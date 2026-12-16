import type { AuthRequest, OAuthHelpers } from "@cloudflare/workers-oauth-provider";
import { Hono } from "hono";
import { fetchUpstreamAuthToken, getUpstreamAuthorizeUrl, type Props } from "./utils";
import { approvedClientCookie, clientIdAlreadyApproved, renderApprovalDialog } from "./workers-oauth-utils";
import { checkAllowed } from "./allowlist";
import { cookieValue, randomToken, sha256Hex, timingSafeEqualStr } from "./auth-state";

export const ENTRA_SCOPE = "openid profile email User.Read Tasks.ReadWrite offline_access";

// One-time, server-side state (KV, 10 min TTL) bound to the browser by a __Host- cookie.
// Prevents login CSRF / authorization-code injection and consent-form CSRF.
const STATE_TTL_SECONDS = 600;
const APPROVAL_COOKIE = "__Host-mb_approval";
const STATE_COOKIE = "__Host-mb_state";

const SECURITY_HEADERS: Record<string, string> = {
	"X-Frame-Options": "DENY",
	"Content-Security-Policy": "frame-ancestors 'none'",
	"Referrer-Policy": "no-referrer",
	"X-Content-Type-Options": "nosniff",
	"Cache-Control": "no-store",
};

const app = new Hono<{ Bindings: Env & { OAUTH_PROVIDER: OAuthHelpers } }>();

function shortCookie(name: string, value: string): string {
	return `${name}=${value}; HttpOnly; Secure; Path=/; SameSite=Lax; Max-Age=${STATE_TTL_SECONDS}`;
}

function clearCookie(name: string): string {
	return `${name}=; HttpOnly; Secure; Path=/; SameSite=Lax; Max-Age=0`;
}

function textResponse(body: string, status: number, extra: Record<string, string> = {}): Response {
	return new Response(body, {
		status,
		headers: { "Content-Type": "text/plain; charset=utf-8", ...SECURITY_HEADERS, ...extra },
	});
}

app.get("/authorize", async (c) => {
	let oauthReqInfo: AuthRequest;
	try {
		oauthReqInfo = await c.env.OAUTH_PROVIDER.parseAuthRequest(c.req.raw);
	} catch {
		return textResponse("Invalid authorization request", 400);
	}
	const { clientId } = oauthReqInfo;
	if (!clientId) {
		return textResponse("Invalid request", 400);
	}

	if (await clientIdAlreadyApproved(c.req.raw, clientId, c.env.COOKIE_ENCRYPTION_KEY)) {
		return redirectToMicrosoft(c.req.raw, oauthReqInfo, c.env);
	}

	// Store the request server-side; the form only carries a random nonce that must
	// match an HttpOnly cookie set on this response (CSRF protection).
	const nonce = randomToken();
	await c.env.OAUTH_KV.put(`mb:approval:${nonce}`, JSON.stringify(oauthReqInfo), {
		expirationTtl: STATE_TTL_SECONDS,
	});

	const dialog = renderApprovalDialog(c.req.raw, {
		client: await c.env.OAUTH_PROVIDER.lookupClient(clientId),
		server: {
			description: `This private MCP server uses Microsoft sign-in and provides access to Microsoft To Do. It will redirect to: ${new URL(oauthReqInfo.redirectUri).host}`,
			logo: "https://upload.wikimedia.org/wikipedia/commons/4/44/Microsoft_logo.svg",
			name: "Mars Brain",
		},
		state: { nonce },
	});
	const headers = new Headers(dialog.headers);
	for (const [k, v] of Object.entries(SECURITY_HEADERS)) headers.set(k, v);
	headers.append("Set-Cookie", shortCookie(APPROVAL_COOKIE, nonce));
	return new Response(dialog.body, { status: dialog.status, headers });
});

app.post("/authorize", async (c) => {
	let nonce: string | undefined;
	try {
		const form = await c.req.raw.formData();
		const encoded = form.get("state");
		nonce = typeof encoded === "string" ? JSON.parse(atob(encoded))?.nonce : undefined;
	} catch {
		nonce = undefined;
	}
	const cookieNonce = cookieValue(c.req.raw, APPROVAL_COOKIE);
	if (!nonce || !cookieNonce || !timingSafeEqualStr(nonce, cookieNonce)) {
		return textResponse("Approval request expired or invalid. Start the connection again.", 400);
	}
	const key = `mb:approval:${nonce}`;
	const stored = await c.env.OAUTH_KV.get(key);
	await c.env.OAUTH_KV.delete(key);
	if (!stored) {
		return textResponse("Approval request expired. Start the connection again.", 400);
	}
	const oauthReqInfo = JSON.parse(stored) as AuthRequest;

	const response = await redirectToMicrosoft(c.req.raw, oauthReqInfo, c.env);
	response.headers.append(
		"Set-Cookie",
		await approvedClientCookie(c.req.raw, oauthReqInfo.clientId, c.env.COOKIE_ENCRYPTION_KEY),
	);
	response.headers.append("Set-Cookie", clearCookie(APPROVAL_COOKIE));
	return response;
});

async function redirectToMicrosoft(request: Request, oauthReqInfo: AuthRequest, env: Env): Promise<Response> {
	// Random state; the request info stays server-side. The browser gets a cookie with
	// the state's hash, so a callback with someone else's state is rejected.
	const state = randomToken();
	await env.OAUTH_KV.put(`mb:state:${state}`, JSON.stringify(oauthReqInfo), {
		expirationTtl: STATE_TTL_SECONDS,
	});
	const headers = new Headers({
		location: getUpstreamAuthorizeUrl({
			client_id: env.ENTRA_CLIENT_ID,
			redirect_uri: new URL("/callback", request.url).href,
			scope: ENTRA_SCOPE,
			state,
			tenant_id: env.ENTRA_TENANT_ID,
			upstream_url: "https://login.microsoftonline.com/{tenant}/oauth2/v2.0/authorize",
		}),
		...SECURITY_HEADERS,
	});
	headers.append("Set-Cookie", shortCookie(STATE_COOKIE, await sha256Hex(state)));
	return new Response(null, { status: 302, headers });
}

/**
 * OAuth Callback Endpoint
 *
 * Verifies the one-time state against the browser cookie, exchanges the code with
 * Microsoft, enforces the owner allowlist, then issues the MCP grant.
 */
app.get("/callback", async (c) => {
	const upstreamError = c.req.query("error");
	if (upstreamError) {
		return textResponse(`Microsoft sign-in failed: ${upstreamError.replace(/[^a-z_]/gi, "")}`, 400, {
			"Set-Cookie": clearCookie(STATE_COOKIE),
		});
	}

	const state = c.req.query("state") ?? "";
	const cookieHash = cookieValue(c.req.raw, STATE_COOKIE);
	if (!state || !cookieHash || !timingSafeEqualStr(await sha256Hex(state), cookieHash)) {
		return textResponse("Invalid or expired sign-in state. Start the connection again from your MCP client.", 400);
	}
	const stateKey = `mb:state:${state}`;
	const stored = await c.env.OAUTH_KV.get(stateKey);
	await c.env.OAUTH_KV.delete(stateKey);
	if (!stored) {
		return textResponse("Sign-in state expired. Start the connection again from your MCP client.", 400);
	}
	const oauthReqInfo = JSON.parse(stored) as AuthRequest;

	const [tokens, errResponse] = await fetchUpstreamAuthToken({
		client_id: c.env.ENTRA_CLIENT_ID,
		client_secret: c.env.ENTRA_CLIENT_SECRET,
		code: c.req.query("code"),
		redirect_uri: new URL("/callback", c.req.url).href,
		tenant_id: c.env.ENTRA_TENANT_ID,
		upstream_url: "https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token",
	});
	if (errResponse) return errResponse;

	const userResponse = await fetch("https://graph.microsoft.com/v1.0/me", {
		headers: { Authorization: `Bearer ${tokens.access_token}` },
	});
	if (!userResponse.ok) {
		console.error("Failed to fetch user info:", userResponse.status);
		return textResponse("Failed to fetch user info", 502);
	}
	const user = (await userResponse.json()) as {
		id: string;
		displayName: string;
		mail: string;
		userPrincipalName: string;
	};

	// Owner allowlist, enforced BEFORE any MCP token is issued. Fails closed.
	const decision = checkAllowed(user.id, c.env.ALLOWED_USER_ID);
	if (!decision.allowed) {
		console.warn(
			decision.configured
				? `Rejected sign-in: Graph user id not in ALLOWED_USER_ID: ${user.id}`
				: `Rejected sign-in: ALLOWED_USER_ID is not configured. Signing-in Graph user id: ${user.id}`,
		);
		const help = decision.configured
			? ""
			: `\n\nThis server has no owner configured yet. If this is your server, set the Cloudflare secret ALLOWED_USER_ID to:\n\n${user.id}\n\nthen connect again.`;
		return textResponse(`This Microsoft account is not authorized to use this server.${help}`, 403, {
			"Set-Cookie": clearCookie(STATE_COOKIE),
		});
	}

	const { redirectTo } = await c.env.OAUTH_PROVIDER.completeAuthorization({
		metadata: { label: user.displayName },
		// Stored encrypted in the grant. refreshToken is stripped before reaching the MCP session.
		props: {
			accessToken: tokens.access_token,
			refreshToken: tokens.refresh_token,
			accessTokenExpiresAt: Date.now() + (tokens.expires_in ?? 3600) * 1000,
			displayName: user.displayName,
			id: user.id,
			mail: user.mail || user.userPrincipalName,
			userPrincipalName: user.userPrincipalName,
		} as Props,
		request: oauthReqInfo,
		scope: oauthReqInfo.scope,
		userId: user.id,
	});

	return new Response(null, {
		status: 302,
		headers: { location: redirectTo, "Set-Cookie": clearCookie(STATE_COOKIE), ...SECURITY_HEADERS },
	});
});

export { app as EntraHandler };
