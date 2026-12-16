/**
 * Constructs an authorization URL for Microsoft Entra ID (Azure AD).
 *
 * @param {Object} options
 * @param {string} options.upstream_url - The authorization endpoint URL
 * @param {string} options.client_id - The Azure AD application client ID
 * @param {string} options.redirect_uri - The redirect URI
 * @param {string} options.scope - The requested scopes
 * @param {string} [options.state] - The state parameter
 * @param {string} [options.tenant_id] - The tenant ID (defaults to 'common')
 *
 * @returns {string} The authorization URL
 */
export function getUpstreamAuthorizeUrl({
	upstream_url,
	client_id,
	scope,
	redirect_uri,
	state,
	tenant_id = "common",
}: {
	upstream_url: string;
	client_id: string;
	scope: string;
	redirect_uri: string;
	state?: string;
	tenant_id?: string;
}): string {
	// Replace {tenant} in the URL with actual tenant ID
	const url = upstream_url.replace("{tenant}", tenant_id);
	const upstream = new URL(url);
	
	upstream.searchParams.set("client_id", client_id);
	upstream.searchParams.set("redirect_uri", redirect_uri);
	upstream.searchParams.set("scope", scope);
	upstream.searchParams.set("response_type", "code");
	upstream.searchParams.set("response_mode", "query");
	if (state) upstream.searchParams.set("state", state);
	
	return upstream.href;
}

export type UpstreamTokens = {
	access_token: string;
	refresh_token?: string;
	expires_in?: number;
};

async function postTokenRequest(url: string, body: URLSearchParams): Promise<[UpstreamTokens, null] | [null, Response]> {
	const resp = await fetch(url, {
		method: "POST",
		headers: { "Content-Type": "application/x-www-form-urlencoded" },
		body: body.toString(),
	});
	// Never log the raw response: it can contain tokens. Log only the OAuth error code.
	const data = (await resp.json().catch(() => ({}))) as Partial<UpstreamTokens> & {
		error?: string;
		error_description?: string;
	};
	if (!resp.ok || !data.access_token) {
		console.error(
			"Token request failed:",
			resp.status,
			data.error ?? "unknown_error",
			(data.error_description ?? "").split("\n")[0].slice(0, 200),
		);
		return [null, new Response("Failed to fetch access token", { status: resp.ok ? 400 : 502 })];
	}
	return [{ access_token: data.access_token, refresh_token: data.refresh_token, expires_in: Number(data.expires_in) || undefined }, null];
}

/**
 * Exchanges an authorization code at the Microsoft Entra ID token endpoint.
 * Returns the access token plus refresh token and lifetime when Entra provides them.
 */
export async function fetchUpstreamAuthToken({
	client_id,
	client_secret,
	code,
	redirect_uri,
	upstream_url,
	tenant_id = "common",
}: {
	code: string | undefined;
	upstream_url: string;
	client_secret: string;
	redirect_uri: string;
	client_id: string;
	tenant_id?: string;
}): Promise<[UpstreamTokens, null] | [null, Response]> {
	if (!code) {
		return [null, new Response("Missing code", { status: 400 })];
	}
	const url = upstream_url.replace("{tenant}", tenant_id);
	return postTokenRequest(
		url,
		new URLSearchParams({ client_id, client_secret, code, redirect_uri, grant_type: "authorization_code" }),
	);
}

/** Uses an Entra refresh token to get a new access token (Entra may rotate the refresh token). */
export async function refreshUpstreamToken({
	client_id,
	client_secret,
	refresh_token,
	scope,
	tenant_id = "common",
}: {
	client_id: string;
	client_secret: string;
	refresh_token: string;
	scope: string;
	tenant_id?: string;
}): Promise<[UpstreamTokens, null] | [null, Response]> {
	const url = `https://login.microsoftonline.com/${tenant_id || "common"}/oauth2/v2.0/token`;
	return postTokenRequest(
		url,
		new URLSearchParams({ client_id, client_secret, refresh_token, scope, grant_type: "refresh_token" }),
	);
}

// Context from the auth process, encrypted & stored in the auth token
// and provided to the DurableMCP as this.props
export type Props = {
	userPrincipalName: string;
	displayName: string;
	mail: string;
	id: string;
	accessToken: string;
	/** Entra refresh token. Kept only in the encrypted grant, stripped from MCP session props. */
	refreshToken?: string;
	/** Epoch ms when accessToken expires. */
	accessTokenExpiresAt?: number;
};
