// Owner allowlist for this private, single-user server.
//
// ALLOWED_USER_ID holds the owner's Microsoft Graph user id (the `id` from GET /me:
// a GUID for work/school accounts, a 16-hex-digit id for personal Microsoft accounts).
// Graph only answers /me for a token it validated, so this id is verified and stable.
// Email addresses are never used for identity. Several ids may be comma-separated.
//
// FAIL CLOSED: if ALLOWED_USER_ID is unset or empty, nobody is allowed.

export type AllowDecision = { allowed: boolean; configured: boolean };

export function parseAllowedIds(raw: string | undefined): string[] {
	return (raw ?? "")
		.split(/[\s,]+/)
		.map((s) => s.trim().toLowerCase())
		.filter(Boolean);
}

export function checkAllowed(userId: string | undefined | null, raw: string | undefined): AllowDecision {
	const ids = parseAllowedIds(raw);
	if (ids.length === 0) return { allowed: false, configured: false };
	return { allowed: !!userId && ids.includes(String(userId).trim().toLowerCase()), configured: true };
}
