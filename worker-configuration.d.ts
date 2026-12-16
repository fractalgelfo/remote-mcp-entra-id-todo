interface Env {
	MCP: DurableObjectNamespace;
	COOKIE_ENCRYPTION_KEY: string;
	ENTRA_CLIENT_ID: string;
	ENTRA_CLIENT_SECRET: string;
	ENTRA_TENANT_ID: string;
	DEFAULT_TIMEZONE?: string;
	DEFAULT_LIST_NAME?: string;
}
