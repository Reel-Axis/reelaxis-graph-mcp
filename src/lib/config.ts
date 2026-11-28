function req(name: string): string {
  const v = process.env[name];
  if (!v) throw new Error(`Missing required environment variable ${name}`);
  return v;
}

export const config = {
  get tenantId() {
    return req("ENTRA_TENANT_ID");
  },
  get clientId() {
    return req("ENTRA_CLIENT_ID");
  },
  get clientSecret() {
    return req("ENTRA_CLIENT_SECRET");
  },
  /** Public origin of this deployment, e.g. https://graph-mcp.reelaxis.ai (no trailing slash). */
  get baseUrl() {
    const explicit = process.env.PUBLIC_BASE_URL;
    if (explicit) return explicit.replace(/\/+$/, "");
    if (process.env.VERCEL_PROJECT_PRODUCTION_URL) return `https://${process.env.VERCEL_PROJECT_PRODUCTION_URL}`;
    return "http://localhost:3000";
  },
  get authority() {
    return (process.env.ENTRA_AUTHORITY || "https://login.microsoftonline.com").replace(/\/+$/, "");
  },
  get graphBase() {
    return (process.env.GRAPH_BASE || "https://graph.microsoft.com").replace(/\/+$/, "");
  },
  get encryptionKey() {
    return req("TOKEN_ENCRYPTION_KEY");
  },
  /**
   * Redirect URIs MCP clients may register. Entries ending in "*" are prefixes.
   * Loopback URIs (any port) are always allowed for desktop and CLI clients.
   */
  get allowedRedirects(): string[] {
    const raw = process.env.ALLOWED_REDIRECT_URIS;
    if (raw) return raw.split(/[\s,]+/).filter(Boolean);
    return ["https://claude.ai/api/mcp/auth_callback", "https://claude.com/api/mcp/auth_callback"];
  },
  accessTokenTtl: 60 * 60, // 1 hour
  refreshTokenTtl: 60 * 60 * 24 * 30, // 30 days, rotated on every use
  authCodeTtl: 5 * 60,
  pendingAuthTtl: 10 * 60,
};
