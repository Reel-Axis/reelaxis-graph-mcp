/**
 * OAuth 2.1 authorization server that MCP clients (Claude) talk to.
 * It fronts Entra: clients get opaque tokens from us; Graph tokens never leave the server.
 */
import { config } from "./config";
import { randomToken, safeEqual, sha256, verifyPkce } from "./crypto";
import { getStore } from "./store";

export type OAuthClient = {
  client_id: string;
  client_secret_hash?: string;
  redirect_uris: string[];
  client_name?: string;
  token_endpoint_auth_method: "none" | "client_secret_post" | "client_secret_basic";
  created_at: number;
};

export class OAuthError extends Error {
  constructor(public error: string, description: string, public status = 400) {
    super(description);
  }
  toJSON() {
    return { error: this.error, error_description: this.message };
  }
}

function isLoopback(uri: URL) {
  return uri.protocol === "http:" && (uri.hostname === "localhost" || uri.hostname === "127.0.0.1" || uri.hostname === "[::1]");
}

export function redirectUriAllowed(raw: string): boolean {
  let u: URL;
  try {
    u = new URL(raw);
  } catch {
    return false;
  }
  if (u.hash) return false;
  if (isLoopback(u)) return true;
  if (u.protocol !== "https:") return false;
  return config.allowedRedirects.some((a) => (a.endsWith("*") ? raw.startsWith(a.slice(0, -1)) : raw === a));
}

/** Loopback redirects match on everything but the port (RFC 8252 7.3). */
export function redirectMatches(registered: string[], requested: string): boolean {
  if (registered.includes(requested)) return true;
  let r: URL;
  try {
    r = new URL(requested);
  } catch {
    return false;
  }
  if (!isLoopback(r)) return false;
  return registered.some((reg) => {
    try {
      const g = new URL(reg);
      return isLoopback(g) && g.hostname === r.hostname && g.pathname === r.pathname && g.search === r.search;
    } catch {
      return false;
    }
  });
}

const clientKey = (id: string) => `client:${id}`;

/** RFC 7591 dynamic client registration. */
export async function registerClient(body: Record<string, unknown>) {
  const redirect_uris = body.redirect_uris;
  if (!Array.isArray(redirect_uris) || redirect_uris.length === 0 || !redirect_uris.every((u) => typeof u === "string")) {
    throw new OAuthError("invalid_redirect_uri", "redirect_uris must be a non-empty array of strings");
  }
  const bad = redirect_uris.find((u) => !redirectUriAllowed(u));
  if (bad) throw new OAuthError("invalid_redirect_uri", `redirect_uri not allowed by this server: ${bad}`);
  const method = (body.token_endpoint_auth_method as string) || "none";
  if (!["none", "client_secret_post", "client_secret_basic"].includes(method)) {
    throw new OAuthError("invalid_client_metadata", `Unsupported token_endpoint_auth_method ${method}`);
  }
  const client_id = `rgm_${randomToken(18)}`;
  const secret = method === "none" ? undefined : randomToken(32);
  const client: OAuthClient = {
    client_id,
    client_secret_hash: secret ? sha256(secret) : undefined,
    redirect_uris: redirect_uris as string[],
    client_name: typeof body.client_name === "string" ? body.client_name.slice(0, 200) : undefined,
    token_endpoint_auth_method: method as OAuthClient["token_endpoint_auth_method"],
    created_at: Math.floor(Date.now() / 1000),
  };
  await getStore().set(clientKey(client_id), JSON.stringify(client));
  return {
    client_id,
    ...(secret ? { client_secret: secret, client_secret_expires_at: 0 } : {}),
    client_id_issued_at: client.created_at,
    redirect_uris: client.redirect_uris,
    client_name: client.client_name,
    token_endpoint_auth_method: method,
    grant_types: ["authorization_code", "refresh_token"],
    response_types: ["code"],
  };
}

/** Client ID Metadata Documents: client_id is an https URL serving the client's metadata. */
async function fetchClientMetadataDocument(clientId: string): Promise<OAuthClient> {
  const url = new URL(clientId);
  if (url.protocol !== "https:" || url.hash || url.pathname === "/") {
    throw new OAuthError("invalid_client", "client_id metadata URL must be https with a path");
  }
  // Only fetch metadata from hosts we already trust as redirect targets (prevents SSRF).
  const trustedHosts = new Set(
    config.allowedRedirects.flatMap((a) => {
      try {
        return [new URL(a.replace(/\*$/, "")).host];
      } catch {
        return [];
      }
    }),
  );
  if (!trustedHosts.has(url.host)) throw new OAuthError("invalid_client", `Client metadata host ${url.host} is not trusted by this server`);
  const cacheKey = `cimd:${sha256(clientId)}`;
  const store = getStore();
  const cached = await store.get(cacheKey);
  if (cached) return JSON.parse(cached);
  const res = await fetch(clientId, { headers: { accept: "application/json" }, redirect: "error", signal: AbortSignal.timeout(5000) });
  if (!res.ok) throw new OAuthError("invalid_client", `Could not fetch client metadata (${res.status})`);
  const text = await res.text();
  if (text.length > 10_000) throw new OAuthError("invalid_client", "Client metadata document too large");
  const doc = JSON.parse(text) as Record<string, unknown>;
  if (doc.client_id !== clientId) throw new OAuthError("invalid_client", "client_id in metadata document does not match");
  const uris = Array.isArray(doc.redirect_uris) ? (doc.redirect_uris as string[]) : [];
  const allowed = uris.filter(redirectUriAllowed);
  if (allowed.length === 0) throw new OAuthError("invalid_client", "No redirect_uris in the metadata document are allowed by this server");
  const client: OAuthClient = {
    client_id: clientId,
    redirect_uris: allowed,
    client_name: typeof doc.client_name === "string" ? doc.client_name : undefined,
    token_endpoint_auth_method: "none",
    created_at: Math.floor(Date.now() / 1000),
  };
  await store.set(cacheKey, JSON.stringify(client), 3600);
  return client;
}

export async function getClient(clientId: string | null | undefined): Promise<OAuthClient> {
  if (!clientId) throw new OAuthError("invalid_client", "client_id is required");
  if (clientId.startsWith("https://")) return fetchClientMetadataDocument(clientId);
  const raw = await getStore().get(clientKey(clientId));
  if (!raw) throw new OAuthError("invalid_client", "Unknown client_id", 401);
  return JSON.parse(raw);
}

export function authenticateClient(client: OAuthClient, secret: string | undefined) {
  if (!client.client_secret_hash) return;
  if (!secret || !safeEqual(sha256(secret), client.client_secret_hash)) {
    throw new OAuthError("invalid_client", "Client authentication failed", 401);
  }
}

/* ---------- pending authorization (between /authorize and Entra callback) ---------- */

export type PendingAuth = {
  clientId: string;
  redirectUri: string;
  codeChallenge: string;
  state?: string;
  scope: string;
  resource?: string;
  entraVerifier: string;
};

export async function savePendingAuth(p: PendingAuth): Promise<string> {
  const id = randomToken(24);
  await getStore().set(`pending:${id}`, JSON.stringify(p), config.pendingAuthTtl);
  return id;
}

export async function takePendingAuth(id: string): Promise<PendingAuth | null> {
  const raw = await getStore().take(`pending:${id}`);
  return raw ? JSON.parse(raw) : null;
}

/* ---------- authorization codes ---------- */

type CodeRecord = Omit<PendingAuth, "entraVerifier" | "state"> & { oid: string };

export async function issueAuthCode(rec: CodeRecord): Promise<string> {
  const code = `rgm_ac_${randomToken(32)}`;
  await getStore().set(`code:${sha256(code)}`, JSON.stringify(rec), config.authCodeTtl);
  return code;
}

/* ---------- access and refresh tokens ---------- */

export type TokenRecord = { oid: string; clientId: string; scope: string; exp: number; resource?: string };

async function issueTokens(oid: string, clientId: string, scope: string, resource?: string) {
  const store = getStore();
  const now = Math.floor(Date.now() / 1000);
  const access = `rgm_at_${randomToken(32)}`;
  const refresh = `rgm_rt_${randomToken(32)}`;
  const at: TokenRecord = { oid, clientId, scope, exp: now + config.accessTokenTtl, resource };
  const rt: TokenRecord = { oid, clientId, scope, exp: now + config.refreshTokenTtl, resource };
  await store.set(`at:${sha256(access)}`, JSON.stringify(at), config.accessTokenTtl);
  await store.set(`rt:${sha256(refresh)}`, JSON.stringify(rt), config.refreshTokenTtl);
  return {
    access_token: access,
    token_type: "Bearer",
    expires_in: config.accessTokenTtl,
    refresh_token: refresh,
    scope,
  };
}

export async function exchangeAuthCode(p: {
  code: string;
  clientId: string;
  redirectUri: string;
  codeVerifier: string;
}) {
  const raw = await getStore().take(`code:${sha256(p.code)}`);
  if (!raw) throw new OAuthError("invalid_grant", "Authorization code is invalid, expired or already used");
  const rec = JSON.parse(raw) as CodeRecord;
  if (rec.clientId !== p.clientId) throw new OAuthError("invalid_grant", "Code was issued to a different client");
  if (rec.redirectUri !== p.redirectUri) throw new OAuthError("invalid_grant", "redirect_uri does not match");
  if (!verifyPkce(p.codeVerifier, rec.codeChallenge)) throw new OAuthError("invalid_grant", "PKCE verification failed");
  return issueTokens(rec.oid, rec.clientId, rec.scope, rec.resource);
}

export async function refreshTokens(refreshToken: string, clientId: string) {
  const raw = await getStore().take(`rt:${sha256(refreshToken)}`);
  if (!raw) throw new OAuthError("invalid_grant", "Refresh token is invalid, expired or already used");
  const rec = JSON.parse(raw) as TokenRecord;
  if (rec.clientId !== clientId) throw new OAuthError("invalid_grant", "Refresh token was issued to a different client");
  return issueTokens(rec.oid, rec.clientId, rec.scope, rec.resource);
}

export async function lookupAccessToken(token: string): Promise<TokenRecord | null> {
  if (!token.startsWith("rgm_at_")) return null;
  const raw = await getStore().get(`at:${sha256(token)}`);
  if (!raw) return null;
  const rec = JSON.parse(raw) as TokenRecord;
  if (rec.exp < Math.floor(Date.now() / 1000)) return null;
  return rec;
}

export const MCP_SCOPE = "graph";
