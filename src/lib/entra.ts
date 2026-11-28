import { config } from "./config";
import { decryptJson, encrypt, encryptJson, decrypt, sha256 } from "./crypto";
import { entraScopeString } from "./scopes";
import { getStore } from "./store";

type EntraTokenResponse = {
  access_token: string;
  refresh_token?: string;
  id_token?: string;
  expires_in: number;
  scope?: string;
  error?: string;
  error_description?: string;
};

export type UserRecord = {
  oid: string;
  tid: string;
  upn: string;
  name: string;
  refreshToken: string;
  grantedScopes: string[];
  updatedAt: number;
};

function tokenEndpoint() {
  return `${config.authority}/${config.tenantId}/oauth2/v2.0/token`;
}

export function entraRedirectUri() {
  return `${config.baseUrl}/callback`;
}

export function entraAuthorizeUrl(state: string, codeVerifier: string): string {
  const u = new URL(`${config.authority}/${config.tenantId}/oauth2/v2.0/authorize`);
  u.searchParams.set("client_id", config.clientId);
  u.searchParams.set("response_type", "code");
  u.searchParams.set("redirect_uri", entraRedirectUri());
  u.searchParams.set("response_mode", "query");
  u.searchParams.set("scope", entraScopeString());
  u.searchParams.set("state", state);
  u.searchParams.set("code_challenge", sha256(codeVerifier));
  u.searchParams.set("code_challenge_method", "S256");
  return u.toString();
}

async function postToken(params: Record<string, string>): Promise<EntraTokenResponse> {
  const body = new URLSearchParams({
    client_id: config.clientId,
    client_secret: config.clientSecret,
    scope: entraScopeString(),
    ...params,
  });
  const res = await fetch(tokenEndpoint(), {
    method: "POST",
    headers: { "content-type": "application/x-www-form-urlencoded" },
    body,
  });
  const json = (await res.json().catch(() => ({}))) as EntraTokenResponse;
  if (!res.ok || json.error) {
    const err = new Error(`Entra token request failed: ${json.error ?? res.status} ${json.error_description ?? ""}`.trim());
    (err as Error & { code?: string }).code = json.error;
    throw err;
  }
  return json;
}

/**
 * The id_token came straight from Entra's token endpoint over TLS on an
 * authenticated back-channel request, so per OIDC Core 3.1.3.7 its claims can
 * be read without re-verifying the signature.
 */
function readIdToken(idToken: string): Record<string, unknown> {
  const part = idToken.split(".")[1];
  return JSON.parse(Buffer.from(part, "base64url").toString("utf8"));
}

const userKey = (oid: string) => `user:${oid}`;
const accessKey = (oid: string) => `gat:${oid}`;

/** Finish Microsoft sign-in: exchange the code, enforce tenant, persist encrypted tokens. */
export async function completeEntraSignIn(code: string, codeVerifier: string): Promise<UserRecord> {
  const tok = await postToken({
    grant_type: "authorization_code",
    code,
    code_verifier: codeVerifier,
    redirect_uri: entraRedirectUri(),
  });
  if (!tok.id_token || !tok.refresh_token) throw new Error("Entra did not return an id_token and refresh_token");
  const claims = readIdToken(tok.id_token);
  const tid = String(claims.tid ?? "");
  const oid = String(claims.oid ?? "");
  if (tid.toLowerCase() !== config.tenantId.toLowerCase()) {
    throw new Error("This connector only accepts accounts from the ReelAxis Microsoft 365 tenant.");
  }
  if (!oid) throw new Error("Entra id_token has no oid claim");
  const user: UserRecord = {
    oid,
    tid,
    upn: String(claims.preferred_username ?? claims.upn ?? ""),
    name: String(claims.name ?? ""),
    refreshToken: tok.refresh_token,
    grantedScopes: (tok.scope ?? "").split(" ").filter(Boolean),
    updatedAt: Date.now(),
  };
  const store = getStore();
  await store.set(userKey(oid), encryptJson(user));
  await store.set(accessKey(oid), encrypt(tok.access_token), Math.max(60, tok.expires_in - 300));
  return user;
}

export async function getUser(oid: string): Promise<UserRecord | null> {
  const raw = await getStore().get(userKey(oid));
  return raw ? decryptJson<UserRecord>(raw) : null;
}

export class ReauthRequiredError extends Error {}

/** Graph access token for a user, refreshing through Entra when the cached one is gone. */
export async function getGraphAccessToken(oid: string, forceRefresh = false): Promise<string> {
  const store = getStore();
  if (!forceRefresh) {
    const cached = await store.get(accessKey(oid));
    if (cached) return decrypt(cached);
  }
  const user = await getUser(oid);
  if (!user) throw new ReauthRequiredError("No Microsoft sign-in on file. Reconnect the connector in Claude.");
  let tok: EntraTokenResponse;
  try {
    tok = await postToken({ grant_type: "refresh_token", refresh_token: user.refreshToken });
  } catch (e) {
    if ((e as { code?: string }).code === "invalid_grant") {
      await store.del(userKey(oid));
      throw new ReauthRequiredError("Microsoft sign-in expired or was revoked. Reconnect the connector in Claude.");
    }
    throw e;
  }
  if (tok.refresh_token) {
    user.refreshToken = tok.refresh_token;
    user.grantedScopes = (tok.scope ?? "").split(" ").filter(Boolean);
    user.updatedAt = Date.now();
    await store.set(userKey(oid), encryptJson(user));
  }
  await store.set(accessKey(oid), encrypt(tok.access_token), Math.max(60, tok.expires_in - 300));
  return tok.access_token;
}
