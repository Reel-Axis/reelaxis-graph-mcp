import { json, oauthErrorResponse, options } from "@/lib/http";
import { OAuthError, authenticateClient, exchangeAuthCode, getClient, refreshTokens } from "@/lib/oauth";

export const dynamic = "force-dynamic";

async function readParams(req: Request): Promise<URLSearchParams> {
  const ct = req.headers.get("content-type") ?? "";
  if (ct.includes("application/json")) {
    const j = (await req.json().catch(() => ({}))) as Record<string, string>;
    return new URLSearchParams(Object.entries(j).map(([k, v]) => [k, String(v)]));
  }
  return new URLSearchParams(await req.text());
}

function basicAuth(req: Request): { id?: string; secret?: string } {
  const h = req.headers.get("authorization");
  if (!h?.toLowerCase().startsWith("basic ")) return {};
  const [id, secret] = Buffer.from(h.slice(6), "base64").toString("utf8").split(":");
  return { id: id && decodeURIComponent(id), secret: secret && decodeURIComponent(secret) };
}

export async function POST(req: Request) {
  try {
    const p = await readParams(req);
    const basic = basicAuth(req);
    const clientId = basic.id ?? p.get("client_id");
    const client = await getClient(clientId);
    authenticateClient(client, basic.secret ?? p.get("client_secret") ?? undefined);
    const grant = p.get("grant_type");
    if (grant === "authorization_code") {
      const code = p.get("code");
      const redirectUri = p.get("redirect_uri");
      const verifier = p.get("code_verifier");
      if (!code || !redirectUri || !verifier) throw new OAuthError("invalid_request", "code, redirect_uri and code_verifier are required");
      return json(await exchangeAuthCode({ code, clientId: client.client_id, redirectUri, codeVerifier: verifier }));
    }
    if (grant === "refresh_token") {
      const rt = p.get("refresh_token");
      if (!rt) throw new OAuthError("invalid_request", "refresh_token is required");
      return json(await refreshTokens(rt, client.client_id));
    }
    throw new OAuthError("unsupported_grant_type", `Unsupported grant_type ${grant}`);
  } catch (e) {
    return oauthErrorResponse(e);
  }
}
export const OPTIONS = options;
