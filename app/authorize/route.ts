import { randomToken } from "@/lib/crypto";
import { entraAuthorizeUrl } from "@/lib/entra";
import { htmlPage } from "@/lib/http";
import { MCP_SCOPE, OAuthError, getClient, redirectMatches, savePendingAuth } from "@/lib/oauth";

export const dynamic = "force-dynamic";

export async function GET(req: Request) {
  const p = new URL(req.url).searchParams;
  const clientId = p.get("client_id");
  const redirectUri = p.get("redirect_uri");
  // Until client and redirect_uri are validated, errors are shown here, never redirected.
  let client;
  try {
    client = await getClient(clientId);
  } catch (e) {
    return htmlPage("Can't connect", e instanceof OAuthError ? e.message : "Unknown client.");
  }
  if (!redirectUri || !redirectMatches(client.redirect_uris, redirectUri)) {
    return htmlPage("Can't connect", "The redirect_uri does not match this client's registration.");
  }
  const back = (error: string, description: string) => {
    const u = new URL(redirectUri);
    u.searchParams.set("error", error);
    u.searchParams.set("error_description", description);
    if (p.get("state")) u.searchParams.set("state", p.get("state")!);
    return Response.redirect(u.toString(), 302);
  };
  if (p.get("response_type") !== "code") return back("unsupported_response_type", "response_type must be code");
  const challenge = p.get("code_challenge");
  if (!challenge || p.get("code_challenge_method") !== "S256") return back("invalid_request", "PKCE with S256 is required");
  const entraVerifier = randomToken(48);
  const pendingId = await savePendingAuth({
    clientId: client.client_id,
    redirectUri,
    codeChallenge: challenge,
    state: p.get("state") ?? undefined,
    scope: MCP_SCOPE,
    resource: p.get("resource") ?? undefined,
    entraVerifier,
  });
  return Response.redirect(entraAuthorizeUrl(pendingId, entraVerifier), 302);
}
