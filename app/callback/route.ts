import { config } from "@/lib/config";
import { completeEntraSignIn } from "@/lib/entra";
import { htmlPage } from "@/lib/http";
import { issueAuthCode, takePendingAuth } from "@/lib/oauth";

export const dynamic = "force-dynamic";

/** Entra redirects here after Microsoft sign-in. */
export async function GET(req: Request) {
  const p = new URL(req.url).searchParams;
  const state = p.get("state");
  const pending = state ? await takePendingAuth(state) : null;
  if (!pending) return htmlPage("Sign-in expired", "This sign-in link has expired or was already used. Start connecting again from Claude.");
  const back = (params: Record<string, string>) => {
    const u = new URL(pending.redirectUri);
    for (const [k, v] of Object.entries(params)) u.searchParams.set(k, v);
    if (pending.state) u.searchParams.set("state", pending.state);
    u.searchParams.set("iss", config.baseUrl);
    return Response.redirect(u.toString(), 302);
  };
  const entraError = p.get("error");
  if (entraError) {
    return back({ error: "access_denied", error_description: `${entraError}: ${p.get("error_description") ?? ""}`.slice(0, 500) });
  }
  const code = p.get("code");
  if (!code) return back({ error: "server_error", error_description: "Microsoft did not return an authorization code" });
  try {
    const user = await completeEntraSignIn(code, pending.entraVerifier);
    const ourCode = await issueAuthCode({
      clientId: pending.clientId,
      redirectUri: pending.redirectUri,
      codeChallenge: pending.codeChallenge,
      scope: pending.scope,
      resource: pending.resource,
      oid: user.oid,
    });
    return back({ code: ourCode });
  } catch (e) {
    console.error("callback failed", e);
    return back({ error: "access_denied", error_description: (e as Error).message.slice(0, 500) });
  }
}
