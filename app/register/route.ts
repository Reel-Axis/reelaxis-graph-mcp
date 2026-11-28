import { json, oauthErrorResponse, options } from "@/lib/http";
import { OAuthError, registerClient } from "@/lib/oauth";

export const dynamic = "force-dynamic";

export async function POST(req: Request) {
  try {
    const body = (await req.json().catch(() => null)) as Record<string, unknown> | null;
    if (!body) throw new OAuthError("invalid_client_metadata", "Body must be JSON");
    return json(await registerClient(body), 201);
  } catch (e) {
    return oauthErrorResponse(e);
  }
}
export const OPTIONS = options;
