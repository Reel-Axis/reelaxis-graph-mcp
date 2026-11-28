import { createMcpHandler, withMcpAuth } from "mcp-handler";
import { config } from "@/lib/config";
import { getUser } from "@/lib/entra";
import { lookupAccessToken } from "@/lib/oauth";
import { registerAllTools } from "@/tools";

export const dynamic = "force-dynamic";
export const maxDuration = 300;

const handler = createMcpHandler(
  (server) => {
    registerAllTools(server);
  },
  {
    serverInfo: { name: "reelaxis-microsoft-365", version: "0.1.0" },
    instructions:
      "Microsoft 365 for ReelAxis: Outlook mail (including shared mailboxes: pass mailbox / from_mailbox), calendars (create and edit events and calendars, including calendars shared with you), Teams chats and channels, Teams meeting transcripts, recordings and Copilot recaps, OneDrive/SharePoint files, and a graph_request tool for any other Microsoft Graph endpoint. Always confirm before sending, posting or deleting.",
  },
);

const authed = withMcpAuth(
  handler,
  async (_req, token) => {
    if (!token) return undefined;
    const rec = await lookupAccessToken(token);
    if (!rec) return undefined;
    const user = await getUser(rec.oid);
    if (!user) return undefined; // Microsoft sign-in revoked: force the client to re-authorize
    return {
      token,
      clientId: rec.clientId,
      scopes: rec.scope.split(" "),
      expiresAt: rec.exp,
      extra: { oid: rec.oid, upn: user.upn },
    };
  },
  { required: true, resourceMetadataPath: "/.well-known/oauth-protected-resource/mcp", resourceUrl: config.baseUrl },
);

export { authed as GET, authed as POST, authed as DELETE };
