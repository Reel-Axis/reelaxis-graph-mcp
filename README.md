# ReelAxis Microsoft 365 MCP

Remote MCP server for Microsoft Graph, hosted on Vercel. It replaces Claude's built-in Microsoft 365 connector for the ReelAxis team and adds what that connector can't do:

- **Send from shared mailboxes**: send as, or on behalf of, a shared mailbox. Drafts, replies and forwards inside shared mailboxes.
- **Create and edit calendars and events**, including calendars colleagues have shared with you.
- **Teams meeting transcripts, recordings and Copilot recaps.**
- **Large attachments** from OneDrive or SharePoint (up to about 35 MB), using upload sessions.
- **`graph_request`** for any other Graph endpoint the granted scopes allow.

Every person signs in with their own Microsoft account (delegated OAuth). Only accounts in the ReelAxis tenant are accepted.

## Tools (53)

| Area | Tools |
|---|---|
| Mail | `mail_search`, `mail_get`, `mail_list_folders`, `mail_send`, `mail_draft_create`, `mail_draft_update`, `mail_draft_send`, `mail_reply`, `mail_forward`, `mail_update`, `mail_move`, `mail_attachment_get`, `mail_auto_reply` |
| Calendar | `calendar_list`, `calendar_create`, `calendar_update`, `calendar_delete`, `events_list`, `event_get`, `event_create`, `event_update`, `event_cancel`, `event_respond`, `find_meeting_times`, `get_free_busy` |
| Contacts | `contacts_search`, `contact_folders_list`, `contact_create`, `contact_update`, `contact_delete` |
| Meetings | `meeting_find`, `meetings_recent_transcripts`, `meeting_transcripts_list`, `meeting_transcript_get`, `meeting_recordings_list`, `meeting_ai_insights` |
| Teams | `teams_list`, `channels_list`, `channel_messages_list`, `channel_message_send`, `chats_list`, `chat_messages_list`, `chat_message_send`, `chat_create` |
| Files | `files_search`, `files_list`, `file_read` (text, .docx, .pptx, .xlsx), `file_upload`, `sites_search` |
| People | `me` (profile and granted scopes), `users_search`, `people_relevant` |
| Anything else | `graph_request` |

Mail and calendar tools take `mailbox`, `from_mailbox` or `owner` to work in a shared mailbox or someone else's calendar.

## Scopes

Defined in `src/lib/scopes.ts`. The list is the 32 delegated scopes the built-in M365 connector holds in our tenant, plus:

| Added scope | Why |
|---|---|
| `Mail.Send.Shared` | Send as or on behalf of shared mailboxes |
| `Mail.ReadWrite.Shared` | Drafts, moves and flags inside shared mailboxes |
| `Calendars.ReadWrite.Shared` | Create and edit events on calendars shared with you |
| `People.Read` | Relevant-people lookup |
| `Contacts.ReadWrite` | Your Outlook contacts |
| `Contacts.ReadWrite.Shared` | Contacts in shared mailboxes |

`openid profile offline_access` are always requested. Add more scopes to the list (or set `GRAPH_SCOPES`), then re-grant admin consent.

## How it works

```
Claude ──OAuth 2.1 + PKCE──▶ this server ──OAuth (confidential client)──▶ Entra ID
   │  opaque rgm_at_ token          │  Graph refresh token, AES-256-GCM encrypted in Upstash
   └────────── /mcp ───────────────▶│──────── Bearer Graph token ────────▶ graph.microsoft.com
```

- This server is the OAuth authorization server Claude talks to. It supports dynamic client registration (`/register`) and Client ID Metadata Documents.
- Registered redirect URIs must be on an allowlist (claude.ai, claude.com, and loopback for desktop/CLI clients).
- Microsoft tokens never leave the server. Claude gets short-lived opaque tokens (1 hour). Refresh tokens last 30 days and rotate on every use.
- When a person's Microsoft sign-in is revoked or expires, their next request gets a 401 and Claude asks them to reconnect.

## Setup

### 1. Entra app registration (needs an Entra admin)

1. Entra admin center → App registrations → New registration.
   - Name: `ReelAxis Claude MCP`
   - Supported account types: **Single tenant**
   - Redirect URI (Web): `https://<your-domain>/callback`
2. Certificates & secrets → New client secret. Save its value.
3. API permissions → Microsoft Graph → **Delegated** → add every scope in `src/lib/scopes.ts`.
4. Click **Grant admin consent for ReelAxis**. Several scopes (`*.All`, `OnlineMeeting*`) can't be consented to by regular users.
5. Note the Application (client) ID and Directory (tenant) ID.

### 2. Exchange permissions for shared mailboxes

Graph scopes allow the app to *attempt* shared-mailbox actions. Exchange decides who actually can. For each person and shared mailbox, in the Exchange admin center → Mailboxes → *shared mailbox* → Delegation:
- **Read and manage (Full Access)** to read it and to create drafts in it.
- **Send as** for `send_mode: "send_as"` (the default), or **Send on behalf** for `send_mode: "on_behalf"`.

For editing a colleague's calendar, they share it with **Can edit** (or make you a delegate).

### 3. Vercel

1. Import this repo as a Vercel project. The framework is detected as Next.js.
2. Storage → add **Upstash Redis** (Marketplace). It sets `KV_REST_API_URL` and `KV_REST_API_TOKEN`.
3. Add environment variables from `.env.example`: `ENTRA_TENANT_ID`, `ENTRA_CLIENT_ID`, `ENTRA_CLIENT_SECRET`, `PUBLIC_BASE_URL`, `TOKEN_ENCRYPTION_KEY` (`openssl rand -base64 32`).
4. Add the custom domain (for example `graph-mcp.reelaxis.ai`). Make sure `PUBLIC_BASE_URL` and the Entra redirect URI use it.
5. Deploy.

### 4. Claude

Organization owner: Claude → Admin settings → Connectors → Add custom connector → URL `https://<your-domain>/mcp`. Each person then clicks Connect and signs in with Microsoft. Ask Claude to run the `me` tool to confirm. It lists granted scopes and flags any that are missing.

## Known Microsoft limits

- **Transcripts and recordings**: Graph returns them only to the meeting **organizer**, and only if transcription or recording was on.
- **Copilot recaps** (`meeting_ai_insights`) need a Microsoft 365 Copilot license and appear a few hours after the meeting.
- **Mail search** (`query`) is relevance-ranked and can't be combined with filters. That is a Graph limitation.
- PDFs and images can't be read as text by `file_read`.
- **Shared mailbox settings** (automatic replies, inbox rules) can't be changed with delegated access; there is no `.Shared` mailbox-settings scope. `mail_auto_reply` works on your own mailbox only. Use the Exchange admin center for shared mailboxes.

## Development

```bash
npm install
npm run typecheck
npm test        # unit tests + end-to-end tests (real Next.js server, mock Entra/Graph, official MCP client)
npm run dev     # local; without Upstash env vars it uses an in-memory store
```

The end-to-end suite covers discovery, the 401 challenge, the redirect allowlist, PKCE, single-use codes, tenant enforcement, refresh rotation, send-as and send-on-behalf, large attachments over upload sessions, calendar and Teams event creation, transcript reading, error hints and `graph_request` host restriction.
