/**
 * Delegated Microsoft Graph scopes requested at sign-in.
 *
 * BASE_CONNECTOR_SCOPES mirrors what the built-in Claude Microsoft 365 connector
 * is granted in the ReelAxis tenant (pulled with get_granted_scopes on 2026-11-28).
 * ADDED_SCOPES are the reasons this server exists.
 */
export const BASE_CONNECTOR_SCOPES = [
  "Calendars.Read",
  "Calendars.Read.Shared",
  "Calendars.ReadWrite",
  "Channel.ReadBasic.All",
  "ChannelMessage.Read.All",
  "ChannelMessage.Send",
  "Chat.Create",
  "Chat.Read",
  "Chat.ReadBasic",
  "ChatMember.Read",
  "ChatMessage.Read",
  "ChatMessage.Send",
  "Files.Read",
  "Files.Read.All",
  "Files.ReadWrite.All",
  "Mail.Read",
  "Mail.Read.Shared",
  "Mail.ReadBasic",
  "Mail.ReadWrite",
  "Mail.Send",
  "MailboxFolder.Read",
  "MailboxItem.Read",
  "MailboxSettings.Read",
  "MailboxSettings.ReadWrite",
  "OnlineMeetingAiInsight.Read.All",
  "OnlineMeetingArtifact.Read.All",
  "OnlineMeetingRecording.Read.All",
  "OnlineMeetings.Read",
  "OnlineMeetingTranscript.Read.All",
  "Sites.Read.All",
  "User.Read",
  "User.ReadBasic.All",
] as const;

export const ADDED_SCOPES = [
  "Mail.Send.Shared", // send as / on behalf of shared mailboxes
  "Mail.ReadWrite.Shared", // drafts, moves and flags inside shared mailboxes
  "Calendars.ReadWrite.Shared", // create and edit events on calendars shared with the user
  "People.Read", // relevant-people lookup
  "Contacts.ReadWrite", // your Outlook contacts
  "Contacts.ReadWrite.Shared", // contacts in shared mailboxes
] as const;

const OIDC = ["openid", "profile", "offline_access"];

export function graphScopes(): string[] {
  const override = process.env.GRAPH_SCOPES?.trim();
  const list = override
    ? override.split(/[\s,]+/).filter(Boolean)
    : [...BASE_CONNECTOR_SCOPES, ...ADDED_SCOPES];
  return list;
}

/** Scope string sent to Entra: fully-qualified Graph scopes plus OIDC scopes. */
export function entraScopeString(): string {
  return [...graphScopes().map((s) => `https://graph.microsoft.com/${s}`), ...OIDC].join(" ");
}
