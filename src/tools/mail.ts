import type { McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import { Graph, enc, principal } from "../lib/graph";
import { compact, defineTool, emailList, mailboxParam, recipients, truncate } from "./helpers";

const MSG_SELECT =
  "id,subject,from,sender,toRecipients,ccRecipients,receivedDateTime,sentDateTime,isRead,isDraft,hasAttachments,importance,bodyPreview,conversationId,parentFolderId,webLink,flag,categories";

const INLINE_LIMIT = 3 * 1024 * 1024; // Graph limit for attachments posted in one request
const CHUNK = 327_680 * 12; // upload-session chunk; must be a multiple of 320 KiB

const attachmentInput = z
  .object({
    name: z.string().describe("File name shown to recipients"),
    content_base64: z.string().describe("File bytes, base64-encoded"),
    content_type: z.string().optional(),
  })
  .describe("A file supplied directly. Keep to a few MB; use drive_attachments for large files.");

const driveAttachmentInput = z
  .object({
    drive_id: z.string().optional().describe("Drive id (SharePoint library or someone else's OneDrive). Omit for your own OneDrive."),
    item_id: z.string().optional().describe("Drive item id"),
    path: z.string().optional().describe('Path in your own OneDrive, e.g. "Proposals/Acme.pdf" (used when item_id is not given)'),
  })
  .describe("A OneDrive or SharePoint file to attach (up to about 35 MB per message).");

type FileToAttach = { name: string; bytes: Buffer; contentType: string };

async function resolveDriveFile(g: Graph, d: z.infer<typeof driveAttachmentInput>): Promise<FileToAttach> {
  let base: string;
  if (d.item_id) base = d.drive_id ? `/drives/${enc(d.drive_id)}/items/${enc(d.item_id)}` : `/me/drive/items/${enc(d.item_id)}`;
  else if (d.path) base = `/me/drive/root:/${d.path.replace(/^\/+/, "").split("/").map(enc).join("/")}:`;
  else throw new Error("drive attachment needs item_id or path");
  const meta = await g.get<{ name: string; size: number; file?: { mimeType?: string } }>(base, { $select: "name,size,file" });
  if (meta.size > 35 * 1024 * 1024) throw new Error(`${meta.name} is ${(meta.size / 1048576).toFixed(1)} MB; Outlook's limit is about 35 MB. Share a link instead.`);
  const { data } = await g.bytes(`${base}/content`);
  return { name: meta.name, bytes: data, contentType: meta.file?.mimeType ?? "application/octet-stream" };
}

async function collectFiles(
  g: Graph,
  inline?: z.infer<typeof attachmentInput>[],
  drive?: z.infer<typeof driveAttachmentInput>[],
): Promise<FileToAttach[]> {
  const files: FileToAttach[] = (inline ?? []).map((a) => ({
    name: a.name,
    bytes: Buffer.from(a.content_base64, "base64"),
    contentType: a.content_type ?? "application/octet-stream",
  }));
  for (const d of drive ?? []) files.push(await resolveDriveFile(g, d));
  return files;
}

/** Attach files to an existing draft, using upload sessions for anything over 3 MB. */
async function attachToMessage(g: Graph, msgPath: string, files: FileToAttach[]) {
  for (const f of files) {
    if (f.bytes.length <= INLINE_LIMIT) {
      await g.post(`${msgPath}/attachments`, {
        "@odata.type": "#microsoft.graph.fileAttachment",
        name: f.name,
        contentType: f.contentType,
        contentBytes: f.bytes.toString("base64"),
      });
      continue;
    }
    const session = await g.post<{ uploadUrl: string }>(`${msgPath}/attachments/createUploadSession`, {
      AttachmentItem: { attachmentType: "file", name: f.name, size: f.bytes.length, contentType: f.contentType },
    });
    for (let start = 0; start < f.bytes.length; start += CHUNK) {
      const end = Math.min(start + CHUNK, f.bytes.length);
      const res = await fetch(session.uploadUrl, {
        method: "PUT",
        headers: {
          "content-type": "application/octet-stream",
          "content-length": String(end - start),
          "content-range": `bytes ${start}-${end - 1}/${f.bytes.length}`,
        },
        body: new Uint8Array(f.bytes.subarray(start, end)),
      });
      if (!res.ok) throw new Error(`Attachment upload failed for ${f.name}: ${res.status} ${await res.text()}`);
    }
  }
}

const composeFields = {
  to: emailList.optional(),
  cc: emailList.optional(),
  bcc: emailList.optional(),
  subject: z.string().optional(),
  body: z.string().optional().describe("Message body"),
  body_type: z.enum(["html", "text"]).default("html").describe("Body format. Default html."),
  reply_to: emailList.optional().describe("Reply-To addresses"),
  importance: z.enum(["low", "normal", "high"]).optional(),
  attachments: z.array(attachmentInput).optional(),
  drive_attachments: z.array(driveAttachmentInput).optional(),
};

function buildMessage(a: {
  to?: string[];
  cc?: string[];
  bcc?: string[];
  subject?: string;
  body?: string;
  body_type?: "html" | "text";
  reply_to?: string[];
  importance?: string;
}) {
  return compact({
    subject: a.subject,
    body: a.body !== undefined ? { contentType: a.body_type === "text" ? "Text" : "HTML", content: a.body } : undefined,
    toRecipients: recipients(a.to),
    ccRecipients: recipients(a.cc),
    bccRecipients: recipients(a.bcc),
    replyTo: recipients(a.reply_to),
    importance: a.importance,
  });
}

/**
 * Where a message is composed and who it is from.
 * send_as: composed and sent inside the shared mailbox; recipients see only the shared address.
 * on_behalf: composed in your mailbox with From set to the shared address; shows "you on behalf of shared".
 */
function sender(from_mailbox: string | undefined, mode: "send_as" | "on_behalf") {
  if (!from_mailbox) return { base: "/me", from: undefined };
  if (mode === "on_behalf") return { base: "/me", from: { emailAddress: { address: from_mailbox } } };
  return { base: principal(from_mailbox), from: undefined };
}

export function registerMailTools(server: McpServer) {
  defineTool(
    server,
    "mail_search",
    {
      title: "Search mail",
      description:
        "List or search email in your mailbox or a shared mailbox. Use query for keyword search (KQL, e.g. 'from:alex subject:invoice'); results are by relevance. Without query, results are newest first and can be filtered.",
      input: z.object({
        mailbox: mailboxParam,
        folder: z.string().optional().describe("Folder id or well-known name: inbox, sentitems, drafts, archive, deleteditems, junkemail. Omit for all folders."),
        query: z.string().optional().describe("Keyword / KQL search. Cannot be combined with the filters below."),
        from: z.string().optional().describe("Only messages from this address"),
        since: z.string().optional().describe("ISO date/time; only messages received at or after it"),
        until: z.string().optional().describe("ISO date/time; only messages received before it"),
        unread_only: z.boolean().optional(),
        has_attachments: z.boolean().optional(),
        filter: z.string().optional().describe("Extra raw OData $filter clause, ANDed with the others"),
        top: z.number().int().min(1).max(100).default(25),
        skip: z.number().int().min(0).optional(),
      }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => {
      const p = principal(a.mailbox);
      const path = a.folder ? `${p}/mailFolders/${enc(a.folder)}/messages` : `${p}/messages`;
      const q: Record<string, string | number | undefined> = { $select: MSG_SELECT, $top: a.top, $skip: a.skip };
      if (a.query) {
        q.$search = `"${a.query.replace(/"/g, '\\"')}"`;
        delete q.$skip;
      } else {
        const f: string[] = [`receivedDateTime ge ${a.since ?? "1900-01-01T00:00:00Z"}`];
        if (a.until) f.push(`receivedDateTime lt ${a.until}`);
        if (a.from) f.push(`from/emailAddress/address eq '${a.from.replace(/'/g, "''")}'`);
        if (a.unread_only) f.push("isRead eq false");
        if (a.has_attachments !== undefined) f.push(`hasAttachments eq ${a.has_attachments}`);
        if (a.filter) f.push(`(${a.filter})`);
        q.$filter = f.join(" and ");
        q.$orderby = "receivedDateTime desc";
      }
      const r = await graph.get(path, q);
      return { messages: r.value, next_link: r["@odata.nextLink"] };
    },
  );

  defineTool(
    server,
    "mail_get",
    {
      title: "Read an email",
      description: "Get one message with its body and attachment list.",
      input: z.object({
        message_id: z.string(),
        mailbox: mailboxParam,
        body_format: z.enum(["text", "html"]).default("text"),
        max_chars: z.number().int().min(500).max(200_000).default(30_000),
      }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => {
      const m = await graph.get(
        `${principal(a.mailbox)}/messages/${enc(a.message_id)}`,
        {
          $select: `${MSG_SELECT},body,bccRecipients,replyTo,internetMessageId`,
          $expand: "attachments($select=id,name,contentType,size,isInline)",
        },
        { Prefer: `outlook.body-content-type="${a.body_format}"` },
      );
      const content = String(m.body?.content ?? "");
      const t = truncate(content, a.max_chars);
      m.body = { contentType: m.body?.contentType, content: t.text, truncated: t.truncated, total_chars: t.total_chars };
      return m;
    },
  );

  defineTool(
    server,
    "mail_list_folders",
    {
      title: "List mail folders",
      description: "List mail folders (with unread counts) in your mailbox or a shared mailbox. Pass parent_folder_id to list subfolders.",
      input: z.object({ mailbox: mailboxParam, parent_folder_id: z.string().optional() }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => {
      const p = principal(a.mailbox);
      const path = a.parent_folder_id ? `${p}/mailFolders/${enc(a.parent_folder_id)}/childFolders` : `${p}/mailFolders`;
      const r = await graph.get(path, { $top: 200, $select: "id,displayName,parentFolderId,childFolderCount,unreadItemCount,totalItemCount" });
      return r.value;
    },
  );

  defineTool(
    server,
    "mail_send",
    {
      title: "Send email",
      description:
        "Send an email now, optionally from a shared mailbox. from_mailbox + send_mode='send_as' (default) sends as the shared mailbox and saves to its Sent Items; send_mode='on_behalf' shows 'you on behalf of shared'. Supports direct and OneDrive/SharePoint attachments. Confirm recipients and content with the user before calling.",
      input: z.object({
        ...composeFields,
        to: emailList,
        subject: z.string(),
        body: z.string(),
        from_mailbox: z.string().optional().describe("Shared mailbox address to send from. Omit to send as yourself."),
        send_mode: z.enum(["send_as", "on_behalf"]).default("send_as"),
        save_to_sent_items: z.boolean().default(true),
      }),
      annotations: { destructiveHint: true },
    },
    async (a, { graph }) => {
      const s = sender(a.from_mailbox, a.send_mode);
      const message = { ...buildMessage(a), ...(s.from ? { from: s.from } : {}) };
      const files = await collectFiles(graph, a.attachments, a.drive_attachments);
      if (files.length === 0) {
        await graph.post(`${s.base}/sendMail`, { message, saveToSentItems: a.save_to_sent_items });
        return { sent: true, from: a.from_mailbox ?? "me", send_mode: a.from_mailbox ? a.send_mode : undefined };
      }
      const draft = await graph.post<{ id: string }>(`${s.base}/messages`, message);
      const msgPath = `${s.base}/messages/${enc(draft.id)}`;
      try {
        await attachToMessage(graph, msgPath, files);
        await graph.post(`${msgPath}/send`);
      } catch (e) {
        throw new Error(`${(e as Error).message}. The unsent draft was left in Drafts (id ${draft.id}).`);
      }
      return { sent: true, from: a.from_mailbox ?? "me", send_mode: a.from_mailbox ? a.send_mode : undefined, attachments: files.map((f) => f.name) };
    },
  );

  defineTool(
    server,
    "mail_draft_create",
    {
      title: "Create draft",
      description:
        "Create a draft email (with attachments) without sending. Set from_mailbox to draft from a shared mailbox (send_as puts the draft in the shared mailbox's Drafts). Returns the draft id and an Outlook link.",
      input: z.object({
        ...composeFields,
        from_mailbox: z.string().optional(),
        send_mode: z.enum(["send_as", "on_behalf"]).default("send_as"),
      }),
    },
    async (a, { graph }) => {
      const s = sender(a.from_mailbox, a.send_mode);
      const draft = await graph.post<{ id: string; webLink: string }>(`${s.base}/messages`, {
        ...buildMessage(a),
        ...(s.from ? { from: s.from } : {}),
      });
      const files = await collectFiles(graph, a.attachments, a.drive_attachments);
      if (files.length) await attachToMessage(graph, `${s.base}/messages/${enc(draft.id)}`, files);
      return { draft_id: draft.id, mailbox: a.from_mailbox && a.send_mode === "send_as" ? a.from_mailbox : "me", web_link: draft.webLink, attachments: files.map((f) => f.name) };
    },
  );

  defineTool(
    server,
    "mail_draft_update",
    {
      title: "Update draft",
      description: "Change a draft's recipients, subject or body, or add attachments. Recipient lists you pass replace the existing ones.",
      input: z.object({ message_id: z.string(), mailbox: mailboxParam, ...composeFields }),
      annotations: { idempotentHint: false },
    },
    async (a, { graph }) => {
      const msgPath = `${principal(a.mailbox)}/messages/${enc(a.message_id)}`;
      const patch = buildMessage(a);
      if (Object.keys(patch).length) await graph.patch(msgPath, patch);
      const files = await collectFiles(graph, a.attachments, a.drive_attachments);
      if (files.length) await attachToMessage(graph, msgPath, files);
      return { updated: true, message_id: a.message_id, attachments_added: files.map((f) => f.name) };
    },
  );

  defineTool(
    server,
    "mail_draft_send",
    {
      title: "Send draft",
      description: "Send an existing draft. Use the same mailbox the draft was created in. Confirm with the user first.",
      input: z.object({ message_id: z.string(), mailbox: mailboxParam }),
      annotations: { destructiveHint: true },
    },
    async (a, { graph }) => {
      await graph.post(`${principal(a.mailbox)}/messages/${enc(a.message_id)}/send`);
      return { sent: true, message_id: a.message_id };
    },
  );

  defineTool(
    server,
    "mail_reply",
    {
      title: "Reply to email",
      description:
        "Reply or reply-all to a message, in your mailbox or a shared mailbox (replies from a shared mailbox go out as that mailbox). The original message is quoted below your text. as_draft=true leaves it in Drafts for review.",
      input: z.object({
        message_id: z.string(),
        mailbox: mailboxParam,
        body: z.string().describe("Your reply text (HTML allowed)"),
        reply_all: z.boolean().default(false),
        add_cc: emailList.optional(),
        attachments: z.array(attachmentInput).optional(),
        drive_attachments: z.array(driveAttachmentInput).optional(),
        as_draft: z.boolean().default(false),
      }),
      annotations: { destructiveHint: true },
    },
    async (a, { graph }) => {
      const p = principal(a.mailbox);
      const action = a.reply_all ? "createReplyAll" : "createReply";
      const draft = await graph.post<{ id: string; webLink: string; ccRecipients?: unknown[] }>(`${p}/messages/${enc(a.message_id)}/${action}`, {
        comment: a.body,
      });
      const msgPath = `${p}/messages/${enc(draft.id)}`;
      if (a.add_cc?.length) {
        await graph.patch(msgPath, { ccRecipients: [...(draft.ccRecipients ?? []), ...(recipients(a.add_cc) ?? [])] });
      }
      const files = await collectFiles(graph, a.attachments, a.drive_attachments);
      if (files.length) await attachToMessage(graph, msgPath, files);
      if (a.as_draft) return { draft_id: draft.id, web_link: draft.webLink };
      await graph.post(`${msgPath}/send`);
      return { sent: true };
    },
  );

  defineTool(
    server,
    "mail_forward",
    {
      title: "Forward email",
      description: "Forward a message (with its attachments) to new recipients, from your mailbox or a shared mailbox.",
      input: z.object({
        message_id: z.string(),
        mailbox: mailboxParam,
        to: emailList,
        body: z.string().optional().describe("Note to add above the forwarded message"),
        as_draft: z.boolean().default(false),
      }),
      annotations: { destructiveHint: true },
    },
    async (a, { graph }) => {
      const p = principal(a.mailbox);
      const draft = await graph.post<{ id: string; webLink: string }>(`${p}/messages/${enc(a.message_id)}/createForward`, {
        comment: a.body ?? "",
        toRecipients: recipients(a.to),
      });
      if (a.as_draft) return { draft_id: draft.id, web_link: draft.webLink };
      await graph.post(`${p}/messages/${enc(draft.id)}/send`);
      return { sent: true };
    },
  );

  defineTool(
    server,
    "mail_update",
    {
      title: "Mark, flag or categorize email",
      description: "Mark read/unread, flag/unflag, set categories or importance on a message.",
      input: z.object({
        message_id: z.string(),
        mailbox: mailboxParam,
        is_read: z.boolean().optional(),
        flag: z.enum(["flagged", "complete", "notFlagged"]).optional(),
        categories: z.array(z.string()).optional().describe("Replaces the message's categories"),
        importance: z.enum(["low", "normal", "high"]).optional(),
      }),
      annotations: { idempotentHint: true },
    },
    async (a, { graph }) => {
      const r = await graph.patch(
        `${principal(a.mailbox)}/messages/${enc(a.message_id)}`,
        compact({ isRead: a.is_read, flag: a.flag ? { flagStatus: a.flag } : undefined, categories: a.categories, importance: a.importance }),
      );
      return { id: r.id, isRead: r.isRead, flag: r.flag, categories: r.categories, importance: r.importance };
    },
  );

  defineTool(
    server,
    "mail_move",
    {
      title: "Move email",
      description: "Move a message to another folder (folder id or well-known name like archive, inbox, deleteditems, junkemail). Moving to deleteditems is how to delete.",
      input: z.object({ message_id: z.string(), mailbox: mailboxParam, destination_folder: z.string() }),
    },
    async (a, { graph }) => {
      const r = await graph.post(`${principal(a.mailbox)}/messages/${enc(a.message_id)}/move`, { destinationId: a.destination_folder });
      return { moved: true, new_message_id: r.id, folder: a.destination_folder };
    },
  );

  defineTool(
    server,
    "mail_attachment_get",
    {
      title: "Get an attachment",
      description:
        "Read an email attachment. Text files are returned as text; other files as base64 when small. Set save_to_onedrive_path to copy the file into your OneDrive instead (any size).",
      input: z.object({
        message_id: z.string(),
        attachment_id: z.string(),
        mailbox: mailboxParam,
        save_to_onedrive_path: z.string().optional().describe('e.g. "Attachments/contract.pdf"'),
        max_base64_bytes: z.number().int().max(5_000_000).default(1_500_000),
      }),
    },
    async (a, { graph }) => {
      const base = `${principal(a.mailbox)}/messages/${enc(a.message_id)}/attachments/${enc(a.attachment_id)}`;
      const meta = await graph.get(base, { $select: "id,name,contentType,size,isInline" });
      const kind = meta["@odata.type"];
      if (kind && kind !== "#microsoft.graph.fileAttachment") {
        return { ...meta, note: "This is an attached Outlook item or link, not a file. Use graph_request on the attachment with $expand=microsoft.graph.itemattachment/item to read it." };
      }
      const { data } = await graph.bytes(`${base}/$value`);
      if (a.save_to_onedrive_path) {
        const path = a.save_to_onedrive_path.replace(/^\/+/, "").split("/").map(enc).join("/");
        const item = await graph.call({ method: "PUT", path: `/me/drive/root:/${path}:/content`, body: new Uint8Array(data), headers: { "content-type": "application/octet-stream" } });
        return { saved: true, name: item.name, drive_item_id: item.id, web_url: item.webUrl, size: item.size };
      }
      const ct = String(meta.contentType ?? "");
      if (/^text\/|json|xml|csv|calendar/.test(ct) && data.length < 2_000_000) {
        return { name: meta.name, contentType: ct, size: meta.size, text: data.toString("utf8") };
      }
      if (data.length > a.max_base64_bytes) {
        return { name: meta.name, contentType: ct, size: meta.size, note: "Too large to return inline. Use save_to_onedrive_path." };
      }
      return { name: meta.name, contentType: ct, size: meta.size, content_base64: data.toString("base64") };
    },
  );

  defineTool(
    server,
    "mail_auto_reply",
    {
      title: "Set automatic replies",
      description:
        "Turn your own out-of-office automatic replies on, off or scheduled. Read current settings with get_only=true. Microsoft does not allow this for shared mailboxes with delegated access; an Exchange admin sets those in the Exchange admin center.",
      input: z.object({
        get_only: z.boolean().default(false),
        status: z.enum(["disabled", "alwaysEnabled", "scheduled"]).optional(),
        internal_message: z.string().optional(),
        external_message: z.string().optional(),
        external_audience: z.enum(["none", "contactsOnly", "all"]).optional(),
        start: z.string().optional().describe("ISO date/time, for scheduled"),
        end: z.string().optional().describe("ISO date/time, for scheduled"),
        time_zone: z.string().default("UTC").describe("Time zone for start/end"),
      }),
    },
    async (a, { graph }) => {
      const p = "/me/mailboxSettings";
      if (a.get_only) return (await graph.get(p, { $select: "automaticRepliesSetting,timeZone" }));
      const setting = compact({
        status: a.status,
        internalReplyMessage: a.internal_message,
        externalReplyMessage: a.external_message,
        externalAudience: a.external_audience,
        scheduledStartDateTime: a.start ? { dateTime: a.start, timeZone: a.time_zone } : undefined,
        scheduledEndDateTime: a.end ? { dateTime: a.end, timeZone: a.time_zone } : undefined,
      });
      const r = await graph.patch(p, { automaticRepliesSetting: setting });
      return r.automaticRepliesSetting ?? { updated: true };
    },
  );
}
