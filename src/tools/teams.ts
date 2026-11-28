import type { McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import { config } from "../lib/config";
import { enc } from "../lib/graph";
import { htmlToText } from "../lib/textract";
import { defineTool } from "./helpers";

function slimMessage(m: any, html: boolean): any {
  return {
    id: m.id,
    created: m.createdDateTime,
    from: m.from?.user?.displayName ?? m.from?.application?.displayName ?? null,
    subject: m.subject || undefined,
    text: html ? m.body?.content : m.body?.contentType === "html" ? htmlToText(m.body?.content ?? "") : m.body?.content,
    attachments: m.attachments?.length ? m.attachments.map((x: any) => ({ name: x.name, url: x.contentUrl, type: x.contentType })) : undefined,
    reactions: m.reactions?.length || undefined,
    replies: m.replies?.length ? m.replies.map((r: any) => slimMessage(r, html)) : undefined,
    message_type: m.messageType !== "message" ? m.messageType : undefined,
  };
}

export function registerTeamsTools(server: McpServer) {
  defineTool(
    server,
    "teams_list",
    { title: "List my teams", description: "List the Microsoft Teams teams you belong to.", input: z.object({}), annotations: { readOnlyHint: true } },
    async (_a, { graph }) => (await graph.get("/me/joinedTeams", { $select: "id,displayName,description" })).value,
  );

  defineTool(
    server,
    "channels_list",
    {
      title: "List channels",
      description: "List channels in a team.",
      input: z.object({ team_id: z.string() }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => (await graph.get(`/teams/${enc(a.team_id)}/channels`, { $select: "id,displayName,description,membershipType,webUrl" })).value,
  );

  defineTool(
    server,
    "channel_messages_list",
    {
      title: "Read channel messages",
      description: "Read recent posts in a Teams channel (newest first), optionally with replies.",
      input: z.object({
        team_id: z.string(),
        channel_id: z.string(),
        top: z.number().int().min(1).max(50).default(20),
        include_replies: z.boolean().default(true),
        raw_html: z.boolean().default(false),
      }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => {
      const r = await graph.get(`/teams/${enc(a.team_id)}/channels/${enc(a.channel_id)}/messages`, {
        $top: a.top,
        $expand: a.include_replies ? "replies" : undefined,
      });
      return { messages: (r.value as any[]).map((m) => slimMessage(m, a.raw_html)), next_link: r["@odata.nextLink"] };
    },
  );

  defineTool(
    server,
    "channel_message_send",
    {
      title: "Post to channel",
      description: "Post a new message in a Teams channel, or reply to a thread with reply_to_message_id. Confirm content with the user first.",
      input: z.object({
        team_id: z.string(),
        channel_id: z.string(),
        content: z.string().describe("Message (HTML allowed)"),
        subject: z.string().optional().describe("Thread subject (new posts only)"),
        reply_to_message_id: z.string().optional(),
      }),
      annotations: { destructiveHint: true },
    },
    async (a, { graph }) => {
      const base = `/teams/${enc(a.team_id)}/channels/${enc(a.channel_id)}/messages`;
      const path = a.reply_to_message_id ? `${base}/${enc(a.reply_to_message_id)}/replies` : base;
      const m = await graph.post(path, { body: { contentType: "html", content: a.content }, ...(a.subject && !a.reply_to_message_id ? { subject: a.subject } : {}) });
      return { id: m.id, web_url: m.webUrl };
    },
  );

  defineTool(
    server,
    "chats_list",
    {
      title: "List chats",
      description: "List your Teams chats (1:1, group, meeting chats), most recent first, with members and last message preview.",
      input: z.object({ top: z.number().int().min(1).max(50).default(25) }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => {
      const r = await graph.get("/me/chats", {
        $top: a.top,
        $expand: "members,lastMessagePreview",
        $orderby: "lastMessagePreview/createdDateTime desc",
      });
      return (r.value as any[]).map((c) => ({
        id: c.id,
        type: c.chatType,
        topic: c.topic,
        members: c.members?.map((m: any) => m.displayName),
        last_message: c.lastMessagePreview
          ? { at: c.lastMessagePreview.createdDateTime, from: c.lastMessagePreview.from?.user?.displayName, text: htmlToText(c.lastMessagePreview.body?.content ?? "").slice(0, 200) }
          : undefined,
        web_url: c.webUrl,
      }));
    },
  );

  defineTool(
    server,
    "chat_messages_list",
    {
      title: "Read chat messages",
      description: "Read recent messages in a Teams chat, newest first.",
      input: z.object({ chat_id: z.string(), top: z.number().int().min(1).max(50).default(30), raw_html: z.boolean().default(false) }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => {
      const r = await graph.get(`/chats/${enc(a.chat_id)}/messages`, { $top: a.top, $orderby: "createdDateTime desc" });
      return { messages: (r.value as any[]).map((m) => slimMessage(m, a.raw_html)), next_link: r["@odata.nextLink"] };
    },
  );

  defineTool(
    server,
    "chat_message_send",
    {
      title: "Send chat message",
      description: "Send a message in an existing Teams chat. Confirm content with the user first.",
      input: z.object({ chat_id: z.string(), content: z.string().describe("Message (HTML allowed)") }),
      annotations: { destructiveHint: true },
    },
    async (a, { graph }) => {
      const m = await graph.post(`/chats/${enc(a.chat_id)}/messages`, { body: { contentType: "html", content: a.content } });
      return { id: m.id, sent: true };
    },
  );

  defineTool(
    server,
    "chat_create",
    {
      title: "Start a chat",
      description: "Start a 1:1 or group Teams chat with colleagues (returns the existing 1:1 chat if there is one), optionally sending a first message.",
      input: z.object({
        members: z.array(z.string()).min(1).describe("Colleagues' emails/UPNs (not including you)"),
        topic: z.string().optional().describe("Group chat name"),
        first_message: z.string().optional(),
      }),
      annotations: { destructiveHint: true },
    },
    async (a, { graph, oid }) => {
      const member = (id: string) => ({
        "@odata.type": "#microsoft.graph.aadUserConversationMember",
        roles: ["owner"],
        "user@odata.bind": `${config.graphBase}/v1.0/users('${id.replace(/'/g, "''")}')`,
      });
      const oneOnOne = a.members.length === 1;
      const chat = await graph.post("/chats", {
        chatType: oneOnOne ? "oneOnOne" : "group",
        ...(a.topic && !oneOnOne ? { topic: a.topic } : {}),
        members: [member(oid), ...a.members.map(member)],
      });
      let message_id: string | undefined;
      if (a.first_message) {
        const m = await graph.post(`/chats/${enc(chat.id)}/messages`, { body: { contentType: "html", content: a.first_message } });
        message_id = m.id;
      }
      return { chat_id: chat.id, web_url: chat.webUrl, message_id };
    },
  );
}
