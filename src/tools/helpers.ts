import type { McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import { ReauthRequiredError } from "../lib/entra";
import { Graph, GraphError } from "../lib/graph";

export type ToolCtx = { graph: Graph; oid: string; upn?: string };

type Annotations = { readOnlyHint?: boolean; destructiveHint?: boolean; idempotentHint?: boolean; openWorldHint?: boolean };

function strip(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(strip);
  if (value && typeof value === "object") {
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(value)) {
      if (k === "@odata.context" || k === "@odata.etag") continue;
      out[k] = strip(v);
    }
    return out;
  }
  return value;
}

export function text(result: unknown) {
  return typeof result === "string" ? result : JSON.stringify(strip(result));
}

export function defineTool<S extends z.ZodObject<z.ZodRawShape>>(
  server: McpServer,
  name: string,
  def: { title: string; description: string; input: S; annotations?: Annotations },
  handler: (args: z.infer<S>, ctx: ToolCtx) => Promise<unknown>,
) {
  server.registerTool(
    name,
    {
      title: def.title,
      description: def.description,
      inputSchema: def.input,
      annotations: { openWorldHint: true, ...def.annotations },
    },
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    (async (args: any, extra: any) => {
      const auth = extra?.http?.authInfo ?? extra?.authInfo;
      const oid = auth?.extra?.oid as string | undefined;
      if (!oid) {
        return { isError: true, content: [{ type: "text", text: "Not signed in. Reconnect the connector in Claude." }] };
      }
      try {
        const result = await handler(args, { graph: new Graph(oid), oid, upn: auth?.extra?.upn as string | undefined });
        return { content: [{ type: "text", text: text(result ?? { ok: true }) }] };
      } catch (e) {
        let msg: string;
        if (e instanceof GraphError) {
          msg = `Microsoft Graph error ${e.status} ${e.code}: ${e.message}${e.requestId ? ` (request-id ${e.requestId})` : ""}`;
          if (e.status === 403) msg += hint403(name);
        } else if (e instanceof ReauthRequiredError) {
          msg = e.message;
        } else {
          msg = `Error: ${(e as Error).message}`;
        }
        return { isError: true, content: [{ type: "text", text: msg }] };
      }
    }) as never,
  );
}

function hint403(tool: string) {
  if (tool.startsWith("mail_")) {
    return " Hint: for a shared mailbox, the signed-in user needs Full Access (to read) and Send As or Send on Behalf (to send) on that mailbox in Exchange.";
  }
  if (tool.startsWith("meeting")) {
    return " Hint: Microsoft only returns transcripts and recordings to the meeting organizer, and only when transcription or recording was turned on.";
  }
  if (tool.startsWith("calendar") || tool.startsWith("event")) {
    return " Hint: for someone else's calendar, they must share it with you with edit (or delegate) access.";
  }
  return "";
}

/* ---------- shared schema pieces ---------- */

export const mailboxParam = z
  .string()
  .optional()
  .describe("Mailbox or user to act on: email/UPN or user id. Omit for the signed-in user. Use the shared mailbox address to work in a shared mailbox.");

export const emailList = z.array(z.string()).describe('Email addresses. "Name <addr@x.com>" is accepted.');

export function recipients(list?: string[]) {
  if (!list) return undefined;
  return list.map((raw) => {
    const m = raw.match(/^\s*(.*?)\s*<\s*([^>]+)\s*>\s*$/);
    return { emailAddress: m ? { name: m[1].replace(/^"|"$/g, ""), address: m[2] } : { address: raw.trim() } };
  });
}

export function truncate(s: string, max: number, offset = 0) {
  const slice = s.slice(offset, offset + max);
  const more = s.length > offset + max;
  return { text: slice, total_chars: s.length, offset, truncated: more, ...(more ? { next_offset: offset + max } : {}) };
}

export function compact<T extends Record<string, unknown>>(o: T): Partial<T> {
  return Object.fromEntries(Object.entries(o).filter(([, v]) => v !== undefined)) as Partial<T>;
}
