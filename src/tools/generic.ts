import type { McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import { config } from "../lib/config";
import { defineTool, truncate } from "./helpers";

const ALLOWED_HEADERS = new Set(["consistencylevel", "prefer", "if-match"]);

export function registerGenericTools(server: McpServer) {
  defineTool(
    server,
    "graph_request",
    {
      title: "Microsoft Graph request",
      description:
        "Call any Microsoft Graph endpoint as the signed-in user, for anything the other tools don't cover (e.g. contacts, To Do, OneNote, Planner). Limited to the permissions granted to this connector. Use path like '/me/contacts' and pass a next_link URL as path to page. Confirm with the user before any write or delete.",
      input: z.object({
        method: z.enum(["GET", "POST", "PATCH", "PUT", "DELETE"]).default("GET"),
        path: z.string().describe("Path after the version, e.g. /me/todo/lists, or a full https://graph.microsoft.com/... URL"),
        version: z.enum(["v1.0", "beta"]).default("v1.0"),
        query: z.record(z.string(), z.string()).optional().describe("Query parameters, e.g. {$select:'id,subject', $top:'10'}"),
        body: z.unknown().optional().describe("JSON body for POST/PATCH/PUT"),
        headers: z.record(z.string(), z.string()).optional().describe("Only ConsistencyLevel, Prefer and If-Match are passed through"),
        max_chars: z.number().int().min(1000).max(400_000).default(60_000),
      }),
      annotations: { destructiveHint: true },
    },
    async (a, { graph }) => {
      let path = a.path.trim();
      let version = a.version;
      const root = config.graphBase;
      if (path.startsWith("http")) {
        if (!path.startsWith(`${root}/`)) throw new Error(`Only ${root} URLs are allowed`);
        const rest = path.slice(root.length);
        const m = rest.match(/^\/(v1\.0|beta)(\/.*)$/);
        if (!m) throw new Error("URL must include /v1.0/ or /beta/");
        version = m[1] as "v1.0" | "beta";
        path = m[2];
      }
      if (!path.startsWith("/")) path = `/${path}`;
      const headers = Object.fromEntries(Object.entries(a.headers ?? {}).filter(([k]) => ALLOWED_HEADERS.has(k.toLowerCase())));
      const res = await graph.fetch({ method: a.method, path, version, query: a.query, body: a.method === "GET" || a.method === "DELETE" ? undefined : a.body, headers });
      if (res.status === 204 || res.status === 202) return { status: res.status, ok: true };
      const ct = res.headers.get("content-type") ?? "";
      if (ct.includes("json")) {
        const json = await res.json();
        const s = JSON.stringify(json);
        return s.length <= a.max_chars ? json : { status: res.status, ...truncate(s, a.max_chars), note: "JSON truncated; narrow with $select/$top." };
      }
      if (/^text\/|xml|csv/.test(ct)) return { status: res.status, content_type: ct, ...truncate(await res.text(), a.max_chars) };
      const buf = Buffer.from(await res.arrayBuffer());
      return { status: res.status, content_type: ct, size: buf.length, content_base64: buf.length <= 1_500_000 ? buf.toString("base64") : undefined, note: buf.length > 1_500_000 ? "Binary too large to return" : undefined };
    },
  );
}
