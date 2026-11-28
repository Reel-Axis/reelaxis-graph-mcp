import type { McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import { Graph, enc } from "../lib/graph";
import { docxToText, pptxToText } from "../lib/textract";
import { defineTool, truncate } from "./helpers";

const itemRef = {
  drive_id: z.string().optional().describe("Drive id (SharePoint library or another user's OneDrive). Omit for your OneDrive."),
  item_id: z.string().optional(),
  path: z.string().optional().describe('Path within the drive, e.g. "Clients/Acme/brief.docx"'),
  share_url: z.string().optional().describe("A OneDrive/SharePoint sharing or browser link"),
};

function itemPath(a: { drive_id?: string; item_id?: string; path?: string; share_url?: string }) {
  if (a.share_url) return `/shares/u!${Buffer.from(a.share_url).toString("base64url")}/driveItem`;
  const drive = a.drive_id ? `/drives/${enc(a.drive_id)}` : "/me/drive";
  if (a.item_id) return `${drive}/items/${enc(a.item_id)}`;
  if (a.path) {
    const p = a.path.replace(/^\/+|\/+$/g, "");
    return p ? `${drive}/root:/${p.split("/").map(enc).join("/")}:` : `${drive}/root`;
  }
  return `${drive}/root`;
}

const ITEM_SELECT = "id,name,size,webUrl,lastModifiedDateTime,lastModifiedBy,createdBy,file,folder,parentReference";

async function readWorkbook(g: Graph, base: string, sheet?: string, maxRows = 500) {
  const sheets = await g.get(`${base}/workbook/worksheets`, { $select: "id,name,position" });
  const names: string[] = (sheets.value as any[]).map((s) => s.name);
  const targets = sheet ? [sheet] : names.slice(0, 5);
  const out: Record<string, unknown> = { sheets: names };
  for (const name of targets) {
    const r = await g.get(`${base}/workbook/worksheets/${enc(name)}/usedRange(valuesOnly=true)`, { $select: "address,values,rowCount,columnCount" });
    out[name] = { address: r.address, rows: r.rowCount, columns: r.columnCount, values: (r.values as unknown[][]).slice(0, maxRows), truncated: r.rowCount > maxRows };
  }
  return out;
}

export function registerFileTools(server: McpServer) {
  defineTool(
    server,
    "files_search",
    {
      title: "Search files",
      description: "Search OneDrive and SharePoint files you can access, across the organization.",
      input: z.object({ query: z.string(), top: z.number().int().min(1).max(50).default(15) }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => {
      const r = await graph.post("/search/query", {
        requests: [{ entityTypes: ["driveItem"], query: { queryString: a.query }, from: 0, size: a.top }],
      });
      const hits = r.value?.[0]?.hitsContainers?.[0]?.hits ?? [];
      return hits.map((h: any) => ({
        name: h.resource?.name,
        item_id: h.resource?.id,
        drive_id: h.resource?.parentReference?.driveId,
        web_url: h.resource?.webUrl,
        modified: h.resource?.lastModifiedDateTime,
        modified_by: h.resource?.lastModifiedBy?.user?.displayName,
        size: h.resource?.size,
        summary: h.summary?.replace(/<\/?c0>/g, ""),
      }));
    },
  );

  defineTool(
    server,
    "files_list",
    {
      title: "List folder",
      description: "List the contents of a OneDrive or SharePoint folder (default: your OneDrive root).",
      input: z.object({ ...itemRef, top: z.number().int().min(1).max(200).default(100) }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => {
      const r = await graph.get(`${itemPath(a)}/children`, { $top: a.top, $select: ITEM_SELECT });
      return { items: r.value, next_link: r["@odata.nextLink"] };
    },
  );

  defineTool(
    server,
    "file_read",
    {
      title: "Read a file",
      description:
        "Read a OneDrive/SharePoint file's content. Supports text formats, Word (.docx), PowerPoint (.pptx) and Excel (.xlsx, returns cell values per sheet). Accepts sharing links.",
      input: z.object({
        ...itemRef,
        sheet: z.string().optional().describe("Excel: worksheet name (default first 5 sheets)"),
        max_chars: z.number().int().min(1000).max(400_000).default(100_000),
        offset: z.number().int().min(0).default(0),
      }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => {
      const base = itemPath(a);
      const meta = await graph.get(base, { $select: ITEM_SELECT });
      if (meta.folder) throw new Error(`${meta.name} is a folder; use files_list.`);
      const name = String(meta.name).toLowerCase();
      const info = { name: meta.name, web_url: meta.webUrl, size: meta.size, modified: meta.lastModifiedDateTime };
      const realBase = meta.parentReference?.driveId ? `/drives/${enc(meta.parentReference.driveId)}/items/${enc(meta.id)}` : base;
      if (name.endsWith(".xlsx") || name.endsWith(".xlsm")) return { ...info, workbook: await readWorkbook(graph, realBase, a.sheet) };
      if (meta.size > 50 * 1024 * 1024) return { ...info, note: "File too large to read here." };
      const { data } = await graph.bytes(`${realBase}/content`);
      let body: string;
      if (name.endsWith(".docx")) body = docxToText(data);
      else if (name.endsWith(".pptx")) body = pptxToText(data);
      else if (/\.(txt|md|csv|tsv|json|xml|html?|ya?ml|log|vtt|srt|js|ts|py|css|sql)$/.test(name) || String(meta.file?.mimeType).startsWith("text/")) body = data.toString("utf8");
      else return { ...info, mime_type: meta.file?.mimeType, note: "Binary format not readable as text here (PDFs and images included). Open web_url, or use graph_request." };
      return { ...info, ...truncate(body, a.max_chars, a.offset) };
    },
  );

  defineTool(
    server,
    "file_upload",
    {
      title: "Upload a file",
      description: "Create or overwrite a file in OneDrive or a SharePoint library (up to about 4 MB through this tool).",
      input: z.object({
        drive_id: itemRef.drive_id,
        path: z.string().describe('Destination path including file name, e.g. "Clients/Acme/notes.md"'),
        content: z.string().describe("File content: plain text, or base64 when is_base64 is true"),
        is_base64: z.boolean().default(false),
        conflict: z.enum(["replace", "rename", "fail"]).default("fail"),
      }),
    },
    async (a, { graph }) => {
      const bytes = a.is_base64 ? Buffer.from(a.content, "base64") : Buffer.from(a.content, "utf8");
      const target = itemPath({ drive_id: a.drive_id, path: a.path });
      const item = await graph.call({
        method: "PUT",
        path: `${target}/content`,
        query: { "@microsoft.graph.conflictBehavior": a.conflict },
        body: new Uint8Array(bytes),
        headers: { "content-type": "application/octet-stream" },
      });
      return { item_id: item.id, name: item.name, web_url: item.webUrl, size: item.size, drive_id: item.parentReference?.driveId };
    },
  );

  defineTool(
    server,
    "sites_search",
    {
      title: "Find SharePoint sites",
      description: "Find SharePoint sites by name, and optionally list their document libraries (drives).",
      input: z.object({ query: z.string(), include_drives: z.boolean().default(false) }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => {
      const r = await graph.get("/sites", { search: a.query, $select: "id,displayName,name,webUrl,description" });
      const sites = r.value as any[];
      if (a.include_drives) {
        for (const s of sites.slice(0, 10)) {
          s.drives = (await graph.get(`/sites/${enc(s.id)}/drives`, { $select: "id,name,webUrl,driveType" })).value;
        }
      }
      return sites;
    },
  );
}
