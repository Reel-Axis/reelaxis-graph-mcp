import type { McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import { Graph, GraphError, enc, principal } from "../lib/graph";
import { vttToText } from "../lib/textract";
import { defineTool, truncate } from "./helpers";

async function findMeetingByJoinUrl(g: Graph, joinUrl: string) {
  const r = await g.get("/me/onlineMeetings", { $filter: `JoinWebUrl eq '${joinUrl.replace(/'/g, "''")}'` });
  return r.value?.[0] ?? null;
}

async function resolveMeetingId(g: Graph, a: { meeting_id?: string; join_url?: string; event_id?: string; owner?: string }) {
  if (a.meeting_id) return a.meeting_id;
  let joinUrl = a.join_url;
  if (!joinUrl && a.event_id) {
    const e = await g.get(`${principal(a.owner)}/events/${enc(a.event_id)}`, { $select: "subject,onlineMeeting,isOnlineMeeting" });
    joinUrl = e.onlineMeeting?.joinUrl;
    if (!joinUrl) throw new Error(`Event "${e.subject}" has no Teams meeting link.`);
  }
  if (!joinUrl) throw new Error("Pass meeting_id, join_url or event_id.");
  const m = await findMeetingByJoinUrl(g, joinUrl);
  if (!m) throw new Error("No Teams meeting found for that join link (it may belong to another tenant, or you may not have access).");
  return m.id as string;
}

const meetingRef = {
  meeting_id: z.string().optional().describe("Online meeting id (from meeting_find or meetings_recent_transcripts)"),
  join_url: z.string().optional().describe("Teams join link"),
  event_id: z.string().optional().describe("Calendar event id of the Teams meeting"),
  owner: z.string().optional().describe("Calendar owner for event_id, if not you"),
};

async function pool<T, R>(items: T[], n: number, fn: (t: T) => Promise<R>): Promise<R[]> {
  const out: R[] = new Array(items.length);
  let i = 0;
  await Promise.all(
    Array.from({ length: Math.min(n, items.length) }, async () => {
      while (i < items.length) {
        const idx = i++;
        out[idx] = await fn(items[idx]);
      }
    }),
  );
  return out;
}

export function registerMeetingTools(server: McpServer) {
  defineTool(
    server,
    "meeting_find",
    {
      title: "Find Teams meeting",
      description: "Resolve a Teams meeting (from a join link or calendar event id) to its online meeting id and details.",
      input: z.object({ join_url: meetingRef.join_url, event_id: meetingRef.event_id, owner: meetingRef.owner }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => {
      const id = await resolveMeetingId(graph, a);
      return graph.get(`/me/onlineMeetings/${enc(id)}`, { $select: "id,subject,startDateTime,endDateTime,joinWebUrl,participants,allowTranscription,allowRecording" });
    },
  );

  defineTool(
    server,
    "meetings_recent_transcripts",
    {
      title: "Recent meetings with transcripts",
      description:
        "Scan your calendar for Teams meetings in a date range and list which have transcripts or recordings. Microsoft only exposes these to the meeting organizer.",
      input: z.object({
        start: z.string().describe("ISO date/time"),
        end: z.string().describe("ISO date/time"),
        max_meetings: z.number().int().min(1).max(40).default(20),
        include_recordings: z.boolean().default(false),
      }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => {
      const ev = await graph.get("/me/calendarView", {
        startDateTime: a.start,
        endDateTime: a.end,
        $top: 200,
        $orderby: "start/dateTime desc",
        $select: "id,subject,start,end,isOnlineMeeting,onlineMeeting,isOrganizer,isCancelled",
      });
      const meetings = (ev.value as any[]).filter((e) => e.onlineMeeting?.joinUrl && !e.isCancelled).slice(0, a.max_meetings);
      const results = await pool(meetings, 5, async (e) => {
        const row: Record<string, unknown> = { subject: e.subject, start: e.start, event_id: e.id, you_organized: e.isOrganizer };
        try {
          const m = await findMeetingByJoinUrl(graph, e.onlineMeeting.joinUrl);
          if (!m) return { ...row, note: "meeting not found" };
          row.meeting_id = m.id;
          const t = await graph.get(`/me/onlineMeetings/${enc(m.id)}/transcripts`, { $select: "id,createdDateTime,endDateTime" });
          row.transcripts = t.value;
          if (a.include_recordings) {
            const r = await graph.get(`/me/onlineMeetings/${enc(m.id)}/recordings`, { $select: "id,createdDateTime,endDateTime" });
            row.recordings = r.value;
          }
        } catch (err) {
          row.error = err instanceof GraphError ? `${err.status} ${err.code}` : (err as Error).message;
        }
        return row;
      });
      return { scanned: meetings.length, meetings: results };
    },
  );

  defineTool(
    server,
    "meeting_transcripts_list",
    {
      title: "List meeting transcripts",
      description: "List transcripts for a Teams meeting.",
      input: z.object(meetingRef),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => {
      const id = await resolveMeetingId(graph, a);
      const r = await graph.get(`/me/onlineMeetings/${enc(id)}/transcripts`);
      return { meeting_id: id, transcripts: r.value };
    },
  );

  defineTool(
    server,
    "meeting_transcript_get",
    {
      title: "Read meeting transcript",
      description:
        "Get a Teams meeting transcript as readable 'Speaker: text' lines (or raw WebVTT). Defaults to the latest transcript. Long transcripts are paged with offset.",
      input: z.object({
        ...meetingRef,
        transcript_id: z.string().optional(),
        format: z.enum(["text", "text_with_timestamps", "vtt"]).default("text"),
        max_chars: z.number().int().min(1000).max(400_000).default(120_000),
        offset: z.number().int().min(0).default(0),
      }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => {
      const id = await resolveMeetingId(graph, a);
      let tid = a.transcript_id;
      if (!tid) {
        const list = await graph.get(`/me/onlineMeetings/${enc(id)}/transcripts`);
        const latest = (list.value as any[]).sort((x, y) => String(y.createdDateTime).localeCompare(String(x.createdDateTime)))[0];
        if (!latest) return { meeting_id: id, note: "No transcripts for this meeting. Transcription may not have been turned on." };
        tid = latest.id as string;
      }
      const res = await graph.fetch({ path: `/me/onlineMeetings/${enc(id)}/transcripts/${enc(tid)}/content`, query: { $format: "text/vtt" } });
      const vtt = await res.text();
      const body = a.format === "vtt" ? vtt : vttToText(vtt, a.format === "text_with_timestamps");
      return { meeting_id: id, transcript_id: tid, ...truncate(body, a.max_chars, a.offset) };
    },
  );

  defineTool(
    server,
    "meeting_recordings_list",
    {
      title: "List meeting recordings",
      description: "List recordings for a Teams meeting, with links.",
      input: z.object(meetingRef),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => {
      const id = await resolveMeetingId(graph, a);
      const r = await graph.get(`/me/onlineMeetings/${enc(id)}/recordings`);
      return { meeting_id: id, recordings: r.value };
    },
  );

  defineTool(
    server,
    "meeting_ai_insights",
    {
      title: "Teams meeting AI recap",
      description: "Get Microsoft 365 Copilot's meeting recap for a Teams meeting: notes, action items and mentions. Requires a Copilot license; available a few hours after the meeting.",
      input: z.object(meetingRef),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph, oid }) => {
      const id = await resolveMeetingId(graph, a);
      const base = `/copilot/users/${enc(oid)}/onlineMeetings/${enc(id)}/aiInsights`;
      const list = await graph.get(base);
      const insights = await Promise.all((list.value as any[]).map((i) => graph.get(`${base}/${enc(i.id)}`)));
      return { meeting_id: id, insights };
    },
  );
}
