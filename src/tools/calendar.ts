import type { McpServer } from "@modelcontextprotocol/server";
import { z } from "zod";
import { Graph, enc, principal } from "../lib/graph";
import { getStore } from "../lib/store";
import { compact, defineTool, emailList, recipients } from "./helpers";

const ownerParam = z
  .string()
  .optional()
  .describe("Whose calendars: email/UPN or user id. Omit for your own. Use a colleague's or shared mailbox's address for calendars shared with you.");

const EVENT_SELECT =
  "id,subject,start,end,isAllDay,location,organizer,attendees,isOnlineMeeting,onlineMeeting,showAs,isCancelled,responseStatus,webLink,seriesMasterId,type,categories,bodyPreview,sensitivity,recurrence";

async function userTimeZone(g: Graph, oid: string): Promise<string> {
  const key = `tz:${oid}`;
  const store = getStore();
  const hit = await store.get(key);
  if (hit) return hit;
  try {
    const r = await g.get<{ value?: string }>("/me/mailboxSettings/timeZone");
    const tz = r.value || "UTC";
    await store.set(key, tz, 86_400);
    return tz;
  } catch {
    return "UTC";
  }
}

function calBase(owner: string | undefined, calendarId?: string) {
  const p = principal(owner);
  return calendarId ? `${p}/calendars/${enc(calendarId)}` : `${p}/calendar`;
}

const attendeeInput = z.union([
  z.string(),
  z.object({ email: z.string(), name: z.string().optional(), type: z.enum(["required", "optional", "resource"]).default("required") }),
]);

function attendees(list?: z.infer<typeof attendeeInput>[]) {
  return list?.map((x) =>
    typeof x === "string"
      ? { ...recipients([x])![0], type: "required" }
      : { emailAddress: compact({ address: x.email, name: x.name }), type: x.type },
  );
}

const eventFields = {
  subject: z.string().optional(),
  start: z.string().optional().describe('Local date/time, e.g. "2026-12-03T14:00:00" (or "2026-12-03" for all-day)'),
  end: z.string().optional().describe("Local date/time; for all-day events, the day after the last day"),
  time_zone: z.string().optional().describe("IANA or Windows time zone for start/end. Defaults to the signed-in user's Outlook time zone."),
  all_day: z.boolean().optional(),
  body: z.string().optional().describe("Description (HTML allowed)"),
  location: z.string().optional(),
  attendees: z.array(attendeeInput).optional().describe("Email strings, or {email, name, type}. Replaces the attendee list on update."),
  teams_meeting: z.boolean().optional().describe("Add a Teams meeting link"),
  show_as: z.enum(["free", "tentative", "busy", "oof", "workingElsewhere"]).optional(),
  reminder_minutes: z.number().int().min(0).optional(),
  categories: z.array(z.string()).optional(),
  sensitivity: z.enum(["normal", "personal", "private", "confidential"]).optional(),
  recurrence: z
    .record(z.string(), z.unknown())
    .optional()
    .describe("Graph patternedRecurrence object, e.g. {pattern:{type:'weekly',interval:1,daysOfWeek:['monday']},range:{type:'endDate',startDate:'2026-12-01',endDate:'2027-03-01'}}"),
};

function buildEvent(a: z.infer<z.ZodObject<typeof eventFields>>, tz: string) {
  const dt = (v?: string) => (v ? { dateTime: a.all_day && v.length === 10 ? `${v}T00:00:00` : v, timeZone: tz } : undefined);
  return compact({
    subject: a.subject,
    start: dt(a.start),
    end: dt(a.end),
    isAllDay: a.all_day,
    body: a.body !== undefined ? { contentType: "HTML", content: a.body } : undefined,
    location: a.location !== undefined ? { displayName: a.location } : undefined,
    attendees: attendees(a.attendees),
    isOnlineMeeting: a.teams_meeting,
    onlineMeetingProvider: a.teams_meeting ? "teamsForBusiness" : undefined,
    showAs: a.show_as,
    isReminderOn: a.reminder_minutes !== undefined ? true : undefined,
    reminderMinutesBeforeStart: a.reminder_minutes,
    categories: a.categories,
    sensitivity: a.sensitivity,
    recurrence: a.recurrence,
  });
}

export function registerCalendarTools(server: McpServer) {
  defineTool(
    server,
    "calendar_list",
    {
      title: "List calendars",
      description: "List calendars you own or that are shared with you (or a given user's / shared mailbox's calendars), with edit permission flags.",
      input: z.object({ owner: ownerParam }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph }) => {
      const r = await graph.get(`${principal(a.owner)}/calendars`, {
        $top: 100,
        $select: "id,name,color,hexColor,isDefaultCalendar,canEdit,canShare,owner,isRemovable",
      });
      return r.value;
    },
  );

  defineTool(
    server,
    "calendar_create",
    {
      title: "Create calendar",
      description: "Create a new calendar in your mailbox (or in a shared mailbox you have rights to).",
      input: z.object({
        name: z.string(),
        color: z.enum(["auto", "lightBlue", "lightGreen", "lightOrange", "lightGray", "lightYellow", "lightTeal", "lightPink", "lightBrown", "lightRed"]).optional(),
        owner: ownerParam,
      }),
    },
    async (a, { graph }) => graph.post(`${principal(a.owner)}/calendars`, compact({ name: a.name, color: a.color })),
  );

  defineTool(
    server,
    "calendar_update",
    {
      title: "Rename or recolor calendar",
      description: "Rename a calendar or change its color.",
      input: z.object({ calendar_id: z.string(), owner: ownerParam, name: z.string().optional(), color: z.string().optional() }),
      annotations: { idempotentHint: true },
    },
    async (a, { graph }) => graph.patch(`${principal(a.owner)}/calendars/${enc(a.calendar_id)}`, compact({ name: a.name, color: a.color })),
  );

  defineTool(
    server,
    "calendar_delete",
    {
      title: "Delete calendar",
      description: "Permanently delete a calendar and all its events. The default calendar cannot be deleted. Confirm with the user first.",
      input: z.object({ calendar_id: z.string(), owner: ownerParam }),
      annotations: { destructiveHint: true },
    },
    async (a, { graph }) => {
      await graph.delete(`${principal(a.owner)}/calendars/${enc(a.calendar_id)}`);
      return { deleted: true };
    },
  );

  defineTool(
    server,
    "events_list",
    {
      title: "List events",
      description: "List events (recurring ones expanded) between two times on your calendar, a specific calendar, or a calendar shared with you.",
      input: z.object({
        start: z.string().describe("ISO date/time, range start"),
        end: z.string().describe("ISO date/time, range end"),
        owner: ownerParam,
        calendar_id: z.string().optional(),
        search: z.string().optional().describe("Only events whose subject contains this text"),
        top: z.number().int().min(1).max(250).default(50),
      }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph, oid }) => {
      const tz = await userTimeZone(graph, oid);
      const r = await graph.get(
        `${calBase(a.owner, a.calendar_id)}/calendarView`,
        {
          startDateTime: a.start,
          endDateTime: a.end,
          $top: a.top,
          $orderby: "start/dateTime",
          $select: EVENT_SELECT,
          $filter: a.search ? `contains(subject,'${a.search.replace(/'/g, "''")}')` : undefined,
        },
        { Prefer: `outlook.timezone="${tz}"` },
      );
      return { time_zone: tz, events: r.value, next_link: r["@odata.nextLink"] };
    },
  );

  defineTool(
    server,
    "event_get",
    {
      title: "Get event",
      description: "Get one event with full description and attendees.",
      input: z.object({ event_id: z.string(), owner: ownerParam }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph, oid }) => {
      const tz = await userTimeZone(graph, oid);
      return graph.get(`${principal(a.owner)}/events/${enc(a.event_id)}`, { $select: `${EVENT_SELECT},body` }, {
        Prefer: `outlook.timezone="${tz}", outlook.body-content-type="text"`,
      });
    },
  );

  defineTool(
    server,
    "event_create",
    {
      title: "Create event",
      description:
        "Create a calendar event or meeting (invites go out to attendees). Works on your calendar, a specific calendar, or a calendar shared with you with edit rights. Set teams_meeting for a Teams link.",
      input: z.object({ ...eventFields, subject: z.string(), start: z.string(), end: z.string(), owner: ownerParam, calendar_id: z.string().optional() }),
    },
    async (a, { graph, oid }) => {
      const tz = a.time_zone ?? (await userTimeZone(graph, oid));
      const path = a.calendar_id ? `${principal(a.owner)}/calendars/${enc(a.calendar_id)}/events` : `${principal(a.owner)}/events`;
      const e = await graph.post(path, buildEvent(a, tz), { Prefer: `outlook.timezone="${tz}"` });
      return { id: e.id, subject: e.subject, start: e.start, end: e.end, web_link: e.webLink, teams_join_url: e.onlineMeeting?.joinUrl };
    },
  );

  defineTool(
    server,
    "event_update",
    {
      title: "Update event",
      description: "Change an event's time, title, location, attendees, description or other fields. Only fields you pass change. Updates are sent to attendees.",
      input: z.object({ event_id: z.string(), owner: ownerParam, ...eventFields }),
      annotations: { idempotentHint: true },
    },
    async (a, { graph, oid }) => {
      const tz = a.time_zone ?? (await userTimeZone(graph, oid));
      const e = await graph.patch(`${principal(a.owner)}/events/${enc(a.event_id)}`, buildEvent(a, tz), { Prefer: `outlook.timezone="${tz}"` });
      return { id: e.id, subject: e.subject, start: e.start, end: e.end, location: e.location, attendees: e.attendees, web_link: e.webLink };
    },
  );

  defineTool(
    server,
    "event_cancel",
    {
      title: "Cancel or delete event",
      description: "As organizer, cancel a meeting and notify attendees (optional message). For events without attendees this deletes it. Confirm with the user first.",
      input: z.object({ event_id: z.string(), owner: ownerParam, message: z.string().optional() }),
      annotations: { destructiveHint: true },
    },
    async (a, { graph }) => {
      const p = `${principal(a.owner)}/events/${enc(a.event_id)}`;
      const e = await graph.get(p, { $select: "isOrganizer,attendees" });
      if (e.isOrganizer && e.attendees?.length) {
        await graph.post(`${p}/cancel`, { comment: a.message ?? "" });
        return { cancelled: true, attendees_notified: e.attendees.length };
      }
      await graph.delete(p);
      return { deleted: true };
    },
  );

  defineTool(
    server,
    "event_respond",
    {
      title: "Respond to invitation",
      description: "Accept, tentatively accept or decline a meeting invitation, optionally proposing a new time.",
      input: z.object({
        event_id: z.string(),
        response: z.enum(["accept", "tentativelyAccept", "decline"]),
        message: z.string().optional(),
        send_response: z.boolean().default(true),
        propose_start: z.string().optional(),
        propose_end: z.string().optional(),
        time_zone: z.string().optional(),
        owner: ownerParam,
      }),
    },
    async (a, { graph, oid }) => {
      const body: Record<string, unknown> = { comment: a.message ?? "", sendResponse: a.send_response };
      if (a.propose_start && a.propose_end && a.response !== "accept") {
        const tz = a.time_zone ?? (await userTimeZone(graph, oid));
        body.proposedNewTime = { start: { dateTime: a.propose_start, timeZone: tz }, end: { dateTime: a.propose_end, timeZone: tz } };
      }
      await graph.post(`${principal(a.owner)}/events/${enc(a.event_id)}/${a.response}`, body);
      return { responded: a.response };
    },
  );

  defineTool(
    server,
    "find_meeting_times",
    {
      title: "Find meeting times",
      description: "Suggest times when you and the attendees are free, within a window.",
      input: z.object({
        attendees: emailList,
        duration_minutes: z.number().int().min(15).max(480).default(30),
        window_start: z.string(),
        window_end: z.string(),
        time_zone: z.string().optional(),
        max_candidates: z.number().int().min(1).max(20).default(5),
        working_hours_only: z.boolean().default(true),
      }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph, oid }) => {
      const tz = a.time_zone ?? (await userTimeZone(graph, oid));
      const r = await graph.post(
        "/me/findMeetingTimes",
        {
          attendees: a.attendees.map((x) => ({ ...recipients([x])![0], type: "required" })),
          timeConstraint: {
            activityDomain: a.working_hours_only ? "work" : "unrestricted",
            timeSlots: [{ start: { dateTime: a.window_start, timeZone: tz }, end: { dateTime: a.window_end, timeZone: tz } }],
          },
          meetingDuration: `PT${a.duration_minutes}M`,
          maxCandidates: a.max_candidates,
          returnSuggestionReasons: true,
        },
        { Prefer: `outlook.timezone="${tz}"` },
      );
      return { time_zone: tz, emptySuggestionsReason: r.emptySuggestionsReason, suggestions: r.meetingTimeSuggestions };
    },
  );

  defineTool(
    server,
    "get_free_busy",
    {
      title: "Free/busy",
      description: "Free/busy blocks for people or rooms over a time range.",
      input: z.object({
        people: emailList,
        start: z.string(),
        end: z.string(),
        time_zone: z.string().optional(),
        interval_minutes: z.number().int().min(5).max(1440).default(30),
      }),
      annotations: { readOnlyHint: true },
    },
    async (a, { graph, oid }) => {
      const tz = a.time_zone ?? (await userTimeZone(graph, oid));
      const r = await graph.post(
        "/me/calendar/getSchedule",
        {
          schedules: a.people,
          startTime: { dateTime: a.start, timeZone: tz },
          endTime: { dateTime: a.end, timeZone: tz },
          availabilityViewInterval: a.interval_minutes,
        },
        { Prefer: `outlook.timezone="${tz}"` },
      );
      return { time_zone: tz, schedules: r.value };
    },
  );
}
