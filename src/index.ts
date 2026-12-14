#!/usr/bin/env node
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { z } from "zod";
import { login } from "./auth.js";
import { configPath, getConfig, writeConfig, DEFAULTS } from "./config.js";
import { createFolder, createMeeting, createRule, deleteEvent, deleteRule, flagMail, listRules, RULE_IMPORTANCE, FLAG_STATES, getBusy, getEvents, getMyEmail, listFolders, listMail, MAIL_FOLDERS, markMailRead, moveMail, readMail, sendMail, RECURRENCE_PATTERNS, SHOW_AS, WEEKDAYS } from "./ews.js";
import { findFreeRanges, type WorkingHours } from "./slots.js";

if (process.argv[2] === "init") {
  const argv = process.argv.slice(3);
  const opt = (n: string) => {
    const i = argv.indexOf(`--${n}`);
    return i >= 0 ? argv[i + 1] : undefined;
  };
  try {
    const cfg = {
      clientId: opt("client-id") ?? DEFAULTS.clientId,
      tenantId: opt("tenant"),
      redirectUri: opt("redirect-uri") ?? DEFAULTS.redirectUri,
    };
    if (!cfg.tenantId) throw new Error("Pass --tenant <guid-or-domain>");
    await writeConfig(cfg, argv.includes("--force"));
    console.error(`Wrote ${configPath}. Next: npm run login`);
    process.exit(0);
  } catch (e) {
    console.error(`init failed: ${(e as NodeJS.ErrnoException).code === "EEXIST" ? `${configPath} exists (use --force)` : (e as Error).message}`);
    process.exit(1);
  }
}

if (process.argv[2] === "login") {
  try {
    await login();
    process.exit(0);
  } catch (e) {
    console.error(`Login failed: ${(e as Error).message}`);
    process.exit(1);
  }
}

const server = new McpServer({ name: "outlook-mcp", version: "0.2.0" });

const WELL_KNOWN_HELP = MAIL_FOLDERS.join(", ");
const folderArg = z.string().min(1).max(1024);

const text = (obj: unknown) => ({ content: [{ type: "text" as const, text: JSON.stringify(obj, null, 2) }] });
const fail = (e: unknown) => ({ isError: true, content: [{ type: "text" as const, text: (e as Error).message }] });

/** Format an instant in a time zone as "YYYY-MM-DD HH:mm". */
function fmt(instant: number, timeZone: string): string {
  const p = new Intl.DateTimeFormat("sv-SE", {
    timeZone, year: "numeric", month: "2-digit", day: "2-digit", hour: "2-digit", minute: "2-digit", hourCycle: "h23",
  }).format(new Date(instant));
  return p;
}

server.registerTool(
  "get_events",
  {
    description: "List events in the user's own Outlook calendar between two ISO datetimes (read-only). Recurring series are expanded (`isRecurring`); use the ids with delete_event or cancel_meeting. If `truncated` is true the 200-event cap was hit: narrow the range.",
    inputSchema: {
      from: z.string().describe("ISO 8601 start, e.g. 2026-11-16T00:00:00Z"),
      to: z.string().describe("ISO 8601 end"),
    },
    annotations: { readOnlyHint: true, openWorldHint: true },
  },
  async ({ from, to }) => {
    try {
      return text(await getEvents(Date.parse(from), Date.parse(to)));
    } catch (e) {
      return fail(e);
    }
  },
);

server.registerTool(
  "find_free_slots",
  {
    description:
      "Find free meeting slots in the user's Outlook calendar, optionally intersected with other people's availability " +
      "(free/busy only, via Exchange Web Services; requires that the org shares free/busy). " +
      "Returns free ranges inside working hours that fit the requested duration.",
    inputSchema: {
      durationMinutes: z.number().int().min(5).max(600).describe("Required meeting length"),
      from: z.string().describe("ISO 8601 range start (UTC or with offset)"),
      to: z.string().describe("ISO 8601 range end"),
      attendees: z.array(z.string().email()).optional().describe("Other people's email addresses"),
      timeZone: z.string().optional().describe("IANA zone for working hours/output; defaults to this machine's zone"),
      workingHoursStart: z.string().regex(/^\d{2}:\d{2}$/).optional().describe("HH:MM, default 09:00"),
      workingHoursEnd: z.string().regex(/^\d{2}:\d{2}$/).optional().describe("HH:MM, default 17:00"),
      bufferMinutes: z.number().int().min(0).max(120).optional().describe("Gap kept around existing meetings"),
      includeTentative: z.boolean().optional().describe("Treat tentative as busy (default true)"),
      maxResults: z.number().int().min(1).max(100).optional(),
    },
    annotations: { readOnlyHint: true, openWorldHint: true },
  },
  async (a) => {
    try {
      const from = Date.parse(a.from), to = Date.parse(a.to);
      if (!(from < to)) throw new Error("`from` must be before `to`");
      if (to - from > 62 * 86_400_000) throw new Error("Range too large (max 62 days)");

      const timeZone = a.timeZone ?? getConfig().timeZone ?? Intl.DateTimeFormat().resolvedOptions().timeZone;
      new Intl.DateTimeFormat("en-US", { timeZone }); // throws on invalid IANA zone
      const wh: WorkingHours = {
        start: a.workingHoursStart ?? "09:00",
        end: a.workingHoursEnd ?? "17:00",
        days: [1, 2, 3, 4, 5],
        timeZone,
      };

      const me = await getMyEmail();
      const emails = [me, ...(a.attendees ?? []).filter((e) => e.toLowerCase() !== me.toLowerCase())];
      const people = await getBusy(emails, from, to, a.includeTentative ?? true);

      const ranges = findFreeRanges({
        from, to, durationMin: a.durationMinutes, workingHours: wh,
        busy: people.flatMap((p) => p.busy),
        bufferMin: a.bufferMinutes, stepMin: 15, maxResults: a.maxResults ?? 20,
      });

      return text({
        timeZone,
        workingHours: `${wh.start}-${wh.end}`,
        warnings: people.filter((p) => p.error).map((p) => `${p.email}: ${p.error} (treated as free!)`),
        freeRanges: ranges.map((r) => ({
          start: fmt(r.start, timeZone),
          end: fmt(r.end, timeZone),
          startUtc: new Date(r.start).toISOString(),
          endUtc: new Date(r.end).toISOString(),
          minutes: Math.round((r.end - r.start) / 60_000),
        })),
      });
    } catch (e) {
      return fail(e);
    }
  },
);

const eventShape = {
  subject: z.string().trim().min(1).max(255),
  start: z.string().describe("ISO 8601 start (UTC or with offset), e.g. 2026-11-17T09:00:00Z"),
  end: z.string().describe("ISO 8601 end, after start"),
  location: z.string().max(255).optional(),
  body: z.string().max(200_000).optional().describe("Event body / meeting request text (plain text unless isHtml)"),
  isHtml: z.boolean().optional().describe("Treat body as HTML (default false)"),
  attendees: z.array(z.string().email()).max(100).optional().describe("Required attendees; room/equipment mailboxes work too"),
  optionalAttendees: z.array(z.string().email()).max(100).optional(),
  reminderMinutes: z.number().int().min(0).max(1440).optional().describe("Alert this many minutes before the start"),
  showAs: z.enum(SHOW_AS).optional().describe("Free/busy status while the event runs (Exchange default Busy)"),
  recurrence: z
    .object({
      pattern: z.enum(RECURRENCE_PATTERNS),
      interval: z.number().int().min(1).max(99).optional().describe("Every n days/weeks/months/years (default 1)"),
      daysOfWeek: z.array(z.enum(WEEKDAYS)).min(1).max(7).optional().describe("Weekly only; default: the weekday of start"),
      dayOfMonth: z.number().int().min(1).max(31).optional().describe("Monthly/yearly only; default: the day of month of start"),
      occurrences: z.number().int().min(1).max(9999).optional().describe("Repeat this many times (alternative to ends)"),
      ends: z.string().optional().describe("ISO 8601; repeat until this instant (alternative to occurrences)"),
    })
    .optional()
    .describe("Repeat the event daily/weekly/monthly/yearly"),
};

/** Shared handler for create_event (SaveOnly) and schedule_meeting (send invitations). */
async function createEvent(a: z.infer<z.ZodObject<typeof eventShape>>, saveAsDraft: boolean) {
  const start = Date.parse(a.start), end = Date.parse(a.end);
  if (Number.isNaN(start) || Number.isNaN(end)) throw new Error("`start`/`end` must be ISO 8601 datetimes");
  if (end <= start) throw new Error("`end` must be after `start`");
  const r = a.recurrence;
  if (r && r.pattern !== "weekly" && r.daysOfWeek) throw new Error("`daysOfWeek` only applies to weekly recurrence");
  if (r?.ends !== undefined && Number.isNaN(Date.parse(r.ends))) throw new Error("`recurrence.ends` must be an ISO 8601 datetime");
  return text(
    await createMeeting({
      subject: a.subject,
      start,
      end,
      location: a.location,
      body: a.body,
      isHtml: a.isHtml,
      attendees: a.attendees,
      optionalAttendees: a.optionalAttendees,
      reminderMinutes: a.reminderMinutes,
      showAs: a.showAs,
      recurrence: r
        ? {
            pattern: r.pattern,
            interval: r.interval,
            daysOfWeek: r.daysOfWeek,
            dayOfMonth: r.dayOfMonth,
            occurrences: r.occurrences,
            ends: r.ends === undefined ? undefined : Date.parse(r.ends),
          }
        : undefined,
      saveAsDraft,
    }),
  );
}

server.registerTool(
  "create_event",
  {
    description:
      "Save a calendar event in the user's Outlook calendar. Nothing is sent to anyone: with attendees this is only a " +
      "DRAFT meeting request they have to be invited with later; without attendees it is a plain appointment. Use " +
      "schedule_meeting to actually invite people. Supports daily/weekly/monthly/yearly recurrence.",
    inputSchema: eventShape,
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  async (a) => {
    try {
      return await createEvent(a, true);
    } catch (e) {
      return fail(e);
    }
  },
);

server.registerTool(
  "schedule_meeting",
  {
    description:
      "Create a calendar event AND send meeting invitations to its attendees (and save a copy). Sending invitations is " +
      "irreversible: only call it with the date, subject and attendees the user has explicitly approved. Needs at " +
      "least one attendee; use create_event to save an appointment or a draft request without notifying anyone.",
    inputSchema: eventShape,
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: true },
  },
  async (a) => {
    try {
      if (!a.attendees?.length) throw new Error("`attendees` with at least one address required (use create_event for appointments/drafts)");
      return await createEvent(a, false);
    } catch (e) {
      return fail(e);
    }
  },
);

const deleteEventShape = {
  id: z.string().min(1).describe("Event id from get_events, create_event or schedule_meeting"),
  series: z.boolean().optional().describe("Delete the whole recurring series instead of this one occurrence (default false)"),
};

server.registerTool(
  "delete_event",
  {
    description:
      "Delete an event from the user's Outlook calendar (moved to Deleted Items). Nothing is sent to anyone: for a " +
      "meeting the user organised, attendees keep it in their calendars, so use cancel_meeting for that.",
    inputSchema: deleteEventShape,
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
  },
  async ({ id, series }) => {
    try {
      return text(await deleteEvent(id, { series: series ?? false, sendCancellations: false }));
    } catch (e) {
      return fail(e);
    }
  },
);

server.registerTool(
  "cancel_meeting",
  {
    description:
      "Delete a meeting the user organised AND send cancellations to its attendees. Irreversible for the recipients: " +
      "only call it for a meeting the user has explicitly approved cancelling.",
    inputSchema: deleteEventShape,
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: true },
  },
  async ({ id, series }) => {
    try {
      return text(await deleteEvent(id, { series: series ?? false, sendCancellations: true }));
    } catch (e) {
      return fail(e);
    }
  },
);

server.registerTool(
  "list_mail",
  {
    description:
      "Overview of mail in a folder, newest first: id, sender, subject, received time, read state and a short preview. " +
      "Use unreadOnly for an unread overview. Read-only: does NOT mark anything as read. Use read_mail with an id for the full body.",
    inputSchema: {
      folder: folderArg.optional().describe(`${WELL_KNOWN_HELP}, or a folder id from list_folders. Default inbox`),
      unreadOnly: z.boolean().optional().describe("Only unread messages (default false)"),
      since: z.string().optional().describe("ISO 8601; only mail received at or after this instant"),
      limit: z.number().int().min(1).max(100).optional().describe("Default 25"),
      offset: z.number().int().min(0).optional().describe("Skip this many (paging)"),
    },
    annotations: { readOnlyHint: true, openWorldHint: false },
  },
  async (a) => {
    try {
      const since = a.since === undefined ? undefined : Date.parse(a.since);
      if (since !== undefined && Number.isNaN(since)) throw new Error("`since` is not a valid ISO 8601 datetime");
      return text(
        await listMail({
          folder: a.folder ?? "inbox",
          unreadOnly: a.unreadOnly ?? false,
          since,
          limit: a.limit ?? 25,
          offset: a.offset ?? 0,
        }),
      );
    } catch (e) {
      return fail(e);
    }
  },
);

server.registerTool(
  "search_mail",
  {
    description:
      "Search mail with Exchange's server-side query syntax (AQS), newest first. Bare words match anywhere; " +
      "keywords narrow it: from:alice, to:bob, subject:report, hasattachments:true, isread:false, " +
      "received:>=2026-11-01, and AND/OR/NOT, e.g. 'from:alice subject:(budget OR forecast) hasattachments:true'. " +
      "Searches all mail folders except Deleted Items and Junk by default. Returns the same fields as list_mail " +
      "(use read_mail with an id for the body). Read-only: does NOT mark anything as read.",
    inputSchema: {
      query: z.string().min(1).max(500).describe("AQS query"),
      folder: folderArg.optional().describe(`all (default), ${WELL_KNOWN_HELP}, or a folder id from list_folders`),
      unreadOnly: z.boolean().optional().describe("Only unread messages (default false)"),
      since: z.string().optional().describe("ISO 8601; only mail received on or after this date (day granularity)"),
      limit: z.number().int().min(1).max(100).optional().describe("Default 25"),
      offset: z.number().int().min(0).optional().describe("Skip this many (paging)"),
    },
    annotations: { readOnlyHint: true, openWorldHint: false },
  },
  async (a) => {
    try {
      const since = a.since === undefined ? undefined : Date.parse(a.since);
      if (since !== undefined && Number.isNaN(since)) throw new Error("`since` is not a valid ISO 8601 datetime");
      return text(
        await listMail({
          query: a.query,
          folder: a.folder ?? "all",
          unreadOnly: a.unreadOnly ?? false,
          since,
          limit: a.limit ?? 25,
          offset: a.offset ?? 0,
        }),
      );
    } catch (e) {
      return fail(e);
    }
  },
);

server.registerTool(
  "read_mail",
  {
    description:
      "Read one message (headers + plain-text body) by id from list_mail. Read-only: does NOT mark it as read; " +
      "call mark_mail_read for that.",
    inputSchema: {
      id: z.string().min(1).describe("Message id from list_mail"),
      maxChars: z.number().int().min(100).max(200_000).optional().describe("Body length cap (default 20000)"),
    },
    annotations: { readOnlyHint: true, openWorldHint: false },
  },
  async ({ id, maxChars }) => {
    try {
      return text(await readMail(id, maxChars ?? 20_000));
    } catch (e) {
      return fail(e);
    }
  },
);

server.registerTool(
  "mark_mail_read",
  {
    description: "Mark messages as read (or unread with isRead=false). Sends no read receipts.",
    inputSchema: {
      ids: z.array(z.string().min(1)).min(1).max(50).describe("Message ids from list_mail"),
      isRead: z.boolean().optional().describe("Default true"),
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  async ({ ids, isRead }) => {
    try {
      return text(await markMailRead(ids, isRead ?? true));
    } catch (e) {
      return fail(e);
    }
  },
);

server.registerTool(
  "flag_mail",
  {
    description:
      "Set the follow-up flag on messages: 'flagged' (optionally with dueDate, and startDate which defaults to now), " +
      "'complete' (marks the follow-up done) or 'cleared' (removes the flag). list_mail and read_mail show the flag.",
    inputSchema: {
      ids: z.array(z.string().min(1)).min(1).max(50).describe("Message ids from list_mail or search_mail"),
      state: z.enum(FLAG_STATES).optional().describe("Default flagged"),
      dueDate: z.string().optional().describe("ISO 8601; only with state flagged"),
      startDate: z.string().optional().describe("ISO 8601; only with dueDate, default now"),
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
  },
  async ({ ids, state, dueDate, startDate }) => {
    try {
      const s = state ?? "flagged";
      if (startDate !== undefined && dueDate === undefined) throw new Error("`startDate` needs `dueDate`");
      if (dueDate !== undefined && s !== "flagged") throw new Error("`dueDate` only applies to state flagged");
      let dates: { start: number; due: number } | undefined;
      if (dueDate !== undefined) {
        const due = Date.parse(dueDate), start = startDate === undefined ? Math.min(Date.now(), due) : Date.parse(startDate);
        if (Number.isNaN(due) || Number.isNaN(start)) throw new Error("`dueDate`/`startDate` must be ISO 8601 datetimes");
        if (start > due) throw new Error("`startDate` must not be after `dueDate`");
        dates = { start, due };
      }
      return text(await flagMail(ids, s, dates));
    } catch (e) {
      return fail(e);
    }
  },
);

server.registerTool(
  "list_folders",
  {
    description:
      "List all mail folders (including subfolders) with id, path (e.g. 'Inbox/Projects'), parent id, total and " +
      "unread counts. Use the ids with list_mail, search_mail, move_mail and create_folder.",
    inputSchema: {},
    annotations: { readOnlyHint: true, openWorldHint: false },
  },
  async () => {
    try {
      return text(await listFolders());
    } catch (e) {
      return fail(e);
    }
  },
);

server.registerTool(
  "create_folder",
  {
    description:
      "Create a mail folder. Without parent it is created at the top level (next to Inbox); with parent it becomes a " +
      "subfolder. Fails if a folder with that name already exists there. Returns the new folder's id.",
    inputSchema: {
      name: z.string().trim().min(1).max(255).describe("Folder display name"),
      parent: folderArg.optional().describe(`${WELL_KNOWN_HELP}, or a folder id from list_folders. Default: top level`),
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  async ({ name, parent }) => {
    try {
      return text(await createFolder(name, parent ?? "msgfolderroot"));
    } catch (e) {
      return fail(e);
    }
  },
);

server.registerTool(
  "move_mail",
  {
    description:
      "Move messages into a folder, e.g. to sort mail found with list_mail or search_mail. Moved messages get new ids " +
      "(returned as newId); the old ids stop working. Does not change read state.",
    inputSchema: {
      ids: z.array(z.string().min(1)).min(1).max(50).describe("Message ids from list_mail or search_mail"),
      destination: folderArg.describe(`${WELL_KNOWN_HELP}, or a folder id from list_folders`),
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  async ({ ids, destination }) => {
    try {
      return text(await moveMail(ids, destination));
    } catch (e) {
      return fail(e);
    }
  },
);

const mailShape = {
  to: z.array(z.string().email()).min(1).max(50).describe("Recipient email addresses"),
  cc: z.array(z.string().email()).max(50).optional(),
  bcc: z.array(z.string().email()).max(50).optional(),
  subject: z.string().max(255),
  body: z.string().max(200_000).describe("Message body (plain text unless isHtml)"),
  isHtml: z.boolean().optional().describe("Treat body as HTML (default false)"),
};

server.registerTool(
  "draft_mail",
  {
    description: "Save an email to the Drafts folder of the user's Outlook mailbox. Nothing is sent.",
    inputSchema: mailShape,
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  async (a) => {
    try {
      return text(await sendMail({ ...a, saveAsDraft: true }));
    } catch (e) {
      return fail(e);
    }
  },
);

server.registerTool(
  "send_mail",
  {
    description:
      "Send an email from the user's own Outlook mailbox. Sending is irreversible: only call it with recipients, " +
      "subject and body the user has explicitly approved (prefer draft_mail first).",
    inputSchema: mailShape,
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: true },
  },
  async (a) => {
    try {
      return text(await sendMail(a));
    } catch (e) {
      return fail(e);
    }
  },
);

await server.connect(new StdioServerTransport());

server.registerTool(
  "list_rules",
  {
    description:
      "List the mailbox's inbox rules (server-side rules that act on incoming mail) in priority order, with id, name, " +
      "enabled state, conditions and actions. Use the ids with delete_rule.",
    inputSchema: {},
    annotations: { readOnlyHint: true, openWorldHint: false },
  },
  async () => {
    try {
      return text(await listRules());
    } catch (e) {
      return fail(e);
    }
  },
);

const strList = z.array(z.string().min(1).max(255)).min(1).max(20);

server.registerTool(
  "create_rule",
  {
    description:
      "Create an inbox rule. It runs on the server for messages arriving from now on (it does not touch existing mail; " +
      "use move_mail for that). At least one condition and one action are required; all given conditions must match. " +
      "Forwarding/redirecting is deliberately not supported.",
    inputSchema: {
      name: z.string().trim().min(1).max(255).describe("Unique rule name"),
      priority: z.number().int().min(1).optional().describe("1 runs first; default: after all existing rules"),
      enabled: z.boolean().optional().describe("Default true"),
      fromAddresses: strList.optional().describe("Condition: sender is one of these email addresses"),
      senderContains: strList.optional().describe("Condition: sender address/name contains any of these strings"),
      subjectContains: strList.optional().describe("Condition: subject contains any of these strings"),
      bodyContains: strList.optional().describe("Condition: body contains any of these strings"),
      sentToAddresses: strList.optional().describe("Condition: sent to any of these addresses"),
      hasAttachments: z.boolean().optional().describe("Condition: has (or has no) attachments"),
      importance: z.enum(RULE_IMPORTANCE).optional().describe("Condition: message importance"),
      moveToFolder: folderArg.optional().describe(`Action: ${WELL_KNOWN_HELP}, or a folder id from list_folders`),
      markAsRead: z.boolean().optional().describe("Action: mark as read"),
      markImportance: z.enum(RULE_IMPORTANCE).optional().describe("Action: set importance"),
      assignCategories: strList.optional().describe("Action: assign these categories"),
      deleteMessage: z.boolean().optional().describe("Action: move to Deleted Items"),
      stopProcessingRules: z.boolean().optional().describe("Action: skip lower-priority rules"),
    },
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
  },
  async (a) => {
    try {
      return text(await createRule(a));
    } catch (e) {
      return fail(e);
    }
  },
);

server.registerTool(
  "delete_rule",
  {
    description: "Delete an inbox rule by id (from list_rules). Messages already processed by it are not affected.",
    inputSchema: { id: z.string().min(1).describe("Rule id from list_rules") },
    annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: false },
  },
  async ({ id }) => {
    try {
      return text(await deleteRule(id));
    } catch (e) {
      return fail(e);
    }
  },
);
