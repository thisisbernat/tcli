import { GRAPH, SCOPES } from "../auth/scopes";
import { TeamsApiError, type TeamsSession } from "../auth/session";
import { GraphClient } from "./graph";

const MAX_MEETING_DAYS = 62;
const MAX_AVAILABILITY_DAYS = 14;
const MAX_AVAILABILITY_PEOPLE = 20;
const MAX_ATTENDEES = 50;

export interface MeetingItem {
  id: string;
  title: string;
  start: string;
  end: string;
  all_day: boolean;
  organizer?: string;
  location?: string;
  join_url?: string;
  meeting_chat_id?: string;
  response?: string;
}

export interface BusySlot {
  start: string;
  end: string;
  status: string;
}

export interface PersonAvailability {
  email: string;
  busy: BusySlot[];
  error?: string;
}

export interface CreateMeetingOptions {
  subject: string;
  start: Date;
  end: Date;
  attendees: string[];
  description?: string;
  dryRun?: boolean;
}

export interface CreatedMeetingResult {
  id?: string;
  join_url?: string;
  dry_run?: boolean;
  payload?: Record<string, unknown>;
}

function formatIsoNoMs(date: Date): string {
  return date.toISOString().replace(/\.\d{3}Z$/, "Z");
}

function formatGraphUtc(date: Date): string {
  return date.toISOString().replace(/\.\d{3}Z$/, "");
}

function parseDateSafe(raw: unknown): Date | null {
  if (typeof raw !== "string" || !raw) return null;
  // Naive UTC strings from Teams MT lack trailing 'Z'
  const normalized = /[zZ]|[+-]\d{2}:\d{2}$/.test(raw) ? raw : `${raw}Z`;
  const ms = Date.parse(normalized);
  return Number.isFinite(ms) ? new Date(ms) : null;
}

function cleanEmails(raw: string[], limit: number): string[] {
  const cleaned: string[] = [];
  for (const entry of raw) {
    const addr = entry.trim().toLowerCase();
    const parts = addr.split("@");
    const local = parts[0] ?? "";
    const domain = parts[1] ?? "";
    if (
      parts.length !== 2 ||
      !local ||
      !domain.includes(".") ||
      domain.startsWith(".") ||
      domain.endsWith(".") ||
      /[\s,]/.test(addr)
    ) {
      throw new Error(`Invalid email address: "${entry}"`);
    }
    if (!cleaned.includes(addr)) cleaned.push(addr);
  }
  if (cleaned.length === 0) throw new Error("At least one attendee email is required");
  if (cleaned.length > limit) throw new Error(`At most ${limit} attendees are allowed`);
  return cleaned;
}

export function parseCalendarEvents(body: unknown): MeetingItem[] {
  const entries = Array.isArray(body)
    ? body
    : Array.isArray((body as { value?: unknown })?.value)
      ? ((body as { value: unknown[] }).value)
      : [];

  const out: MeetingItem[] = [];
  for (const raw of entries) {
    if (!raw || typeof raw !== "object") continue;
    const e = raw as Record<string, unknown>;
    if (e.isCancelled === true) continue;

    const start = parseDateSafe(e.startTime ?? (e.start as Record<string, unknown>)?.dateTime);
    const end = parseDateSafe(e.endTime ?? (e.end as Record<string, unknown>)?.dateTime);
    if (!start || !end) continue;

    let threadId = asNonEmpty(e.threadId);
    if (!threadId && typeof e.skypeTeamsData === "string") {
      try {
        const parsed = JSON.parse(e.skypeTeamsData) as { cid?: string };
        threadId = asNonEmpty(parsed.cid);
      } catch {
        // ignore
      }
    }

    const joinUrl =
      asNonEmpty(e.skypeTeamsMeetingUrl) ||
      asNonEmpty(e.onlineMeetingUrl) ||
      asNonEmpty((e.onlineMeeting as Record<string, unknown> | undefined)?.joinUrl);

    const organizer =
      asNonEmpty(e.organizerName) ||
      asNonEmpty(
        ((e.organizer as Record<string, unknown> | undefined)?.emailAddress as
          | Record<string, unknown>
          | undefined)?.name,
      );

    const location =
      asNonEmpty(e.locationDisplayName) ||
      asNonEmpty(e.location) ||
      asNonEmpty((e.location as Record<string, unknown> | undefined)?.displayName);

    const response =
      e.isOrganizer === true
        ? "organizer"
        : asNonEmpty(e.myResponseType) ||
          asNonEmpty((e.responseStatus as Record<string, unknown> | undefined)?.response) ||
          asNonEmpty(e.responseStatus);

    out.push({
      id: asNonEmpty(e.objectId) || asNonEmpty(e.id) || "",
      title: asNonEmpty(e.subject) || "(No title)",
      start: start.toISOString(),
      end: end.toISOString(),
      // Graph calls it isAllDay; the Teams MT calendarView calls it isAllDayEvent.
      all_day: Boolean(e.isAllDay ?? e.isAllDayEvent),
      ...(organizer ? { organizer } : {}),
      ...(location ? { location } : {}),
      ...(joinUrl ? { join_url: joinUrl } : {}),
      ...(threadId ? { meeting_chat_id: threadId } : {}),
      ...(response ? { response } : {}),
    });
  }

  out.sort((a, b) => Date.parse(a.start) - Date.parse(b.start) || Date.parse(a.end) - Date.parse(b.end));
  return out;
}

/**
 * Keeps meetings that overlap the half-open window [start, end). The calendar API also
 * returns a meeting that starts exactly at `end` or ends exactly at `start`, which would
 * show it in two adjacent windows.
 */
export function filterToWindow(meetings: MeetingItem[], start: Date, end: Date): MeetingItem[] {
  const startMs = start.getTime();
  const endMs = end.getTime();
  return meetings.filter((m) => {
    const mStart = Date.parse(m.start);
    const mEnd = Date.parse(m.end);
    if (mStart >= endMs) return false;
    return mEnd > startMs || (mEnd === mStart && mStart >= startMs);
  });
}

export function parseSchedules(body: unknown): PersonAvailability[] {
  const list = Array.isArray((body as { value?: unknown })?.value)
    ? ((body as { value: unknown[] }).value)
    : [];

  const out: PersonAvailability[] = [];
  for (const raw of list) {
    if (!raw || typeof raw !== "object") continue;
    const entry = raw as Record<string, unknown>;
    const email = asNonEmpty(entry.scheduleId);
    if (!email) continue;
    const items = Array.isArray(entry.scheduleItems) ? entry.scheduleItems : [];
    const busy: BusySlot[] = [];

    for (const item of items) {
      if (!item || typeof item !== "object") continue;
      const obj = item as Record<string, unknown>;
      const status = asNonEmpty(obj.status);
      if (!status || status.toLowerCase() === "free") continue;
      const start = parseDateSafe((obj.start as Record<string, unknown> | undefined)?.dateTime);
      const end = parseDateSafe((obj.end as Record<string, unknown> | undefined)?.dateTime);
      if (!start || !end) continue;
      busy.push({ start: start.toISOString(), end: end.toISOString(), status });
    }

    const errMsg = asNonEmpty((entry.error as Record<string, unknown> | undefined)?.message);
    out.push({
      email,
      busy,
      ...(errMsg ? { error: errMsg } : {}),
    });
  }
  return out;
}

export class CalendarClient {
  private readonly graph: GraphClient;

  constructor(private readonly session: TeamsSession) {
    this.graph = new GraphClient(session);
  }

  async listMeetings(opts: { start?: Date; end?: Date } = {}): Promise<MeetingItem[]> {
    if (this.session.tenant) {
      throw new Error("Calendar is not available while querying a guest tenant.");
    }
    const start = opts.start ?? startOfTodayUtc();
    const maxEnd = new Date(start.getTime() + MAX_MEETING_DAYS * 86_400_000);
    const end = opts.end
      ? new Date(Math.min(opts.end.getTime(), maxEnd.getTime()))
      : new Date(start.getTime() + 7 * 86_400_000);
    if (end <= start) throw new Error("End time must be after start time");

    const region = await this.session.getRegion();
    const startStr = formatIsoNoMs(start);
    const endStr = formatIsoNoMs(end);

    const primaryUrl = `https://teams.cloud.microsoft/api/mt/${region}/v2.1/me/calendars/calendarView?startDate=${startStr}&endDate=${endStr}`;
    const fallbackUrl = `https://teams.cloud.microsoft/api/mt/${region}/beta/me/calendarEvents?StartDate=${startStr}&EndDate=${endStr}`;

    let body: unknown;
    try {
      body = (await this.session.request(primaryUrl, SCOPES.spacesUser)).body;
    } catch (err) {
      if (!(err instanceof TeamsApiError && (err.status === 403 || err.status === 404))) throw err;
      body = (await this.session.request(fallbackUrl, SCOPES.spacesUser)).body;
    }
    return filterToWindow(parseCalendarEvents(body), start, end);
  }

  async findAvailability(opts: {
    attendees: string[];
    start: Date;
    end: Date;
  }): Promise<PersonAvailability[]> {
    if (opts.end <= opts.start) throw new Error("End time must be after start time");
    if (opts.end.getTime() - opts.start.getTime() > MAX_AVAILABILITY_DAYS * 86_400_000) {
      throw new Error(`Availability window may span at most ${MAX_AVAILABILITY_DAYS} days`);
    }
    const emails = cleanEmails(opts.attendees, MAX_AVAILABILITY_PEOPLE);

    const body = {
      schedules: emails,
      startTime: { dateTime: formatGraphUtc(opts.start), timeZone: "UTC" },
      endTime: { dateTime: formatGraphUtc(opts.end), timeZone: "UTC" },
      availabilityViewInterval: 30,
    };

    const res = await this.session.request(
      `${GRAPH}/v1.0/me/calendar/getSchedule`,
      SCOPES.graphCalendars,
      {
        method: "POST",
        idempotent: true,
        body,
        headers: { Prefer: 'outlook.timezone="UTC"' },
      },
    );
    return parseSchedules(res.body);
  }

  async createMeeting(opts: CreateMeetingOptions): Promise<CreatedMeetingResult> {
    const subject = opts.subject.trim();
    if (!subject) throw new Error("Meeting subject cannot be empty");
    if (subject.length > 255) throw new Error("Meeting subject cannot exceed 255 characters");
    if (opts.end <= opts.start) throw new Error("End time must be after start time");
    if (opts.end.getTime() - opts.start.getTime() > 24 * 3_600_000) {
      throw new Error("A meeting may last at most 24 hours");
    }
    const emails = cleanEmails(opts.attendees, MAX_ATTENDEES);

    const attendees = await Promise.all(
      emails.map(async (address) => {
        let name = address;
        try {
          const user = await this.graph.userByAddress(address);
          if (user?.displayName) name = user.displayName;
        } catch {
          // keep email as display name
        }
        return {
          type: "required",
          emailAddress: { address, name },
        };
      }),
    );

    const payload: Record<string, unknown> = {
      subject,
      start: { dateTime: formatGraphUtc(opts.start), timeZone: "UTC" },
      end: { dateTime: formatGraphUtc(opts.end), timeZone: "UTC" },
      attendees,
      isOnlineMeeting: true,
      onlineMeetingProvider: "teamsForBusiness",
      showAs: "busy",
    };

    if (opts.description?.trim()) {
      payload.body = { contentType: "text", content: opts.description.trim() };
    }

    if (opts.dryRun) {
      return { dry_run: true, payload };
    }

    const res = await this.session.request<{
      id?: string;
      onlineMeeting?: { joinUrl?: string };
    }>(`${GRAPH}/v1.0/me/events`, SCOPES.graphCalendars, {
      method: "POST",
      body: payload,
    });

    return {
      id: res.body?.id,
      ...(res.body?.onlineMeeting?.joinUrl ? { join_url: res.body.onlineMeeting.joinUrl } : {}),
    };
  }
}

function startOfTodayUtc(): Date {
  const now = new Date();
  return new Date(Date.UTC(now.getUTCFullYear(), now.getUTCMonth(), now.getUTCDate(), 0, 0, 0));
}

function asNonEmpty(value: unknown): string | undefined {
  return typeof value === "string" && value.trim().length > 0 ? value.trim() : undefined;
}
