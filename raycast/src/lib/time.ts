import type { Meeting } from "./types";

export const EXPIRY_OPTIONS = [
  { value: "30m", title: "30 Minutes" },
  { value: "1h", title: "1 Hour" },
  { value: "2h", title: "2 Hours" },
  { value: "4h", title: "4 Hours" },
  { value: "today", title: "Rest of Today" },
] as const;

function localMidnight(now: Date, dayOffset: number): Date {
  return new Date(now.getFullYear(), now.getMonth(), now.getDate() + dayOffset);
}

/** The `--expires` value for an option; undefined when nothing should expire. */
export function expiresArg(option: string, now = new Date()): string | undefined {
  if (!option) return undefined;
  return option === "today" ? localMidnight(now, 1).toISOString() : option;
}

export function todayWindow(now = new Date()): { start: string; end: string } {
  return { start: localMidnight(now, 0).toISOString(), end: localMidnight(now, 1).toISOString() };
}

export interface MeetingGroups {
  now: Meeting[];
  upcoming: Meeting[];
  allDay: Meeting[];
  earlier: Meeting[];
}

export function groupMeetings(meetings: Meeting[], now = new Date()): MeetingGroups {
  const groups: MeetingGroups = { now: [], upcoming: [], allDay: [], earlier: [] };
  const sorted = [...meetings].sort((a, b) => Date.parse(a.start) - Date.parse(b.start));
  for (const meeting of sorted) {
    if (meeting.all_day) groups.allDay.push(meeting);
    else if (Date.parse(meeting.end) <= now.getTime()) groups.earlier.push(meeting);
    else if (Date.parse(meeting.start) <= now.getTime()) groups.now.push(meeting);
    else groups.upcoming.push(meeting);
  }
  return groups;
}

export function clockTime(iso: string): string {
  return new Date(iso).toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
}

/** "14:05" today, "18 Dec, 14:05" on any other day. */
export function shortDateTime(iso: string, now = new Date()): string {
  const date = new Date(iso);
  if (date.toDateString() === now.toDateString()) return clockTime(iso);
  return `${date.toLocaleDateString([], { day: "numeric", month: "short" })}, ${clockTime(iso)}`;
}
