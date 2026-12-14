import type { MeetingItem, PersonAvailability } from "./api/calendar";
import type { ChannelSummary, ChatSummary, RecentMessageItem } from "./api/chats";
import type { MessageView } from "./api/message-parser";
import type { WatchEvent } from "./api/realtime";
import type { SearchResults } from "./api/search";
import type { MeetingTranscript } from "./api/transcripts";

const useColor = Boolean(process.stdout.isTTY) && !process.env.NO_COLOR;

export const style = {
  bold: (s: string) => (useColor ? `\x1b[1m${s}\x1b[0m` : s),
  dim: (s: string) => (useColor ? `\x1b[2m${s}\x1b[0m` : s),
  cyan: (s: string) => (useColor ? `\x1b[36m${s}\x1b[0m` : s),
  green: (s: string) => (useColor ? `\x1b[32m${s}\x1b[0m` : s),
  yellow: (s: string) => (useColor ? `\x1b[33m${s}\x1b[0m` : s),
  red: (s: string) => (useColor ? `\x1b[31m${s}\x1b[0m` : s),
  magenta: (s: string) => (useColor ? `\x1b[35m${s}\x1b[0m` : s),
};

export function printJson(value: unknown): void {
  console.log(JSON.stringify(value, null, 2));
}

export function formatLocalTime(iso?: string): string {
  if (!iso) return "-";
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return iso;
  const pad = (n: number) => String(n).padStart(2, "0");
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())} ${pad(date.getHours())}:${pad(date.getMinutes())}`;
}

export function formatDurationSeconds(seconds: number): string {
  const total = Math.max(0, Math.floor(seconds));
  const h = Math.floor(total / 3600);
  const m = Math.floor((total % 3600) / 60);
  const s = total % 60;
  const pad = (n: number) => String(n).padStart(2, "0");
  return h > 0 ? `${h}:${pad(m)}:${pad(s)}` : `${pad(m)}:${pad(s)}`;
}

/**
 * Parses either an ISO 8601 timestamp or a relative duration like `30m`, `24h`, `7d`.
 */
export function parseSinceOrDate(input: string, mode: "past" | "future" = "past"): Date {
  const trimmed = input.trim();
  const rel = trimmed.match(/^(\d+)\s*([smhdw])$/i);
  if (rel) {
    const amount = Number.parseInt(rel[1]!, 10);
    const unit = rel[2]!.toLowerCase();
    const mult =
      unit === "s"
        ? 1000
        : unit === "m"
          ? 60_000
          : unit === "h"
            ? 3_600_000
            : unit === "d"
              ? 86_400_000
              : 7 * 86_400_000;
    const delta = amount * mult;
    return new Date(mode === "past" ? Date.now() - delta : Date.now() + delta);
  }
  const ms = Date.parse(trimmed);
  if (!Number.isFinite(ms)) {
    throw new Error(
      `Invalid date/duration "${input}". Use ISO 8601 (e.g. 2026-12-14T09:00:00Z) or relative duration (e.g. 24h, 7d, 30m).`,
    );
  }
  return new Date(ms);
}

export function formatChats(chats: ChatSummary[]): string {
  if (chats.length === 0) return style.dim("No chats found.");
  return chats
    .map((chat) => {
      const badge = chat.unread ? style.yellow("●") : " ";
      const time = style.dim(formatLocalTime(chat.last_message_at).padEnd(16));
      const kind = style.dim(`[${chat.kind}]`.padEnd(10));
      const preview = chat.last_message_preview
        ? style.dim(` — ${chat.last_message_preview.replace(/\s+/g, " ").slice(0, 70)}`)
        : "";
      return `${badge} ${time} ${kind} ${style.bold(chat.title)}${preview}\n  ${style.cyan(chat.id)}`;
    })
    .join("\n");
}

export function formatChannels(channels: ChannelSummary[]): string {
  if (channels.length === 0) return style.dim("No channels found.");
  return channels
    .map((ch) => {
      const membership = ch.membership_type && ch.membership_type !== "standard"
        ? style.dim(` (${ch.membership_type})`)
        : "";
      return `${style.bold(ch.team)} / ${style.green(ch.channel)}${membership}\n  ${style.cyan(ch.id)}`;
    })
    .join("\n");
}

export function formatMessage(m: MessageView, headerPrefix?: string): string {
  const lines: string[] = [];
  const who = style.bold(m.sender || m.sender_id || "Unknown");
  const when = style.dim(formatLocalTime(m.time));
  const id = style.dim(`#${m.message_id}`);
  const edited = m.edited_at ? style.dim(" (edited)") : "";
  const prefix = headerPrefix ? `${style.magenta(headerPrefix)}  ` : "";
  lines.push(`${prefix}${who} ${when} ${id}${edited}`);

  if (m.subject) {
    lines.push(`  ${style.bold(`Subject: ${m.subject}`)}`);
  }
  if (m.quote) {
    lines.push(
      `  ${style.dim(`> ${m.quote.sender ? `${m.quote.sender}: ` : ""}${m.quote.text.replace(/\s+/g, " ").slice(0, 120)}`)}`,
    );
  }
  if (m.text) {
    for (const line of m.text.split("\n")) {
      lines.push(`  ${line}`);
    }
  }
  if (m.cards && m.cards.length > 0) {
    for (const card of m.cards) {
      lines.push(`  ${style.dim(`[card] ${card.slice(0, 200)}`)}`);
    }
  }
  if (m.images && m.images.length > 0) {
    const imgSummary = m.images
      .map((img) => `${img.kind}:${img.image_id}${img.alt ? ` (${img.alt})` : ""}`)
      .join(", ");
    lines.push(`  ${style.cyan(`[images] ${imgSummary}`)}`);
  }
  if (m.files && m.files.length > 0) {
    for (const f of m.files) {
      lines.push(`  ${style.cyan(`[file] ${f.name}`)} ${style.dim(f.link)}`);
    }
  }
  if (m.reactions && m.reactions.length > 0) {
    const r = m.reactions
      .map((rx) => `${rx.emoji} ${rx.count}${rx.mine ? "*" : ""}`)
      .join("  ");
    lines.push(`  ${style.dim(r)}`);
  }
  return lines.join("\n");
}

export function formatMessages(messages: MessageView[]): string {
  if (messages.length === 0) return style.dim("No messages found.");
  return messages.map((m) => formatMessage(m)).join("\n\n");
}

export function formatRecentMessages(
  messages: RecentMessageItem[],
  nextCursor: string | null,
): string {
  if (messages.length === 0) return style.dim("No recent messages.");
  const body = messages
    .map((m) => formatMessage(m, `[${m.conversation}]`))
    .join("\n\n");
  return nextCursor
    ? `${body}\n\n${style.dim(`Next page: --cursor ${nextCursor}`)}`
    : body;
}

export function formatSearchResults(res: SearchResults): string {
  const sections: string[] = [];

  if (res.messages.items.length > 0) {
    const rows = res.messages.items.map((m) => {
      const who = style.bold(m.sender || m.sender_email || "Unknown");
      const when = style.dim(formatLocalTime(m.time));
      return `${who} ${when}  ${style.cyan(m.conversation_id)} ${style.dim(`#${m.message_id}`)}\n  ${m.snippet}`;
    });
    sections.push(`${style.bold(`Messages (${res.messages.total})`)}\n${rows.join("\n\n")}`);
  }

  if (res.people.items.length > 0) {
    const rows = res.people.items.map((p) => {
      const role = [p.job_title, p.department].filter(Boolean).join(" · ");
      const email = p.emails[0] || p.upn || "";
      return `${style.bold(p.display_name)}${email ? ` <${email}>` : ""}${role ? style.dim(` — ${role}`) : ""}${p.user_id ? `\n  ${style.cyan(p.user_id)}` : ""}`;
    });
    sections.push(`${style.bold(`People (${res.people.total})`)}\n${rows.join("\n")}`);
  }

  if (res.chats.items.length > 0) {
    const rows = res.chats.items.map(
      (c) => `${style.bold(c.name || c.members.join(", ") || c.thread_id)}\n  ${style.cyan(c.thread_id)}`,
    );
    sections.push(`${style.bold(`Chats (${res.chats.total})`)}\n${rows.join("\n")}`);
  }

  if (res.channels.items.length > 0) {
    const rows = res.channels.items.map(
      (c) => `${style.bold(c.team_name ? `${c.team_name} / ${c.name}` : c.name)}\n  ${style.cyan(c.thread_id)}`,
    );
    sections.push(`${style.bold(`Channels (${res.channels.total})`)}\n${rows.join("\n")}`);
  }

  if (res.files.items.length > 0) {
    const rows = res.files.items.map(
      (f) => `${style.bold(f.name)}${f.author ? style.dim(` by ${f.author}`) : ""}${f.url ? `\n  ${style.cyan(f.url)}` : ""}`,
    );
    sections.push(`${style.bold(`Files (${res.files.total})`)}\n${rows.join("\n")}`);
  }

  return sections.length > 0 ? sections.join("\n\n") : style.dim("No search results.");
}

export function formatMeetings(meetings: MeetingItem[]): string {
  if (meetings.length === 0) return style.dim("No meetings in this window.");
  return meetings
    .map((m) => {
      const range = m.all_day
        ? `${formatLocalTime(m.start).slice(0, 10)} (all day)`
        : `${formatLocalTime(m.start)} – ${formatLocalTime(m.end).slice(11)}`;
      const org = m.organizer ? style.dim(` · ${m.organizer}`) : "";
      const resp = m.response ? style.dim(` [${m.response}]`) : "";
      const extras: string[] = [];
      if (m.meeting_chat_id) extras.push(`  chat: ${style.cyan(m.meeting_chat_id)}`);
      if (m.join_url) extras.push(`  join: ${style.dim(m.join_url)}`);
      return `${style.dim(range)}  ${style.bold(m.title)}${org}${resp}${extras.length ? `\n${extras.join("\n")}` : ""}`;
    })
    .join("\n\n");
}

export function formatAvailability(people: PersonAvailability[]): string {
  return people
    .map((p) => {
      if (p.error) return `${style.bold(p.email)}: ${style.red(p.error)}`;
      if (p.busy.length === 0) return `${style.bold(p.email)}: ${style.green("Free")}`;
      const slots = p.busy
        .map(
          (s) =>
            `  ${formatLocalTime(s.start)} – ${formatLocalTime(s.end).slice(11)}  ${style.yellow(s.status)}`,
        )
        .join("\n");
      return `${style.bold(p.email)}:\n${slots}`;
    })
    .join("\n\n");
}

export function formatTranscript(t: MeetingTranscript): string {
  const header: string[] = [];
  if (t.recording_name) header.push(style.bold(t.recording_name));
  if (t.created_at) header.push(style.dim(formatLocalTime(t.created_at)));
  const turns =
    t.turns.length === 0
      ? style.dim("(Transcript has no turns)")
      : t.turns
          .map(
            (turn) =>
              `${style.dim(`[${formatDurationSeconds(turn.start_seconds)}]`)} ${style.bold(turn.speaker)}: ${turn.text}`,
          )
          .join("\n");
  return header.length > 0 ? `${header.join(" · ")}\n\n${turns}` : turns;
}

export function formatWatchEvent(ev: WatchEvent): string {
  const when = style.dim(formatLocalTime(ev.received_at));
  const kind = style.magenta(ev.event_kind);
  const conv = ev.conversation_id ? ` ${style.cyan(ev.conversation_id)}` : "";
  if (ev.event_kind === "new_message" || ev.event_kind === "message_update") {
    const who = ev.sender ? ` ${style.bold(ev.sender)}:` : "";
    const text = ev.text ? ` ${ev.text.replace(/\s+/g, " ").slice(0, 140)}` : "";
    return `${when} ${kind}${conv}${who}${text}`;
  }
  if (ev.event_kind === "typing") {
    return `${when} ${kind}${conv} ${ev.sender || ev.sender_id || "someone"} (${ev.typing})`;
  }
  return `${when} ${kind}${conv}`;
}
