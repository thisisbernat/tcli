import type { MeetingItem, PersonAvailability } from "./api/calendar";
import type {
  ChannelSummary,
  ChatSummary,
  RecentConversationFailure,
  RecentMessageItem,
  RecentTruncationInfo,
} from "./api/chats";
import type { MessageView } from "./api/message-parser";
import type { PresenceView } from "./api/presence";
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

/**
 * Strips ANSI/OSC escape sequences and C0/C1 control characters (keeping `\n` and `\t`)
 * so untrusted Teams content cannot inject terminal escape sequences or overwrite output lines.
 */
export function sanitizeTerminalText(input: string): string {
  if (!input) return "";
  return input
    .replace(/\r\n/g, "\n")
    // OSC (7-bit ESC ] ... BEL/ST and 8-bit 0x9D ... 0x9C/BEL)
    .replace(/\x1b\][^\x07\x1b]*(?:\x07|\x1b\\)/g, "")
    .replace(/\x9d[^\x07\x9c]*(?:\x07|\x9c)/g, "")
    // DCS / SOS / PM / APC string sequences
    .replace(/\x1b[PX^_][^\x1b]*\x1b\\/g, "")
    // CSI (ESC [ or 0x9B)
    .replace(/(?:\x1b\[|\x9b)[0-?]*[ -/]*[@-~]/g, "")
    // 2-byte ESC sequences
    .replace(/\x1b[@-Z\\-_]/g, "")
    // Remaining C0/C1 control characters except \n (0x0A) and \t (0x09)
    .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "");
}

/**
 * Sanitizes untrusted text meant for a single terminal line (collapsing newlines/tabs to spaces).
 */
export function sanitizeInlineText(input: string): string {
  return sanitizeTerminalText(input).replace(/[\n\t]+/g, " ");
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
      const title = sanitizeInlineText(chat.title);
      const preview = chat.last_message_preview
        ? style.dim(` — ${sanitizeInlineText(chat.last_message_preview).replace(/\s+/g, " ").slice(0, 70)}`)
        : "";
      return `${badge} ${time} ${kind} ${style.bold(title)}${preview}\n  ${style.cyan(sanitizeInlineText(chat.id))}`;
    })
    .join("\n");
}

export function formatChannels(channels: ChannelSummary[]): string {
  if (channels.length === 0) return style.dim("No channels found.");
  return channels
    .map((ch) => {
      const membership = ch.membership_type && ch.membership_type !== "standard"
        ? style.dim(` (${sanitizeInlineText(ch.membership_type)})`)
        : "";
      return `${style.bold(sanitizeInlineText(ch.team))} / ${style.green(sanitizeInlineText(ch.channel))}${membership}\n  ${style.cyan(sanitizeInlineText(ch.id))}`;
    })
    .join("\n");
}

export function formatMessage(m: MessageView, headerPrefix?: string): string {
  const lines: string[] = [];
  const who = style.bold(sanitizeInlineText(m.sender || m.sender_id || "Unknown"));
  const when = style.dim(formatLocalTime(m.time));
  const id = style.dim(`#${sanitizeInlineText(m.message_id)}`);
  const edited = m.edited_at ? style.dim(" (edited)") : "";
  const prefix = headerPrefix ? `${style.magenta(sanitizeInlineText(headerPrefix))}  ` : "";
  lines.push(`${prefix}${who} ${when} ${id}${edited}`);

  if (m.subject) {
    lines.push(`  ${style.bold(`Subject: ${sanitizeInlineText(m.subject)}`)}`);
  }
  if (m.quote) {
    const quoteSender = m.quote.sender ? `${sanitizeInlineText(m.quote.sender)}: ` : "";
    const quoteText = sanitizeInlineText(m.quote.text).replace(/\s+/g, " ").slice(0, 120);
    lines.push(`  ${style.dim(`> ${quoteSender}${quoteText}`)}`);
  }
  if (m.text) {
    for (const line of sanitizeTerminalText(m.text).split("\n")) {
      lines.push(`  ${line}`);
    }
  }
  if (m.cards && m.cards.length > 0) {
    for (const card of m.cards) {
      lines.push(`  ${style.dim(`[card] ${sanitizeInlineText(card).slice(0, 200)}`)}`);
    }
  }
  if (m.images && m.images.length > 0) {
    const imgSummary = m.images
      .map((img) => {
        const alt = img.alt ? ` (${sanitizeInlineText(img.alt)})` : "";
        return `${sanitizeInlineText(img.kind)}:${sanitizeInlineText(img.image_id)}${alt}`;
      })
      .join(", ");
    lines.push(`  ${style.cyan(`[images] ${imgSummary}`)}`);
  }
  if (m.files && m.files.length > 0) {
    for (const f of m.files) {
      lines.push(
        `  ${style.cyan(`[file] ${sanitizeInlineText(f.name)}`)} ${style.dim(sanitizeInlineText(f.link))}`,
      );
    }
  }
  if (m.reactions && m.reactions.length > 0) {
    const r = m.reactions
      .map((rx) => `${sanitizeInlineText(rx.emoji)} ${rx.count}${rx.mine ? "*" : ""}`)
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
  truncated = false,
  truncation?: RecentTruncationInfo,
  failedConversations?: RecentConversationFailure[],
): string {
  const body =
    messages.length === 0
      ? style.dim("No recent messages.")
      : messages.map((m) => formatMessage(m, `[${m.conversation}]`)).join("\n\n");
  const footers: string[] = [];
  if (nextCursor) {
    footers.push(style.dim(`Next page: --cursor ${sanitizeInlineText(nextCursor)}`));
  }
  if (truncated) {
    const reasons: string[] = [];
    if (truncation?.conversation_list_capped) {
      reasons.push("conversation discovery reached the 80-chat / 5-page limit");
    }
    if (truncation?.chats_skipped) {
      reasons.push(`${truncation.chats_skipped} active chat(s) skipped by candidate budget`);
    }
    if (truncation?.channels_skipped) {
      reasons.push(`${truncation.channels_skipped} active channel(s) skipped by candidate budget`);
    }
    if (truncation?.message_pages_capped) {
      reasons.push("one or more busy conversations reached the per-conversation page cap");
    }
    const detail =
      reasons.length > 0
        ? reasons.join("; ")
        : "one or more busy conversations reached the per-conversation page cap";
    footers.push(style.yellow(`Note: results may be incomplete (${detail}).`));
  }
  if (failedConversations && failedConversations.length > 0) {
    const summary = failedConversations
      .slice(0, 5)
      .map((f) => `${sanitizeInlineText(f.conversation)} (${sanitizeInlineText(f.error)})`)
      .join("; ");
    const extra =
      failedConversations.length > 5 ? ` (+${failedConversations.length - 5} more)` : "";
    footers.push(
      style.yellow(
        `Warning: failed to read ${failedConversations.length} conversation(s): ${summary}${extra}`,
      ),
    );
  }
  return footers.length > 0 ? `${body}\n\n${footers.join("\n")}` : body;
}

export function formatSearchResults(res: SearchResults): string {
  const sections: string[] = [];

  if (res.messages.items.length > 0) {
    const rows = res.messages.items.map((m) => {
      const who = style.bold(sanitizeInlineText(m.sender || m.sender_email || "Unknown"));
      const when = style.dim(formatLocalTime(m.time));
      const convId = sanitizeInlineText(m.conversation_id);
      const msgId = sanitizeInlineText(m.message_id);
      const snippet = sanitizeTerminalText(m.snippet).replace(/\n/g, "\n  ");
      return `${who} ${when}  ${style.cyan(convId)} ${style.dim(`#${msgId}`)}\n  ${snippet}`;
    });
    sections.push(`${style.bold(`Messages (${res.messages.total})`)}\n${rows.join("\n\n")}`);
  }

  if (res.people.items.length > 0) {
    const rows = res.people.items.map((p) => {
      const role = [p.job_title, p.department]
        .filter((s): s is string => Boolean(s))
        .map(sanitizeInlineText)
        .join(" · ");
      const email = sanitizeInlineText(p.emails[0] || p.upn || "");
      const name = sanitizeInlineText(p.display_name);
      const userId = p.user_id ? `\n  ${style.cyan(sanitizeInlineText(p.user_id))}` : "";
      return `${style.bold(name)}${email ? ` <${email}>` : ""}${role ? style.dim(` — ${role}`) : ""}${userId}`;
    });
    sections.push(`${style.bold(`People (${res.people.total})`)}\n${rows.join("\n")}`);
  }

  if (res.chats.items.length > 0) {
    const rows = res.chats.items.map(
      (c) =>
        `${style.bold(sanitizeInlineText(c.name || c.members.join(", ") || c.thread_id))}\n  ${style.cyan(sanitizeInlineText(c.thread_id))}`,
    );
    sections.push(`${style.bold(`Chats (${res.chats.total})`)}\n${rows.join("\n")}`);
  }

  if (res.channels.items.length > 0) {
    const rows = res.channels.items.map((c) => {
      const label = c.team_name ? `${c.team_name} / ${c.name}` : c.name;
      return `${style.bold(sanitizeInlineText(label))}\n  ${style.cyan(sanitizeInlineText(c.thread_id))}`;
    });
    sections.push(`${style.bold(`Channels (${res.channels.total})`)}\n${rows.join("\n")}`);
  }

  if (res.files.items.length > 0) {
    const rows = res.files.items.map((f) => {
      const author = f.author ? style.dim(` by ${sanitizeInlineText(f.author)}`) : "";
      const url = f.url ? `\n  ${style.cyan(sanitizeInlineText(f.url))}` : "";
      return `${style.bold(sanitizeInlineText(f.name))}${author}${url}`;
    });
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
      const org = m.organizer ? style.dim(` · ${sanitizeInlineText(m.organizer)}`) : "";
      const resp = m.response ? style.dim(` [${sanitizeInlineText(m.response)}]`) : "";
      const extras: string[] = [];
      if (m.meeting_chat_id) extras.push(`  chat: ${style.cyan(sanitizeInlineText(m.meeting_chat_id))}`);
      if (m.join_url) extras.push(`  join: ${style.dim(sanitizeInlineText(m.join_url))}`);
      return `${style.dim(range)}  ${style.bold(sanitizeInlineText(m.title))}${org}${resp}${extras.length ? `\n${extras.join("\n")}` : ""}`;
    })
    .join("\n\n");
}

export function formatAvailability(people: PersonAvailability[]): string {
  return people
    .map((p) => {
      const email = sanitizeInlineText(p.email);
      if (p.error) return `${style.bold(email)}: ${style.red(sanitizeInlineText(p.error))}`;
      if (p.busy.length === 0) return `${style.bold(email)}: ${style.green("Free")}`;
      const slots = p.busy
        .map(
          (s) =>
            `  ${formatLocalTime(s.start)} – ${formatLocalTime(s.end).slice(11)}  ${style.yellow(sanitizeInlineText(s.status))}`,
        )
        .join("\n");
      return `${style.bold(email)}:\n${slots}`;
    })
    .join("\n\n");
}

export function formatPresence(p: PresenceView): string {
  const until = (iso?: string) => (iso ? style.dim(` until ${formatLocalTime(iso)}`) : "");
  const activity = p.activity !== p.availability ? ` (${sanitizeInlineText(p.activity)})` : "";
  const origin = p.manual_state
    ? `${style.dim(" · set manually")}${until(p.manual_state.expires_at)}`
    : style.dim(" · automatic");
  const lines = [`${style.bold(sanitizeInlineText(p.availability))}${activity}${origin}`];
  // A manual state can be overridden, e.g. by a call, so name it when it isn't what shows.
  if (p.manual_state && p.manual_state.availability !== p.availability) {
    lines.push(`  manual state: ${sanitizeInlineText(p.manual_state.availability)}`);
  }
  if (p.status_message) {
    lines.push(`  message: ${sanitizeInlineText(p.status_message.text)}${until(p.status_message.expires_at)}`);
  }
  if (p.out_of_office) lines.push(`  ${style.yellow("out of office")}`);
  return lines.join("\n");
}

export function formatTranscript(t: MeetingTranscript): string {
  const header: string[] = [];
  if (t.recording_name) header.push(style.bold(sanitizeInlineText(t.recording_name)));
  if (t.created_at) header.push(style.dim(formatLocalTime(t.created_at)));
  const turns =
    t.turns.length === 0
      ? style.dim("(Transcript has no turns)")
      : t.turns
          .map(
            (turn) =>
              `${style.dim(`[${formatDurationSeconds(turn.start_seconds)}]`)} ${style.bold(sanitizeInlineText(turn.speaker))}: ${sanitizeTerminalText(turn.text)}`,
          )
          .join("\n");
  return header.length > 0 ? `${header.join(" · ")}\n\n${turns}` : turns;
}

export function formatWatchEvent(ev: WatchEvent): string {
  const when = style.dim(formatLocalTime(ev.received_at));
  const kind = style.magenta(sanitizeInlineText(ev.event_kind));
  const conv = ev.conversation_id ? ` ${style.cyan(sanitizeInlineText(ev.conversation_id))}` : "";
  if (ev.event_kind === "new_message" || ev.event_kind === "message_update") {
    const who = ev.sender ? ` ${style.bold(sanitizeInlineText(ev.sender))}:` : "";
    const text = ev.text
      ? ` ${sanitizeInlineText(ev.text).replace(/\s+/g, " ").slice(0, 140)}`
      : "";
    return `${when} ${kind}${conv}${who}${text}`;
  }
  if (ev.event_kind === "typing") {
    const who = sanitizeInlineText(ev.sender || ev.sender_id || "someone");
    return `${when} ${kind}${conv} ${who} (${sanitizeInlineText(ev.typing ?? "")})`;
  }
  return `${when} ${kind}${conv}`;
}
