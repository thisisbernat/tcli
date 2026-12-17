import type { Message } from "./types";

/** Escapes message text so it shows as written: no formatting, links or remote images. */
export function escapeMarkdown(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/[\\`*_{}[\]()#+\-.!|~>$:]/g, "\\$&")
    .replace(/^[ \t]+/gm, (indent) => "&nbsp;".repeat(indent.length))
    .replace(/\n/g, "  \n");
}

export function oneLine(text: string): string {
  return text.replace(/\s+/g, " ").trim();
}

/** What to show for a message in a single row, including ones that carry no text. */
export function messageSummary(message: Message): string {
  const text = oneLine([message.subject, message.text].filter(Boolean).join(" — "));
  if (text) return text;
  if (message.files?.length) return message.files.map((file) => file.name).join(", ");
  if (message.images?.length) return message.images.length === 1 ? "Image" : "Images";
  return oneLine(message.cards?.[0] ?? "") || "(no text)";
}

export function messageMarkdown(message: Message): string {
  const parts: string[] = [];
  if (message.subject) parts.push(`### ${escapeMarkdown(oneLine(message.subject))}`);
  if (message.quote) {
    const quoted = escapeMarkdown(message.quote.text).replace(/\n/g, "\n> ");
    const sender = message.quote.sender ? `**${escapeMarkdown(message.quote.sender)}**  \n> ` : "";
    parts.push(`> ${sender}${quoted}`);
  }
  if (message.text) parts.push(escapeMarkdown(message.text));
  for (const card of message.cards ?? []) parts.push(escapeMarkdown(card));
  const extras = [
    ...(message.files ?? []).map((file) => `📎 ${escapeMarkdown(file.name)}`),
    ...(message.images?.length
      ? [`🖼 ${message.images.length === 1 ? "1 image" : `${message.images.length} images`}`]
      : []),
  ];
  if (extras.length) parts.push(extras.join("  \n"));
  if (message.reactions?.length) {
    parts.push(message.reactions.map((r) => `${escapeMarkdown(r.emoji)} ${r.count}`).join("   "));
  }
  return parts.join("\n\n") || "*No text*";
}
