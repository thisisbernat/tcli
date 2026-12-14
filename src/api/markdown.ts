const MENTION_ITEMTYPE = "http://schema.skype.com/Mention";

export interface OutgoingMention {
  id: number;
  userId: string;
  name: string;
}

export function escapeHtml(input: string): string {
  return input
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

export function unescapeHtml(input: string): string {
  return input
    .replaceAll("&nbsp;", " ")
    .replaceAll("&lt;", "<")
    .replaceAll("&gt;", ">")
    .replaceAll("&quot;", '"')
    .replaceAll("&apos;", "'")
    .replaceAll("&#39;", "'")
    .replaceAll(/&#(\d+);/g, (_, num) => {
      const code = Number.parseInt(num, 10);
      return Number.isFinite(code) ? String.fromCodePoint(code) : "";
    })
    .replaceAll(/&#x([0-9a-fA-F]+);/g, (_, hex) => {
      const code = Number.parseInt(hex, 16);
      return Number.isFinite(code) ? String.fromCodePoint(code) : "";
    })
    .replaceAll("&amp;", "&");
}

function renderInlineMarkdown(text: string): string {
  // Split out inline code spans first so formatting inside code is untouched.
  const segments = text.split(/(`[^`]+`)/g);
  return segments
    .map((seg) => {
      if (seg.startsWith("`") && seg.endsWith("`") && seg.length >= 2) {
        return `<code>${escapeHtml(seg.slice(1, -1))}</code>`;
      }
      let out = escapeHtml(seg);
      // Links: [label](https://...)
      out = out.replace(
        /\[([^\]]+)\]\((https?:\/\/[^)\s]+)\)/g,
        '<a href="$2">$1</a>',
      );
      // Bold **text**
      out = out.replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>");
      // Strikethrough ~~text~~
      out = out.replace(/~~([^~]+)~~/g, "<s>$1</s>");
      // Italic *text* or _text_
      out = out.replace(/(^|[^*])\*([^*\n]+)\*(?!\*)/g, "$1<em>$2</em>");
      out = out.replace(/(^|[^\w])_([^_\n]+)_(?!\w)/g, "$1<em>$2</em>");
      return out;
    })
    .join("");
}

/**
 * Converts Markdown into clean Teams RichText/Html.
 */
export function markdownToTeamsHtml(markdown: string): string {
  const lines = markdown.replace(/\r\n/g, "\n").split("\n");
  const blocks: string[] = [];
  let i = 0;

  while (i < lines.length) {
    const line = lines[i]!;

    // Fenced code block
    if (line.trimStart().startsWith("```")) {
      const fence = line.trimStart().slice(0, 3);
      const codeLines: string[] = [];
      i++;
      while (i < lines.length && !lines[i]!.trimStart().startsWith(fence)) {
        codeLines.push(lines[i]!);
        i++;
      }
      if (i < lines.length) i++;
      blocks.push(`<pre><code>${escapeHtml(codeLines.join("\n"))}</code></pre>`);
      continue;
    }

    // Blank line
    if (line.trim() === "") {
      i++;
      continue;
    }

    // Unordered list
    if (/^\s*[-*]\s+/.test(line)) {
      const items: string[] = [];
      while (i < lines.length && /^\s*[-*]\s+/.test(lines[i]!)) {
        items.push(`<li>${renderInlineMarkdown(lines[i]!.replace(/^\s*[-*]\s+/, ""))}</li>`);
        i++;
      }
      blocks.push(`<ul>${items.join("")}</ul>`);
      continue;
    }

    // Ordered list
    if (/^\s*\d+\.\s+/.test(line)) {
      const items: string[] = [];
      while (i < lines.length && /^\s*\d+\.\s+/.test(lines[i]!)) {
        items.push(`<li>${renderInlineMarkdown(lines[i]!.replace(/^\s*\d+\.\s+/, ""))}</li>`);
        i++;
      }
      blocks.push(`<ol>${items.join("")}</ol>`);
      continue;
    }

    // Blockquote
    if (line.trimStart().startsWith("> ")) {
      const quoteLines: string[] = [];
      while (i < lines.length && lines[i]!.trimStart().startsWith("> ")) {
        quoteLines.push(renderInlineMarkdown(lines[i]!.trimStart().slice(2)));
        i++;
      }
      blocks.push(`<blockquote><p>${quoteLines.join("<br>")}</p></blockquote>`);
      continue;
    }

    // Heading
    const heading = line.match(/^(#{1,3})\s+(.+)$/);
    if (heading) {
      const level = heading[1]!.length;
      blocks.push(`<h${level}>${renderInlineMarkdown(heading[2]!)}</h${level}>`);
      i++;
      continue;
    }

    // Paragraph (collect consecutive plain lines)
    const paraLines: string[] = [];
    while (
      i < lines.length &&
      lines[i]!.trim() !== "" &&
      !lines[i]!.trimStart().startsWith("```") &&
      !/^\s*[-*]\s+/.test(lines[i]!) &&
      !/^\s*\d+\.\s+/.test(lines[i]!) &&
      !lines[i]!.trimStart().startsWith("> ") &&
      !/^#{1,3}\s+/.test(lines[i]!)
    ) {
      paraLines.push(renderInlineMarkdown(lines[i]!));
      i++;
    }
    blocks.push(`<p>${paraLines.join("<br>")}</p>`);
  }

  return blocks.join("");
}

/**
 * Replaces `@Name` occurrences in HTML (outside tags and `<code>`/`<a>` blocks)
 * with Teams mention spans, matching the exact format expected by chatsvc.
 */
export function applyChatsvcMentions(
  html: string,
  mentions: OutgoingMention[],
): { html: string; propertiesMentions: string } {
  if (mentions.length === 0) {
    return { html, propertiesMentions: "[]" };
  }

  let updated = html;
  for (const m of mentions) {
    const escapedName = escapeHtml(m.name);
    const pattern = new RegExp(`@${escapeRegex(escapedName)}(?![\\w])`);
    const span = `<span itemscope="" itemtype="${MENTION_ITEMTYPE}" itemid="${m.id}">${escapedName}</span>`;
    // Replace only in text nodes outside HTML tags
    let replaced = false;
    updated = updated.replace(/(<[^>]+>)|([^<]+)/g, (match, tag, textNode) => {
      if (tag || replaced || !textNode) return match;
      if (pattern.test(textNode)) {
        replaced = true;
        return textNode.replace(pattern, span);
      }
      return textNode;
    });
  }

  const entries = mentions.map((m) => ({
    "@type": MENTION_ITEMTYPE,
    itemid: String(m.id),
    mri: m.userId.includes(":") ? m.userId : `8:orgid:${m.userId}`,
    mentionType: "person",
    displayName: m.name,
  }));

  return { html: updated, propertiesMentions: JSON.stringify(entries) };
}

function escapeRegex(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

/**
 * Strips Teams HTML into readable plain text with preserved line breaks.
 */
export function htmlToReadableText(html: string): string {
  if (!html) return "";
  let text = html;
  // Normalize line breaks for block tags
  text = text.replace(/<br\s*\/?>/gi, "\n");
  text = text.replace(/<\/(p|div|li|tr|h[1-6]|blockquote|pre)>/gi, "\n");
  text = text.replace(/<li[^>]*>/gi, "• ");
  // Replace inline emoji/img tags with alt text if non-image-placeholder
  text = text.replace(/<emoji[^>]*\balt="([^"]*)"[^>]*>.*?<\/emoji>/gi, "$1");
  // Remove all remaining tags
  text = text.replace(/<[^>]+>/g, "");
  text = unescapeHtml(text);
  // Collapse excessive blank lines & trim lines
  return text
    .split("\n")
    .map((line) => line.replace(/[ \t]+/g, " ").trimEnd())
    .join("\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}
