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
    .replaceAll(/&#(\d+);/g, (match, num) => {
      const code = Number.parseInt(num, 10);
      return isValidCodePoint(code) ? String.fromCodePoint(code) : match;
    })
    .replaceAll(/&#x([0-9a-fA-F]+);/g, (match, hex) => {
      const code = Number.parseInt(hex, 16);
      return isValidCodePoint(code) ? String.fromCodePoint(code) : match;
    })
    .replaceAll("&amp;", "&");
}

function formatInlineEmphasis(escaped: string): string {
  let out = escaped;
  // Bold **text**
  out = out.replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>");
  // Strikethrough ~~text~~
  out = out.replace(/~~([^~]+)~~/g, "<s>$1</s>");
  // Italic *text* or _text_
  out = out.replace(/(^|[^*])\*([^*\n]+)\*(?!\*)/g, "$1<em>$2</em>");
  out = out.replace(/(^|[^\w])_([^_\n]+)_(?!\w)/g, "$1<em>$2</em>");
  return out;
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
      // Extract markdown links into placeholders before emphasis formatting so
      // `*`, `_`, or `~~` inside href URLs are never rewritten as HTML tags.
      const links: Array<{ label: string; url: string }> = [];
      let sentinel = "\u0000L";
      while (out.includes(sentinel)) {
        sentinel += "X";
      }
      out = out.replace(
        /\[([^\]]+)\]\((https?:\/\/[^)\s]+)\)/g,
        (_match, label: string, url: string) => {
          const idx = links.length;
          links.push({ label, url });
          return `${sentinel}${idx}\u0000`;
        },
      );
      out = formatInlineEmphasis(out);
      for (let i = 0; i < links.length; i++) {
        const link = links[i]!;
        out = out.replaceAll(
          `${sentinel}${i}\u0000`,
          `<a href="${link.url}">${formatInlineEmphasis(link.label)}</a>`,
        );
      }
      return out;
    })
    .join("");
}

/** Blank lines between two items of the same kind don't end a list; any other blank line does. */
function skipBlankLinesBefore(item: RegExp, lines: string[], from: number): number {
  let next = from;
  while (next < lines.length && lines[next]!.trim() === "") next++;
  return next < lines.length && item.test(lines[next]!) ? next : from;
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
        i = skipBlankLinesBefore(/^\s*[-*]\s+/, lines, i + 1);
      }
      blocks.push(`<ul>${items.join("")}</ul>`);
      continue;
    }

    // Ordered list
    if (/^\s*\d+\.\s+/.test(line)) {
      const items: string[] = [];
      while (i < lines.length && /^\s*\d+\.\s+/.test(lines[i]!)) {
        items.push(`<li>${renderInlineMarkdown(lines[i]!.replace(/^\s*\d+\.\s+/, ""))}</li>`);
        i = skipBlankLinesBefore(/^\s*\d+\.\s+/, lines, i + 1);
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
 * Replaces `@Name` occurrences in HTML (outside tags and `<code>`/`<pre>`/`<a>` blocks)
 * with Teams mention spans, matching the exact format expected by chatsvc.
 */
export function applyChatsvcMentions(
  html: string,
  mentions: OutgoingMention[],
): {
  html: string;
  propertiesMentions: string;
  matched: OutgoingMention[];
  notMentioned: string[];
} {
  if (mentions.length === 0) {
    return { html, propertiesMentions: "[]", matched: [], notMentioned: [] };
  }

  let updated = html;
  const matched: OutgoingMention[] = [];
  const notMentioned: string[] = [];

  for (const m of mentions) {
    const escapedName = escapeHtml(m.name);
    const pattern = new RegExp(`@${escapeRegex(escapedName)}(?![\\w])`);
    const itemId = matched.length;
    const span = `<span itemscope="" itemtype="${MENTION_ITEMTYPE}" itemid="${itemId}">${escapedName}</span>`;

    // Replace only in text nodes outside HTML tags and excluded elements (code/pre/a/existing mentions)
    let replaced = false;
    let excludedDepth = 0;
    let mentionSpanDepth = 0;

    updated = updated.replace(/(<[^>]+>)|([^<]+)/g, (match, tag, textNode) => {
      if (tag) {
        const tagMatch = /^<\s*(\/?)\s*([a-z0-9]+)/i.exec(tag);
        if (tagMatch) {
          const isClosing = tagMatch[1] === "/";
          const tagName = tagMatch[2]!.toLowerCase();
          const isSelfClosing = /\/\s*>$/.test(tag);
          if (tagName === "code" || tagName === "pre" || tagName === "a") {
            if (isClosing) {
              excludedDepth = Math.max(0, excludedDepth - 1);
            } else if (!isSelfClosing) {
              excludedDepth++;
            }
          } else if (tagName === "span") {
            if (isClosing) {
              if (mentionSpanDepth > 0) mentionSpanDepth--;
            } else if (!isSelfClosing) {
              if (mentionSpanDepth > 0 || tag.includes(MENTION_ITEMTYPE)) {
                mentionSpanDepth++;
              }
            }
          }
        }
        return match;
      }

      if (replaced || !textNode || excludedDepth > 0 || mentionSpanDepth > 0) {
        return match;
      }
      if (pattern.test(textNode)) {
        replaced = true;
        return textNode.replace(pattern, span);
      }
      return textNode;
    });

    if (replaced) {
      matched.push({ ...m, id: itemId });
    } else {
      notMentioned.push(m.name);
    }
  }

  const entries = matched.map((m) => ({
    "@type": MENTION_ITEMTYPE,
    itemid: String(m.id),
    mri: m.userId.includes(":") ? m.userId : `8:orgid:${m.userId}`,
    mentionType: "person",
    displayName: m.name,
  }));

  return {
    html: updated,
    propertiesMentions: JSON.stringify(entries),
    matched,
    notMentioned,
  };
}

function isValidCodePoint(code: number): boolean {
  return (
    Number.isInteger(code) &&
    code >= 0 &&
    code <= 0x10ffff &&
    (code < 0xd800 || code > 0xdfff)
  );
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
