import { emojiForReactionKey } from "./emotions";
import { htmlToReadableText, unescapeHtml } from "./markdown";

export interface ImageInfo {
  image_id: string;
  kind: "inline" | "gif" | "sticker";
  alt?: string;
  url: string;
}

export interface ReactionInfo {
  emoji: string;
  key: string;
  count: number;
  mine: boolean;
}

export interface MentionInfo {
  name: string;
  user_id?: string;
}

export interface FileInfo {
  name: string;
  size?: number;
  type?: string;
  link: string;
}

export interface QuoteInfo {
  message_id: string;
  sender?: string;
  text: string;
}

export interface ForwardedInfo {
  message_id: string;
  conversation_id?: string;
  sender?: string;
  sender_id?: string;
  time?: string;
  text: string;
}

export interface LinkInfo {
  url: string;
  title?: string;
}

export interface MessageView {
  message_id: string;
  sender?: string;
  sender_id?: string;
  time: string;
  edited_at?: string;
  text: string;
  subject?: string;
  reply_to?: string;
  thread_root_id?: string;
  images?: ImageInfo[];
  reactions?: ReactionInfo[];
  mentions?: MentionInfo[];
  files?: FileInfo[];
  quote?: QuoteInfo;
  forwarded?: ForwardedInfo[];
  cards?: string[];
  links?: LinkInfo[];
}

export interface RawChatsvcMessage {
  id?: string | number;
  sequenceId?: number;
  version?: string | number;
  messagetype?: string;
  contenttype?: string;
  content?: string;
  from?: string;
  imdisplayname?: string;
  originalarrivaltime?: string;
  composetime?: string;
  conversationid?: string;
  conversationLink?: string;
  rootMessageId?: string;
  properties?: Record<string, unknown>;
  [key: string]: unknown;
}

export function extractUserIdFromMri(raw?: string): string | undefined {
  if (!raw) return undefined;
  const tail = raw.includes("/") ? raw.slice(raw.lastIndexOf("/") + 1) : raw;
  const colon = tail.lastIndexOf(":");
  const id = colon >= 0 ? tail.slice(colon + 1) : tail;
  return id || undefined;
}

export function isDisplayableMessage(raw: RawChatsvcMessage): boolean {
  const mt = raw.messagetype ?? "";
  if (!mt) return false;
  if (mt.startsWith("Control/") || mt.startsWith("ThreadActivity/")) return false;
  const props = raw.properties ?? {};
  if (props.deletetime) return false;
  return (
    mt === "RichText/Html" ||
    mt === "Text" ||
    mt === "RichText/Media_Card" ||
    mt === "RichText/Media_GenericFile" ||
    mt === "RichText/UriObject" ||
    mt.startsWith("RichText/")
  );
}

export function parseJsonProperty<T>(value: unknown): T | null {
  if (!value) return null;
  if (typeof value === "object") return value as T;
  if (typeof value === "string") {
    try {
      return JSON.parse(value) as T;
    } catch {
      return null;
    }
  }
  return null;
}

function extractAttr(tag: string, name: string): string | undefined {
  const re = new RegExp(`\\b${name}\\s*=\\s*"([^"]*)"`, "i");
  const match = tag.match(re);
  return match?.[1] !== undefined ? unescapeHtml(match[1]) : undefined;
}

const REPLY_BLOCKQUOTE_RE =
  /<blockquote[^>]*itemtype="http:\/\/schema\.skype\.com\/Reply"[^>]*>([\s\S]*?)<\/blockquote>/i;

function parseQuote(html: string): { quote?: QuoteInfo; strippedHtml: string } {
  const match = html.match(REPLY_BLOCKQUOTE_RE);
  if (!match) return { strippedHtml: html };

  const fullTag = match[0];
  const inner = match[1] ?? "";
  const openTag = fullTag.slice(0, fullTag.indexOf(">") + 1);
  const messageId = extractAttr(openTag, "itemid") ?? "";
  const senderMatch = inner.match(/<strong[^>]*>([\s\S]*?)<\/strong>/i);
  const previewMatch = inner.match(/<p[^>]*itemprop="preview"[^>]*>([\s\S]*?)<\/p>/i);
  const sender = senderMatch?.[1] ? htmlToReadableText(senderMatch[1]) : undefined;
  const text = previewMatch?.[1]
    ? htmlToReadableText(previewMatch[1])
    : htmlToReadableText(inner);

  const strippedHtml = html.replace(fullTag, "");
  if (!messageId && !text) return { strippedHtml };
  return {
    quote: {
      message_id: messageId,
      ...(sender ? { sender } : {}),
      text,
    },
    strippedHtml,
  };
}

function isEmojiSprite(tag: string): boolean {
  const itemType = (extractAttr(tag, "itemtype") ?? "").toLowerCase();
  return itemType.includes("emoji") || (extractAttr(tag, "src") ?? "").includes("/emoticons/");
}

/**
 * Splits out the parts of a message's HTML that Markdown can't express, so an edit can carry them
 * over: the quoted-reply block and the inline images/GIFs/stickers (not emoji sprites).
 */
export function extractEditPreservedHtml(html: string): { quoteHtml: string; imageTags: string[] } {
  const quotes = new RegExp(REPLY_BLOCKQUOTE_RE, "gi");
  const images = html.replace(quotes, "").match(/<img\b[^>]*>/gi) ?? [];
  return {
    quoteHtml: (html.match(quotes) ?? []).join(""),
    imageTags: images.filter((tag) => !isEmojiSprite(tag)),
  };
}

function parseImages(html: string): ImageInfo[] {
  const images: ImageInfo[] = [];
  const seen = new Set<string>();
  const re = /<img\b[^>]*>/gi;
  let match: RegExpExecArray | null;
  let idx = 0;

  while ((match = re.exec(html)) !== null) {
    const tag = match[0];
    const src = extractAttr(tag, "src");
    if (!src || !src.startsWith("https://")) continue;
    const itemType = (extractAttr(tag, "itemtype") ?? "").toLowerCase();
    // Skip inline Teams emoji sprites
    if (isEmojiSprite(tag)) continue;

    const itemId = extractAttr(tag, "itemid");
    const alt = extractAttr(tag, "alt");
    const kind: ImageInfo["kind"] =
      itemType.includes("gif") || src.includes("giphy") || src.includes("tenor")
        ? "gif"
        : itemType.includes("sticker")
          ? "sticker"
          : "inline";

    const imageId = itemId || `img-${++idx}`;
    if (seen.has(imageId)) continue;
    seen.add(imageId);

    images.push({
      image_id: imageId,
      kind,
      ...(alt && alt !== "image" ? { alt } : {}),
      url: src,
    });
  }

  return images;
}

function parseLinks(html: string): LinkInfo[] {
  const links: LinkInfo[] = [];
  const seen = new Set<string>();
  const re = /<a\b[^>]*href="([^"]+)"[^>]*>([\s\S]*?)<\/a>/gi;
  let match: RegExpExecArray | null;

  while ((match = re.exec(html)) !== null) {
    const url = unescapeHtml(match[1] ?? "").trim();
    if (!url.startsWith("http://") && !url.startsWith("https://")) continue;
    if (seen.has(url)) continue;
    seen.add(url);
    const title = htmlToReadableText(match[2] ?? "").trim();
    links.push({
      url,
      ...(title && title !== url ? { title } : {}),
    });
  }
  return links;
}

function parseReactions(props: Record<string, unknown>, myUserId?: string): ReactionInfo[] {
  const emotions = props.emotions as
    | Array<{ key?: string; users?: Array<{ mri?: string; time?: number }> }>
    | undefined;
  if (!Array.isArray(emotions)) return [];

  const reactions: ReactionInfo[] = [];
  for (const entry of emotions) {
    if (!entry.key || !Array.isArray(entry.users) || entry.users.length === 0) continue;
    const mine = Boolean(
      myUserId &&
        entry.users.some((u) => extractUserIdFromMri(u.mri)?.toLowerCase() === myUserId.toLowerCase()),
    );
    reactions.push({
      emoji: emojiForReactionKey(entry.key),
      key: entry.key,
      count: entry.users.length,
      mine,
    });
  }
  return reactions;
}

function parseMentions(props: Record<string, unknown>): MentionInfo[] {
  const raw = parseJsonProperty<
    Array<{ displayName?: string; mri?: string; mentionType?: string }>
  >(props.mentions);
  if (!Array.isArray(raw)) return [];
  const out: MentionInfo[] = [];
  for (const item of raw) {
    if (!item.displayName) continue;
    const userId = extractUserIdFromMri(item.mri);
    out.push({
      name: item.displayName,
      ...(userId ? { user_id: userId } : {}),
    });
  }
  return out;
}

function parseFiles(props: Record<string, unknown>): FileInfo[] {
  const raw = parseJsonProperty<
    Array<{
      title?: string;
      fileName?: string;
      fileType?: string;
      type?: string;
      objectUrl?: string;
      fileInfo?: { fileUrl?: string };
      size?: number;
    }>
  >(props.files);
  if (!Array.isArray(raw)) return [];
  const out: FileInfo[] = [];
  for (const item of raw) {
    const name = item.fileName || item.title;
    const link = item.objectUrl || item.fileInfo?.fileUrl;
    if (!name || !link) continue;
    out.push({
      name,
      ...(typeof item.size === "number" ? { size: item.size } : {}),
      ...(item.fileType || item.type ? { type: item.fileType || item.type } : {}),
      link,
    });
  }
  return out;
}

function parseCards(props: Record<string, unknown>): string[] {
  const raw = parseJsonProperty<Array<{ content?: unknown }>>(props.cards);
  if (!Array.isArray(raw)) return [];
  const texts: string[] = [];

  const collectText = (node: unknown, buf: string[]): void => {
    if (!node || typeof node !== "object") return;
    if (Array.isArray(node)) {
      for (const item of node) collectText(item, buf);
      return;
    }
    const obj = node as Record<string, unknown>;
    for (const key of ["title", "subtitle", "text", "value"]) {
      if (typeof obj[key] === "string" && obj[key].trim()) {
        buf.push(obj[key].trim());
      }
    }
    for (const key of ["body", "items", "columns", "facts", "actions"]) {
      if (obj[key]) collectText(obj[key], buf);
    }
  };

  for (const card of raw) {
    const content =
      typeof card.content === "string" ? parseJsonProperty(card.content) : card.content;
    const buf: string[] = [];
    collectText(content, buf);
    if (buf.length > 0) {
      texts.push(buf.join(" — "));
    }
  }
  return texts;
}

function parseForwarded(props: Record<string, unknown>): ForwardedInfo[] {
  const raw = parseJsonProperty<
    Array<{
      originalMessageId?: string;
      originalConversationId?: string;
      originalDisplayName?: string;
      originalSenderMri?: string;
      originalArrivalTime?: string;
      content?: string;
    }>
  >(props.forwardedMessages);
  if (!Array.isArray(raw)) return [];
  const out: ForwardedInfo[] = [];
  for (const fwd of raw) {
    if (!fwd.originalMessageId) continue;
    const senderId = extractUserIdFromMri(fwd.originalSenderMri);
    out.push({
      message_id: fwd.originalMessageId,
      ...(fwd.originalConversationId ? { conversation_id: fwd.originalConversationId } : {}),
      ...(fwd.originalDisplayName ? { sender: fwd.originalDisplayName } : {}),
      ...(senderId ? { sender_id: senderId } : {}),
      ...(fwd.originalArrivalTime ? { time: fwd.originalArrivalTime } : {}),
      text: htmlToReadableText(fwd.content ?? ""),
    });
  }
  return out;
}

export function parseChatsvcMessage(
  raw: RawChatsvcMessage,
  opts: { myUserId?: string; isChannel?: boolean } = {},
): MessageView {
  const props = (raw.properties ?? {}) as Record<string, unknown>;
  const messageId = raw.id !== undefined ? String(raw.id) : "";
  const rawContent = typeof raw.content === "string" ? raw.content : "";

  const { quote, strippedHtml } = parseQuote(rawContent);
  const text =
    raw.messagetype === "Text" ? rawContent.trim() : htmlToReadableText(strippedHtml);

  const images = parseImages(strippedHtml);
  const links = parseLinks(strippedHtml);
  const reactions = parseReactions(props, opts.myUserId);
  const mentions = parseMentions(props);
  const files = parseFiles(props);
  const cards = parseCards(props);
  const forwarded = parseForwarded(props);

  const senderId = extractUserIdFromMri(raw.from);
  const sender = raw.imdisplayname?.trim() || undefined;
  const time =
    raw.originalarrivaltime ||
    raw.composetime ||
    (Number.isFinite(Number(messageId)) && Number(messageId) > 1_000_000_000_000
      ? new Date(Number(messageId)).toISOString()
      : new Date(0).toISOString());

  let editedAt: string | undefined;
  if (props.edittime) {
    const ms = Number(props.edittime);
    if (Number.isFinite(ms) && ms > 0) {
      editedAt = new Date(ms).toISOString();
    }
  }

  const subject =
    typeof props.subject === "string" && props.subject.trim()
      ? props.subject.trim()
      : typeof props.title === "string" && props.title.trim()
        ? props.title.trim()
        : undefined;

  let replyTo: string | undefined;
  if (typeof raw.rootMessageId === "string" && raw.rootMessageId && raw.rootMessageId !== messageId) {
    replyTo = raw.rootMessageId;
  } else if (typeof raw.conversationLink === "string") {
    const m = raw.conversationLink.match(/;messageid=([^/?#]+)/i);
    if (m?.[1] && m[1] !== messageId) {
      replyTo = decodeURIComponent(m[1]);
    }
  }

  const threadRootId = opts.isChannel ? replyTo || messageId : undefined;

  const view: MessageView = {
    message_id: messageId,
    ...(sender ? { sender } : {}),
    ...(senderId ? { sender_id: senderId } : {}),
    time,
    ...(editedAt ? { edited_at: editedAt } : {}),
    text,
    ...(subject ? { subject } : {}),
    ...(replyTo ? { reply_to: replyTo } : {}),
    ...(threadRootId ? { thread_root_id: threadRootId } : {}),
    ...(images.length > 0 ? { images } : {}),
    ...(reactions.length > 0 ? { reactions } : {}),
    ...(mentions.length > 0 ? { mentions } : {}),
    ...(files.length > 0 ? { files } : {}),
    ...(quote ? { quote } : {}),
    ...(forwarded.length > 0 ? { forwarded } : {}),
    ...(cards.length > 0 ? { cards } : {}),
    ...(links.length > 0 ? { links } : {}),
  };

  return view;
}
