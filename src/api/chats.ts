import { randomBytes } from "node:crypto";
import { SCOPES } from "../auth/scopes";
import { AuthRequiredError, TeamsApiError, type TeamsSession } from "../auth/session";
import { AmsClient, validateImageUpload } from "./ams";
import { allReactionKeysForInput, reactionKeyForInput } from "./emotions";
import { GraphClient } from "./graph";
import {
  applyChatsvcMentions,
  escapeHtml,
  markdownToTeamsHtml,
  type OutgoingMention,
} from "./markdown";
import {
  extractEditPreservedHtml,
  extractUserIdFromMri,
  isDisplayableMessage,
  parseChatsvcMessage,
  parseJsonProperty,
  type MessageView,
  type RawChatsvcMessage,
} from "./message-parser";

const VIEW = "view=msnp24Equivalent";
const AMS_IMAGE_ITEMTYPE = "http://schema.skype.com/AMSImage";
const REPLY_ITEMTYPE = "http://schema.skype.com/Reply";
const PROXY_HOSTS = new Set(["teams.cloud.microsoft", "teams.microsoft.com"]);
const REGIONAL_HOST_SUFFIX = ".msg.teams.microsoft.com";

export type ChatKind = "oneOnOne" | "group" | "meeting" | "notes";

export interface ChatSummary {
  id: string;
  title: string;
  kind: ChatKind;
  last_message_at?: string;
  last_message_preview?: string;
  unread: boolean;
}

export interface ChannelSummary {
  id: string;
  team_id: string;
  team: string;
  channel: string;
  membership_type?: string;
}

export interface RecentMessageItem extends MessageView {
  conversation_id: string;
  conversation: string;
  kind: "chat" | "channel" | "meeting";
}

export interface RecentConversationFailure {
  conversation_id: string;
  conversation: string;
  kind: "chat" | "channel" | "meeting";
  error: string;
  status?: number;
}

export interface RecentTruncationInfo {
  conversation_list_capped?: boolean;
  chats_skipped?: number;
  channels_skipped?: number;
  message_pages_capped?: boolean;
}

export interface RecentMessagesResult {
  messages: RecentMessageItem[];
  next_cursor: string | null;
  truncated?: boolean;
  truncation?: RecentTruncationInfo;
  failed_conversations?: RecentConversationFailure[];
}

export interface ChatMemberInfo {
  user_id: string;
  display_name: string;
  email?: string;
}

export interface SendMessageOptions {
  conversationId: string;
  text: string;
  replyToMessageId?: string;
  subject?: string;
  mentions?: Array<{ userId: string; name: string }>;
  images?: Array<{ bytes: Uint8Array; filename: string }>;
  dryRun?: boolean;
}

export interface SendMessageResult {
  conversation_id: string;
  message_id?: string;
  dry_run?: boolean;
  html?: string;
  mentions: Array<{ user_id: string; name: string }>;
  not_mentioned?: string[];
  images_uploaded: number;
  images?: Array<{ filename: string; mime_type: string; bytes: number }>;
}

export interface EditMessageOptions {
  conversationId: string;
  messageId: string;
  text: string;
  threadRootId?: string;
  mentions?: Array<{ userId: string; name: string }>;
  dryRun?: boolean;
}

export interface EditMessageResult {
  conversation_id: string;
  message_id: string;
  dry_run?: boolean;
  html?: string;
  previous_text: string;
  mentions: Array<{ user_id: string; name: string }>;
  not_mentioned?: string[];
  images_kept: number;
}

interface RawConversation {
  id?: string;
  type?: string;
  threadProperties?: Record<string, unknown>;
  properties?: Record<string, unknown>;
  lastMessage?: RawChatsvcMessage;
  [key: string]: unknown;
}

export function encodeComponent(value: string): string {
  return encodeURIComponent(value);
}

export function newClientMessageId(): string {
  const buf = randomBytes(8);
  const first = buf.readUInt32BE(0);
  const second = buf.readUInt32BE(4);
  return `${first}${second}`.slice(0, 19);
}

function parseSafeChatsvcTail(link: string): { tail: string[]; query: string } | null {
  if (/[\s\\\x00-\x1f]/.test(link)) return null;
  let parsed: URL;
  try {
    parsed = new URL(link);
  } catch {
    return null;
  }
  if (parsed.protocol !== "https:" || parsed.port || parsed.username || parsed.password) {
    return null;
  }

  const rawPath = link.split("://")[1]?.split(/[?#]/)[0] ?? "";
  for (const seg of rawPath.split("/")) {
    let decodedOnce = seg;
    let decodedTwice = seg;
    try {
      decodedOnce = decodeURIComponent(seg);
      decodedTwice = decodeURIComponent(decodedOnce);
    } catch {
      return null;
    }
    for (const form of [seg, decodedOnce, decodedTwice]) {
      if (form === "." || form === ".." || form.includes("\\")) return null;
    }
  }

  const host = parsed.hostname.toLowerCase();
  const segments = parsed.pathname.split("/").filter(Boolean);
  let tail: string[] | null = null;

  if (PROXY_HOSTS.has(host)) {
    if (segments[0] === "api" && segments[1] === "chatsvc" && segments[2] && segments[3] === "v1") {
      tail = segments.slice(4);
    }
  } else if (host.length > REGIONAL_HOST_SUFFIX.length && host.endsWith(REGIONAL_HOST_SUFFIX)) {
    if (segments[0] === "v1") {
      tail = segments.slice(1);
    }
  }
  if (!tail) return null;

  let query = parsed.search.replace(/^\?/, "");
  const hasView = query
    .split("&")
    .some((pair) => pair.split("=")[0]?.toLowerCase() === "view");
  if (!hasView) {
    query = query ? `${query}&${VIEW}` : VIEW;
  }
  return { tail, query };
}

/**
 * Safely rewrites a chatsvc conversations-list `backwardLink` onto the canonical proxy base URL.
 */
export function safeConversationsPageUrl(
  conversationsBaseUrl: string,
  link: string,
): string | null {
  const parsed = parseSafeChatsvcTail(link);
  if (!parsed) return null;
  const { tail, query } = parsed;
  if (
    tail.length !== 3 ||
    tail[0] !== "users" ||
    tail[1]!.toLowerCase() !== "me" ||
    tail[2] !== "conversations"
  ) {
    return null;
  }
  return `${conversationsBaseUrl}?${query}`;
}

/**
 * Safely rewrites a chatsvc `backwardLink` onto the canonical proxy base URL,
 * preventing token exfiltration or path traversal.
 */
export function safeOlderPageUrl(
  conversationsBaseUrl: string,
  conversationId: string,
  link: string,
): string | null {
  const parsed = parseSafeChatsvcTail(link);
  if (!parsed) return null;
  const { tail, query } = parsed;
  if (tail.length !== 5) return null;
  if (
    tail[0] !== "users" ||
    tail[1]!.toLowerCase() !== "me" ||
    tail[2] !== "conversations" ||
    tail[4] !== "messages"
  ) {
    return null;
  }
  let named: string;
  try {
    named = decodeURIComponent(tail[3]!);
  } catch {
    return null;
  }
  if (named !== conversationId) return null;

  return `${conversationsBaseUrl}/${encodeComponent(conversationId)}/messages?${query}`;
}

function dedupeNewestVersions(messages: RawChatsvcMessage[]): RawChatsvcMessage[] {
  const kept: RawChatsvcMessage[] = [];
  const positions = new Map<string, number>();
  const changeMs = (m: RawChatsvcMessage): number => {
    const v = Number(m.version ?? m.id ?? 0);
    return Number.isFinite(v) ? v : 0;
  };
  for (const m of messages) {
    const id = m.id !== undefined ? String(m.id) : "";
    if (!id) {
      kept.push(m);
      continue;
    }
    const existing = positions.get(id);
    if (existing !== undefined) {
      if (changeMs(m) > changeMs(kept[existing]!)) {
        kept[existing] = m;
      }
    } else {
      positions.set(id, kept.length);
      kept.push(m);
    }
  }
  return kept;
}

function parseConsumptionHorizonMs(props?: Record<string, unknown>): number | null {
  const raw = props?.consumptionhorizon;
  if (typeof raw !== "string" || !raw) return null;
  // Format: "<lastReadMs>;<timestampMs>;<clientMessageId>"
  const first = raw.split(";")[0];
  const ms = Number(first);
  return Number.isFinite(ms) && ms > 0 ? ms : null;
}

function classifyChat(conv: RawConversation): ChatKind | null {
  const id = conv.id ?? "";
  if (!id) return null;
  if (id === "48:notes") return "notes";
  // Skip system pseudo-threads (48:notifications, 48:calllogs, 48:annotations, etc.)
  if (id.startsWith("48:")) return null;
  // Skip channel threads (they end in @thread.tacv2 or @thread.skype with threadType space/topic)
  const tp = conv.threadProperties ?? {};
  const threadType = String(tp.threadType ?? "").toLowerCase();
  if (threadType === "space" || threadType === "topic" || id.endsWith("@thread.tacv2")) {
    return null;
  }
  if (threadType === "meeting" || id.startsWith("19:meeting_")) return "meeting";
  if (id.endsWith("@unq.gbl.spaces") || threadType === "chat") {
    const isOneOnOne =
      id.endsWith("@unq.gbl.spaces") ||
      String(tp.productThreadType ?? "").toLowerCase() === "oneonone" ||
      String(tp.isOneOnOne ?? "").toLowerCase() === "true";
    return isOneOnOne ? "oneOnOne" : "group";
  }
  if (id.startsWith("19:")) return "group";
  return null;
}

function isChannelId(conversationId: string): boolean {
  return conversationId.endsWith("@thread.tacv2") || conversationId.endsWith("@thread.skype");
}

function compareStrings(a: string, b: string): number {
  if (a < b) return -1;
  if (a > b) return 1;
  return 0;
}

function compareRecentKey(
  a: { timeMs: number; messageId: string; conversationId: string },
  b: { timeMs: number; messageId: string; conversationId: string },
): number {
  if (a.timeMs !== b.timeMs) return a.timeMs - b.timeMs;
  const msgCmp = compareStrings(a.messageId, b.messageId);
  if (msgCmp !== 0) return msgCmp;
  return compareStrings(a.conversationId, b.conversationId);
}

function summarizeAllFailuresError(
  label: string,
  count: number,
  errors: unknown[],
): Error {
  if (errors.length === 1 && errors[0] instanceof Error) {
    return errors[0];
  }
  const first = errors[0];
  const firstMsg = first instanceof Error ? first.message : String(first);
  const apiErrors = errors.filter((e): e is TeamsApiError => e instanceof TeamsApiError);
  const msg = `Failed to retrieve ${label} from all ${count} targets (first error: ${firstMsg})`;
  if (
    apiErrors.length === errors.length &&
    apiErrors.length > 0 &&
    apiErrors.every((e) => e.status === apiErrors[0]!.status)
  ) {
    return new TeamsApiError(apiErrors[0]!.status, apiErrors[0]!.url, apiErrors[0]!.body, msg);
  }
  return new Error(msg);
}

export class ChatsClient {
  private readonly graph: GraphClient;
  private readonly ams: AmsClient;

  constructor(private readonly session: TeamsSession) {
    this.graph = new GraphClient(session);
    this.ams = new AmsClient(session);
  }

  private async conversationsBaseUrl(): Promise<string> {
    const region = await this.session.getRegion();
    return `https://teams.cloud.microsoft/api/chatsvc/${region}/v1/users/ME/conversations`;
  }

  private async ensureMyIdentity(): Promise<{ userId?: string; displayName: string }> {
    const cached = this.session.store.getAccount();
    if (cached.userId && cached.displayName) {
      return { userId: cached.userId, displayName: cached.displayName };
    }
    try {
      const me = await this.graph.me();
      return {
        userId: me.id,
        displayName: me.displayName || me.mail || "Me",
      };
    } catch {
      return { userId: cached.userId, displayName: cached.displayName || "Me" };
    }
  }

  async listChats(opts: { limit?: number; unreadOnly?: boolean } = {}): Promise<ChatSummary[]> {
    const { chats } = await this.listConversationsInternal(opts);
    return chats;
  }

  private async listConversationsInternal(
    opts: { limit?: number; unreadOnly?: boolean } = {},
  ): Promise<{
    chats: ChatSummary[];
    channelActivityMs: Map<string, number>;
    channelUnread: Map<string, boolean>;
    truncated: boolean;
    /**
     * When truncated: the newest last-activity time (ms) among conversations left out,
     * counting unfetched pages by the oldest activity on the last page fetched (the list
     * comes newest activity first). Infinity when it can't be bounded; null when not truncated.
     */
    newestSkippedActivityMs: number | null;
  }> {
    const limit = Math.max(1, Math.min(opts.limit ?? 50, 200));
    const baseUrl = await this.conversationsBaseUrl();
    const myAccount = this.session.store.getAccount();
    const myUserId = myAccount.userId;

    const chats: ChatSummary[] = [];
    const channelActivityMs = new Map<string, number>();
    const channelUnread = new Map<string, boolean>();
    let url: string | null = `${baseUrl}?${VIEW}&pageSize=${Math.min(Math.max(limit * 2, 50), 200)}`;
    let pages = 0;
    const maxPages = 5;
    let truncated = false;
    let newestSkippedActivityMs = Number.NEGATIVE_INFINITY;

    while (url && chats.length < limit && pages < maxPages) {
      pages++;
      const currentUrl: string = url;
      const res = await this.session.request<{
        conversations?: RawConversation[];
        _metadata?: { backwardLink?: string };
      }>(currentUrl, SCOPES.ic3);

      const list = res.body?.conversations ?? [];
      let pageOldestMs = Number.POSITIVE_INFINITY;
      for (const conv of list) {
        const id = conv.id ?? "";
        const props = (conv.properties ?? {}) as Record<string, unknown>;
        const lastMsg = conv.lastMessage;
        const lastMsgTime =
          lastMsg?.originalarrivaltime ||
          lastMsg?.composetime ||
          (typeof props.lastimreceivedtime === "string" ? props.lastimreceivedtime : undefined);
        const lastMsgMs = lastMsgTime ? Date.parse(lastMsgTime) : 0;
        if (Number.isFinite(lastMsgMs) && lastMsgMs > 0 && lastMsgMs < pageOldestMs) {
          pageOldestMs = lastMsgMs;
        }

        const readHorizonMs = parseConsumptionHorizonMs(props);
        const lastSenderId = extractUserIdFromMri(lastMsg?.from);
        const isFromMe = Boolean(
          myUserId && lastSenderId && lastSenderId.toLowerCase() === myUserId.toLowerCase(),
        );
        const unread = Boolean(
          lastMsgMs > 0 &&
            !isFromMe &&
            (readHorizonMs === null || lastMsgMs > readHorizonMs),
        );

        if (id && isChannelId(id) && Number.isFinite(lastMsgMs) && lastMsgMs > 0) {
          const prev = channelActivityMs.get(id) ?? 0;
          if (lastMsgMs > prev) {
            channelActivityMs.set(id, lastMsgMs);
            channelUnread.set(id, unread);
          } else if (lastMsgMs === prev && unread) {
            channelUnread.set(id, true);
          }
        }

        const kind = classifyChat(conv);
        if (!kind) continue;

        const tp = (conv.threadProperties ?? {}) as Record<string, unknown>;
        if (props.isemptyconversation === "True" || props.isHidden === "true") continue;

        if (opts.unreadOnly && !unread) continue;

        if (chats.length >= limit) {
          truncated = true;
          const skippedMs = Number.isFinite(lastMsgMs) && lastMsgMs > 0 ? lastMsgMs : Number.POSITIVE_INFINITY;
          newestSkippedActivityMs = Math.max(newestSkippedActivityMs, skippedMs);
          continue;
        }

        const topic =
          (typeof tp.topic === "string" && tp.topic.trim()) ||
          (typeof props.topic === "string" && props.topic.trim()) ||
          "";

        let title = topic;
        if (!title) {
          if (kind === "notes") {
            title = "Notes (You)";
          } else if (kind === "oneOnOne") {
            const partner = !isFromMe && lastMsg?.imdisplayname ? lastMsg.imdisplayname : "";
            title = partner || id;
          } else {
            title = lastMsg?.imdisplayname ? `${lastMsg.imdisplayname} (group)` : id;
          }
        }

        const preview = lastMsg ? parseChatsvcMessage(lastMsg, { myUserId }).text.slice(0, 120) : undefined;

        chats.push({
          id,
          title,
          kind,
          ...(lastMsgTime ? { last_message_at: lastMsgTime } : {}),
          ...(preview ? { last_message_preview: preview } : {}),
          unread,
        });
      }

      const next = res.body?._metadata?.backwardLink;
      const safeNext = next ? safeConversationsPageUrl(baseUrl, next) : null;
      const hasNextPage = Boolean(safeNext && safeNext !== currentUrl && list.length > 0);
      if (hasNextPage && (chats.length >= limit || pages >= maxPages)) {
        truncated = true;
        newestSkippedActivityMs = Math.max(newestSkippedActivityMs, pageOldestMs);
      }
      url = hasNextPage ? safeNext : null;
    }

    // Best-effort resolve missing 1:1 titles via CSA chat aggregator (bounded to top 15 unnamed chats)
    const unnamed = chats.filter((c) => c.title === c.id && c.kind !== "notes").slice(0, 15);
    if (unnamed.length > 0) {
      const region = await this.session.getRegion();
      await Promise.all(
        unnamed.map(async (chat) => {
          try {
            const detail = await this.getChatAggregatorInfo(region, chat.id);
            const members = detail.members.filter(
              (m) => !myUserId || m.user_id.toLowerCase() !== myUserId.toLowerCase(),
            );
            if (detail.title) {
              chat.title = detail.title;
            } else if (members.length > 0) {
              chat.title = members.map((m) => m.display_name).filter(Boolean).join(", ");
            }
          } catch {
            // keep fallback id
          }
        }),
      );
    }

    chats.sort((a, b) => {
      const ta = a.last_message_at ? Date.parse(a.last_message_at) : 0;
      const tb = b.last_message_at ? Date.parse(b.last_message_at) : 0;
      return tb - ta;
    });

    return {
      chats: chats.slice(0, limit),
      channelActivityMs,
      channelUnread,
      truncated,
      newestSkippedActivityMs: truncated ? newestSkippedActivityMs : null,
    };
  }

  async getChatAggregatorInfo(
    region: string,
    chatId: string,
  ): Promise<{ title?: string; members: ChatMemberInfo[] }> {
    const url = `https://teams.cloud.microsoft/api/csa/${region}/api/v1/teams/users/me/chats/${encodeComponent(chatId)}`;
    const res = await this.session.request<{
      title?: string;
      members?: Array<{
        objectId?: string;
        mri?: string;
        displayName?: string;
        email?: string;
        userPrincipalName?: string;
      }>;
    }>(url, SCOPES.csa);

    const members: ChatMemberInfo[] = [];
    for (const m of res.body?.members ?? []) {
      const userId = m.objectId || extractUserIdFromMri(m.mri);
      const displayName = m.displayName?.trim() || m.email || m.userPrincipalName || "";
      if (userId && displayName) {
        members.push({
          user_id: userId,
          display_name: displayName,
          email: m.email || m.userPrincipalName,
        });
      }
    }
    return {
      title: res.body?.title?.trim() || undefined,
      members,
    };
  }

  private async listChannelsInternal(opts: { teamFilter?: string } = {}): Promise<{
    channels: ChannelSummary[];
    failedTeams: RecentConversationFailure[];
  }> {
    const teams = await this.graph.joinedTeams();
    const filter = opts.teamFilter?.trim().toLowerCase();
    const matchingTeams = filter
      ? teams.filter(
          (t) =>
            t.id.toLowerCase() === filter || t.displayName.toLowerCase().includes(filter),
        )
      : teams;

    const channels: ChannelSummary[] = [];
    const failedTeams: RecentConversationFailure[] = [];
    const rawErrors: unknown[] = [];
    const concurrency = 5;

    for (let i = 0; i < matchingTeams.length; i += concurrency) {
      const slice = matchingTeams.slice(i, i + concurrency);
      const batch = await Promise.all(
        slice.map(async (team) => {
          try {
            const teamChannels = await this.graph.teamChannels(team.id);
            return teamChannels.map<ChannelSummary>((ch) => ({
              id: ch.id,
              team_id: team.id,
              team: team.displayName,
              channel: ch.displayName,
              ...(ch.membershipType ? { membership_type: ch.membershipType } : {}),
            }));
          } catch (err) {
            if (err instanceof AuthRequiredError) {
              throw err;
            }
            rawErrors.push(err);
            failedTeams.push({
              conversation_id: team.id,
              conversation: team.displayName,
              kind: "channel",
              error: err instanceof Error ? err.message : String(err),
              ...(err instanceof TeamsApiError ? { status: err.status } : {}),
            });
            return [];
          }
        }),
      );
      for (const list of batch) channels.push(...list);
    }

    if (matchingTeams.length > 0 && failedTeams.length === matchingTeams.length) {
      throw summarizeAllFailuresError("channels", matchingTeams.length, rawErrors);
    }

    return { channels, failedTeams };
  }

  async listChannels(opts: { teamFilter?: string } = {}): Promise<ChannelSummary[]> {
    const { channels } = await this.listChannelsInternal(opts);
    return channels;
  }

  async readMessages(opts: {
    conversationId: string;
    limit?: number;
    beforeMessageId?: string;
    threadRootId?: string;
    sinceMs?: number;
    beforeTimeMs?: number;
    beforeCursorMessageId?: string;
    beforeCursorConversationId?: string;
  }): Promise<{ conversation_id: string; messages: MessageView[]; truncated?: boolean }> {
    return this.readMessagesInternal(opts, 200);
  }

  private async readMessagesInternal(
    opts: {
      conversationId: string;
      limit?: number;
      beforeMessageId?: string;
      threadRootId?: string;
      sinceMs?: number;
      beforeTimeMs?: number;
      beforeCursorMessageId?: string;
      beforeCursorConversationId?: string;
    },
    maxLimit: number,
  ): Promise<{ conversation_id: string; messages: MessageView[]; truncated?: boolean }> {
    const limit = Math.max(1, Math.min(opts.limit ?? 30, maxLimit));
    const baseUrl = await this.conversationsBaseUrl();
    const myUserId = this.session.store.getAccount().userId;
    const isChannel = isChannelId(opts.conversationId);

    const targetConversation = opts.threadRootId
      ? `${opts.conversationId};messageid=${opts.threadRootId}`
      : opts.conversationId;

    const pageSize = Math.min(Math.max(limit * 2, 50), 200);
    let url: string | null =
      `${baseUrl}/${encodeComponent(targetConversation)}/messages?${VIEW}&pageSize=${pageSize}&startTime=1`;

    const collected: RawChatsvcMessage[] = [];
    const seenIds = new Set<string>();
    let beforeCutoffMs: number | null = null;
    if (opts.beforeMessageId !== undefined) {
      const trimmed = opts.beforeMessageId.trim();
      if (!/^\d+$/.test(trimmed)) {
        throw new Error(
          `Invalid --before message ID "${opts.beforeMessageId}". Expected a numeric Teams message ID.`,
        );
      }
      const parsedBefore = Number(trimmed);
      if (!Number.isSafeInteger(parsedBefore) || parsedBefore <= 0) {
        throw new Error(
          `Invalid --before message ID "${opts.beforeMessageId}". Expected a positive numeric Teams message ID.`,
        );
      }
      beforeCutoffMs = parsedBefore;
    }

    let pages = 0;
    const maxPages = opts.beforeMessageId || opts.beforeTimeMs !== undefined ? 15 : 5;
    let truncated = false;

    while (url && pages < maxPages) {
      pages++;
      const res = await this.session.request<{
        messages?: RawChatsvcMessage[];
        _metadata?: { backwardLink?: string };
      }>(url, SCOPES.ic3);

      const pageMsgs = dedupeNewestVersions(res.body?.messages ?? []);
      let oldestPageMs = Number.POSITIVE_INFINITY;

      for (const m of pageMsgs) {
        const id = m.id !== undefined ? String(m.id) : "";
        if (!id || seenIds.has(id)) continue;
        seenIds.add(id);

        const rawTimeStr = m.originalarrivaltime || m.composetime;
        const msgMs = rawTimeStr ? Date.parse(rawTimeStr) : Number(id);
        if (Number.isFinite(msgMs) && msgMs > 0) {
          oldestPageMs = Math.min(oldestPageMs, msgMs);
        }

        if (opts.beforeMessageId && id === opts.beforeMessageId) {
          if (Number.isFinite(msgMs) && msgMs > 0) beforeCutoffMs = msgMs;
          continue;
        }
        if (!isDisplayableMessage(m)) continue;

        if (opts.beforeMessageId && beforeCutoffMs !== null) {
          const msgTs = Number.isFinite(msgMs) && msgMs > 0 ? msgMs : Number(id);
          if (Number.isFinite(msgTs)) {
            if (msgTs > beforeCutoffMs) continue;
            if (msgTs === beforeCutoffMs && compareStrings(id, opts.beforeMessageId) >= 0) {
              continue;
            }
          }
        }
        if (opts.sinceMs !== undefined && Number.isFinite(msgMs) && msgMs < opts.sinceMs) {
          continue;
        }
        if (opts.beforeTimeMs !== undefined && Number.isFinite(msgMs)) {
          if (
            opts.beforeCursorMessageId !== undefined &&
            opts.beforeCursorConversationId !== undefined
          ) {
            if (
              compareRecentKey(
                { timeMs: msgMs, messageId: id, conversationId: opts.conversationId },
                {
                  timeMs: opts.beforeTimeMs,
                  messageId: opts.beforeCursorMessageId,
                  conversationId: opts.beforeCursorConversationId,
                },
              ) >= 0
            ) {
              continue;
            }
          } else {
            if (msgMs > opts.beforeTimeMs) continue;
            if (
              msgMs === opts.beforeTimeMs &&
              opts.beforeCursorMessageId &&
              compareStrings(id, opts.beforeCursorMessageId) >= 0
            ) {
              continue;
            }
          }
        }
        collected.push(m);
      }

      if (collected.length >= limit && (!opts.beforeMessageId || beforeCutoffMs !== null)) {
        break;
      }
      if (opts.sinceMs !== undefined && oldestPageMs < opts.sinceMs) {
        break;
      }

      const backward = res.body?._metadata?.backwardLink;
      if (!backward) break;
      const next = safeOlderPageUrl(baseUrl, targetConversation, backward);
      if (!next || next === url) break;
      if (pages >= maxPages) {
        truncated = true;
        break;
      }
      url = next;
    }

    // Parse and return oldest-first (deterministic tie-break on message_id)
    const parsed = collected
      .map((m) => parseChatsvcMessage(m, { myUserId, isChannel }))
      .sort((a, b) => {
        const diff = Date.parse(a.time) - Date.parse(b.time);
        if (diff !== 0) return diff;
        return compareStrings(a.message_id, b.message_id);
      });

    const trimmed = parsed.slice(Math.max(0, parsed.length - limit));
    return {
      conversation_id: opts.conversationId,
      messages: trimmed,
      ...(truncated ? { truncated: true } : {}),
    };
  }

  async recentMessages(opts: {
    since?: Date;
    limit?: number;
    unreadOnly?: boolean;
    kinds?: Array<"chat" | "channel" | "meeting">;
    cursor?: string;
    maxChatCandidates?: number;
    maxChannelCandidates?: number;
  } = {}): Promise<RecentMessagesResult> {
    const limit = Math.max(1, Math.min(opts.limit ?? 50, 200));
    const cursorData = opts.cursor ? decodeRecentCursor(opts.cursor) : null;
    const since = cursorData
      ? new Date(cursorData.sinceMs)
      : opts.since ?? new Date(Date.now() - 24 * 60 * 60 * 1000);
    const wanted = new Set(opts.kinds ?? ["chat", "channel", "meeting"]);

    interface Candidate {
      id: string;
      title: string;
      kind: "chat" | "channel" | "meeting";
      isChannel: boolean;
    }

    const maxChatCandidates = Math.max(1, opts.maxChatCandidates ?? 25);
    const maxChannelCandidates = Math.max(1, opts.maxChannelCandidates ?? 25);

    const chatCandidates: Candidate[] = [];
    const channelCandidates: Candidate[] = [];
    let channelActivityMs = new Map<string, number>();
    let channelUnread = new Map<string, boolean>();
    let conversationListCapped = false;
    let chatsSkipped = 0;
    let channelsSkipped = 0;
    const failedConversations: RecentConversationFailure[] = [];
    const rawCandidateErrors: unknown[] = [];

    if (wanted.has("chat") || wanted.has("meeting") || wanted.has("channel")) {
      const {
        chats,
        channelActivityMs: activity,
        channelUnread: unreadMap,
        truncated: listTruncated,
        newestSkippedActivityMs,
      } = await this.listConversationsInternal({
        limit: 80,
        unreadOnly: opts.unreadOnly,
      });
      channelActivityMs = activity;
      channelUnread = unreadMap;
      // Only a cap that left out a conversation active inside the window loses messages.
      // Channels beyond the cap are still scanned below (unknown activity counts as a candidate).
      conversationListCapped =
        listTruncated && (newestSkippedActivityMs === null || newestSkippedActivityMs >= since.getTime());

      if (wanted.has("chat") || wanted.has("meeting")) {
        for (const chat of chats) {
          const k: "chat" | "meeting" = chat.kind === "meeting" ? "meeting" : "chat";
          if (!wanted.has(k)) continue;
          if (chat.last_message_at && Date.parse(chat.last_message_at) < since.getTime()) {
            continue;
          }
          if (chatCandidates.length >= maxChatCandidates) {
            chatsSkipped++;
            continue;
          }
          chatCandidates.push({ id: chat.id, title: chat.title, kind: k, isChannel: false });
        }
      }
    }

    if (wanted.has("channel")) {
      const { channels, failedTeams } = await this.listChannelsInternal();
      failedConversations.push(...failedTeams);

      const sortedChannels = [...channels]
        .filter((ch) => {
          const lastMs = channelActivityMs.get(ch.id);
          if (opts.unreadOnly) {
            if (channelUnread.get(ch.id) !== true) return false;
            return lastMs !== undefined && lastMs >= since.getTime();
          }
          return lastMs === undefined || lastMs >= since.getTime();
        })
        .sort((a, b) => (channelActivityMs.get(b.id) ?? 0) - (channelActivityMs.get(a.id) ?? 0));

      if (sortedChannels.length > maxChannelCandidates) {
        channelsSkipped = sortedChannels.length - maxChannelCandidates;
      }

      for (const ch of sortedChannels.slice(0, maxChannelCandidates)) {
        channelCandidates.push({
          id: ch.id,
          title: `${ch.team} / ${ch.channel}`,
          kind: "channel",
          isChannel: true,
        });
      }
    }

    // Separate budgets ensure active chats never starve channels.
    const candidates = [...chatCandidates, ...channelCandidates];
    // Allow internal +1 lookahead even when limit is 200 so pagination can detect a 201st message.
    const perConversationLimit = limit + 1;
    const allItems: RecentMessageItem[] = [];
    let messagePagesCapped = false;
    const concurrency = 5;

    for (let i = 0; i < candidates.length; i += concurrency) {
      const slice = candidates.slice(i, i + concurrency);
      const batch = await Promise.all(
        slice.map(async (c) => {
          try {
            const { messages, truncated: convTruncated } = await this.readMessagesInternal(
              {
                conversationId: c.id,
                limit: perConversationLimit,
                sinceMs: since.getTime(),
                beforeTimeMs: cursorData?.timeMs,
                beforeCursorMessageId: cursorData?.messageId,
                beforeCursorConversationId: cursorData?.conversationId,
              },
              perConversationLimit,
            );
            if (convTruncated) messagePagesCapped = true;
            return messages
              .filter((m) => {
                const ms = Date.parse(m.time);
                if (ms < since.getTime()) return false;
                if (cursorData) {
                  if (
                    compareRecentKey(
                      { timeMs: ms, messageId: m.message_id, conversationId: c.id },
                      cursorData,
                    ) >= 0
                  ) {
                    return false;
                  }
                }
                return true;
              })
              .map<RecentMessageItem>((m) => ({
                conversation_id: c.id,
                conversation: c.title,
                kind: c.kind,
                ...m,
              }));
          } catch (err) {
            if (err instanceof AuthRequiredError) {
              throw err;
            }
            rawCandidateErrors.push(err);
            failedConversations.push({
              conversation_id: c.id,
              conversation: c.title,
              kind: c.kind,
              error: err instanceof Error ? err.message : String(err),
              ...(err instanceof TeamsApiError ? { status: err.status } : {}),
            });
            return [];
          }
        }),
      );
      for (const list of batch) allItems.push(...list);
    }

    if (candidates.length > 0 && rawCandidateErrors.length === candidates.length) {
      throw summarizeAllFailuresError("messages", candidates.length, rawCandidateErrors);
    }

    // Newest first with deterministic tie-breaking: time -> message_id -> conversation_id
    allItems.sort((a, b) =>
      compareRecentKey(
        { timeMs: Date.parse(b.time), messageId: b.message_id, conversationId: b.conversation_id },
        { timeMs: Date.parse(a.time), messageId: a.message_id, conversationId: a.conversation_id },
      ),
    );

    const hasMore = allItems.length > limit;
    const page = allItems.slice(0, limit);
    const last = page[page.length - 1];
    const nextCursor =
      hasMore && last
        ? encodeRecentCursor({
            timeMs: Date.parse(last.time),
            messageId: last.message_id,
            conversationId: last.conversation_id,
            sinceMs: since.getTime(),
          })
        : null;

    const truncation: RecentTruncationInfo = {};
    if (conversationListCapped) truncation.conversation_list_capped = true;
    if (chatsSkipped > 0) truncation.chats_skipped = chatsSkipped;
    if (channelsSkipped > 0) truncation.channels_skipped = channelsSkipped;
    if (messagePagesCapped) truncation.message_pages_capped = true;
    const truncated = Object.keys(truncation).length > 0;

    return {
      messages: page,
      next_cursor: nextCursor,
      ...(truncated ? { truncated: true, truncation } : {}),
      ...(failedConversations.length > 0 ? { failed_conversations: failedConversations } : {}),
    };
  }

  /**
   * Explicit mentions, plus an automatic one for each chat member (or `extraCandidates` entry)
   * whose `@Display Name` appears in the text.
   */
  private async resolveMentions(
    conversationId: string,
    text: string,
    explicitMentions: Array<{ userId: string; name: string }> = [],
    extraCandidates: ChatMemberInfo[] = [],
  ): Promise<OutgoingMention[]> {
    const resolvedMentions: OutgoingMention[] = explicitMentions.map((m, idx) => ({
      id: idx,
      userId: m.userId,
      name: m.name,
    }));

    // Auto-detect @DisplayName against chat members if `@` appears in text
    if (text.includes("@")) {
      let members: ChatMemberInfo[] = [];
      try {
        const region = await this.session.getRegion();
        const info = await this.getChatAggregatorInfo(region, conversationId);
        members = info.members;
      } catch {
        // Fallback: no member auto-lookup
      }

      const explicitNames = new Set(resolvedMentions.map((m) => m.name.toLowerCase()));
      for (const member of [...extraCandidates, ...members]) {
        if (!member.display_name) continue;
        if (explicitNames.has(member.display_name.toLowerCase())) continue;
        // Teams display names sometimes carry doubled spaces ("Jane  Doe"); match any run of
        // whitespace so "@Jane Doe" as typed still resolves.
        const escaped = member.display_name
          .trim()
          .split(/\s+/)
          .map((part) => part.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"))
          .join("\\s+");
        const re = new RegExp(`(^|[\\s([{"'<,:;])@(${escaped})(?![\\w])`, "i");
        const match = text.match(re);
        if (match?.[2]) {
          resolvedMentions.push({
            id: resolvedMentions.length,
            userId: member.user_id,
            name: match[2],
          });
          explicitNames.add(member.display_name.toLowerCase());
        }
      }
    }
    return resolvedMentions;
  }

  async sendMessage(opts: SendMessageOptions): Promise<SendMessageResult> {
    const text = opts.text.trim();
    if (!text) {
      throw new Error("Message text cannot be empty");
    }
    const isChannel = isChannelId(opts.conversationId);
    if (opts.subject && (!isChannel || opts.replyToMessageId)) {
      throw new Error("--subject is only valid for a new top-level channel post");
    }

    const imageList = opts.images ?? [];
    if (imageList.length > 4) {
      throw new Error("At most 4 images can be attached per message");
    }
    const validatedImages = imageList.map((img) => validateImageUpload(img.bytes, img.filename));

    const baseUrl = await this.conversationsBaseUrl();
    const me = await this.ensureMyIdentity();

    const resolvedMentions = await this.resolveMentions(opts.conversationId, text, opts.mentions);

    let html = markdownToTeamsHtml(text);
    const {
      html: mentionedHtml,
      propertiesMentions,
      matched: appliedMentions,
      notMentioned,
    } = applyChatsvcMentions(html, resolvedMentions);
    html = mentionedHtml;

    // Optional chat quote-reply when replying inside a non-channel chat
    let quoteHtml = "";
    const quotedMsgs: unknown[] = [];
    let targetConversation = opts.conversationId;

    if (opts.replyToMessageId) {
      if (isChannel) {
        targetConversation = `${opts.conversationId};messageid=${opts.replyToMessageId}`;
      } else {
        let raw: RawChatsvcMessage;
        try {
          const msgUrl = `${baseUrl}/${encodeComponent(opts.conversationId)}/messages/${encodeComponent(opts.replyToMessageId)}?${VIEW}`;
          const msgRes = await this.session.request<RawChatsvcMessage>(msgUrl, SCOPES.ic3);
          raw = msgRes.body;
        } catch (err) {
          if (err instanceof AuthRequiredError) {
            throw err;
          }
          const detail = err instanceof Error ? err.message : String(err);
          const msg = `Failed to load message ${opts.replyToMessageId} for --reply-to (${detail}). Refusing to send as a standalone message.`;
          if (err instanceof TeamsApiError) {
            throw new TeamsApiError(err.status, err.url, err.body, msg);
          }
          throw new Error(msg);
        }

        if (!raw || typeof raw !== "object" || raw.properties?.deletetime) {
          throw new Error(
            `Cannot quote-reply to message ${opts.replyToMessageId}: original message is missing or deleted. Refusing to send as a standalone message.`,
          );
        }

        const parsed = parseChatsvcMessage(raw);
        const senderMri = raw.from?.includes("/")
          ? raw.from.slice(raw.from.lastIndexOf("/") + 1)
          : raw.from || (parsed.sender_id ? `8:orgid:${parsed.sender_id}` : "");
        if (!senderMri || !parsed.sender) {
          throw new Error(
            `Cannot quote-reply to message ${opts.replyToMessageId}: original message is missing sender metadata. Refusing to send as a standalone message.`,
          );
        }

        const timeMs = Date.parse(parsed.time) || Date.now();
        quoteHtml =
          `<blockquote itemscope="" itemtype="${REPLY_ITEMTYPE}" itemid="${escapeHtml(opts.replyToMessageId)}">` +
          `<strong itemprop="mri" itemid="${escapeHtml(senderMri)}">${escapeHtml(parsed.sender)}</strong>` +
          `<span itemprop="time" itemid="${timeMs}"></span>` +
          `<p itemprop="preview">${escapeHtml(parsed.text.slice(0, 200))}</p>` +
          `</blockquote>`;
        quotedMsgs.push({
          messageId: opts.replyToMessageId,
          sender: senderMri,
          time: timeMs,
        });
      }
    }

    // Upload inline images via AMS (or include placeholders in dry-run preview)
    const amsRefs: string[] = [];
    if (opts.dryRun) {
      for (const img of validatedImages) {
        html += `<p><img itemtype="${AMS_IMAGE_ITEMTYPE}" itemscope="" src="dry-run://${encodeComponent(img.filename)}" alt="${escapeHtml(img.filename)}"></p>`;
      }
    } else if (imageList.length > 0) {
      for (const img of imageList) {
        const uploaded = await this.ams.uploadImage(targetConversation, img.bytes, img.filename);
        amsRefs.push(uploaded.objectId);
        html += `<p><img itemtype="${AMS_IMAGE_ITEMTYPE}" itemscope="" src="${uploaded.url}" itemid="${uploaded.objectId}" alt="image"></p>`;
      }
    }

    const fullContent = `${quoteHtml}${html}`;
    const properties: Record<string, unknown> = {
      importance: "",
      links: "[]",
      mentions: propertiesMentions,
      onbehalfof: null,
      files: "[]",
      qtdMsgs: JSON.stringify(quotedMsgs),
      formatVariant: "TEAMS",
    };
    if (opts.subject) {
      properties.subject = opts.subject.trim();
    }

    const imageMeta =
      validatedImages.length > 0
        ? validatedImages.map((img) => ({
            filename: img.filename,
            mime_type: img.mimeType,
            bytes: img.bytes,
          }))
        : undefined;

    if (opts.dryRun) {
      return {
        conversation_id: targetConversation,
        dry_run: true,
        html: fullContent,
        mentions: appliedMentions.map((m) => ({ user_id: m.userId, name: m.name })),
        ...(notMentioned.length > 0 ? { not_mentioned: notMentioned } : {}),
        images_uploaded: 0,
        ...(imageMeta ? { images: imageMeta } : {}),
      };
    }

    const postUrl = `${baseUrl}/${encodeComponent(targetConversation)}/messages`;
    const body = {
      clientmessageid: newClientMessageId(),
      content: fullContent,
      messagetype: "RichText/Html",
      contenttype: "text",
      imdisplayname: me.displayName,
      amsreferences: amsRefs,
      properties,
    };

    const res = await this.session.request<{ OriginalArrivalTime?: string | number }>(
      postUrl,
      SCOPES.ic3,
      { method: "POST", idempotent: true, body },
    );

    const messageId =
      res.body?.OriginalArrivalTime !== undefined
        ? String(res.body.OriginalArrivalTime)
        : undefined;

    return {
      conversation_id: targetConversation,
      ...(messageId ? { message_id: messageId } : {}),
      mentions: appliedMentions.map((m) => ({ user_id: m.userId, name: m.name })),
      ...(notMentioned.length > 0 ? { not_mentioned: notMentioned } : {}),
      images_uploaded: amsRefs.length,
    };
  }

  /**
   * Replaces the text of one of the user's own messages. chatsvc overwrites the whole message, so
   * everything the new Markdown can't express (quoted reply, images, files, cards, subject) is
   * carried over from the original.
   */
  async editMessage(opts: EditMessageOptions): Promise<EditMessageResult> {
    const text = opts.text.trim();
    if (!text) {
      throw new Error("Message text cannot be empty");
    }
    const messageId = opts.messageId.trim();
    if (!/^\d+$/.test(messageId)) {
      throw new Error(`Invalid message ID "${opts.messageId}". Expected a numeric Teams message ID.`);
    }

    const baseUrl = await this.conversationsBaseUrl();
    const me = await this.ensureMyIdentity();
    const targetConv = opts.threadRootId
      ? `${opts.conversationId};messageid=${opts.threadRootId}`
      : opts.conversationId;
    const url = `${baseUrl}/${encodeComponent(targetConv)}/messages/${encodeComponent(messageId)}`;

    const { body: raw } = await this.session.request<RawChatsvcMessage>(`${url}?${VIEW}`, SCOPES.ic3);
    const props = raw?.properties ?? {};
    if (!raw || typeof raw !== "object" || props.deletetime) {
      throw new Error(`Cannot edit message ${messageId}: it is missing or deleted.`);
    }
    const senderId = extractUserIdFromMri(raw.from);
    if (!me.userId) {
      throw new Error(`Cannot edit message ${messageId}: could not determine the signed-in user.`);
    }
    if (senderId?.toLowerCase() !== me.userId.toLowerCase()) {
      throw new Error(`Cannot edit message ${messageId}: you can only edit your own messages.`);
    }
    const forwarded = parseJsonProperty<unknown[]>(props.forwardedMessages);
    if (
      (raw.messagetype !== "RichText/Html" && raw.messagetype !== "Text") ||
      (Array.isArray(forwarded) && forwarded.length > 0)
    ) {
      throw new Error(`Cannot edit message ${messageId}: only regular text messages can be edited.`);
    }

    const previous = parseChatsvcMessage(raw);
    const { quoteHtml, imageTags } =
      raw.messagetype === "Text"
        ? { quoteHtml: "", imageTags: [] }
        : extractEditPreservedHtml(raw.content ?? "");

    // Channels have no member lookup, so also match the people the original message mentioned.
    const originalMentions = parseJsonProperty<Array<{ displayName?: string; mri?: string }>>(
      props.mentions,
    );
    const mentionCandidates = (Array.isArray(originalMentions) ? originalMentions : []).flatMap((m) =>
      m.displayName && m.mri?.startsWith("8:")
        ? [{ user_id: m.mri.replace(/^8:orgid:/, ""), display_name: m.displayName }]
        : [],
    );
    const resolvedMentions = await this.resolveMentions(
      opts.conversationId,
      text,
      opts.mentions,
      mentionCandidates,
    );
    const { html, propertiesMentions, matched, notMentioned } = applyChatsvcMentions(
      markdownToTeamsHtml(text),
      resolvedMentions,
    );
    const content = quoteHtml + html + imageTags.map((tag) => `<p>${tag}</p>`).join("");

    const result: EditMessageResult = {
      conversation_id: targetConv,
      message_id: messageId,
      previous_text: previous.text,
      mentions: matched.map((m) => ({ user_id: m.userId, name: m.name })),
      ...(notMentioned.length > 0 ? { not_mentioned: notMentioned } : {}),
      images_kept: imageTags.length,
    };
    if (opts.dryRun) {
      return { ...result, dry_run: true, html: content };
    }

    // chatsvc returns these as JSON strings or parsed arrays; write them as strings, like sendMessage.
    const asJsonString = (value: unknown): string =>
      typeof value === "string" && value ? value : JSON.stringify(value || []);
    const quoted = parseJsonProperty<Array<{ messageId?: unknown; sender?: unknown; time?: unknown }>>(
      props.qtdMsgs,
    );

    await this.session.request(url, SCOPES.ic3, {
      method: "PUT",
      body: {
        id: messageId,
        type: "Message",
        conversationid: targetConv,
        ...(raw.clientmessageid ? { clientmessageid: raw.clientmessageid } : {}),
        content,
        messagetype: "RichText/Html",
        contenttype: "text",
        imdisplayname: raw.imdisplayname || me.displayName,
        amsreferences: Array.isArray(raw.amsreferences) ? raw.amsreferences : [],
        properties: {
          importance: props.importance ?? "",
          subject: props.subject ?? "",
          title: props.title ?? "",
          links: "[]",
          mentions: propertiesMentions,
          files: asJsonString(props.files),
          cards: asJsonString(props.cards),
          qtdMsgs: JSON.stringify(
            (Array.isArray(quoted) ? quoted : []).map((q) => ({
              messageId: String(q.messageId),
              sender: q.sender,
              time: q.time,
            })),
          ),
          formatVariant: "TEAMS",
        },
      },
    });
    return result;
  }

  async addReaction(opts: {
    conversationId: string;
    messageId: string;
    emoji: string;
    threadRootId?: string;
  }): Promise<{ conversation_id: string; message_id: string; emoji: string; key: string }> {
    const key = reactionKeyForInput(opts.emoji);
    if (!key) {
      throw new Error(
        `Unsupported Teams reaction emoji "${opts.emoji}". Pass a standard emoji (e.g. 👍, ❤️, 🎉) or a Teams emotion key.`,
      );
    }
    const baseUrl = await this.conversationsBaseUrl();
    const targetConv = opts.threadRootId
      ? `${opts.conversationId};messageid=${opts.threadRootId}`
      : opts.conversationId;
    const url = `${baseUrl}/${encodeComponent(targetConv)}/messages/${encodeComponent(opts.messageId)}/properties?name=emotions`;

    await this.session.request(url, SCOPES.ic3, {
      method: "PUT",
      body: { emotions: { key, value: Date.now() } },
    });

    return {
      conversation_id: targetConv,
      message_id: opts.messageId,
      emoji: opts.emoji,
      key,
    };
  }

  async removeReaction(opts: {
    conversationId: string;
    messageId: string;
    emoji: string;
    threadRootId?: string;
  }): Promise<{ conversation_id: string; message_id: string; emoji: string; removed_keys: string[] }> {
    const keys = allReactionKeysForInput(opts.emoji);
    if (keys.length === 0) {
      throw new Error(`Unsupported Teams reaction emoji "${opts.emoji}".`);
    }
    const baseUrl = await this.conversationsBaseUrl();
    const targetConv = opts.threadRootId
      ? `${opts.conversationId};messageid=${opts.threadRootId}`
      : opts.conversationId;
    const url = `${baseUrl}/${encodeComponent(targetConv)}/messages/${encodeComponent(opts.messageId)}/properties?name=emotions`;

    const removed: string[] = [];
    let lastErr: unknown = null;
    for (const key of keys) {
      try {
        await this.session.request(url, SCOPES.ic3, {
          method: "DELETE",
          body: { emotions: { key } },
        });
        removed.push(key);
      } catch (err) {
        lastErr = err;
      }
    }
    if (removed.length === 0 && lastErr) {
      throw lastErr;
    }

    return {
      conversation_id: targetConv,
      message_id: opts.messageId,
      emoji: opts.emoji,
      removed_keys: removed,
    };
  }

  async getMessageImage(opts: {
    conversationId: string;
    messageId: string;
    imageId: string;
    threadRootId?: string;
  }): Promise<{ image_id: string; kind: string; alt?: string; contentType: string; bytes: Uint8Array }> {
    const baseUrl = await this.conversationsBaseUrl();
    const targetConv = opts.threadRootId
      ? `${opts.conversationId};messageid=${opts.threadRootId}`
      : opts.conversationId;
    const url = `${baseUrl}/${encodeComponent(targetConv)}/messages/${encodeComponent(opts.messageId)}?${VIEW}`;
    const res = await this.session.request<RawChatsvcMessage>(url, SCOPES.ic3);
    if (!res.body || typeof res.body !== "object") {
      throw new Error(
        `Message ${opts.messageId} was not found or returned an empty response.`,
      );
    }
    const parsed = parseChatsvcMessage(res.body);
    const img = parsed.images?.find((item) => item.image_id === opts.imageId);
    if (!img) {
      const available = (parsed.images ?? []).map((item) => item.image_id).join(", ");
      throw new Error(
        `Unknown image_id "${opts.imageId}" on message ${opts.messageId}` +
          (available ? ` (available: ${available})` : " (message has no images)"),
      );
    }
    const downloaded = await this.ams.downloadImage(img.url);
    return {
      image_id: img.image_id,
      kind: img.kind,
      ...(img.alt ? { alt: img.alt } : {}),
      contentType: downloaded.contentType,
      bytes: downloaded.bytes,
    };
  }
}

interface RecentCursor {
  timeMs: number;
  messageId: string;
  conversationId: string;
  sinceMs: number;
}

function encodeRecentCursor(c: RecentCursor): string {
  const json = JSON.stringify([c.timeMs, c.messageId, c.conversationId, c.sinceMs]);
  return Buffer.from(json, "utf8").toString("base64url");
}

function decodeRecentCursor(raw: string): RecentCursor {
  try {
    const arr = JSON.parse(Buffer.from(raw, "base64url").toString("utf8")) as [
      number,
      string,
      string,
      number,
    ];
    if (
      !Array.isArray(arr) ||
      typeof arr[0] !== "number" ||
      typeof arr[1] !== "string" ||
      typeof arr[2] !== "string" ||
      typeof arr[3] !== "number"
    ) {
      throw new Error("bad tuple");
    }
    return { timeMs: arr[0], messageId: arr[1], conversationId: arr[2], sinceMs: arr[3] };
  } catch {
    throw new Error("Invalid cursor. Pass the next_cursor value from a previous `teams recent` call.");
  }
}
