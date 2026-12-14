import { SCOPES, scope } from "../auth/scopes";
import type { TeamsSession } from "../auth/session";
import { encodeComponent, safeOlderPageUrl } from "./chats";
import { unescapeHtml } from "./markdown";
import type { RawChatsvcMessage } from "./message-parser";

const VIEW = "view=msnp24Equivalent";
const MAX_MESSAGE_PAGES = 40;
const MESSAGE_PAGE_SIZE = 200;

export interface TranscriptTurn {
  speaker: string;
  start_seconds: number;
  end_seconds: number;
  text: string;
}

export interface MeetingTranscript {
  meeting_chat_id: string;
  recording_name?: string;
  created_at?: string;
  turns: TranscriptTurn[];
}

export interface RecordingMatch {
  url: string;
  name?: string;
}

export function shareIdForUrl(url: string): string {
  return `u!${Buffer.from(url, "utf8").toString("base64url")}`;
}

export function siteOriginOf(url: string): string {
  const parsed = new URL(url);
  return parsed.origin;
}

function extractElementAttr(content: string, element: string, attrName: string): string | undefined {
  const openRe = new RegExp(`<${element}\\b([^>]*)>`, "i");
  const openMatch = content.match(openRe);
  if (!openMatch?.[1]) return undefined;
  const attrRe = new RegExp(`\\b${attrName}\\s*=\\s*"([^"]*)"`, "i");
  const attrMatch = openMatch[1].match(attrRe);
  return attrMatch?.[1] !== undefined ? unescapeHtml(attrMatch[1]) : undefined;
}

/**
 * Extracts a finished `RichText/Media_CallRecording` recording URL from raw chatsvc messages.
 */
export function findRecordingInMessages(messages: RawChatsvcMessage[]): RecordingMatch | null {
  for (const msg of messages) {
    if (msg.messagetype !== "RichText/Media_CallRecording") continue;
    const content = typeof msg.content === "string" ? msg.content : "";
    if (!content) continue;

    const status = extractElementAttr(content, "RecordingStatus", "status")?.toLowerCase();
    if (status !== "success") continue;

    const url = extractElementAttr(content, "a", "href");
    if (!url || !url.startsWith("https://")) continue;

    const origName = extractElementAttr(content, "OriginalName", "v");
    const titleMatch = content.match(/<Title>([\s\S]*?)<\/Title>/i);
    const name = origName || (titleMatch?.[1] ? unescapeHtml(titleMatch[1]).trim() : undefined);

    return {
      url,
      ...(name ? { name } : {}),
    };
  }
  return null;
}

export function offsetToSeconds(offset: unknown): number {
  if (typeof offset !== "string" || !offset) return 0;
  return offset.split(":").reduce((acc, part) => {
    const val = Number.parseFloat(part);
    return acc * 60 + (Number.isFinite(val) ? val : 0);
  }, 0);
}

export function parseTranscriptTurns(contentJson: unknown): TranscriptTurn[] {
  const entries = (contentJson as { entries?: unknown[] } | null)?.entries;
  if (!Array.isArray(entries)) return [];

  const rawTurns: TranscriptTurn[] = [];
  for (const item of entries) {
    if (!item || typeof item !== "object") continue;
    const entry = item as Record<string, unknown>;
    const text = typeof entry.text === "string" ? entry.text.trim() : "";
    if (!text) continue;
    const speaker =
      typeof entry.speakerDisplayName === "string" && entry.speakerDisplayName.trim()
        ? entry.speakerDisplayName.trim()
        : "?";
    rawTurns.push({
      speaker,
      start_seconds: offsetToSeconds(entry.startOffset),
      end_seconds: offsetToSeconds(entry.endOffset),
      text,
    });
  }

  // Merge consecutive turns by the same speaker
  const merged: TranscriptTurn[] = [];
  for (const turn of rawTurns) {
    const prev = merged[merged.length - 1];
    if (prev && prev.speaker === turn.speaker) {
      prev.text = `${prev.text} ${turn.text}`;
      prev.end_seconds = turn.end_seconds;
    } else {
      merged.push(turn);
    }
  }
  return merged;
}

export class TranscriptsClient {
  constructor(private readonly session: TeamsSession) {}

  async getTranscript(meetingChatId: string): Promise<MeetingTranscript> {
    const recording = await this.findRecording(meetingChatId);
    if (!recording) {
      throw new Error("No finished recording found in this meeting chat.");
    }

    const site = siteOriginOf(recording.url);
    const siteScope = scope(site, ".default");

    const itemRes = await this.session.request<{
      id?: string;
      parentReference?: { driveId?: string };
    }>(
      `${site}/_api/v2.1/shares/${shareIdForUrl(recording.url)}/driveItem?$select=id,parentReference`,
      siteScope,
    );

    const driveId = itemRes.body?.parentReference?.driveId;
    const itemId = itemRes.body?.id;
    if (!driveId || !itemId) {
      throw new Error("Could not resolve SharePoint drive item for the meeting recording.");
    }

    const itemUrl = `${site}/_api/v2.1/drives/${encodeComponent(driveId)}/items/${encodeComponent(itemId)}`;
    const listRes = await this.session.request<{
      value?: Array<{ id?: string; createdDateTime?: string; isVisible?: boolean }>;
    }>(`${itemUrl}/media/transcripts`, siteScope);

    const visible = (listRes.body?.value ?? []).filter(
      (t) => t.id && t.isVisible !== false,
    );
    if (visible.length === 0) {
      throw new Error("The meeting recording has no transcript available.");
    }

    visible.sort((a, b) => (a.createdDateTime ?? "").localeCompare(b.createdDateTime ?? ""));
    const newest = visible[visible.length - 1]!;

    const contentRes = await this.session.request<unknown>(
      `${itemUrl}/media/transcripts/${encodeComponent(newest.id!)}/streamContent?format=json`,
      siteScope,
    );

    return {
      meeting_chat_id: meetingChatId,
      ...(recording.name ? { recording_name: recording.name } : {}),
      ...(newest.createdDateTime ? { created_at: newest.createdDateTime } : {}),
      turns: parseTranscriptTurns(contentRes.body),
    };
  }

  private async findRecording(meetingChatId: string): Promise<RecordingMatch | null> {
    const region = await this.session.getRegion();
    const baseUrl = `https://teams.cloud.microsoft/api/chatsvc/${region}/v1/users/ME/conversations`;
    let url: string | null =
      `${baseUrl}/${encodeComponent(meetingChatId)}/messages?${VIEW}&pageSize=${MESSAGE_PAGE_SIZE}&startTime=1`;

    for (let pageIndex = 0; pageIndex < MAX_MESSAGE_PAGES && url; pageIndex++) {
      const res = await this.session.request<{
        messages?: RawChatsvcMessage[];
        _metadata?: { backwardLink?: string };
      }>(url, SCOPES.ic3);

      const found = findRecordingInMessages(res.body?.messages ?? []);
      if (found) return found;

      const backward = res.body?._metadata?.backwardLink;
      if (!backward) break;
      const next = safeOlderPageUrl(baseUrl, meetingChatId, backward);
      if (!next || next === url) break;
      url = next;
    }
    return null;
  }
}
