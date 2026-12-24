import { describe, expect, test } from "bun:test";
import { parseTeamsError } from "../raycast/src/lib/errors";
import { chatLink, desktopLink, isWebLink, messageLink } from "../raycast/src/lib/links";
import { escapeMarkdown, messageMarkdown, messageSummary } from "../raycast/src/lib/text";
import { expiresArg, groupMeetings, todayWindow } from "../raycast/src/lib/time";
import type * as Ext from "../raycast/src/lib/types";
import type { MeetingItem } from "../src/api/calendar";
import type { ChannelSummary, ChatSummary } from "../src/api/chats";
import type { MessageView } from "../src/api/message-parser";
import type { PresenceView } from "../src/api/presence";
import type { SearchMessageHit } from "../src/api/search";

// Compile-time only: `bun run typecheck` fails here when a change to the CLI's JSON output
// breaks what the Raycast extension reads.
type Reads<Extension, _Cli extends Extension> = true;
type _Contract = [
  Reads<Ext.Chat, ChatSummary>,
  Reads<Ext.Channel, ChannelSummary>,
  Reads<Ext.Message, MessageView>,
  Reads<Ext.SearchHit, SearchMessageHit>,
  Reads<Ext.Meeting, MeetingItem>,
  Reads<Ext.Presence, PresenceView>,
];

describe("raycast extension helpers", () => {
  test("reads teams-cli's JSON error line, also after other stderr output", () => {
    const err = parseTeamsError('[teams-cli] debug\n{"error":"auth_required","message":"Sign in"}\n');
    expect(err.code).toBe("auth_required");
    expect(err.message).toBe("Sign in");
    expect(parseTeamsError("boom").message).toBe("boom");
  });

  test("builds chat and channel links and hands only deep links to the desktop app", () => {
    const chat = messageLink({ conversationId: "19:a@thread.v2", messageId: "1", isChannel: false });
    expect(chat).toBe(
      "https://teams.microsoft.com/l/message/19%3Aa%40thread.v2/1?context=%7B%22contextType%22%3A%22chat%22%7D",
    );
    expect(
      messageLink({ conversationId: "19:c", messageId: "2", isChannel: true, rootMessageId: "1" }),
    ).toEndWith("/2?parentMessageId=1");
    expect(desktopLink(chatLink("19:a"))).toBe("msteams:/l/chat/19%3Aa/0");
    expect(desktopLink("https://zoom.us/j/1")).toBe("https://zoom.us/j/1");
    expect(desktopLink("https://teams.microsoft.com.evil.example/l/x")).toStartWith("https://");
    expect(isWebLink("file:///etc/passwd")).toBe(false);
  });

  test("message text can't format, link or load images", () => {
    const text = escapeMarkdown("![x](https://t.example/p.png) <img src=x> **b**");
    expect(text).not.toContain("![");
    expect(text).not.toContain("](");
    expect(text).not.toContain("<");
    expect(text).toContain("\\*\\*b\\*\\*");
  });

  test("summarises messages without text", () => {
    const base = { message_id: "1", time: "2026-12-17T10:00:00Z", text: "" };
    expect(messageSummary({ ...base, files: [{ name: "a.pdf", link: "https://x" }] })).toBe("a.pdf");
    expect(messageSummary({ ...base, images: [{ image_id: "i" }] })).toBe("Image");
    expect(messageMarkdown(base)).toBe("*No text*");
  });

  test("works out expiries and today's window in local time", () => {
    const now = new Date(2026, 11, 17, 15, 30);
    const midnight = new Date(2026, 11, 18).toISOString();
    expect(expiresArg("", now)).toBeUndefined();
    expect(expiresArg("2h", now)).toBe("2h");
    expect(expiresArg("today", now)).toBe(midnight);
    expect(todayWindow(now)).toEqual({ start: new Date(2026, 11, 17).toISOString(), end: midnight });
  });

  test("groups meetings around the current time", () => {
    const now = new Date("2026-12-17T12:00:00Z");
    const at = (id: string, start: string, end: string, all_day = false) => ({
      id,
      title: id,
      start: `2026-12-17T${start}:00Z`,
      end: `2026-12-17T${end}:00Z`,
      all_day,
    });
    const groups = groupMeetings(
      [
        at("later", "15:00", "16:00"),
        at("next", "13:00", "14:00"),
        at("current", "11:30", "12:30"),
        at("just ended", "11:00", "12:00"),
        at("holiday", "00:00", "23:59", true),
      ],
      now,
    );
    expect(groups.upcoming.map((m) => m.id)).toEqual(["next", "later"]);
    expect(groups.now.map((m) => m.id)).toEqual(["current"]);
    expect(groups.earlier.map((m) => m.id)).toEqual(["just ended"]);
    expect(groups.allDay.map((m) => m.id)).toEqual(["holiday"]);
  });
});
