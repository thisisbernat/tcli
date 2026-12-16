import { describe, expect, test } from "bun:test";
import { filterToWindow, parseCalendarEvents, parseSchedules } from "../src/api/calendar";
import { safeConversationsPageUrl, safeOlderPageUrl } from "../src/api/chats";
import { emojiForReactionKey, reactionKeyForInput } from "../src/api/emotions";
import {
  applyChatsvcMentions,
  htmlToReadableText,
  markdownToTeamsHtml,
  unescapeHtml,
} from "../src/api/markdown";
import { parseChatsvcMessage } from "../src/api/message-parser";
import { isValidTrouterHost, parseTrouterFrame } from "../src/api/realtime";
import { buildMessageKql, parseSubstrateQueryResults } from "../src/api/search";
import { findRecordingInMessages, parseTranscriptTurns, shareIdForUrl } from "../src/api/transcripts";
import {
  formatChats,
  formatMessage,
  formatWatchEvent,
  parseSinceOrDate,
  sanitizeInlineText,
  sanitizeTerminalText,
} from "../src/format";

describe("emotions mapping", () => {
  test("maps common emojis and skin tones to Teams keys and back", () => {
    expect(reactionKeyForInput("👍")).toBe("like");
    expect(reactionKeyForInput("❤️")).toBe("heart");
    expect(reactionKeyForInput("👍🏼")).toBe("yes-tone2");
    expect(reactionKeyForInput("👏")).toBe("clap");
    expect(reactionKeyForInput("👏🏼")).toBe("clappinghands-tone2");
    expect(reactionKeyForInput("🙌")).toBe("handsinair");
    expect(reactionKeyForInput("♻️")).toBe("recycle");
    expect(reactionKeyForInput("like")).toBe("like");
    expect(emojiForReactionKey("like")).toBe("👍");
    expect(emojiForReactionKey("yes-tone2")).toBe("👍🏼");
    expect(emojiForReactionKey("clappinghands-tone2")).toBe("👏🏼");
    expect(emojiForReactionKey("1f680_unknownnewrocket")).toBe("🚀");
    expect(reactionKeyForInput("custom_parrot;0-weu-d1-abc123")).toBe("custom_parrot;0-weu-d1-abc123");
    expect(reactionKeyForInput("not-an-emoji")).toBeNull();
  });
});

describe("markdown and mentions", () => {
  test("renders markdown to Teams HTML and inserts mention spans", () => {
    const html = markdownToTeamsHtml("Hello **@Ada** check `code` and [docs](https://example.com)");
    expect(html).toContain("<strong>@Ada</strong>");
    expect(html).toContain("<code>code</code>");
    expect(html).toContain('<a href="https://example.com">docs</a>');

    const { html: mentioned, propertiesMentions } = applyChatsvcMentions(
      "<p>Hi @Ada Lovelace!</p>",
      [{ id: 0, userId: "1111-2222", name: "Ada Lovelace" }],
    );
    expect(mentioned).toContain('itemtype="http://schema.skype.com/Mention"');
    expect(mentioned).toContain('itemid="0">Ada Lovelace</span>');
    const parsed = JSON.parse(propertiesMentions);
    expect(parsed[0].mri).toBe("8:orgid:1111-2222");
  });

  test("strips HTML to readable text with line breaks", () => {
    expect(htmlToReadableText("<p>Line 1</p><p>Line 2 &amp; more</p>")).toBe("Line 1\nLine 2 & more");
  });

  test("unescapeHtml ignores out-of-range and surrogate numeric entities without throwing", () => {
    expect(unescapeHtml("ok &#128640; &#x1F680;")).toBe("ok 🚀 🚀");
    expect(unescapeHtml("bad &#1114112; &#x110000; &#55296; &#99999999999999999;")).toBe(
      "bad &#1114112; &#x110000; &#55296; &#99999999999999999;",
    );
    expect(htmlToReadableText("<p>Hi &#1114112;</p>")).toBe("Hi &#1114112;");
  });

  test("applyChatsvcMentions skips code/pre/a blocks and reports unmatched mentions", () => {
    const html =
      '<p>In code: <code>@Ada</code>, link: <a href="https://example.com">@Ada</a>, pre: <pre><code>@Ada</code></pre> and real @Ada!</p>';
    const res = applyChatsvcMentions(html, [
      { id: 0, userId: "ghost-id", name: "Ghost" },
      { id: 1, userId: "ada-id", name: "Ada" },
    ]);

    expect(res.html).toContain("<code>@Ada</code>");
    expect(res.html).toContain('<a href="https://example.com">@Ada</a>');
    expect(res.html).toContain("<pre><code>@Ada</code></pre>");
    expect(res.html).toContain('and real <span itemscope="" itemtype="http://schema.skype.com/Mention" itemid="0">Ada</span>!');
    expect(res.matched).toEqual([{ id: 0, userId: "ada-id", name: "Ada" }]);
    expect(res.notMentioned).toEqual(["Ghost"]);

    const parsed = JSON.parse(res.propertiesMentions);
    expect(parsed).toHaveLength(1);
    expect(parsed[0].itemid).toBe("0");
    expect(parsed[0].displayName).toBe("Ada");
  });

  test("applyChatsvcMentions leaves code-only mention unmatched", () => {
    const res = applyChatsvcMentions("<p><code>@Ada</code></p>", [
      { id: 0, userId: "ada-id", name: "Ada" },
    ]);
    expect(res.html).toBe("<p><code>@Ada</code></p>");
    expect(res.matched).toEqual([]);
    expect(res.notMentioned).toEqual(["Ada"]);
    expect(res.propertiesMentions).toBe("[]");
  });

  test("preserves underscores, asterisks, and tildes inside markdown link URLs", () => {
    const html = markdownToTeamsHtml(
      "See [docs](https://example.com/a*b*_c_/~~d~~) and **check [*bold* link](https://example.com/_x_y_)**",
    );
    expect(html).toContain('<a href="https://example.com/a*b*_c_/~~d~~">docs</a>');
    expect(html).toContain(
      '<strong>check <a href="https://example.com/_x_y_"><em>bold</em> link</a></strong>',
    );
  });

  test("markdownToTeamsHtml keeps items separated by blank lines in one list", () => {
    expect(markdownToTeamsHtml("1. a\n\n2. b\n\n\n3. c\n\nAfter")).toBe(
      "<ol><li>a</li><li>b</li><li>c</li></ol><p>After</p>",
    );
    expect(markdownToTeamsHtml("- a\n\n- b\n\n1. c")).toBe(
      "<ul><li>a</li><li>b</li></ul><ol><li>c</li></ol>",
    );
  });
});

describe("terminal escape sanitization", () => {
  test("strips OSC, CSI, C1, and carriage return control sequences while preserving newlines and tabs", () => {
    const decoded = unescapeHtml("Hello &#27;]0;pwned&#7; \x1b]52;c;YWJj\x1b\\\x1b[31mred\x1b[0m\r\nLine\t2\x00\x9b2J");
    const clean = sanitizeTerminalText(decoded);
    expect(clean).toBe("Hello  red\nLine\t2");
    expect(sanitizeInlineText("Line1\nLine2\tTab")).toBe("Line1 Line2 Tab");
  });

  test("formatters sanitize untrusted sender, text, titles, files, cards, and watch events", () => {
    const msgOut = formatMessage({
      message_id: "1",
      time: "2026-12-14T10:00:00Z",
      sender: "Eve\x1b]0;pwned\x07\nFake",
      text: unescapeHtml("Look &#27;]0;pwned&#7; here\rFAKE"),
      cards: ["Card \x1b[2J text"],
      files: [{ name: "report\x1b]0;x\x07.pdf", link: "https://example.com/\x1b[31ma" }],
    });
    expect(msgOut).not.toContain("\x1b]0;");
    expect(msgOut).not.toContain("\x07");
    expect(msgOut).not.toContain("\r");
    expect(msgOut).toContain("Eve Fake");
    expect(msgOut).toContain("Look  hereFAKE");
    expect(msgOut).toContain("report.pdf");

    const chatOut = formatChats([
      {
        id: "19:abc",
        title: "Chat\x1b]0;pwn\x07Title",
        kind: "group",
        unread: false,
        last_message_preview: "Hi\x1b[31mthere",
      },
    ]);
    expect(chatOut).not.toContain("\x1b]0;");
    expect(chatOut).toContain("ChatTitle");

    const watchOut = formatWatchEvent({
      event_kind: "new_message",
      conversation_id: "19:abc",
      sender: "Mallory\x1b]0;x\x07",
      text: "Hello\x1b[2Jworld",
      received_at: "2026-12-14T10:00:00Z",
    });
    expect(watchOut).not.toContain("\x1b]0;");
    expect(watchOut).toContain("Mallory");
    expect(watchOut).toContain("Helloworld");
  });
});

describe("message parser", () => {
  test("extracts text, quote, images, reactions, mentions, files, and links", () => {
    const msg = parseChatsvcMessage(
      {
        id: "1734200000000",
        messagetype: "RichText/Html",
        from: "https://emea.ng.msg.teams.microsoft.com/v1/users/ME/contacts/8:orgid:user-a",
        imdisplayname: "Alice",
        originalarrivaltime: "2026-12-14T10:00:00.000Z",
        content:
          '<blockquote itemscope="" itemtype="http://schema.skype.com/Reply" itemid="1734199000000">' +
          '<strong itemprop="mri" itemid="8:orgid:user-b">Bob</strong>' +
          '<p itemprop="preview">Earlier message</p></blockquote>' +
          '<p>See <a href="https://example.com/spec">Spec</a></p>' +
          '<img itemtype="http://schema.skype.com/AMSImage" src="https://de-prod.asyncgw.teams.microsoft.com/v1/objects/obj-1/views/imgo" itemid="obj-1" alt="diagram">',
        properties: {
          emotions: [
            { key: "like", users: [{ mri: "8:orgid:me-id" }, { mri: "8:orgid:user-b" }] },
          ],
          mentions: JSON.stringify([{ displayName: "Bob", mri: "8:orgid:user-b" }]),
          files: JSON.stringify([
            { fileName: "plan.pdf", fileType: "pdf", objectUrl: "https://contoso.sharepoint.com/plan.pdf" },
          ]),
        },
      },
      { myUserId: "me-id" },
    );

    expect(msg.sender).toBe("Alice");
    expect(msg.sender_id).toBe("user-a");
    expect(msg.text).toBe("See Spec");
    expect(msg.quote?.message_id).toBe("1734199000000");
    expect(msg.quote?.sender).toBe("Bob");
    expect(msg.quote?.text).toBe("Earlier message");
    expect(msg.images?.[0]?.image_id).toBe("obj-1");
    expect(msg.reactions?.[0]).toEqual({ emoji: "👍", key: "like", count: 2, mine: true });
    expect(msg.mentions?.[0]).toEqual({ name: "Bob", user_id: "user-b" });
    expect(msg.files?.[0]?.name).toBe("plan.pdf");
    expect(msg.links?.[0]).toEqual({ url: "https://example.com/spec", title: "Spec" });
  });
});

describe("safeOlderPageUrl", () => {
  const BASE = "https://teams.cloud.microsoft/api/chatsvc/emea/v1/users/ME/conversations";

  test("rewrites regional and proxy backwardLinks onto canonical base URL", () => {
    const link =
      "https://emea.ng.msg.teams.microsoft.com/v1/users/ME/conversations/19%3Aabc%40thread.v2/messages?startTime=1&syncState=xyz";
    expect(safeOlderPageUrl(BASE, "19:abc@thread.v2", link)).toBe(
      `${BASE}/19%3Aabc%40thread.v2/messages?startTime=1&syncState=xyz&view=msnp24Equivalent`,
    );
  });

  test("rejects foreign hosts, path traversal, and mismatched conversations", () => {
    expect(
      safeOlderPageUrl(BASE, "48:notes", "https://evil.example/v1/users/ME/conversations/48%3Anotes/messages"),
    ).toBeNull();
    expect(
      safeOlderPageUrl(BASE, "48:notes", `${BASE}/48%3Anotes/messages/%2e%2e/x`),
    ).toBeNull();
    expect(
      safeOlderPageUrl(BASE, "48:notes", `${BASE}/19%3Aother%40thread.v2/messages?syncState=a`),
    ).toBeNull();
  });

  test("safeConversationsPageUrl validates and rewrites listChats backwardLinks", () => {
    expect(
      safeConversationsPageUrl(
        BASE,
        "https://emea.ng.msg.teams.microsoft.com/v1/users/ME/conversations?syncState=abc&pageSize=100",
      ),
    ).toBe(`${BASE}?syncState=abc&pageSize=100&view=msnp24Equivalent`);

    expect(
      safeConversationsPageUrl(BASE, "https://evil.example/v1/users/ME/conversations?syncState=a"),
    ).toBeNull();
    expect(
      safeConversationsPageUrl(BASE, `${BASE}/19%3Aabc/messages?syncState=a`),
    ).toBeNull();
    expect(
      safeConversationsPageUrl(BASE, `${BASE}/%2e%2e/conversations?syncState=a`),
    ).toBeNull();
  });
});

describe("substrate search", () => {
  test("builds KQL query with filters", () => {
    const kql = buildMessageKql({
      text: "release",
      userId: "0a1b2c3d-0000-1111-2222-333344445555",
      mentionsMe: true,
      hasAttachment: true,
    });
    expect(kql).toBe(
      "NOT (isClientSoftDeleted:TRUE) AND mentions:0a1b2c3d000011112222333344445555 AND hasattachment:yes AND release",
    );
  });

  test("parses message search hits and strips highlight markers", () => {
    const parsed = parseSubstrateQueryResults("release", "messages", {
      EntitySets: [
        {
          EntityType: "Message",
          ResultSets: [
            {
              Total: 1,
              MoreResultsAvailable: false,
              Results: [
                {
                  HitHighlightedSummary: "Ready for <c0>release</c0> today",
                  Source: {
                    ClientThreadId: "19:abc@thread.v2",
                    InternetMessageId: "1734200000000",
                    DateTimeSent: "2026-12-14T10:00:00Z",
                    From: { EmailAddress: { Name: "Alice", Address: "alice@example.com" } },
                    Preview: "Ready for release today",
                  },
                },
              ],
            },
          ],
        },
      ],
    });
    expect(parsed.messages.total).toBe(1);
    expect(parsed.messages.items[0]?.snippet).toBe("Ready for release today");
    expect(parsed.messages.items[0]?.sender).toBe("Alice");
  });
});

describe("calendar & transcripts & trouter", () => {
  test("parses calendar events and availability schedules", () => {
    const events = parseCalendarEvents({
      value: [
        {
          objectId: "evt-1",
          subject: "Daily Standup",
          startTime: "2026-12-15T09:00:00Z",
          endTime: "2026-12-15T09:30:00Z",
          isAllDay: false,
          isCancelled: false,
          organizerName: "Alice",
          skypeTeamsMeetingUrl: "https://teams.microsoft.com/l/meetup-join/123",
          skypeTeamsData: JSON.stringify({ cid: "19:meeting_abc@thread.v2" }),
        },
        {
          objectId: "evt-cancelled",
          subject: "Cancelled",
          startTime: "2026-12-15T10:00:00Z",
          endTime: "2026-12-15T10:30:00Z",
          isCancelled: true,
        },
      ],
    });
    expect(events).toHaveLength(1);
    expect(events[0]?.meeting_chat_id).toBe("19:meeting_abc@thread.v2");

    const schedules = parseSchedules({
      value: [
        {
          scheduleId: "alice@example.com",
          scheduleItems: [
            {
              status: "busy",
              start: { dateTime: "2026-12-15T09:00:00.0000000" },
              end: { dateTime: "2026-12-15T10:00:00.0000000" },
            },
            {
              status: "free",
              start: { dateTime: "2026-12-15T10:00:00.0000000" },
              end: { dateTime: "2026-12-15T11:00:00.0000000" },
            },
          ],
        },
      ],
    });
    expect(schedules[0]?.busy).toHaveLength(1);
    expect(schedules[0]?.busy[0]?.status).toBe("busy");
  });

  test("finds recording url, encodes shareId, and merges consecutive speaker turns", () => {
    const rec = findRecordingInMessages([
      {
        id: "1",
        messagetype: "RichText/Media_CallRecording",
        content:
          '<URIObject><RecordingStatus status="Success" code="200"></RecordingStatus>' +
          '<a href="https://contoso-my.sharepoint.com/personal/a/Weekly%20sync.mp4">Play</a>' +
          '<OriginalName v="Weekly sync.mp4" /></URIObject>',
      },
    ]);
    expect(rec?.url).toBe("https://contoso-my.sharepoint.com/personal/a/Weekly%20sync.mp4");
    expect(rec?.name).toBe("Weekly sync.mp4");
    expect(shareIdForUrl("https://a.example/x?y=>>")).toBe("u!aHR0cHM6Ly9hLmV4YW1wbGUveD95PT4-");

    const turns = parseTranscriptTurns({
      entries: [
        { speakerDisplayName: "Alex", startOffset: "00:00:01.5", endOffset: "00:00:04.0", text: "Welcome everyone." },
        { speakerDisplayName: "Alex", startOffset: "00:00:04.2", endOffset: "00:00:07.0", text: "Let us start." },
        { speakerDisplayName: "", startOffset: "01:00:00", endOffset: "01:00:05", text: "Sounds good." },
      ],
    });
    expect(turns).toHaveLength(2);
    expect(turns[0]).toEqual({
      speaker: "Alex",
      start_seconds: 1.5,
      end_seconds: 7.0,
      text: "Welcome everyone. Let us start.",
    });
    expect(turns[1]?.speaker).toBe("?");
    expect(turns[1]?.start_seconds).toBe(3600);
  });

  test("validates trouter host and parses trouter frames", () => {
    expect(isValidTrouterHost("go-eu.trouter.teams.microsoft.com")).toBe(true);
    expect(isValidTrouterHost("go-eu.trouter.teams.microsoft.com.evil.com")).toBe(false);
    expect(parseTrouterFrame('5:::{"name":"trouter.connected"}')).toEqual({
      kind: "5",
      data: '{"name":"trouter.connected"}',
    });
  });

  test("parses relative duration and ISO dates", () => {
    const past = parseSinceOrDate("24h", "past");
    expect(Date.now() - past.getTime()).toBeGreaterThan(23 * 3_600_000);
    expect(parseSinceOrDate("2026-12-15T09:00:00Z").toISOString()).toBe("2026-12-15T09:00:00.000Z");
  });
});

describe("calendar window and all-day parsing", () => {
  test("reads isAllDayEvent from the Teams calendarView shape", () => {
    const [m] = parseCalendarEvents([
      {
        objectId: "e1",
        subject: "Sprint start",
        startTime: "2026-12-14T00:00:00+00:00",
        endTime: "2026-12-15T00:00:00+00:00",
        isAllDayEvent: true,
      },
    ]);
    expect(m?.all_day).toBe(true);
  });

  test("keeps only meetings overlapping the half-open window", () => {
    const mk = (id: string, start: string, end: string) => ({
      id,
      title: id,
      start,
      end,
      all_day: false,
    });
    const kept = filterToWindow(
      [
        mk("ends-at-start", "2026-12-13T23:00:00.000Z", "2026-12-14T00:00:00.000Z"),
        mk("inside", "2026-12-14T10:00:00.000Z", "2026-12-14T11:00:00.000Z"),
        mk("straddles-end", "2026-12-20T23:30:00.000Z", "2026-12-21T00:30:00.000Z"),
        mk("starts-at-end", "2026-12-21T00:00:00.000Z", "2026-12-22T00:00:00.000Z"),
        mk("zero-length-at-start", "2026-12-14T00:00:00.000Z", "2026-12-14T00:00:00.000Z"),
      ],
      new Date("2026-12-14T00:00:00.000Z"),
      new Date("2026-12-21T00:00:00.000Z"),
    );
    expect(kept.map((m) => m.id)).toEqual(["inside", "straddles-end", "zero-length-at-start"]);
  });
});
