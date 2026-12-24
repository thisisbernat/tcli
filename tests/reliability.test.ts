import { afterEach, describe, expect, test } from "bun:test";
import {
  existsSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  rmSync,
  symlinkSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  AmsClient,
  isAllowedExternalImageUrl,
  readResponseBytesWithLimit,
} from "../src/api/ams";
import { ChatsClient } from "../src/api/chats";
import { watchEvents, type WatchEvent, type WatchWebSocket } from "../src/api/realtime";
import { waitForCdpReady } from "../src/auth/browser";
import { SCOPES, scopeKey } from "../src/auth/scopes";
import { AuthRequiredError, TeamsApiError, TeamsSession } from "../src/auth/session";
import {
  PROFILE_MARKER_FILENAME,
  prepareProfileDir,
  TokenStore,
  withFileLock,
} from "../src/auth/store";
import { formatRecentMessages } from "../src/format";

const tempDirs: string[] = [];

function makeTempDir(): string {
  const dir = mkdtempSync(join(tmpdir(), "teams-cli-test-"));
  tempDirs.push(dir);
  return dir;
}

afterEach(() => {
  while (tempDirs.length > 0) {
    const dir = tempDirs.pop()!;
    rmSync(dir, { recursive: true, force: true });
  }
});

describe("TokenStore atomicity, merging, and file locking", () => {
  test("saves atomically without leaving temp files and merges concurrent writers", () => {
    const dir = makeTempDir();
    const storeA = new TokenStore(dir);
    const storeB = new TokenStore(dir);

    const future = Date.now() + 3_600_000;
    storeA.setToken("scopeA", { token: "tok-a", expiresAt: future, scopes: ["a"] });
    storeA.save();

    // storeB was constructed before storeA saved; saving storeB must preserve scopeA
    storeB.setToken("scopeB", { token: "tok-b", expiresAt: future, scopes: ["b"] });
    storeB.save();

    const files = readdirSync(dir);
    expect(files).toEqual(["tokens.json"]);

    const storeC = new TokenStore(dir);
    expect(storeC.getToken("scopeA")?.token).toBe("tok-a");
    expect(storeC.getToken("scopeB")?.token).toBe("tok-b");
  });

  test("withFileLock serializes concurrent callers and recovers stale dead-PID locks", async () => {
    const dir = makeTempDir();
    const lockPath = join(dir, "refresh.lock");

    // Seed a stale lock from a dead PID
    writeFileSync(
      lockPath,
      JSON.stringify({ pid: 999_999, owner: "dead", createdAt: Date.now() }),
      "utf8",
    );

    const order: string[] = [];
    const p1 = withFileLock(
      lockPath,
      async () => {
        order.push("start-1");
        await Bun.sleep(60);
        order.push("end-1");
        return 1;
      },
      { pollMs: 10, timeoutMs: 2000 },
    );

    await Bun.sleep(15);
    const p2 = withFileLock(
      lockPath,
      async () => {
        order.push("start-2");
        order.push("end-2");
        return 2;
      },
      { pollMs: 10, timeoutMs: 2000 },
    );

    const results = await Promise.all([p1, p2]);
    expect(results).toEqual([1, 2]);
    expect(order).toEqual(["start-1", "end-1", "start-2", "end-2"]);
  });
});

describe("browser waitForCdpReady", () => {
  test("stops immediately when the browser exits instead of waiting for full timeout", async () => {
    const start = Date.now();
    await expect(
      waitForCdpReady("http://127.0.0.1:1", 15_000, () => ({
        exited: true,
        code: 0,
        signal: null,
        error: null,
      })),
    ).rejects.toThrow(/Browser exited before DevTools endpoint became ready/);
    expect(Date.now() - start).toBeLessThan(500);
  });
});

describe("TeamsSession.request retry and redirect behavior", () => {
  test("resets forceRefresh after 401 so subsequent 429 retries do not re-refresh", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });

    const getTokenCalls: Array<{ forceRefresh?: boolean; rejectedToken?: string }> = [];
    let tokenSeq = 0;
    session.getToken = async (_scope, opts = {}) => {
      getTokenCalls.push({ forceRefresh: opts.forceRefresh, rejectedToken: opts.rejectedToken });
      if (opts.forceRefresh || tokenSeq === 0) tokenSeq++;
      return `tok-${tokenSeq}`;
    };

    const originalFetch = globalThis.fetch;
    let fetchCalls = 0;
    const statuses = [401, 429, 429, 200];
    globalThis.fetch = (async (_input: RequestInfo | URL, init?: RequestInit) => {
      expect(init?.redirect).toBe("manual");
      const status = statuses[fetchCalls++] ?? 200;
      const headers = new Headers();
      if (status === 429) headers.set("Retry-After", "0");
      return new Response(JSON.stringify({ ok: status === 200 }), { status, headers });
    }) as unknown as typeof fetch;

    try {
      const res = await session.request<{ ok: boolean }>(
        "https://graph.microsoft.com/v1.0/me",
        SCOPES.graphMe,
      );
      expect(res.body.ok).toBe(true);
      expect(fetchCalls).toBe(4);
      expect(getTokenCalls).toEqual([
        { forceRefresh: false, rejectedToken: undefined },
        { forceRefresh: true, rejectedToken: "tok-1" },
        { forceRefresh: false, rejectedToken: "tok-1" },
        { forceRefresh: false, rejectedToken: "tok-1" },
      ]);
    } finally {
      globalThis.fetch = originalFetch;
    }
  });

  test("handles 429 followed by 401 by still refreshing once", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });

    const forceFlags: boolean[] = [];
    let version = 1;
    session.getToken = async (_scope, opts = {}) => {
      forceFlags.push(Boolean(opts.forceRefresh));
      if (opts.forceRefresh) version++;
      return `tok-${version}`;
    };

    const originalFetch = globalThis.fetch;
    const statuses = [429, 401, 200];
    let idx = 0;
    globalThis.fetch = (async () => {
      const status = statuses[idx++] ?? 200;
      const headers = new Headers();
      if (status === 429) headers.set("Retry-After", "0");
      return new Response(JSON.stringify({ ok: true }), { status, headers });
    }) as unknown as typeof fetch;

    try {
      const res = await session.request<{ ok: boolean }>(
        "https://graph.microsoft.com/v1.0/me",
        SCOPES.graphMe,
      );
      expect(res.body.ok).toBe(true);
      expect(forceFlags).toEqual([false, false, true]);
    } finally {
      globalThis.fetch = originalFetch;
    }
  });

  test("refuses to follow 3xx redirects on credentialed requests", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getToken = async () => "tok-1";

    const originalFetch = globalThis.fetch;
    globalThis.fetch = (async () =>
      new Response(null, {
        status: 302,
        headers: { Location: "https://evil.example/steal" },
      })) as unknown as typeof fetch;

    try {
      await expect(
        session.request("https://graph.microsoft.com/v1.0/me", SCOPES.graphMe),
      ).rejects.toThrow(/Refusing to follow HTTP 302 redirect/);
    } finally {
      globalThis.fetch = originalFetch;
    }
  });
});

class FakeWebSocket implements WatchWebSocket {
  readyState = 1; // OPEN
  sent: string[] = [];
  private listeners: Record<string, Array<(ev: never) => void>> = {
    open: [],
    message: [],
    error: [],
    close: [],
  };

  addEventListener(type: "open", listener: () => void): void;
  addEventListener(type: "message", listener: (ev: { data: unknown }) => void): void;
  addEventListener(type: "error", listener: () => void): void;
  addEventListener(type: "close", listener: (ev: { code?: number }) => void): void;
  addEventListener(type: string, listener: (...args: never[]) => void): void {
    this.listeners[type]?.push(listener as (ev: never) => void);
  }

  send(data: string): void {
    this.sent.push(data);
  }

  close(code = 1000): void {
    if (this.readyState === 3) return;
    this.readyState = 3;
    this.emit("close", { code });
  }

  emit(type: string, ev: unknown = {}): void {
    for (const fn of [...(this.listeners[type] ?? [])]) {
      (fn as (arg: unknown) => void)(ev);
    }
  }
}

describe("watchEvents renewal, reconnect, and error resilience", () => {
  test("renews registration periodically, survives bad messages, and reconnects on close with fresh token", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getAuthz = async () => ({
      skypeToken: "sk",
      expiresAt: Date.now() + 3_600_000,
      region: "emea",
      trouterHost: "go-eu.trouter.teams.microsoft.com",
    });

    let tokenCount = 0;
    session.getToken = async () => `ic3-token-${++tokenCount}`;

    let registrationCalls = 0;
    session.request = (async () => {
      registrationCalls++;
      return { status: 200, headers: new Headers(), body: {}, retryAfter: null };
    }) as TeamsSession["request"];

    const sockets: FakeWebSocket[] = [];
    const events: WatchEvent[] = [];
    const ac = new AbortController();

    const watchPromise = watchEvents(session, {
      signal: ac.signal,
      renewIntervalMs: 35,
      pingIntervalMs: 5_000,
      reconnectBaseDelayMs: 20,
      maxReconnectDelayMs: 50,
      createWebSocket: () => {
        const ws = new FakeWebSocket();
        sockets.push(ws);
        return ws;
      },
      onEvent: (ev) => {
        events.push(ev);
        if (events.length >= 2) {
          ac.abort();
        }
      },
    });

    // Wait for first socket
    await Bun.sleep(20);
    expect(sockets).toHaveLength(1);
    const ws1 = sockets[0]!;
    ws1.emit("open");
    ws1.emit("message", { data: "1:::" });
    expect(ws1.sent.some((m) => m.includes("ic3-token-1"))).toBe(true);

    // Trigger trouter.connected -> initial registration + renewal after 35ms
    ws1.emit("message", {
      data: `5:::${JSON.stringify({ name: "trouter.connected", args: [{ surl: "https://surl/1" }] })}`,
    });
    await Bun.sleep(95);
    expect(registrationCalls).toBeGreaterThanOrEqual(2);

    // Send a message with an out-of-range entity AND a valid message
    ws1.emit("message", {
      data: `3:::${JSON.stringify({
        id: 1,
        url: "/v4/f/x/messaging",
        body: JSON.stringify({
          resourceType: "NewMessage",
          resource: {
            id: "1001",
            messagetype: "RichText/Html",
            conversationLink: "https://emea/conversations/19:chat1",
            imdisplayname: "Alice",
            content: "<p>Hello &#1114112; world</p>",
          },
        }),
      })}`,
    });
    await Bun.sleep(10);
    expect(events).toHaveLength(1);
    expect(events[0]?.text).toBe("Hello &#1114112; world");

    // Drop ws1 abnormally -> should reconnect with fresh ic3-token-2
    ws1.readyState = 3;
    ws1.emit("close", { code: 1006 });

    await Bun.sleep(60);
    expect(sockets).toHaveLength(2);
    const ws2 = sockets[1]!;
    ws2.emit("open");
    ws2.emit("message", { data: "1:::" });
    expect(ws2.sent.some((m) => m.includes("ic3-token-2"))).toBe(true);

    ws2.emit("message", {
      data: `3:::${JSON.stringify({
        id: 2,
        url: "/v4/f/x/messaging",
        body: JSON.stringify({
          resourceType: "NewMessage",
          resource: {
            id: "1002",
            messagetype: "RichText/Html",
            conversationLink: "https://emea/conversations/19:chat1",
            imdisplayname: "Bob",
            content: "<p>After reconnect</p>",
          },
        }),
      })}`,
    });

    await watchPromise;
    expect(events).toHaveLength(2);
    expect(events[1]?.text).toBe("After reconnect");
  });

  test("stops immediately on AuthRequiredError instead of reconnecting", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getAuthz = async () => ({
      skypeToken: "sk",
      expiresAt: Date.now() + 3_600_000,
      region: "emea",
      trouterHost: "go-eu.trouter.teams.microsoft.com",
    });
    session.getToken = async () => {
      throw new AuthRequiredError("sign in required");
    };

    await expect(
      watchEvents(session, {
        reconnectBaseDelayMs: 10,
        onEvent: () => {},
      }),
    ).rejects.toThrow(AuthRequiredError);
  });
});

describe("ChatsClient recent paging, channel budgets, and mentions", () => {
  test("does not let 30 active chats starve channels and ranks active channels first", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.store.setToken(scopeKey(SCOPES.ic3), {
      token: "t",
      expiresAt: Date.now() + 3_600_000,
      scopes: [],
    });
    session.getRegion = async () => "emea";

    const now = Date.now();
    const rawConversations = [
      // 30 active chats
      ...Array.from({ length: 30 }, (_, i) => ({
        id: `19:chat-${i}@thread.v2`,
        threadProperties: { threadType: "chat", topic: `Chat ${i}` },
        lastMessage: {
          id: String(now - i * 1000),
          originalarrivaltime: new Date(now - i * 1000).toISOString(),
          messagetype: "Text",
          content: `msg ${i}`,
          imdisplayname: "Alice",
        },
      })),
      // Active channel #28 listed late in Graph but active right now in chatsvc
      {
        id: "19:chan-28@thread.tacv2",
        threadProperties: { threadType: "topic" },
        lastMessage: {
          id: String(now + 5000),
          originalarrivaltime: new Date(now + 5000).toISOString(),
          messagetype: "Text",
          content: "channel hello",
          imdisplayname: "Carol",
        },
      },
    ];

    session.request = (async (url: string) => {
      if (url.includes("/users/ME/conversations?")) {
        return {
          status: 200,
          headers: new Headers(),
          body: { conversations: rawConversations },
          retryAfter: null,
        };
      }
      if (url.includes("graph.microsoft.com/v1.0/me/joinedTeams")) {
        return {
          status: 200,
          headers: new Headers(),
          body: { value: [{ id: "team-1", displayName: "Eng" }] },
          retryAfter: null,
        };
      }
      if (url.includes("/teams/team-1/channels")) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            value: Array.from({ length: 30 }, (_, i) => ({
              id: `19:chan-${i}@thread.tacv2`,
              displayName: `Channel ${i}`,
            })),
          },
          retryAfter: null,
        };
      }
      if (url.includes(encodeURIComponent("19:chan-28@thread.tacv2"))) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            messages: [
              {
                id: String(now + 5000),
                originalarrivaltime: new Date(now + 5000).toISOString(),
                messagetype: "Text",
                content: "Important channel post",
                imdisplayname: "Carol",
              },
            ],
          },
          retryAfter: null,
        };
      }
      return {
        status: 200,
        headers: new Headers(),
        body: { messages: [] },
        retryAfter: null,
      };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    const res = await client.recentMessages({
      since: new Date(now - 3_600_000),
      limit: 10,
    });

    expect(res.messages.some((m) => m.kind === "channel" && m.conversation === "Eng / Channel 28")).toBe(
      true,
    );
    expect(res.truncated).toBe(true);
    expect(res.truncation).toEqual({
      chats_skipped: 5,
      channels_skipped: 5,
    });
  });

  test("flags conversation_list_capped only when a conversation left out was active in the window", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";

    const baseTime = Date.parse("2026-12-14T12:00:00.000Z");
    // 90 chats, newest activity first, one hour apart: more than the 80 recent scans.
    const conversations = Array.from({ length: 90 }, (_, i) => {
      const ts = baseTime - i * 3_600_000;
      return {
        id: `19:c${i}@thread.v2`,
        threadProperties: { threadType: "chat", topic: `Chat ${i}` },
        lastMessage: {
          id: String(ts),
          originalarrivaltime: new Date(ts).toISOString(),
          messagetype: "Text",
          content: `Last in ${i}`,
          imdisplayname: "Alice",
        },
      };
    });

    session.request = (async (url: string) => {
      if (url.includes("/users/ME/conversations?")) {
        return { status: 200, headers: new Headers(), body: { conversations }, retryAfter: null };
      }
      const conv = conversations.find((c) => url.includes(encodeURIComponent(c.id)));
      return {
        status: 200,
        headers: new Headers(),
        body: { messages: conv ? [conv.lastMessage] : [] },
        retryAfter: null,
      };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);

    // Window covers chats 0-2; the 10 left out are all older.
    const narrow = await client.recentMessages({ since: new Date(baseTime - 2.5 * 3_600_000), kinds: ["chat"] });
    expect(narrow.messages).toHaveLength(3);
    expect(narrow.truncation?.conversation_list_capped).toBeUndefined();

    // Window reaches chat 85, which the scan left out.
    const wide = await client.recentMessages({ since: new Date(baseTime - 86 * 3_600_000), kinds: ["chat"] });
    expect(wide.truncated).toBe(true);
    expect(wide.truncation?.conversation_list_capped).toBe(true);
  });

  test("pages past 25 messages in a busy chat using next_cursor", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";

    const baseTime = Date.parse("2026-12-14T12:00:00.000Z");
    // 40 messages newest-first split across two chatsvc pages of 20 each
    const allMsgs = Array.from({ length: 40 }, (_, i) => {
      const ts = baseTime - i * 1000;
      return {
        id: String(ts),
        originalarrivaltime: new Date(ts).toISOString(),
        messagetype: "Text",
        content: `Message #${i + 1}`,
        imdisplayname: "Alice",
      };
    });

    const convId = "19:busy@thread.v2";
    const baseUrl = "https://teams.cloud.microsoft/api/chatsvc/emea/v1/users/ME/conversations";

    session.request = (async (url: string) => {
      if (url.includes("/users/ME/conversations?")) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            conversations: [
              {
                id: convId,
                threadProperties: { threadType: "chat", topic: "Busy Chat" },
                lastMessage: allMsgs[0],
              },
            ],
          },
          retryAfter: null,
        };
      }
      if (url.includes("page=2")) {
        return {
          status: 200,
          headers: new Headers(),
          body: { messages: allMsgs.slice(20, 40) },
          retryAfter: null,
        };
      }
      return {
        status: 200,
        headers: new Headers(),
        body: {
          messages: allMsgs.slice(0, 20),
          _metadata: {
            backwardLink: `${baseUrl}/${encodeURIComponent(convId)}/messages?page=2`,
          },
        },
        retryAfter: null,
      };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    const since = new Date(baseTime - 60_000);

    const p1 = await client.recentMessages({ since, limit: 15, kinds: ["chat"] });
    expect(p1.messages).toHaveLength(15);
    expect(p1.messages[0]?.text).toBe("Message #1");
    expect(p1.messages[14]?.text).toBe("Message #15");
    expect(p1.next_cursor).not.toBeNull();

    const p2 = await client.recentMessages({ cursor: p1.next_cursor!, limit: 15, kinds: ["chat"] });
    expect(p2.messages).toHaveLength(15);
    expect(p2.messages[0]?.text).toBe("Message #16");
    expect(p2.messages[14]?.text).toBe("Message #30");
    expect(p2.next_cursor).not.toBeNull();

    const p3 = await client.recentMessages({ cursor: p2.next_cursor!, limit: 15, kinds: ["chat"] });
    expect(p3.messages).toHaveLength(10);
    expect(p3.messages[0]?.text).toBe("Message #31");
    expect(p3.messages[9]?.text).toBe("Message #40");
    expect(p3.next_cursor).toBeNull();
  });

  test("sendMessage dry-run populates not_mentioned and omits unmatched mentions", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";
    session.store.updateAccount({ userId: "me-1", displayName: "Me" });

    const client = new ChatsClient(session);
    const res = await client.sendMessage({
      conversationId: "19:abc@thread.v2",
      text: "Hello @Ada and `@Bob`",
      mentions: [
        { userId: "ada-1", name: "Ada" },
        { userId: "bob-1", name: "Bob" },
        { userId: "ghost-1", name: "Ghost" },
      ],
      dryRun: true,
    });

    expect(res.mentions).toEqual([{ user_id: "ada-1", name: "Ada" }]);
    expect(res.not_mentioned).toEqual(["Bob", "Ghost"]);
    expect(res.html).toContain("<code>@Bob</code>");
    expect(res.html).toContain('itemid="0">Ada</span>');
  });

  test("sendMessage auto-mentions a member whose display name has doubled spaces", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";
    session.store.updateAccount({ userId: "me-1", displayName: "Me" });

    const client = new ChatsClient(session);
    client.getChatAggregatorInfo = async () => ({
      members: [{ user_id: "jane-1", display_name: "Jane  Doe" }],
    });
    const res = await client.sendMessage({
      conversationId: "19:abc@unq.gbl.spaces",
      text: "Thanks @Jane Doe!",
      dryRun: true,
    });

    expect(res.mentions).toEqual([{ user_id: "jane-1", name: "Jane Doe" }]);
    expect(res.html).toContain('itemid="0">Jane Doe</span>');
  });

  test("recentMessages throws when all conversation retrievals fail", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";

    const now = Date.now();
    session.request = (async (url: string) => {
      if (url.includes("/users/ME/conversations?")) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            conversations: [
              {
                id: "19:chat-a@thread.v2",
                threadProperties: { threadType: "chat", topic: "Chat A" },
                lastMessage: {
                  id: String(now),
                  originalarrivaltime: new Date(now).toISOString(),
                  messagetype: "Text",
                  content: "hi",
                  imdisplayname: "Alice",
                },
              },
              {
                id: "19:chat-b@thread.v2",
                threadProperties: { threadType: "chat", topic: "Chat B" },
                lastMessage: {
                  id: String(now - 1000),
                  originalarrivaltime: new Date(now - 1000).toISOString(),
                  messagetype: "Text",
                  content: "hey",
                  imdisplayname: "Bob",
                },
              },
            ],
          },
          retryAfter: null,
        };
      }
      throw new TeamsApiError(503, url, "Service Unavailable");
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    let caught: unknown;
    try {
      await client.recentMessages({ since: new Date(now - 60_000), kinds: ["chat"] });
    } catch (err) {
      caught = err;
    }
    expect(caught).toBeInstanceOf(TeamsApiError);
    expect((caught as TeamsApiError).status).toBe(503);
  });

  test("recentMessages returns partial results and failed_conversations when some chats fail", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";

    const now = Date.now();
    session.request = (async (url: string) => {
      if (url.includes("/users/ME/conversations?")) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            conversations: [
              {
                id: "19:good@thread.v2",
                threadProperties: { threadType: "chat", topic: "Good Chat" },
                lastMessage: {
                  id: String(now),
                  originalarrivaltime: new Date(now).toISOString(),
                  messagetype: "Text",
                  content: "hello",
                  imdisplayname: "Alice",
                },
              },
              {
                id: "19:bad@thread.v2",
                threadProperties: { threadType: "chat", topic: "Broken Chat" },
                lastMessage: {
                  id: String(now - 1000),
                  originalarrivaltime: new Date(now - 1000).toISOString(),
                  messagetype: "Text",
                  content: "oops",
                  imdisplayname: "Bob",
                },
              },
            ],
          },
          retryAfter: null,
        };
      }
      if (url.includes(encodeURIComponent("19:bad@thread.v2"))) {
        throw new TeamsApiError(503, url, "Service Unavailable");
      }
      return {
        status: 200,
        headers: new Headers(),
        body: {
          messages: [
            {
              id: String(now),
              originalarrivaltime: new Date(now).toISOString(),
              messagetype: "Text",
              content: "Still works",
              imdisplayname: "Alice",
            },
          ],
        },
        retryAfter: null,
      };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    const res = await client.recentMessages({ since: new Date(now - 60_000), kinds: ["chat"] });

    expect(res.messages).toHaveLength(1);
    expect(res.messages[0]?.text).toBe("Still works");
    expect(res.failed_conversations).toHaveLength(1);
    expect(res.failed_conversations?.[0]?.conversation_id).toBe("19:bad@thread.v2");
    expect(res.failed_conversations?.[0]?.status).toBe(503);

    // Terminal formatter still surfaces failure warnings even when messages array is empty
    const formattedEmpty = formatRecentMessages([], null, false, undefined, res.failed_conversations);
    expect(formattedEmpty).toContain("No recent messages.");
    expect(formattedEmpty).toContain("Warning: failed to read 1 conversation(s): Broken Chat");
  });

  test("recentMessages rethrows AuthRequiredError immediately instead of treating it as partial", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";

    const now = Date.now();
    session.request = (async (url: string) => {
      if (url.includes("/users/ME/conversations?")) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            conversations: [
              {
                id: "19:ok@thread.v2",
                threadProperties: { threadType: "chat", topic: "OK" },
                lastMessage: {
                  id: String(now),
                  originalarrivaltime: new Date(now).toISOString(),
                  messagetype: "Text",
                  content: "hi",
                  imdisplayname: "Alice",
                },
              },
              {
                id: "19:authfail@thread.v2",
                threadProperties: { threadType: "chat", topic: "Expired" },
                lastMessage: {
                  id: String(now - 1000),
                  originalarrivaltime: new Date(now - 1000).toISOString(),
                  messagetype: "Text",
                  content: "hi",
                  imdisplayname: "Bob",
                },
              },
            ],
          },
          retryAfter: null,
        };
      }
      if (url.includes(encodeURIComponent("19:authfail@thread.v2"))) {
        throw new AuthRequiredError("Session expired");
      }
      return { status: 200, headers: new Headers(), body: { messages: [] }, retryAfter: null };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    await expect(
      client.recentMessages({ since: new Date(now - 60_000), kinds: ["chat"] }),
    ).rejects.toBeInstanceOf(AuthRequiredError);
  });

  test("recentMessages paginates cleanly at limit 200 with 201 messages", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";

    const baseTime = Date.parse("2026-12-14T12:00:00.000Z");
    const allMsgs = Array.from({ length: 201 }, (_, i) => {
      const ts = baseTime - i * 1000;
      return {
        id: String(ts),
        originalarrivaltime: new Date(ts).toISOString(),
        messagetype: "Text",
        content: `Msg #${i + 1}`,
        imdisplayname: "Alice",
      };
    });

    const convId = "19:busy201@thread.v2";
    const baseUrl = "https://teams.cloud.microsoft/api/chatsvc/emea/v1/users/ME/conversations";

    session.request = (async (url: string) => {
      if (url.includes("/users/ME/conversations?")) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            conversations: [
              {
                id: convId,
                threadProperties: { threadType: "chat", topic: "Busy 201" },
                lastMessage: allMsgs[0],
              },
            ],
          },
          retryAfter: null,
        };
      }
      if (url.includes("page=2")) {
        return {
          status: 200,
          headers: new Headers(),
          body: { messages: allMsgs.slice(200) },
          retryAfter: null,
        };
      }
      return {
        status: 200,
        headers: new Headers(),
        body: {
          messages: allMsgs.slice(0, 200),
          _metadata: {
            backwardLink: `${baseUrl}/${encodeURIComponent(convId)}/messages?page=2`,
          },
        },
        retryAfter: null,
      };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    const since = new Date(baseTime - 300_000);

    const p1 = await client.recentMessages({ since, limit: 200, kinds: ["chat"] });
    expect(p1.messages).toHaveLength(200);
    expect(p1.messages[0]?.text).toBe("Msg #1");
    expect(p1.messages[199]?.text).toBe("Msg #200");
    expect(p1.next_cursor).not.toBeNull();
    expect(p1.truncated).toBeUndefined();

    const p2 = await client.recentMessages({ cursor: p1.next_cursor!, limit: 200, kinds: ["chat"] });
    expect(p2.messages).toHaveLength(1);
    expect(p2.messages[0]?.text).toBe("Msg #201");
    expect(p2.next_cursor).toBeNull();
  });

  test("recentMessages breaks cursor ties using conversation_id without skipping messages", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";

    const sameTime = Date.parse("2026-12-14T12:00:00.000Z");
    const sameId = String(sameTime);
    const convA = "19:conv-a@thread.v2";
    const convB = "19:conv-b@thread.v2";

    session.request = (async (url: string) => {
      if (url.includes("/users/ME/conversations?")) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            conversations: [
              {
                id: convA,
                threadProperties: { threadType: "chat", topic: "Conv A" },
                lastMessage: {
                  id: sameId,
                  originalarrivaltime: new Date(sameTime).toISOString(),
                  messagetype: "Text",
                  content: "From A",
                  imdisplayname: "Alice",
                },
              },
              {
                id: convB,
                threadProperties: { threadType: "chat", topic: "Conv B" },
                lastMessage: {
                  id: sameId,
                  originalarrivaltime: new Date(sameTime).toISOString(),
                  messagetype: "Text",
                  content: "From B",
                  imdisplayname: "Bob",
                },
              },
            ],
          },
          retryAfter: null,
        };
      }
      if (url.includes(encodeURIComponent(convA))) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            messages: [
              {
                id: sameId,
                originalarrivaltime: new Date(sameTime).toISOString(),
                messagetype: "Text",
                content: "From A",
                imdisplayname: "Alice",
              },
            ],
          },
          retryAfter: null,
        };
      }
      return {
        status: 200,
        headers: new Headers(),
        body: {
          messages: [
            {
              id: sameId,
              originalarrivaltime: new Date(sameTime).toISOString(),
              messagetype: "Text",
              content: "From B",
              imdisplayname: "Bob",
            },
          ],
        },
        retryAfter: null,
      };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    const since = new Date(sameTime - 60_000);

    const p1 = await client.recentMessages({ since, limit: 1, kinds: ["chat"] });
    expect(p1.messages).toHaveLength(1);
    expect(p1.messages[0]?.conversation_id).toBe(convB);
    expect(p1.next_cursor).not.toBeNull();

    const p2 = await client.recentMessages({ cursor: p1.next_cursor!, limit: 1, kinds: ["chat"] });
    expect(p2.messages).toHaveLength(1);
    expect(p2.messages[0]?.conversation_id).toBe(convA);
    expect(p2.next_cursor).toBeNull();
  });

  test("recentMessages --unread excludes already-read and unknown channels", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";
    session.store.updateAccount({ userId: "me-1", displayName: "Me" });

    const now = Date.now();
    const unreadChannelId = "19:chan-unread@thread.tacv2";
    const readChannelId = "19:chan-read@thread.tacv2";
    const unknownChannelId = "19:chan-unknown@thread.tacv2";

    session.request = (async (url: string) => {
      if (url.includes("/users/ME/conversations?")) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            conversations: [
              {
                id: unreadChannelId,
                threadProperties: { threadType: "topic" },
                properties: { consumptionhorizon: `${now - 10_000};0;0` },
                lastMessage: {
                  id: String(now),
                  originalarrivaltime: new Date(now).toISOString(),
                  from: "https://emea.ng.msg.teams.microsoft.com/v1/users/ME/contacts/8:orgid:other-1",
                  messagetype: "Text",
                  content: "Unread channel post",
                  imdisplayname: "Carol",
                },
              },
              {
                id: readChannelId,
                threadProperties: { threadType: "topic" },
                properties: { consumptionhorizon: `${now + 5_000};0;0` },
                lastMessage: {
                  id: String(now),
                  originalarrivaltime: new Date(now).toISOString(),
                  from: "https://emea.ng.msg.teams.microsoft.com/v1/users/ME/contacts/8:orgid:other-2",
                  messagetype: "Text",
                  content: "Already read post",
                  imdisplayname: "Dave",
                },
              },
            ],
          },
          retryAfter: null,
        };
      }
      if (url.includes("graph.microsoft.com/v1.0/me/joinedTeams")) {
        return {
          status: 200,
          headers: new Headers(),
          body: { value: [{ id: "team-1", displayName: "Eng" }] },
          retryAfter: null,
        };
      }
      if (url.includes("/teams/team-1/channels")) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            value: [
              { id: unreadChannelId, displayName: "Unread" },
              { id: readChannelId, displayName: "Read" },
              { id: unknownChannelId, displayName: "Unknown" },
            ],
          },
          retryAfter: null,
        };
      }
      if (url.includes(encodeURIComponent(unreadChannelId))) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            messages: [
              {
                id: String(now),
                originalarrivaltime: new Date(now).toISOString(),
                messagetype: "Text",
                content: "Unread channel post",
                imdisplayname: "Carol",
              },
            ],
          },
          retryAfter: null,
        };
      }
      return {
        status: 200,
        headers: new Headers(),
        body: {
          messages: [
            {
              id: String(now),
              originalarrivaltime: new Date(now).toISOString(),
              messagetype: "Text",
              content: "Should not appear when --unread is set",
              imdisplayname: "Dave",
            },
          ],
        },
        retryAfter: null,
      };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    const res = await client.recentMessages({
      since: new Date(now - 60_000),
      unreadOnly: true,
      kinds: ["channel"],
    });

    expect(res.messages).toHaveLength(1);
    expect(res.messages[0]?.conversation_id).toBe(unreadChannelId);
    expect(res.messages[0]?.text).toBe("Unread channel post");
  });

  test("sendMessage refuses to send standalone message when quote-reply target cannot be retrieved", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";
    session.store.updateAccount({ userId: "me-1", displayName: "Me" });

    let postAttempted = false;
    session.request = (async (url: string, _scope: unknown, init?: { method?: string }) => {
      if (init?.method === "POST") {
        postAttempted = true;
      }
      throw new TeamsApiError(404, url, "Not Found");
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    let caught: unknown;
    try {
      await client.sendMessage({
        conversationId: "19:abc@thread.v2",
        text: "Yes, go ahead",
        replyToMessageId: "1700000000000",
      });
    } catch (err) {
      caught = err;
    }

    expect(caught).toBeInstanceOf(TeamsApiError);
    expect((caught as TeamsApiError).status).toBe(404);
    expect((caught as Error).message).toContain("Refusing to send as a standalone message");
    expect(postAttempted).toBe(false);
  });

  test("sendMessage refuses quote-reply when target message lacks sender metadata", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";
    session.store.updateAccount({ userId: "me-1", displayName: "Me" });

    let postAttempted = false;
    session.request = (async (_url: string, _scope: unknown, init?: { method?: string }) => {
      if (init?.method === "POST") {
        postAttempted = true;
      }
      return {
        status: 200,
        headers: new Headers(),
        body: { id: "1700000000000", content: "orphan" },
        retryAfter: null,
      };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    await expect(
      client.sendMessage({
        conversationId: "19:abc@thread.v2",
        text: "Yes",
        replyToMessageId: "1700000000000",
      }),
    ).rejects.toThrow("missing sender metadata");
    expect(postAttempted).toBe(false);
  });

  test("sendMessage dry-run validates images and includes attachment preview metadata", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";
    session.store.updateAccount({ userId: "me-1", displayName: "Me" });

    const client = new ChatsClient(session);

    // Invalid image bytes rejected on dry-run
    await expect(
      client.sendMessage({
        conversationId: "19:abc@thread.v2",
        text: "Chart attached",
        images: [{ bytes: new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]), filename: "bad.png" }],
        dryRun: true,
      }),
    ).rejects.toThrow("valid PNG, JPEG, GIF, or WebP");

    // Empty image rejected on dry-run
    await expect(
      client.sendMessage({
        conversationId: "19:abc@thread.v2",
        text: "Empty attached",
        images: [{ bytes: new Uint8Array(0), filename: "empty.png" }],
        dryRun: true,
      }),
    ).rejects.toThrow("Image size must be between");

    // Valid PNG header accepted on dry-run with metadata + preview HTML
    const pngBytes = new Uint8Array([
      0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d,
    ]);
    const res = await client.sendMessage({
      conversationId: "19:abc@thread.v2",
      text: "Chart attached",
      images: [{ bytes: pngBytes, filename: "chart.png" }],
      dryRun: true,
    });

    expect(res.dry_run).toBe(true);
    expect(res.images_uploaded).toBe(0);
    expect(res.images).toEqual([{ filename: "chart.png", mime_type: "image/png", bytes: 12 }]);
    expect(res.html).toContain('src="dry-run://chart.png"');
  });

  test("sendMessage constructs blockquote and qtdMsgs when quote-reply target succeeds", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";
    session.store.updateAccount({ userId: "me-1", displayName: "Me" });

    let postedBody: Record<string, unknown> | undefined;
    session.request = (async (_url: string, _scope: unknown, init?: { method?: string; body?: unknown }) => {
      if (init?.method === "POST") {
        postedBody = init.body as Record<string, unknown>;
        return {
          status: 201,
          headers: new Headers(),
          body: { OriginalArrivalTime: 1700000001000 },
          retryAfter: null,
        };
      }
      return {
        status: 200,
        headers: new Headers(),
        body: {
          id: "1700000000000",
          originalarrivaltime: "2026-12-14T10:00:00.000Z",
          from: "https://emea.ng.msg.teams.microsoft.com/v1/users/ME/contacts/8:orgid:alice-1",
          imdisplayname: "Alice",
          messagetype: "Text",
          content: "Should we ship?",
        },
        retryAfter: null,
      };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    const res = await client.sendMessage({
      conversationId: "19:abc@thread.v2",
      text: "Yes, go ahead",
      replyToMessageId: "1700000000000",
    });

    expect(res.message_id).toBe("1700000001000");
    expect(String(postedBody?.content)).toContain('<blockquote itemscope="" itemtype="http://schema.skype.com/Reply"');
    const props = postedBody?.properties as Record<string, unknown>;
    const qtd = JSON.parse(String(props.qtdMsgs)) as Array<{ messageId: string; sender: string }>;
    expect(qtd).toHaveLength(1);
    expect(qtd[0]?.messageId).toBe("1700000000000");
    expect(qtd[0]?.sender).toBe("8:orgid:alice-1");
  });

  test("recentMessages reports conversation_list_capped when >80 chats exist", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";

    const now = Date.now();
    const rawConversations = Array.from({ length: 85 }, (_, i) => ({
      id: `19:chat-${i}@thread.v2`,
      threadProperties: { threadType: "chat", topic: `Chat ${i}` },
      lastMessage: {
        id: String(now - i * 1000),
        originalarrivaltime: new Date(now - i * 1000).toISOString(),
        messagetype: "Text",
        content: `msg ${i}`,
        imdisplayname: "Alice",
      },
    }));

    session.request = (async (url: string) => {
      if (url.includes("/users/ME/conversations?")) {
        return {
          status: 200,
          headers: new Headers(),
          body: { conversations: rawConversations },
          retryAfter: null,
        };
      }
      return { status: 200, headers: new Headers(), body: { messages: [] }, retryAfter: null };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    const res = await client.recentMessages({
      since: new Date(now - 3_600_000),
      kinds: ["chat"],
    });

    expect(res.truncated).toBe(true);
    expect(res.truncation).toEqual({
      conversation_list_capped: true,
      chats_skipped: 55,
    });
  });

  test("listChannels caps concurrent teamChannels requests to 5", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });

    const teams = Array.from({ length: 12 }, (_, i) => ({
      id: `team-${i}`,
      displayName: `Team ${i}`,
    }));

    let inFlight = 0;
    let maxInFlight = 0;

    session.request = (async (url: string) => {
      if (url.includes("/me/joinedTeams")) {
        return { status: 200, headers: new Headers(), body: { value: teams }, retryAfter: null };
      }
      inFlight++;
      maxInFlight = Math.max(maxInFlight, inFlight);
      await Bun.sleep(15);
      inFlight--;
      const teamId = url.split("/teams/")[1]?.split("/")[0] ?? "team";
      return {
        status: 200,
        headers: new Headers(),
        body: { value: [{ id: `19:${teamId}@thread.tacv2`, displayName: "General" }] },
        retryAfter: null,
      };
    }) as TeamsSession["request"];

    const channels = await new ChatsClient(session).listChannels();
    expect(channels).toHaveLength(12);
    expect(maxInFlight).toBeLessThanOrEqual(5);
    expect(maxInFlight).toBeGreaterThan(1);
  });

  test("readMessages rejects non-numeric --before IDs before making network calls", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";
    let called = false;
    session.request = (async () => {
      called = true;
      return { status: 200, headers: new Headers(), body: { messages: [] }, retryAfter: null };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    await expect(
      client.readMessages({ conversationId: "19:abc@thread.v2", beforeMessageId: "not-numeric" }),
    ).rejects.toThrow("Expected a numeric Teams message ID");
    expect(called).toBe(false);
  });

  test("getMessageImage fails cleanly on empty/null response body", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";
    session.request = (async () => ({
      status: 200,
      headers: new Headers(),
      body: null,
      retryAfter: null,
    })) as TeamsSession["request"];

    await expect(
      new ChatsClient(session).getMessageImage({
        conversationId: "19:abc@thread.v2",
        messageId: "1700000000000",
        imageId: "img-1",
      }),
    ).rejects.toThrow("not found or returned an empty response");
  });
});

describe("ChatsClient.editMessage", () => {
  const ME = "https://emea.ng.msg.teams.microsoft.com/v1/users/ME/contacts/8:orgid:me-1";
  const QUOTE =
    '<blockquote itemscope itemtype="http://schema.skype.com/Reply" itemid="1700000000000">' +
    '<strong itemprop="mri" itemid="8:orgid:alice-1">Alice</strong><p itemprop="preview">Ship?</p></blockquote>';
  const IMAGE =
    '<img itemtype="http://schema.skype.com/AMSImage" src="https://eu-api.asm.skype.com/v1/objects/img-9/views/imgo" itemid="img-9">';

  function setup(original: Record<string, unknown>) {
    const session = new TeamsSession({ configDir: makeTempDir() });
    session.getRegion = async () => "emea";
    session.store.updateAccount({ userId: "me-1", displayName: "Me" });
    const puts: Array<{ url: string; body: Record<string, any> }> = [];
    session.request = (async (url: string, _scope: unknown, init?: { method?: string; body?: any }) => {
      if (init?.method) puts.push({ url, body: init.body });
      return {
        status: 200,
        headers: new Headers(),
        body: init?.method
          ? null
          : { id: "1700000001000", from: ME, imdisplayname: "Me", messagetype: "RichText/Html", ...original },
        retryAfter: null,
      };
    }) as TeamsSession["request"];
    const client = new ChatsClient(session);
    client.getChatAggregatorInfo = async () => ({ members: [] });
    return { client, puts };
  }

  const edit = { conversationId: "19:abc@thread.v2", messageId: "1700000001000", text: "**new**" };

  test("replaces the text and carries over quote, images, files and subject", async () => {
    const { client, puts } = setup({
      clientmessageid: "42",
      content: `${QUOTE}<p>old ${IMAGE}<img itemtype="http://schema.skype.com/Emoji" src="https://x/emoticons/smile"></p>`,
      amsreferences: ["img-9"],
      properties: {
        subject: "Weekly",
        files: '[{"fileName":"a.pdf"}]',
        cards: [],
        qtdMsgs: [{ messageId: 1700000000000, sender: "8:orgid:alice-1", time: 1700000000000, validationResult: "Valid" }],
      },
    });

    const res = await client.editMessage(edit);

    expect(res.previous_text).toBe("old");
    expect(res.images_kept).toBe(1);
    expect(puts).toHaveLength(1);
    expect(puts[0]!.url).toEndWith("/19%3Aabc%40thread.v2/messages/1700000001000");
    const { body } = puts[0]!;
    expect(body.content).toBe(`${QUOTE}<p><strong>new</strong></p><p>${IMAGE}</p>`);
    expect(body.clientmessageid).toBe("42");
    expect(body.amsreferences).toEqual(["img-9"]);
    expect(body.properties.subject).toBe("Weekly");
    expect(body.properties.files).toBe('[{"fileName":"a.pdf"}]');
    expect(body.properties.cards).toBe("[]");
    expect(JSON.parse(body.properties.qtdMsgs)).toEqual([
      { messageId: "1700000000000", sender: "8:orgid:alice-1", time: 1700000000000 },
    ]);
  });

  test("addresses channel replies through their thread and re-mentions people by name", async () => {
    const { client, puts } = setup({
      content: "<p>hi</p>",
      properties: {
        mentions: JSON.stringify([
          { displayName: "Jane Doe", mri: "8:orgid:jane-1" },
          { displayName: "General", mri: "19:general@thread.tacv2" },
        ]),
      },
    });

    const res = await client.editMessage({
      ...edit,
      conversationId: "19:chan@thread.tacv2",
      threadRootId: "1700000000500",
      text: "Thanks @Jane Doe in @General",
    });

    expect(res.mentions).toEqual([{ user_id: "jane-1", name: "Jane Doe" }]);
    expect(puts[0]!.url).toContain(encodeURIComponent("19:chan@thread.tacv2;messageid=1700000000500"));
    expect(JSON.parse(puts[0]!.body.properties.mentions)[0].mri).toBe("8:orgid:jane-1");
  });

  test("dry-run returns the HTML without editing", async () => {
    const { client, puts } = setup({ content: "<p>old</p>" });
    const res = await client.editMessage({ ...edit, dryRun: true });
    expect(res).toMatchObject({ dry_run: true, html: "<p><strong>new</strong></p>", previous_text: "old" });
    expect(puts).toHaveLength(0);
  });

  test.each([
    ["someone else's message", { from: "8:orgid:alice-1" }, {}, "only edit your own"],
    ["a deleted message", { properties: { deletetime: 1 } }, {}, "missing or deleted"],
    ["a call recording", { messagetype: "RichText/Media_CallRecording" }, {}, "only regular text"],
    ["a forwarded message", { properties: { forwardedMessages: '[{"originalMessageId":"1"}]' } }, {}, "only regular text"],
    ["empty text", {}, { text: "  " }, "cannot be empty"],
    ["a non-numeric message ID", {}, { messageId: "../x" }, "Invalid message ID"],
  ])("refuses %s", async (_label, original, opts, message) => {
    const { client, puts } = setup({ content: "<p>old</p>", ...original });
    await expect(client.editMessage({ ...edit, ...opts })).rejects.toThrow(message);
    expect(puts).toHaveLength(0);
  });
});

describe("Profile directory protection", () => {
  test("refuses to purge unmanaged --profile directories and never marks non-empty external dirs", () => {
    const configDir = makeTempDir();
    const foreignDir = makeTempDir();
    const userFile = join(foreignDir, "Local State");
    writeFileSync(userFile, "important chrome data", "utf8");

    expect(prepareProfileDir(foreignDir, false)).toBe(false);
    expect(existsSync(join(foreignDir, PROFILE_MARKER_FILENAME))).toBe(false);

    const store = new TokenStore(configDir, foreignDir);
    expect(store.isManagedProfile()).toBe(false);
    expect(() => store.purgeProfile()).toThrow(/not created by teams-cli/);
    expect(existsSync(userFile)).toBe(true);
  });

  test("marks and allows purging newly created custom profiles and default profiles", () => {
    const configDir = makeTempDir();
    const customDir = join(makeTempDir(), "fresh-profile");

    expect(prepareProfileDir(customDir, false)).toBe(true);
    expect(existsSync(join(customDir, PROFILE_MARKER_FILENAME))).toBe(true);

    const customStore = new TokenStore(configDir, customDir);
    expect(customStore.isManagedProfile()).toBe(true);
    customStore.purgeProfile();
    expect(existsSync(customDir)).toBe(false);

    // Default profile dir without marker (legacy) is still purgeable, unless it is a symlink
    const defaultStore = new TokenStore(configDir);
    mkdirSync(defaultStore.profileDir, { recursive: true });
    expect(defaultStore.isManagedProfile()).toBe(true);
    defaultStore.purgeProfile();
    expect(existsSync(defaultStore.profileDir)).toBe(false);

    const targetDir = makeTempDir();
    symlinkSync(targetDir, defaultStore.profileDir);
    expect(defaultStore.isManagedProfile()).toBe(false);
    expect(() => defaultStore.purgeProfile()).toThrow(/not created by teams-cli/);
    expect(existsSync(targetDir)).toBe(true);
  });
});

describe("AmsClient download security and streaming limits", () => {
  test("isAllowedExternalImageUrl allows only known HTTPS image CDNs", () => {
    expect(isAllowedExternalImageUrl("https://media.giphy.com/media/abc/giphy.gif")).toBe(true);
    expect(isAllowedExternalImageUrl("https://media.tenor.com/xyz/cat.gif")).toBe(true);
    expect(isAllowedExternalImageUrl("https://statics.teams.cdn.office.net/evergreen/a.png")).toBe(
      true,
    );

    expect(isAllowedExternalImageUrl("http://media.giphy.com/a.gif")).toBe(false);
    expect(isAllowedExternalImageUrl("https://169.254.169.254/latest/meta-data/")).toBe(false);
    expect(isAllowedExternalImageUrl("https://internal.corp.local/secret.png")).toBe(false);
    expect(isAllowedExternalImageUrl("https://evil-giphy.com/a.gif")).toBe(false);
    expect(isAllowedExternalImageUrl("https://user:pass@media.giphy.com/a.gif")).toBe(false);
    expect(isAllowedExternalImageUrl("https://media.giphy.com:8443/a.gif")).toBe(false);
  });

  test("downloadImage refuses untrusted hosts and external redirects without following them", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    const ams = new AmsClient(session);

    const originalFetch = globalThis.fetch;
    let fetchCalls = 0;
    globalThis.fetch = (async (_input: RequestInfo | URL, init?: RequestInit) => {
      fetchCalls++;
      expect(init?.redirect).toBe("manual");
      return new Response(null, {
        status: 302,
        headers: { Location: "https://169.254.169.254/latest/meta-data/" },
      });
    }) as unknown as typeof fetch;

    try {
      await expect(ams.downloadImage("https://internal.corp.local/secret.png")).rejects.toThrow(
        /untrusted external host/,
      );
      expect(fetchCalls).toBe(0);

      await expect(ams.downloadImage("https://media.giphy.com/media/1/giphy.gif")).rejects.toThrow(
        /Refusing to follow HTTP 302 redirect/,
      );
      expect(fetchCalls).toBe(1);
    } finally {
      globalThis.fetch = originalFetch;
    }
  });

  test("readResponseBytesWithLimit rejects oversized Content-Length and oversized streams", async () => {
    const declaredBig = new Response("small", {
      headers: { "content-length": "1000" },
    });
    await expect(readResponseBytesWithLimit(declaredBig, 100)).rejects.toThrow(
      /exceeds 100 byte limit/,
    );

    let chunksSent = 0;
    const stream = new ReadableStream<Uint8Array>({
      pull(controller) {
        chunksSent++;
        if (chunksSent > 10) {
          controller.close();
          return;
        }
        controller.enqueue(new Uint8Array(64));
      },
    });
    const streamedBig = new Response(stream);
    await expect(readResponseBytesWithLimit(streamedBig, 100)).rejects.toThrow(
      /exceeds 100 byte limit/,
    );
    expect(chunksSent).toBeLessThanOrEqual(3);
  });
});

describe("TeamsSession 429 retry idempotency", () => {
  test("does not retry non-idempotent POST on 429, but retries idempotent POST", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getToken = async () => "tok-1";

    const originalFetch = globalThis.fetch;
    let fetchCalls = 0;
    globalThis.fetch = (async () => {
      fetchCalls++;
      if (fetchCalls === 1) {
        return new Response("throttled", { status: 429, headers: { "Retry-After": "0" } });
      }
      return new Response(JSON.stringify({ id: "ev-1" }), { status: 201 });
    }) as unknown as typeof fetch;

    try {
      await expect(
        session.request("https://graph.microsoft.com/v1.0/me/events", SCOPES.graphCalendars, {
          method: "POST",
          body: { subject: "Sync" },
        }),
      ).rejects.toThrow(TeamsApiError);
      expect(fetchCalls).toBe(1);

      fetchCalls = 0;
      const res = await session.request<{ id: string }>(
        "https://teams.cloud.microsoft/api/chatsvc/emea/v1/users/ME/conversations/19:a/messages",
        SCOPES.ic3,
        {
          method: "POST",
          idempotent: true,
          body: { clientmessageid: "123", content: "hi" },
        },
      );
      expect(res.body.id).toBe("ev-1");
      expect(fetchCalls).toBe(2);
    } finally {
      globalThis.fetch = originalFetch;
    }
  });
});

describe("watchEvents frame serialization", () => {
  test("serializes frames arriving while trouter.connected is awaiting registration", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getToken = async () => "ic3-tok";
    session.getAuthz = async () => ({
      skypeToken: "skype-tok",
      expiresAt: Date.now() + 3_600_000,
      region: "emea",
      trouterHost: "trouter2-azsc-a-euno.trouter.teams.microsoft.com",
    });

    const timeline: string[] = [];
    session.request = (async (url: string) => {
      if (url.includes("registrar")) {
        timeline.push("register-start");
        await Bun.sleep(40);
        timeline.push("register-end");
      }
      return { status: 200, headers: new Headers(), body: {}, retryAfter: null };
    }) as TeamsSession["request"];

    const listeners: Record<string, Array<(ev: unknown) => void>> = {};
    const emit = (type: string, ev: unknown = {}) => {
      for (const fn of listeners[type] ?? []) fn(ev);
    };
    const fakeWs: WatchWebSocket = {
      readyState: WebSocket.OPEN,
      send() {},
      close() {},
      addEventListener(type: string, fn: (ev: never) => void) {
        (listeners[type] ??= []).push(fn as (ev: unknown) => void);
      },
    };

    const ac = new AbortController();
    const events: WatchEvent[] = [];

    const run = watchEvents(session, {
      once: true,
      signal: ac.signal,
      createWebSocket: () => fakeWs,
      onEvent: (ev) => {
        timeline.push("event");
        events.push(ev);
      },
    });

    await Bun.sleep(10);
    emit("open");
    // Deliver trouter.connected and an immediate message frame back-to-back
    emit("message", {
      data: `5:::${JSON.stringify({ name: "trouter.connected", args: [{ surl: "https://trouter/s" }] })}`,
    });
    emit("message", {
      data: `3:::${JSON.stringify({
        id: 7,
        url: "/v1/users/ME/messaging",
        body: JSON.stringify({
          resourceType: "NewMessage",
          resource: {
            id: "1700000000001",
            conversationLink: "https://emea.ng.msg.teams.microsoft.com/v1/users/ME/conversations/19:c@thread.v2",
            messagetype: "Text",
            content: "hello",
            imdisplayname: "Alice",
          },
        }),
      })}`,
    });

    await run;
    expect(events).toHaveLength(1);
    expect(timeline).toEqual(["register-start", "register-end", "event"]);
  });
});
