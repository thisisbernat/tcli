import { afterEach, describe, expect, test } from "bun:test";
import { mkdtempSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { ChatsClient } from "../src/api/chats";
import { watchEvents, type WatchEvent, type WatchWebSocket } from "../src/api/realtime";
import { waitForCdpReady } from "../src/auth/browser";
import { SCOPES, scopeKey } from "../src/auth/scopes";
import { AuthRequiredError, TeamsSession } from "../src/auth/session";
import { TokenStore, withFileLock } from "../src/auth/store";

const tempDirs: string[] = [];

function makeTempDir(): string {
  const dir = mkdtempSync(join(tmpdir(), "tcli-test-"));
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
});
