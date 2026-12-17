import { describe, expect, test } from "bun:test";
import { PresenceClient, parsePresence, statusMessageHtml } from "../src/api/presence";
import type { ApiRequestOptions, TeamsSession } from "../src/auth/session";
import { parsePresenceState } from "../src/cli-options";
import { formatPresence } from "../src/format";

const MRI = "8:orgid:00000000-0000-0000-0000-000000000001";
const NOW = Date.parse("2026-12-17T12:00:00Z");

function fakeSession() {
  const calls: Array<{ path: string; opts: ApiRequestOptions }> = [];
  const session = {
    request: async (url: string, _scope: unknown, opts: ApiRequestOptions = {}) => {
      calls.push({ path: new URL(url).pathname, opts });
      return { status: 200, headers: new Headers(), body: null, retryAfter: null };
    },
  } as unknown as TeamsSession;
  return { client: new PresenceClient(session), calls };
}

describe("presence parsing", () => {
  test("reads a manual state and an HTML status message", () => {
    const view = parsePresence(
      [
        {
          mri: MRI,
          presence: {
            availability: "BeRightBack",
            activity: "BeRightBack",
            lastActiveTime: "2026-12-17T11:49:21Z",
            forcedAvailability: { availability: "BeRightBack", expiry: "2026-12-24T11:49:21Z" },
            note: { message: "<p>Q&amp;A</p>", expiry: "9999-12-31T00:00:00.000Z" },
            calendarData: { isOutOfOffice: false },
          },
        },
      ],
      MRI,
      NOW,
    );
    expect(view).toEqual({
      availability: "BeRightBack",
      activity: "BeRightBack",
      out_of_office: false,
      last_active_at: "2026-12-17T11:49:21Z",
      manual_state: { availability: "BeRightBack", expires_at: "2026-12-24T11:49:21Z" },
      status_message: { text: "Q&A" },
    });
    expect(formatPresence(view)).toContain("set manually");
  });

  test("drops an expired message and reports an automatic state", () => {
    const view = parsePresence(
      [
        {
          mri: MRI,
          presence: {
            availability: "Busy",
            activity: "InACall",
            note: { message: "old", expiry: "2026-12-17T11:00:00Z" },
          },
        },
      ],
      MRI,
      NOW,
    );
    expect(view.status_message).toBeUndefined();
    expect(view.manual_state).toBeUndefined();
    expect(formatPresence(view)).toBe("Busy (InACall) · automatic");
  });

  test("fails when Teams returns no presence for the user", () => {
    expect(() => parsePresence([], MRI)).toThrow("did not return your presence");
    expect(() => parsePresence(null, MRI)).toThrow("did not return your presence");
  });
});

describe("presence requests", () => {
  test("sets state and message with one shared expiry", async () => {
    const { client, calls } = fakeSession();
    const expiresAt = new Date(Date.now() + 3_600_000);
    await client.set({ state: "dnd", message: "a < b\nback soon", expiresAt });
    const expiry = expiresAt.toISOString();
    expect(calls).toEqual([
      {
        path: "/v1/me/forceavailability/",
        opts: {
          method: "PUT",
          body: { availability: "DoNotDisturb", desiredExpirationTime: expiry },
        },
      },
      {
        path: "/v1/me/publishnote",
        opts: { method: "PUT", body: { message: "<p>a &lt; b</p><p>back soon</p>", expiry } },
      },
    ]);
  });

  test("offline carries OffWork, and a message alone leaves the state untouched", async () => {
    const offline = fakeSession();
    await offline.client.set({ state: "offline" });
    expect(offline.calls.map((c) => c.opts.body)).toEqual([
      { availability: "Offline", activity: "OffWork" },
    ]);

    const note = fakeSession();
    await note.client.set({ message: "hi" });
    expect(note.calls.map((c) => c.opts.body)).toEqual([
      { message: "<p>hi</p>", expiry: "9999-12-31T00:00:00.000Z" },
    ]);
  });

  test("clearing sends a bodyless state reset and an empty note", async () => {
    const { client, calls } = fakeSession();
    await client.clearState();
    await client.clearMessage();
    expect(calls[0]?.path).toBe("/v1/me/forceavailability/");
    expect(calls[0]?.opts.body).toBeUndefined();
    expect(calls[1]?.opts.body).toEqual({ message: "" });
  });

  test("rejects invalid input before sending anything", async () => {
    const { client, calls } = fakeSession();
    await expect(client.set({})).rejects.toThrow("Nothing to set");
    await expect(client.set({ state: "busy", message: "  " })).rejects.toThrow("empty");
    await expect(client.set({ state: "busy", expiresAt: new Date(0) })).rejects.toThrow("future");
    await expect(client.set({ state: "busy", message: "x".repeat(2000) })).rejects.toThrow("too long");
    expect(calls).toEqual([]);
  });
});

test("parsePresenceState accepts short and Teams names, case-insensitively", () => {
  expect(parsePresenceState("Busy")).toBe("busy");
  expect(parsePresenceState("DoNotDisturb")).toBe("dnd");
  expect(parsePresenceState("be-right-back")).toBe("brb");
  expect(() => parsePresenceState("sleeping")).toThrow("use one of");
});

test("statusMessageHtml escapes markup", () => {
  expect(statusMessageHtml(" <b>x</b> ")).toBe("<p>&lt;b&gt;x&lt;/b&gt;</p>");
});
