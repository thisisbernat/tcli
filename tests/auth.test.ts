import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, test } from "bun:test";
import { buildChromeArgs, majorFromVersionOutput, type ManagedBrowser } from "../src/auth/browser";
import { isLoginUrl, isTeamsAppUrl } from "../src/auth/cdp";
import {
  KEY_LIFETIME_SECS,
  MSAL_KEY_COOKIE,
  hasPersistentEntraSsoCookie,
  persistedKeyCookies,
} from "../src/auth/msal-key";
import { buildMsalAcquireExpression, type MsalAcquireResult } from "../src/auth/msal-script";
import { SCOPES, mayCarryCredentials, resolveScopeAlias } from "../src/auth/scopes";
import {
  AuthRequiredError,
  DEFAULT_REGION,
  TeamsApiError,
  TeamsSession,
  extractRegionFromChatService,
} from "../src/auth/session";
import { decodeJwtClaims } from "../src/auth/store";

describe("msal_key cookie persistence", () => {
  const NOW = 1_800_000_000;

  test("extends host-only msal.cache.encryption cookie by 90 days and keeps host-only via url", () => {
    const cookies = [
      {
        name: MSAL_KEY_COOKIE,
        value: '{"id":"k1","key":"secret"}',
        domain: "teams.cloud.microsoft",
        path: "/",
        expires: -1,
        size: 40,
        httpOnly: false,
        secure: true,
        session: true,
        sameSite: "None",
        priority: "Medium",
        sourceScheme: "Secure",
        sourcePort: 443,
      },
      {
        name: "other",
        value: "ignored",
        domain: ".microsoft.com",
        path: "/",
      },
    ];
    const params = persistedKeyCookies(cookies, NOW);
    expect(params).not.toBeNull();
    expect(params).toHaveLength(1);
    const c = params![0]!;
    expect(c.name).toBe(MSAL_KEY_COOKIE);
    expect(c.url).toBe("https://teams.cloud.microsoft/");
    expect(c.domain).toBeUndefined();
    expect(c.expires).toBe(NOW + KEY_LIFETIME_SECS);
    expect((c as unknown as Record<string, unknown>).size).toBeUndefined();
    expect((c as unknown as Record<string, unknown>).session).toBeUndefined();
  });

  test("host-only cookie wins over stale domain duplicate", () => {
    const cookies = [
      {
        name: MSAL_KEY_COOKIE,
        value: "stale",
        domain: ".teams.cloud.microsoft",
        path: "/",
      },
      {
        name: MSAL_KEY_COOKIE,
        value: "fresh",
        domain: "teams.cloud.microsoft",
        path: "/",
      },
    ];
    const params = persistedKeyCookies(cookies, NOW);
    expect(params).toHaveLength(1);
    expect(params![0]!.value).toBe("fresh");
    expect(params![0]!.url).toBe("https://teams.cloud.microsoft/");
  });

  test("returns null when no MSAL key cookie is present", () => {
    expect(persistedKeyCookies([{ name: "foo", value: "bar", domain: "teams.cloud.microsoft" }], NOW)).toBeNull();
  });

  test("hasPersistentEntraSsoCookie detects valid non-expired ESTSAUTHPERSISTENT on login.microsoftonline.com", () => {
    expect(
      hasPersistentEntraSsoCookie(
        [
          {
            name: "ESTSAUTHPERSISTENT",
            value: "opaque",
            domain: ".login.microsoftonline.com",
            expires: NOW + 3600,
          },
        ],
        NOW,
      ),
    ).toBe(true);
    expect(
      hasPersistentEntraSsoCookie(
        [
          {
            name: "ESTSAUTHPERSISTENT",
            value: "opaque",
            domain: ".login.microsoftonline.com",
            expires: NOW - 10,
          },
        ],
        NOW,
      ),
    ).toBe(false);
    expect(
      hasPersistentEntraSsoCookie(
        [
          {
            name: "ESTSAUTH",
            value: "opaque",
            domain: ".login.microsoftonline.com",
            expires: -1,
          },
        ],
        NOW,
      ),
    ).toBe(false);
    expect(
      hasPersistentEntraSsoCookie(
        [
          {
            name: "ESTSAUTHPERSISTENT",
            value: "opaque",
            domain: "evil.login.microsoftonline.com",
            expires: NOW + 3600,
          },
        ],
        NOW,
      ),
    ).toBe(false);
  });
});

describe("URL security guards", () => {
  test("mayCarryCredentials allows trusted Microsoft hosts and MCAS proxy", () => {
    expect(mayCarryCredentials("https://graph.microsoft.com/v1.0/me")).toBe(true);
    expect(mayCarryCredentials("https://teams.cloud.microsoft/api/chatsvc/emea/v1/users/ME/conversations")).toBe(true);
    expect(mayCarryCredentials("https://teams.cloud.microsoft.mcas.ms/api/authsvc/v1.0/authz")).toBe(true);
    expect(mayCarryCredentials("https://contoso-my.sharepoint.com/_api/v2.1/drives/1")).toBe(true);
    expect(mayCarryCredentials("https://substrate.office.com/searchservice/api/v2/query")).toBe(true);
  });

  test("mayCarryCredentials blocks untrusted hosts, http, and embedded credentials", () => {
    expect(mayCarryCredentials("http://graph.microsoft.com/v1.0/me")).toBe(false);
    expect(mayCarryCredentials("https://graph.microsoft.com.evil.example/v1.0/me")).toBe(false);
    expect(mayCarryCredentials("https://user:pass@graph.microsoft.com/v1.0/me")).toBe(false);
    expect(mayCarryCredentials("https://evil.example/api")).toBe(false);
  });

  test("isTeamsAppUrl and isLoginUrl match exact origins", () => {
    expect(isTeamsAppUrl("https://teams.cloud.microsoft/v2/")).toBe(true);
    expect(isTeamsAppUrl("https://teams.cloud.microsoft.mcas.ms/")).toBe(true);
    expect(isTeamsAppUrl("https://teams.cloud.microsoft.evil.example/")).toBe(false);
    expect(isTeamsAppUrl("http://teams.cloud.microsoft/")).toBe(false);

    expect(isLoginUrl("https://login.microsoftonline.com/common/oauth2")).toBe(true);
    expect(isLoginUrl("https://login.microsoftonline.com.evil.example/")).toBe(false);
  });
});

describe("browser & session helpers", () => {
  test("buildChromeArgs includes mute-audio and HardwareMediaKeyHandling", () => {
    const args = buildChromeArgs({
      port: 9222,
      profileDir: "/tmp/profile",
      headless: true,
      userAgent: "Mozilla/5.0 Chrome/140.0.0.0",
      startUrl: "https://teams.cloud.microsoft/",
    });
    expect(args).toContain("--mute-audio");
    const disableFeat = args.find((a) => a.startsWith("--disable-features="));
    expect(disableFeat).toBeDefined();
    expect(disableFeat).toContain("HardwareMediaKeyHandling");
    expect(args).toContain("--headless=new");
  });

  test("majorFromVersionOutput extracts highest Chromium major", () => {
    expect(majorFromVersionOutput("Google Chrome 138.0.7204.92")).toBe(138);
    expect(majorFromVersionOutput("Helium 0.21.3.1 (Chromium 157.0.8103.78)")).toBe(157);
  });

  test("extractRegionFromChatService parses regional host or path", () => {
    expect(extractRegionFromChatService("https://emea.ng.msg.teams.microsoft.com")).toBe("emea");
    expect(extractRegionFromChatService("https://amer.ng.msg.teams.microsoft.com/v1")).toBe("amer");
    expect(extractRegionFromChatService("https://teams.cloud.microsoft/api/chatsvc/apac/v1")).toBe("apac");
  });

  test("decodeJwtClaims decodes base64url JWT payload", () => {
    const payload = Buffer.from(JSON.stringify({ oid: "user-1", tid: "tenant-1", exp: 1900000000 })).toString("base64url");
    const claims = decodeJwtClaims(`eyJhbGciOiJSUzI1NiJ9.${payload}.sig`);
    expect(claims?.oid).toBe("user-1");
    expect(claims?.tid).toBe("tenant-1");
    expect(claims?.exp).toBe(1900000000);
  });

  test("resolveScopeAlias handles known aliases and https URLs", () => {
    expect(resolveScopeAlias("graph").resource).toBe("https://graph.microsoft.com");
    expect(resolveScopeAlias("ic3").resource).toBe("https://ic3.teams.office.com");
    expect(resolveScopeAlias("https://contoso.sharepoint.com").name).toBe(".default");
    expect(() => resolveScopeAlias("unknown-resource")).toThrow();
  });
});

async function evalMsalScript(
  storage: Record<string, string>,
  scopes = [SCOPES.spacesAuthz, SCOPES.ic3],
): Promise<MsalAcquireResult> {
  const keys = Object.keys(storage);
  const localStorage = {
    get length() {
      return keys.length;
    },
    key(index: number) {
      return keys[index] ?? null;
    },
    getItem(key: string) {
      return Object.prototype.hasOwnProperty.call(storage, key) ? storage[key]! : null;
    },
  };
  const window = {};
  const document = { cookie: "", visibilityState: "visible" };
  const location = { href: "https://teams.cloud.microsoft/" };
  const expr = buildMsalAcquireExpression({
    scopes,
    marginMs: 120_000,
    forceRefresh: false,
  });
  const runner = new Function(
    "localStorage",
    "window",
    "document",
    "location",
    `return (${expr});`,
  );
  return (await runner(localStorage, window, document, location)) as MsalAcquireResult;
}

describe("MSAL page script sign-in detection", () => {
  const OID = "92637ef7-918e-4545-8246-e20f853c1736";
  const TID = "bb62e839-87f4-4ac7-87c8-e8cbc498f8a8";
  const ACTIVE_KEY = "msal.5e3ce6c0-2b1f-4285-8d4b-75ee78787346.active-account-filters";

  test("flags needsLogin and refreshError on UserAuthState InteractionRequired even with no refresh tokens", async () => {
    const result = await evalMsalScript({
      [ACTIVE_KEY]: JSON.stringify({ homeAccountId: `${OID}.${TID}` }),
      [`tmp.auth.v1.${OID}.UserAuthState.UserAuthState`]: JSON.stringify({
        item: {
          state: "InteractionRequired",
          reason: "InteractionRequired",
          customError: { errorCode: "InteractionRequired" },
        },
      }),
    });

    expect(result.needsLogin).toBe(true);
    expect(result.page.refreshTokenCount).toBe(0);
    expect(result.results[0]?.token).toBeNull();
    expect(result.results[0]?.refreshError).toContain("InteractionRequired");
  });

  test("flags needsLogin and refreshError on UserAuthState LoginError with no refresh tokens", async () => {
    const result = await evalMsalScript({
      [ACTIVE_KEY]: JSON.stringify({ homeAccountId: `${OID}.${TID}` }),
      [`tmp.auth.v1.${OID}.UserAuthState.UserAuthState`]: JSON.stringify({
        item: { state: "LoginError", reason: "LoginError" },
      }),
    });

    expect(result.needsLogin).toBe(true);
    expect(result.results[0]?.refreshError).toContain("LoginError");
  });

  test("ignores UserAuthState for a different account when activeHome is known", async () => {
    const otherOid = "11111111-1111-1111-1111-111111111111";
    const result = await evalMsalScript({
      [ACTIVE_KEY]: JSON.stringify({ homeAccountId: `${OID}.${TID}` }),
      [`tmp.auth.v1.${otherOid}.UserAuthState.UserAuthState`]: JSON.stringify({
        item: { state: "InteractionRequired", reason: "InteractionRequired" },
      }),
    });

    expect(result.needsLogin).toBe(false);
    expect(result.results[0]?.refreshError).toBeNull();
  });

  test("still returns fresh AccessToken even if UserAuthState carries an old error", async () => {
    const futureExp = Math.floor(Date.now() / 1000) + 3600;
    const result = await evalMsalScript(
      {
        [ACTIVE_KEY]: JSON.stringify({ homeAccountId: `${OID}.${TID}` }),
        [`tmp.auth.v1.${OID}.UserAuthState.UserAuthState`]: JSON.stringify({
          item: { state: "InteractionRequired" },
        }),
        "msal.2|token": JSON.stringify({
          credentialType: "AccessToken",
          tokenType: "Bearer",
          homeAccountId: `${OID}.${TID}`,
          realm: TID,
          expiresOn: String(futureExp),
          target: "https://api.spaces.skype.com/Authorization.ReadWrite",
          secret: "fresh-token",
        }),
      },
      [SCOPES.spacesAuthz],
    );

    expect(result.results[0]?.token).toBe("fresh-token");
  });
});

describe("TeamsSession.getRegion", () => {
  test("rethrows AuthRequiredError instead of swallowing it and falling back to default region", async () => {
    const session = new TeamsSession({ configDir: "/tmp/teams-cli-test-getregion-auth" });
    session.getAuthz = async () => {
      throw new AuthRequiredError("Teams session needs interactive sign-in. Run `teams auth login`.");
    };

    await expect(session.getRegion()).rejects.toBeInstanceOf(AuthRequiredError);
  });

  test("falls back to DEFAULT_REGION on non-auth errors", async () => {
    const session = new TeamsSession({ configDir: "/tmp/teams-cli-test-getregion-api" });
    session.getAuthz = async () => {
      throw new TeamsApiError(500, "https://teams.cloud.microsoft/api/authsvc/v1.0/authz", "boom");
    };

    expect(await session.getRegion()).toBe(DEFAULT_REGION);
  });
});

function makeFakeJwt(payload: Record<string, unknown>): string {
  const encoded = Buffer.from(JSON.stringify(payload)).toString("base64url");
  return `eyJhbGciOiJSUzI1NiJ9.${encoded}.sig`;
}

describe("TeamsSession.login stale-session recovery and browser-close handling", () => {
  test("clears stale Teams origin state and reloads when needsLogin is true even if a 24h token remains", async () => {
    const configDir = mkdtempSync(join(tmpdir(), "teams-cli-login-reset-"));
    const clearedOrigins: string[] = [];
    const navigatedUrls: string[] = [];
    let msalEvalCount = 0;
    let closed = false;

    const futureExp = Math.floor(Date.now() / 1000) + 3600;
    const freshJwt = makeFakeJwt({
      oid: "user-1",
      tid: "tenant-1",
      name: "Test User",
      upn: "test@example.com",
      exp: futureExp,
    });

    const server = Bun.serve({
      port: 0,
      fetch(req, srv) {
        const url = new URL(req.url);
        if (url.pathname === "/json/list") {
          return Response.json([
            {
              id: "page-1",
              type: "page",
              url: "https://teams.cloud.microsoft/",
              webSocketDebuggerUrl: `ws://127.0.0.1:${srv.port}/ws`,
            },
          ]);
        }
        if (url.pathname === "/ws" && srv.upgrade(req)) {
          return undefined;
        }
        return new Response("not found", { status: 404 });
      },
      websocket: {
        message(ws, raw) {
          const msg = JSON.parse(String(raw)) as {
            id: number;
            method: string;
            params?: Record<string, unknown>;
          };
          if (msg.method === "Runtime.evaluate") {
            const expr = String(msg.params?.expression ?? "");
            if (expr.includes("localStorage.clear")) {
              ws.send(JSON.stringify({ id: msg.id, result: { result: { value: null } } }));
              return;
            }
            msalEvalCount++;
            if (msalEvalCount === 1) {
              // Stale session: needsLogin=true with a still-valid 24h spacesAuthz token
              ws.send(
                JSON.stringify({
                  id: msg.id,
                  result: {
                    result: {
                      value: {
                        activeHome: "user-1.tenant-1",
                        homeTenant: "tenant-1",
                        needsLogin: true,
                        page: {
                          url: "https://teams.cloud.microsoft/",
                          visibility: "visible",
                          plain: 1,
                          sealed: 0,
                          opened: 0,
                          refreshTokenCount: 0,
                        },
                        results: [
                          {
                            resource: SCOPES.spacesAuthz.resource,
                            scope: SCOPES.spacesAuthz.name,
                            token: freshJwt,
                            expiresOn: futureExp * 1000,
                            scopes: ["Authorization.ReadWrite"],
                            refreshError: null,
                          },
                          {
                            resource: SCOPES.ic3.resource,
                            scope: SCOPES.ic3.name,
                            token: null,
                            expiresOn: 0,
                            scopes: [],
                            refreshError: "interaction_required: Teams web asks to sign in again (InteractionRequired)",
                          },
                        ],
                      },
                    },
                  },
                }),
              );
              return;
            }
            ws.send(
              JSON.stringify({
                id: msg.id,
                result: {
                  result: {
                    value: {
                      activeHome: "user-1.tenant-1",
                      homeTenant: "tenant-1",
                      needsLogin: false,
                      page: {
                        url: "https://teams.cloud.microsoft/",
                        visibility: "visible",
                        plain: 2,
                        sealed: 1,
                        opened: 1,
                        refreshTokenCount: 1,
                      },
                      results: [
                        {
                          resource: SCOPES.graphDefault.resource,
                          scope: SCOPES.graphDefault.name,
                          token: freshJwt,
                          expiresOn: futureExp * 1000,
                          scopes: [".default"],
                          refreshError: null,
                        },
                        {
                          resource: SCOPES.ic3.resource,
                          scope: SCOPES.ic3.name,
                          token: freshJwt,
                          expiresOn: futureExp * 1000,
                          scopes: ["Teams.AccessAsUser.All"],
                          refreshError: null,
                        },
                      ],
                    },
                  },
                },
              }),
            );
            return;
          }
          if (msg.method === "Storage.clearDataForOrigin") {
            clearedOrigins.push(String(msg.params?.origin ?? ""));
            ws.send(JSON.stringify({ id: msg.id, result: {} }));
            return;
          }
          if (msg.method === "Page.navigate") {
            navigatedUrls.push(String(msg.params?.url ?? ""));
            ws.send(JSON.stringify({ id: msg.id, result: { frameId: "f1" } }));
            return;
          }
          if (msg.method === "Storage.getCookies") {
            ws.send(JSON.stringify({ id: msg.id, result: { cookies: [] } }));
            return;
          }
          ws.send(JSON.stringify({ id: msg.id, result: {} }));
        },
      },
    });

    try {
      const session = new TeamsSession({ configDir });
      session.getAuthz = async () => ({
        skypeToken: "skype",
        expiresAt: Date.now() + 3600_000,
        region: "emea",
      });

      const statuses: string[] = [];
      const result = await session.login({
        timeoutMs: 15_000,
        onStatus: (m) => statuses.push(m),
        launchBrowser: async (): Promise<ManagedBrowser> => ({
          endpoint: `http://127.0.0.1:${server.port}`,
          port: server.port!,
          headless: false,
          hasExited: () => false,
          close: async () => {
            closed = true;
          },
        }),
      });

      expect(msalEvalCount).toBe(2);
      expect(clearedOrigins).toContain("https://teams.cloud.microsoft");
      expect(clearedOrigins).toContain("https://teams.microsoft.com");
      expect(clearedOrigins.some((o) => o.includes("login.microsoftonline.com"))).toBe(false);
      expect(navigatedUrls).toEqual(["https://teams.cloud.microsoft/"]);
      expect(result.tokenCount).toBe(2);
      expect(statuses.some((s) => s.includes("clearing stale Teams cache"))).toBe(true);
      expect(closed).toBe(true);
    } finally {
      server.stop(true);
      rmSync(configDir, { recursive: true, force: true });
    }
  });

  test("aborts login immediately when the managed browser process exits", async () => {
    const configDir = mkdtempSync(join(tmpdir(), "teams-cli-login-exit-"));
    let exited = false;

    try {
      const session = new TeamsSession({ configDir });
      const startedAt = Date.now();
      await expect(
        session.login({
          timeoutMs: 30_000,
          onStatus: () => {},
          launchBrowser: async (): Promise<ManagedBrowser> => {
            setTimeout(() => {
              exited = true;
            }, 50);
            return {
              endpoint: "http://127.0.0.1:1",
              port: 1,
              headless: false,
              hasExited: () => exited,
              close: async () => {},
            };
          },
        }),
      ).rejects.toThrow(/Browser window was closed before Microsoft Teams sign-in completed/);
      expect(Date.now() - startedAt).toBeLessThan(5_000);
    } finally {
      rmSync(configDir, { recursive: true, force: true });
    }
  });

  test("aborts login and closes browser when all page targets are closed (macOS red close button)", async () => {
    const configDir = mkdtempSync(join(tmpdir(), "teams-cli-login-nopages-"));
    let listCalls = 0;
    let closed = false;

    const server = Bun.serve({
      port: 0,
      fetch(req) {
        const url = new URL(req.url);
        if (url.pathname === "/json/list") {
          listCalls++;
          if (listCalls === 1) {
            return Response.json([
              { id: "page-1", type: "page", url: "https://login.microsoftonline.com/common" },
            ]);
          }
          return Response.json([
            { id: "sw-1", type: "service_worker", url: "https://teams.cloud.microsoft/sw.js" },
          ]);
        }
        return new Response("not found", { status: 404 });
      },
    });

    try {
      const session = new TeamsSession({ configDir });
      const startedAt = Date.now();
      await expect(
        session.login({
          timeoutMs: 30_000,
          onStatus: () => {},
          launchBrowser: async (): Promise<ManagedBrowser> => ({
            endpoint: `http://127.0.0.1:${server.port}`,
            port: server.port!,
            headless: false,
            hasExited: () => false,
            close: async () => {
              closed = true;
            },
          }),
        }),
      ).rejects.toThrow(/Browser window was closed before Microsoft Teams sign-in completed/);
      expect(closed).toBe(true);
      expect(Date.now() - startedAt).toBeLessThan(5_000);
    } finally {
      server.stop(true);
      rmSync(configDir, { recursive: true, force: true });
    }
  });
});

describe("TeamsSession headless silent top-level SSO bounce", () => {
  test("recovers silently through login.microsoftonline.com when ESTSAUTHPERSISTENT is valid", async () => {
    const configDir = mkdtempSync(join(tmpdir(), "teams-cli-sso-bounce-ok-"));
    const clearedOrigins: string[] = [];
    const navigatedUrls: string[] = [];
    const persistedCookieNames: string[] = [];
    let phase: "stale" | "login-redirect" | "recovered" = "stale";
    let loginPollCount = 0;

    const futureExp = Math.floor(Date.now() / 1000) + 3600;
    const freshJwt = makeFakeJwt({
      oid: "user-1",
      tid: "tenant-1",
      name: "Test User",
      upn: "test@example.com",
      exp: futureExp,
    });

    const server = Bun.serve({
      port: 0,
      fetch(req, srv) {
        const url = new URL(req.url);
        if (url.pathname === "/json/list") {
          if (phase === "login-redirect") {
            loginPollCount++;
            if (loginPollCount >= 2) {
              phase = "recovered";
            }
            return Response.json([
              {
                id: "page-1",
                type: "page",
                url: "https://login.microsoftonline.com/common/oauth2/v2.0/authorize?prompt=none",
                webSocketDebuggerUrl: `ws://127.0.0.1:${srv.port}/ws`,
              },
            ]);
          }
          return Response.json([
            {
              id: "page-1",
              type: "page",
              url: "https://teams.cloud.microsoft/",
              webSocketDebuggerUrl: `ws://127.0.0.1:${srv.port}/ws`,
            },
          ]);
        }
        if (url.pathname === "/ws" && srv.upgrade(req)) {
          return undefined;
        }
        return new Response("not found", { status: 404 });
      },
      websocket: {
        message(ws, raw) {
          const msg = JSON.parse(String(raw)) as {
            id: number;
            method: string;
            params?: Record<string, unknown>;
          };
          if (msg.method === "Runtime.evaluate") {
            const expr = String(msg.params?.expression ?? "");
            if (expr.includes("localStorage.clear")) {
              ws.send(JSON.stringify({ id: msg.id, result: { result: { value: null } } }));
              return;
            }
            if (phase === "stale") {
              ws.send(
                JSON.stringify({
                  id: msg.id,
                  result: {
                    result: {
                      value: {
                        activeHome: "user-1.tenant-1",
                        homeTenant: "tenant-1",
                        needsLogin: true,
                        page: {
                          url: "https://teams.cloud.microsoft/",
                          visibility: "visible",
                          plain: 1,
                          sealed: 0,
                          opened: 0,
                          refreshTokenCount: 0,
                        },
                        results: [
                          {
                            resource: SCOPES.ic3.resource,
                            scope: SCOPES.ic3.name,
                            token: null,
                            expiresOn: 0,
                            scopes: [],
                            refreshError: "interaction_required: Teams web asks to sign in again (InteractionRequired)",
                          },
                        ],
                      },
                    },
                  },
                }),
              );
              return;
            }
            ws.send(
              JSON.stringify({
                id: msg.id,
                result: {
                  result: {
                    value: {
                      activeHome: "user-1.tenant-1",
                      homeTenant: "tenant-1",
                      needsLogin: false,
                      page: {
                        url: "https://teams.cloud.microsoft/",
                        visibility: "visible",
                        plain: 1,
                        sealed: 1,
                        opened: 1,
                        refreshTokenCount: 1,
                      },
                      results: [
                        {
                          resource: SCOPES.ic3.resource,
                          scope: SCOPES.ic3.name,
                          token: freshJwt,
                          expiresOn: futureExp * 1000,
                          scopes: ["Teams.AccessAsUser.All"],
                          refreshError: null,
                        },
                      ],
                    },
                  },
                },
              }),
            );
            return;
          }
          if (msg.method === "Storage.getCookies") {
            ws.send(
              JSON.stringify({
                id: msg.id,
                result: {
                  cookies: [
                    {
                      name: "ESTSAUTHPERSISTENT",
                      value: "persistent-sso",
                      domain: ".login.microsoftonline.com",
                      expires: futureExp + 86400 * 89,
                    },
                    {
                      name: MSAL_KEY_COOKIE,
                      value: '{"id":"k2","key":"secret"}',
                      domain: "teams.cloud.microsoft",
                      path: "/",
                      expires: -1,
                    },
                  ],
                },
              }),
            );
            return;
          }
          if (msg.method === "Storage.setCookies") {
            const cookies = (msg.params?.cookies as Array<{ name?: string }>) ?? [];
            for (const c of cookies) {
              if (c.name) persistedCookieNames.push(c.name);
            }
            ws.send(JSON.stringify({ id: msg.id, result: {} }));
            return;
          }
          if (msg.method === "Storage.clearDataForOrigin") {
            clearedOrigins.push(String(msg.params?.origin ?? ""));
            ws.send(JSON.stringify({ id: msg.id, result: {} }));
            return;
          }
          if (msg.method === "Page.navigate") {
            navigatedUrls.push(String(msg.params?.url ?? ""));
            phase = "login-redirect";
            ws.send(JSON.stringify({ id: msg.id, result: { frameId: "f1" } }));
            return;
          }
          ws.send(JSON.stringify({ id: msg.id, result: {} }));
        },
      },
    });

    try {
      const session = new TeamsSession({
        configDir,
        loginBounceGraceMs: 5_000,
        launchBrowser: async (): Promise<ManagedBrowser> => ({
          endpoint: `http://127.0.0.1:${server.port}`,
          port: server.port!,
          headless: true,
          hasExited: () => false,
          close: async () => {},
        }),
      });
      session.store.hasProfile = () => true;

      const token = await session.getToken(SCOPES.ic3);
      expect(token).toBe(freshJwt);
      expect(clearedOrigins).toContain("https://teams.cloud.microsoft");
      expect(clearedOrigins).toContain("https://teams.microsoft.com");
      expect(clearedOrigins.some((o) => o.includes("login.microsoftonline.com"))).toBe(false);
      expect(navigatedUrls).toEqual(["https://teams.cloud.microsoft/"]);
      expect(loginPollCount).toBeGreaterThanOrEqual(2);
      expect(persistedCookieNames).toContain(MSAL_KEY_COOKIE);
    } finally {
      server.stop(true);
      rmSync(configDir, { recursive: true, force: true });
    }
  });

  test("skips SSO bounce and fails immediately when ESTSAUTHPERSISTENT is absent", async () => {
    const configDir = mkdtempSync(join(tmpdir(), "teams-cli-sso-bounce-nocookie-"));
    let clearCalls = 0;

    const server = Bun.serve({
      port: 0,
      fetch(req, srv) {
        const url = new URL(req.url);
        if (url.pathname === "/json/list") {
          return Response.json([
            {
              id: "page-1",
              type: "page",
              url: "https://teams.cloud.microsoft/",
              webSocketDebuggerUrl: `ws://127.0.0.1:${srv.port}/ws`,
            },
          ]);
        }
        if (url.pathname === "/ws" && srv.upgrade(req)) {
          return undefined;
        }
        return new Response("not found", { status: 404 });
      },
      websocket: {
        message(ws, raw) {
          const msg = JSON.parse(String(raw)) as { id: number; method: string };
          if (msg.method === "Runtime.evaluate") {
            ws.send(
              JSON.stringify({
                id: msg.id,
                result: {
                  result: {
                    value: {
                      activeHome: "user-1.tenant-1",
                      homeTenant: "tenant-1",
                      needsLogin: true,
                      page: {
                        url: "https://teams.cloud.microsoft/",
                        visibility: "visible",
                        plain: 1,
                        sealed: 0,
                        opened: 0,
                        refreshTokenCount: 0,
                      },
                      results: [
                        {
                          resource: SCOPES.ic3.resource,
                          scope: SCOPES.ic3.name,
                          token: null,
                          expiresOn: 0,
                          scopes: [],
                          refreshError: "interaction_required: Teams web asks to sign in again (InteractionRequired)",
                        },
                      ],
                    },
                  },
                },
              }),
            );
            return;
          }
          if (msg.method === "Storage.getCookies") {
            ws.send(JSON.stringify({ id: msg.id, result: { cookies: [] } }));
            return;
          }
          if (msg.method === "Storage.clearDataForOrigin") {
            clearCalls++;
            ws.send(JSON.stringify({ id: msg.id, result: {} }));
            return;
          }
          ws.send(JSON.stringify({ id: msg.id, result: {} }));
        },
      },
    });

    try {
      const session = new TeamsSession({
        configDir,
        loginBounceGraceMs: 1_000,
        launchBrowser: async (): Promise<ManagedBrowser> => ({
          endpoint: `http://127.0.0.1:${server.port}`,
          port: server.port!,
          headless: true,
          hasExited: () => false,
          close: async () => {},
        }),
      });
      session.store.hasProfile = () => true;

      await expect(session.getToken(SCOPES.ic3)).rejects.toBeInstanceOf(AuthRequiredError);
      expect(clearCalls).toBe(0);
    } finally {
      server.stop(true);
      rmSync(configDir, { recursive: true, force: true });
    }
  });

  test("fails with AuthRequiredError if SSO bounce stalls on interactive login page", async () => {
    const configDir = mkdtempSync(join(tmpdir(), "teams-cli-sso-bounce-mfa-"));
    let phase: "stale" | "mfa-prompt" = "stale";
    const futureExp = Math.floor(Date.now() / 1000) + 3600;

    const server = Bun.serve({
      port: 0,
      fetch(req, srv) {
        const url = new URL(req.url);
        if (url.pathname === "/json/list") {
          return Response.json([
            {
              id: "page-1",
              type: "page",
              url:
                phase === "stale"
                  ? "https://teams.cloud.microsoft/"
                  : "https://login.microsoftonline.com/common/oauth2/v2.0/authorize",
              webSocketDebuggerUrl: `ws://127.0.0.1:${srv.port}/ws`,
            },
          ]);
        }
        if (url.pathname === "/ws" && srv.upgrade(req)) {
          return undefined;
        }
        return new Response("not found", { status: 404 });
      },
      websocket: {
        message(ws, raw) {
          const msg = JSON.parse(String(raw)) as {
            id: number;
            method: string;
            params?: Record<string, unknown>;
          };
          if (msg.method === "Runtime.evaluate") {
            const expr = String(msg.params?.expression ?? "");
            if (expr.includes("localStorage.clear")) {
              ws.send(JSON.stringify({ id: msg.id, result: { result: { value: null } } }));
              return;
            }
            ws.send(
              JSON.stringify({
                id: msg.id,
                result: {
                  result: {
                    value: {
                      activeHome: "user-1.tenant-1",
                      homeTenant: "tenant-1",
                      needsLogin: true,
                      page: {
                        url: "https://teams.cloud.microsoft/",
                        visibility: "visible",
                        plain: 1,
                        sealed: 0,
                        opened: 0,
                        refreshTokenCount: 0,
                      },
                      results: [
                        {
                          resource: SCOPES.ic3.resource,
                          scope: SCOPES.ic3.name,
                          token: null,
                          expiresOn: 0,
                          scopes: [],
                          refreshError: "interaction_required: Teams web asks to sign in again (InteractionRequired)",
                        },
                      ],
                    },
                  },
                },
              }),
            );
            return;
          }
          if (msg.method === "Storage.getCookies") {
            ws.send(
              JSON.stringify({
                id: msg.id,
                result: {
                  cookies: [
                    {
                      name: "ESTSAUTHPERSISTENT",
                      value: "persistent-sso",
                      domain: ".login.microsoftonline.com",
                      expires: futureExp + 86400 * 89,
                    },
                  ],
                },
              }),
            );
            return;
          }
          if (msg.method === "Page.navigate") {
            phase = "mfa-prompt";
            ws.send(JSON.stringify({ id: msg.id, result: { frameId: "f1" } }));
            return;
          }
          ws.send(JSON.stringify({ id: msg.id, result: {} }));
        },
      },
    });

    try {
      const session = new TeamsSession({
        configDir,
        loginBounceGraceMs: 600,
        launchBrowser: async (): Promise<ManagedBrowser> => ({
          endpoint: `http://127.0.0.1:${server.port}`,
          port: server.port!,
          headless: true,
          hasExited: () => false,
          close: async () => {},
        }),
      });
      session.store.hasProfile = () => true;

      await expect(session.getToken(SCOPES.ic3)).rejects.toThrow(
        /Teams redirected to the Microsoft login page/,
      );
    } finally {
      server.stop(true);
      rmSync(configDir, { recursive: true, force: true });
    }
  });
});
