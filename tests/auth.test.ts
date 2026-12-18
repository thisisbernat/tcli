import { describe, expect, test } from "bun:test";
import { buildChromeArgs, majorFromVersionOutput } from "../src/auth/browser";
import { isLoginUrl, isTeamsAppUrl } from "../src/auth/cdp";
import { KEY_LIFETIME_SECS, MSAL_KEY_COOKIE, persistedKeyCookies } from "../src/auth/msal-key";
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
    const session = new TeamsSession({ configDir: "/tmp/tcli-test-getregion-auth" });
    session.getAuthz = async () => {
      throw new AuthRequiredError("Teams session needs interactive sign-in. Run `tcli auth login`.");
    };

    await expect(session.getRegion()).rejects.toBeInstanceOf(AuthRequiredError);
  });

  test("falls back to DEFAULT_REGION on non-auth errors", async () => {
    const session = new TeamsSession({ configDir: "/tmp/tcli-test-getregion-api" });
    session.getAuthz = async () => {
      throw new TeamsApiError(500, "https://teams.cloud.microsoft/api/authsvc/v1.0/authz", "boom");
    };

    expect(await session.getRegion()).toBe(DEFAULT_REGION);
  });
});
