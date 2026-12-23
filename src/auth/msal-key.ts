/**
 * MSAL.js encrypts its localStorage cache with a key stored in the session cookie
 * `msal.cache.encryption`. Because session cookies vanish when the browser closes,
 * we give that cookie a 90-day expiry so subsequent headless launches keep the cache
 * intact without prompting for sign-in again.
 */

export const MSAL_KEY_COOKIE = "msal.cache.encryption";
export const KEY_LIFETIME_SECS = 90 * 24 * 60 * 60;

const CARRIED_FIELDS = [
  "name",
  "value",
  "path",
  "secure",
  "httpOnly",
  "sameSite",
  "priority",
  "partitionKey",
  "sourceScheme",
  "sourcePort",
] as const;

export interface CdpCookie {
  name?: string;
  value?: string;
  domain?: string;
  path?: string;
  expires?: number;
  secure?: boolean;
  httpOnly?: boolean;
  sameSite?: string;
  priority?: string;
  partitionKey?: unknown;
  sourceScheme?: string;
  sourcePort?: number;
  [key: string]: unknown;
}

export interface CdpCookieParam {
  name: string;
  value: string;
  url?: string;
  domain?: string;
  path?: string;
  expires: number;
  secure?: boolean;
  httpOnly?: boolean;
  sameSite?: string;
  priority?: string;
  partitionKey?: unknown;
  sourceScheme?: string;
  sourcePort?: number;
}

/** Turns a cookie read over CDP into one that `Storage.setCookies` stores identically. */
export function toCookieParam(cookie: CdpCookie, domain: string, expires: number): CdpCookieParam {
  const param: Record<string, unknown> = { expires };
  for (const field of CARRIED_FIELDS) {
    if (cookie[field] !== undefined) {
      param[field] = cookie[field];
    }
  }
  if (domain.startsWith(".")) {
    param.domain = domain;
  } else {
    // Host-only cookies must use `url` rather than `domain` so Chrome keeps them host-only.
    param.url = `https://${domain}${typeof cookie.path === "string" ? cookie.path : "/"}`;
  }
  return param as unknown as CdpCookieParam;
}

export function persistedKeyCookies(
  cookies: CdpCookie[],
  nowSecs: number = Math.floor(Date.now() / 1000),
): CdpCookieParam[] | null {
  const expires = nowSecs + KEY_LIFETIME_SECS;
  const candidates = cookies
    .filter((cookie) => cookie.name === MSAL_KEY_COOKIE)
    .sort((a, b) => {
      const aDomain = typeof a.domain === "string" && a.domain.startsWith(".") ? 1 : 0;
      const bDomain = typeof b.domain === "string" && b.domain.startsWith(".") ? 1 : 0;
      return aDomain - bDomain;
    });

  const seen = new Set<string>();
  const result: CdpCookieParam[] = [];

  for (const cookie of candidates) {
    if (typeof cookie.domain !== "string" || !cookie.domain) continue;
    const path = typeof cookie.path === "string" ? cookie.path : "/";
    const partitionKey =
      cookie.partitionKey !== undefined ? JSON.stringify(cookie.partitionKey) : "";
    const dedupKey = `${cookie.domain.replace(/^\.+/, "")}|${path}|${partitionKey}`;
    if (seen.has(dedupKey)) continue;
    seen.add(dedupKey);

    result.push(toCookieParam(cookie, cookie.domain, expires));
  }

  return result.length > 0 ? result : null;
}

/**
 * Checks whether the browser profile holds a non-expired persistent Microsoft Entra
 * SSO cookie (`ESTSAUTHPERSISTENT` on `login.microsoftonline.com`), indicating that
 * a silent top-level SSO bounce may succeed without interactive sign-in.
 */
export function hasPersistentEntraSsoCookie(
  cookies: readonly CdpCookie[],
  nowSecs: number = Math.floor(Date.now() / 1000),
): boolean {
  return cookies.some((cookie) => {
    if (cookie.name !== "ESTSAUTHPERSISTENT" || !cookie.value) return false;
    const domain = (cookie.domain ?? "").toLowerCase().replace(/^\.+/, "");
    if (domain !== "login.microsoftonline.com") return false;
    return typeof cookie.expires === "number" && cookie.expires > nowSecs;
  });
}
