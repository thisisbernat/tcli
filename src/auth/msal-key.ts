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

    const param: Record<string, unknown> = {};
    for (const field of CARRIED_FIELDS) {
      if (cookie[field] !== undefined) {
        param[field] = cookie[field];
      }
    }
    if (cookie.domain.startsWith(".")) {
      param.domain = cookie.domain;
    } else {
      // Host-only cookies must use `url` rather than `domain` so Chrome keeps them host-only.
      param.url = `https://${cookie.domain}${path}`;
    }
    param.expires = expires;
    result.push(param as unknown as CdpCookieParam);
  }

  return result.length > 0 ? result : null;
}
