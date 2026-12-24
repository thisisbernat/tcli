import { launchBrowser, type ManagedBrowser } from "./browser";
import {
  CdpConnection,
  TEAMS_ORIGINS,
  TEAMS_START_URL,
  findLoginTab,
  findTeamsTab,
  hasLoginTab,
  listTargets,
  openTab,
} from "./cdp";
import { buildMsalAcquireExpression, type MsalAcquireResult } from "./msal-script";
import {
  CORE_PREFETCH_SCOPES,
  SCOPES,
  mayCarryCredentials,
  scopeKey,
  type Scope,
} from "./scopes";
import { TokenStore, decodeJwtClaims, withFileLock, type CachedAuthz } from "./store";

export const DEFAULT_REGION = "emea";
export const DEFAULT_TROUTER_HOST = "go-eu.trouter.teams.microsoft.com";
const REFRESH_MARGIN_MS = 120_000;
const MAX_THROTTLE_RETRIES = 3;
const DEFAULT_LOGIN_BOUNCE_GRACE_MS = 10_000;

export class AuthRequiredError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "AuthRequiredError";
  }
}

export class TeamsApiError extends Error {
  readonly status: number;
  readonly url: string;
  readonly body: unknown;

  constructor(status: number, url: string, body: unknown, messageOverride?: string) {
    const detail = extractErrorMessage(body);
    super(messageOverride ?? `Teams API error HTTP ${status} (${url})${detail ? `: ${detail}` : ""}`);
    this.name = "TeamsApiError";
    this.status = status;
    this.url = url;
    this.body = body;
  }
}

function extractErrorMessage(body: unknown): string {
  if (!body) return "";
  if (typeof body === "string") return body.slice(0, 300);
  if (typeof body === "object") {
    const obj = body as Record<string, unknown>;
    if (obj.error && typeof obj.error === "object") {
      const err = obj.error as Record<string, unknown>;
      if (typeof err.message === "string") return err.message;
    }
    if (typeof obj.message === "string") return obj.message;
    if (typeof obj.error_description === "string") return obj.error_description.split(/\r?\n/)[0] ?? "";
    if (typeof obj.error === "string") return obj.error;
  }
  return "";
}

export interface SessionOptions {
  endpoint?: string;
  browserPath?: string;
  configDir?: string;
  profileDir?: string;
  tenant?: string;
  verbose?: boolean;
  launchBrowser?: typeof launchBrowser;
  loginBounceGraceMs?: number;
}

export interface ApiRequestOptions {
  method?: "GET" | "POST" | "PUT" | "PATCH" | "DELETE";
  headers?: Record<string, string>;
  body?: unknown;
  rawBody?: string | Uint8Array;
  /**
   * Whether the request is safe to retry on HTTP 429.
   * Defaults to true for GET/PUT/DELETE and false for POST/PATCH.
   */
  idempotent?: boolean;
}

export interface ApiResponse<T = unknown> {
  status: number;
  headers: Headers;
  body: T;
  retryAfter: string | null;
}

export class TeamsSession {
  readonly store: TokenStore;
  readonly endpoint?: string;
  readonly browserPath?: string;
  readonly tenant?: string;
  readonly verbose: boolean;
  private readonly browserLauncher: typeof launchBrowser;
  private readonly loginBounceGraceMs: number;

  constructor(opts: SessionOptions = {}) {
    this.store = new TokenStore(opts.configDir, opts.profileDir);
    this.endpoint = opts.endpoint || process.env.TEAMS_CLI_ENDPOINT || undefined;
    this.browserPath = opts.browserPath || process.env.TEAMS_CLI_BROWSER || undefined;
    this.tenant = opts.tenant || process.env.TEAMS_CLI_TENANT || undefined;
    this.verbose = Boolean(opts.verbose);
    this.browserLauncher = opts.launchBrowser ?? launchBrowser;
    this.loginBounceGraceMs = opts.loginBounceGraceMs ?? DEFAULT_LOGIN_BOUNCE_GRACE_MS;
  }

  private log(msg: string): void {
    if (this.verbose) {
      console.error(`[teams-cli] ${msg}`);
    }
  }

  /**
   * Interactive login: opens a visible browser window to Teams, waits for MSAL tokens,
   * persists the `msal.cache.encryption` cookie for 90 days, prefetches core tokens, and exits.
   */
  async login(
    opts: {
      timeoutMs?: number;
      onStatus?: (msg: string) => void;
      launchBrowser?: typeof launchBrowser;
    } = {},
  ): Promise<{
    account: ReturnType<TokenStore["getAccount"]>;
    authz: CachedAuthz | null;
    tokenCount: number;
  }> {
    const notify = opts.onStatus ?? ((m: string) => console.error(m));
    const timeoutMs = opts.timeoutMs ?? 5 * 60 * 1000;
    const launcher = opts.launchBrowser ?? this.browserLauncher;

    let managed: ManagedBrowser | null = null;
    let endpoint = this.endpoint;

    if (!endpoint) {
      notify("Opening browser for Microsoft Teams sign-in...");
      managed = await launcher({
        profileDir: this.store.profileDir,
        headless: false,
        startUrl: TEAMS_START_URL,
        browserPath: this.browserPath,
        manageProfile: this.store.isDefaultProfile,
      });
      endpoint = managed.endpoint;
    } else {
      notify(`Connecting to existing browser at ${endpoint}...`);
    }

    try {
      const deadline = Date.now() + timeoutMs;
      let acquired: MsalAcquireResult | null = null;
      let noticedLogin = false;
      let resetStaleSession = false;
      let seenPageTarget = false;
      let consecutiveNoPages = 0;

      const checkBrowserOpen = () => {
        if (managed?.hasExited()) {
          throw new AuthRequiredError(
            "Browser window was closed before Microsoft Teams sign-in completed. Run `teams auth login` to try again.",
          );
        }
      };

      while (Date.now() < deadline) {
        checkBrowserOpen();

        let targets;
        try {
          targets = await listTargets(endpoint);
        } catch {
          checkBrowserOpen();
          await Bun.sleep(500);
          continue;
        }

        const hasPage = targets.some((t) => t.type === "page");
        if (hasPage) {
          seenPageTarget = true;
          consecutiveNoPages = 0;
        } else if (managed && seenPageTarget) {
          consecutiveNoPages++;
          if (consecutiveNoPages >= 3) {
            throw new AuthRequiredError(
              "Browser window was closed before Microsoft Teams sign-in completed. Run `teams auth login` to try again.",
            );
          }
          await Bun.sleep(500);
          continue;
        }

        if (hasLoginTab(targets) && !noticedLogin) {
          noticedLogin = true;
          notify("Waiting for you to complete Microsoft sign-in in the browser window...");
        }

        const tab = findTeamsTab(targets);
        if (!tab?.webSocketDebuggerUrl) {
          await Bun.sleep(750);
          continue;
        }

        let pollDelayMs = 1000;
        const cdp = await CdpConnection.connect(tab.webSocketDebuggerUrl);
        try {
          const result = await cdp.evaluate<MsalAcquireResult>(
            buildMsalAcquireExpression({
              scopes: CORE_PREFETCH_SCOPES,
              marginMs: REFRESH_MARGIN_MS,
              forceRefresh: false,
              tenant: this.tenant,
            }),
          );
          const gotAny = result?.results?.some((r) => Boolean(r.token));
          if (gotAny && !result.needsLogin) {
            if (!this.endpoint) {
              await cdp.persistMsalKeyCookies();
            }
            acquired = result;
            break;
          }
          if (result?.needsLogin) {
            if (!this.endpoint && !resetStaleSession) {
              resetStaleSession = true;
              notify("Saved Teams session expired; clearing stale Teams cache and reloading sign-in...");
              const origins: string[] = [...TEAMS_ORIGINS];
              try {
                origins.push(new URL(tab.url).origin);
              } catch {
                // ignore
              }
              await cdp.clearOriginSession(origins, TEAMS_START_URL);
              pollDelayMs = 1500;
            } else if (!noticedLogin) {
              noticedLogin = true;
              notify("Waiting for you to complete Microsoft sign-in in the browser window...");
            }
          }
        } catch (err) {
          this.log(`login poll error: ${String(err)}`);
        } finally {
          cdp.close();
        }
        await Bun.sleep(pollDelayMs);
      }

      if (!acquired) {
        throw new AuthRequiredError(
          "Timed out waiting for Microsoft Teams sign-in. Please run `teams auth login` again.",
        );
      }

      const tokenCount = this.absorbMsalResult(acquired);
      this.store.save();

      let authz: CachedAuthz | null = null;
      try {
        authz = await this.getAuthz(true);
      } catch (err) {
        this.log(`authz discovery after login failed (non-fatal): ${String(err)}`);
      }

      return {
        account: this.store.getAccount(),
        authz,
        tokenCount,
      };
    } finally {
      if (managed) {
        await managed.close();
      }
    }
  }

  /**
   * Acquires a Bearer token for `scope`. Uses the local short-lived token cache first,
   * and falls back to headless CDP refresh against the saved browser profile (or `--endpoint`),
   * serialized across parallel CLI invocations via a lock file.
   */
  async getToken(
    scope: Scope,
    opts: { forceRefresh?: boolean; rejectedToken?: string } = {},
  ): Promise<string> {
    const cachedToken = this.lookupCachedToken(scope);
    if (!opts.forceRefresh && cachedToken) {
      return cachedToken;
    }

    return await withFileLock(this.store.refreshLockPath, async () => {
      // Another process may have refreshed while we waited for the lock.
      this.store.reload();
      const refreshedCached = this.lookupCachedToken(scope);
      if (
        refreshedCached &&
        (!opts.forceRefresh || (opts.rejectedToken && refreshedCached !== opts.rejectedToken))
      ) {
        return refreshedCached;
      }

      const scopesToFetch = dedupeScopes([scope, ...CORE_PREFETCH_SCOPES]);
      const acquired = await this.acquireFromBrowser(scopesToFetch, Boolean(opts.forceRefresh));
      this.absorbMsalResult(acquired);
      this.store.save();

      const exact = acquired.results.find(
        (r) =>
          r.resource.toLowerCase() === scope.resource.toLowerCase() &&
          r.scope.toLowerCase() === scope.name.toLowerCase(),
      );
      if (exact?.token) return exact.token;

      if (acquired.needsLogin) {
        throw new AuthRequiredError(
          `Teams sign-in required (${exact?.refreshError || "session expired"}). Run \`teams auth login\`.`,
        );
      }
      throw new AuthRequiredError(
        `Could not acquire token for ${scope.resource}/${scope.name}` +
          (exact?.refreshError ? ` (${exact.refreshError})` : "") +
          ". Run `teams auth login` if your session expired.",
      );
    });
  }

  private lookupCachedToken(scope: Scope): string | null {
    const key = scopeKey(scope, this.tenant);
    const cached = this.store.getToken(key, REFRESH_MARGIN_MS);
    if (cached) {
      this.log(`token cache hit for ${scope.resource}/${scope.name}`);
      return cached.token;
    }
    // Also check if `.default` for the same resource already covers this scope
    const defaultCached = this.store.getToken(
      scopeKey({ resource: scope.resource, name: ".default" }, this.tenant),
      REFRESH_MARGIN_MS,
    );
    if (defaultCached && scopeMatches(defaultCached.scopes, scope)) {
      this.log(`token cache hit (.default) for ${scope.resource}/${scope.name}`);
      return defaultCached.token;
    }
    return null;
  }

  private async acquireFromBrowser(
    scopes: readonly Scope[],
    forceRefresh: boolean,
  ): Promise<MsalAcquireResult> {
    let managed: ManagedBrowser | null = null;
    let endpoint = this.endpoint;

    if (!endpoint) {
      if (!this.store.hasProfile()) {
        throw new AuthRequiredError("Not signed in yet. Run `teams auth login` first.");
      }
      this.log("launching headless browser to refresh MSAL tokens...");
      managed = await this.browserLauncher({
        profileDir: this.store.profileDir,
        headless: true,
        startUrl: TEAMS_START_URL,
        browserPath: this.browserPath,
        manageProfile: this.store.isDefaultProfile,
      });
      endpoint = managed.endpoint;
    }

    try {
      let deadline = Date.now() + 35_000;
      let lastResult: MsalAcquireResult | null = null;
      let lastError: unknown = null;
      let openedNewTab = false;
      let triedSsoBounce = false;
      let loginPageSeenAt: number | null = null;
      let loginSsoCookieChecked = false;
      let loginHasSsoCookie = false;

      while (Date.now() < deadline) {
        if (managed?.hasExited()) {
          throw new AuthRequiredError(
            "Headless browser exited unexpectedly while refreshing Teams tokens. Run `teams auth login`.",
          );
        }

        const targets = await listTargets(endpoint);
        let tab = findTeamsTab(targets);

        if (!tab && hasLoginTab(targets)) {
          if (!this.endpoint) {
            if (!triedSsoBounce && !loginSsoCookieChecked) {
              loginSsoCookieChecked = true;
              const loginTab = findLoginTab(targets);
              if (loginTab?.webSocketDebuggerUrl) {
                try {
                  const loginCdp = await CdpConnection.connect(loginTab.webSocketDebuggerUrl);
                  try {
                    loginHasSsoCookie = await loginCdp.hasPersistentEntraSsoCookie();
                  } finally {
                    loginCdp.close();
                  }
                } catch {
                  loginHasSsoCookie = false;
                }
              }
            }
            if (triedSsoBounce || loginHasSsoCookie) {
              if (loginPageSeenAt === null) {
                loginPageSeenAt = Date.now();
                this.log("waiting briefly for silent Microsoft SSO redirect...");
              }
              if (Date.now() - loginPageSeenAt < this.loginBounceGraceMs) {
                await Bun.sleep(500);
                continue;
              }
            }
          }
          throw new AuthRequiredError(
            "Teams redirected to the Microsoft login page. Run `teams auth login` to sign in.",
          );
        }

        if (!tab && !openedNewTab && this.endpoint) {
          openedNewTab = true;
          tab = await openTab(endpoint, TEAMS_START_URL);
          await Bun.sleep(1500);
          continue;
        }

        if (!tab?.webSocketDebuggerUrl) {
          await Bun.sleep(500);
          continue;
        }

        let pollDelayMs = 1000;
        const cdp = await CdpConnection.connect(tab.webSocketDebuggerUrl);
        try {
          let result: MsalAcquireResult | null = null;
          try {
            result = await cdp.evaluate<MsalAcquireResult>(
              buildMsalAcquireExpression({
                scopes,
                marginMs: REFRESH_MARGIN_MS,
                forceRefresh: forceRefresh && !triedSsoBounce,
                tenant: this.tenant,
              }),
            );
          } catch (err) {
            // The tab can still be mid-redirect or on an interstitial document where
            // localStorage is denied; keep polling until the deadline like login does.
            lastError = err;
            this.log(`refresh poll error at ${tab.url}: ${String(err)}`);
          }

          if (result) {
            lastResult = result;

            const firstWanted = result.results[0];
            if (firstWanted?.token) {
              if (!this.endpoint) {
                await cdp.persistMsalKeyCookies();
              }
              return result;
            }
            if (result.needsLogin) {
              if (!this.endpoint && !triedSsoBounce && (await cdp.hasPersistentEntraSsoCookie())) {
                triedSsoBounce = true;
                loginHasSsoCookie = true;
                loginPageSeenAt = null;
                deadline = Math.max(deadline, Date.now() + 30_000);
                this.log("Teams session expired; attempting silent top-level SSO bounce...");
                const origins: string[] = [...TEAMS_ORIGINS];
                try {
                  origins.push(new URL(tab.url).origin);
                } catch {
                  // ignore
                }
                await cdp.clearOriginSession(origins, TEAMS_START_URL);
                pollDelayMs = 1500;
              } else {
                throw new AuthRequiredError(
                  `Teams session needs interactive sign-in (${firstWanted?.refreshError || "sign-in required"}). Run \`teams auth login\`.`,
                );
              }
            }
          }
        } finally {
          cdp.close();
        }
        await Bun.sleep(pollDelayMs);
      }

      if (lastResult) return lastResult;
      throw new AuthRequiredError(
        "Timed out waiting for Teams MSAL tokens in headless browser" +
          (lastError ? ` (${lastError instanceof Error ? lastError.message : String(lastError)})` : "") +
          ". Run `teams auth login`.",
      );
    } finally {
      if (managed) {
        await managed.close();
      }
    }
  }

  private absorbMsalResult(result: MsalAcquireResult): number {
    if (result.activeHome) {
      this.store.updateAccount({ homeAccountId: result.activeHome });
    }
    if (result.homeTenant) {
      this.store.updateAccount({ homeTenantId: result.homeTenant });
    }

    let count = 0;
    for (const item of result.results) {
      if (!item.token) continue;
      count++;
      const claims = decodeJwtClaims(item.token);
      const jwtExpMs = claims?.exp ? claims.exp * 1000 : 0;
      const expiresAt = jwtExpMs || item.expiresOn || Date.now() + 50 * 60 * 1000;

      const s: Scope = { resource: item.resource, name: item.scope };
      this.store.setToken(scopeKey(s, this.tenant), {
        token: item.token,
        expiresAt,
        scopes: item.scopes.length > 0 ? item.scopes : (claims?.scp?.split(" ") ?? []),
      });

      if (claims && !this.tenant) {
        const patch: Record<string, string> = {};
        if (claims.oid) patch.userId = claims.oid;
        if (claims.tid) patch.homeTenantId = claims.tid;
        if (claims.name) patch.displayName = claims.name;
        const email = claims.upn || claims.preferred_username || claims.unique_name;
        if (email) patch.email = email;
        if (Object.keys(patch).length > 0) {
          this.store.updateAccount(patch);
        }
      }
    }
    return count;
  }

  /**
   * Calls `POST https://teams.cloud.microsoft/api/authsvc/v1.0/authz` to obtain
   * the Skype token, regional chatService host/region, and Trouter WebSocket host.
   */
  async getAuthz(forceRefresh = false): Promise<CachedAuthz> {
    if (!forceRefresh) {
      const cached = this.store.getAuthz(this.tenant);
      if (cached) return cached;
    }

    const res = await this.request<{
      tokens?: { skypeToken?: string; expiresIn?: number };
      regionGtms?: { chatService?: string; calling_trouterUrl?: string };
    }>(
      "https://teams.cloud.microsoft/api/authsvc/v1.0/authz",
      SCOPES.spacesAuthz,
      { method: "POST", idempotent: true },
    );

    const skypeToken = res.body?.tokens?.skypeToken;
    if (!skypeToken) {
      throw new Error("Teams authz response did not contain a skypeToken");
    }
    const expiresInSec = Number(res.body?.tokens?.expiresIn ?? 3600);
    const chatServiceUrl = res.body?.regionGtms?.chatService;
    const region = extractRegionFromChatService(chatServiceUrl) ?? DEFAULT_REGION;
    const trouterHost = extractHost(res.body?.regionGtms?.calling_trouterUrl) ?? DEFAULT_TROUTER_HOST;

    const authz: CachedAuthz = {
      skypeToken,
      expiresAt: Date.now() + expiresInSec * 1000,
      region,
      chatServiceUrl,
      trouterHost,
    };
    this.store.setAuthz(authz, this.tenant);
    this.store.save();
    return authz;
  }

  async getRegion(): Promise<string> {
    try {
      const authz = await this.getAuthz();
      return authz.region || DEFAULT_REGION;
    } catch (err) {
      if (err instanceof AuthRequiredError) {
        throw err;
      }
      return DEFAULT_REGION;
    }
  }

  /**
   * Sends an authenticated HTTP request directly from Bun using the acquired MSAL Bearer token.
   * Retries once with a forced token refresh on HTTP 401 and backs off on HTTP 429.
   */
  async request<T = unknown>(
    url: string,
    scope: Scope,
    opts: ApiRequestOptions = {},
  ): Promise<ApiResponse<T>> {
    if (!mayCarryCredentials(url)) {
      throw new Error(`Refusing to send Microsoft credentials to untrusted URL: ${url}`);
    }

    const method = opts.method ?? "GET";
    const canRetryOnThrottle =
      opts.idempotent ?? (method === "GET" || method === "PUT" || method === "DELETE");
    let forceRefresh = false;
    let didRefresh = false;
    let rejectedToken: string | undefined;
    let throttleRetries = 0;

    while (true) {
      const headers = new Headers(opts.headers);
      const shouldForce = forceRefresh;
      forceRefresh = false;
      const usedToken = await this.getToken(scope, {
        forceRefresh: shouldForce,
        rejectedToken,
      });
      headers.set("Authorization", `Bearer ${usedToken}`);
      if (!headers.has("Origin")) {
        headers.set("Origin", "https://teams.cloud.microsoft");
      }

      let bodyInit: BodyInit | undefined;
      if (opts.rawBody !== undefined) {
        bodyInit =
          opts.rawBody instanceof Uint8Array ? Buffer.from(opts.rawBody) : opts.rawBody;
      } else if (opts.body !== undefined) {
        if (!headers.has("Content-Type")) {
          headers.set("Content-Type", "application/json");
        }
        bodyInit = JSON.stringify(opts.body);
      } else if (method !== "GET") {
        // Some Teams fronts answer bodyless POST/DELETE with 411 Length Required.
        headers.set("Content-Length", "0");
      }

      this.log(`${method} ${url}`);
      const response = await fetch(url, {
        method,
        headers,
        body: bodyInit,
        redirect: "manual",
        signal: AbortSignal.timeout(30_000),
      });

      if (response.status >= 300 && response.status < 400) {
        const location = response.headers.get("Location") ?? "(no Location header)";
        throw new Error(
          `Refusing to follow HTTP ${response.status} redirect on credentialed request to ${url} -> ${location}`,
        );
      }

      const retryAfter = response.headers.get("Retry-After");

      if (response.status === 401 && !didRefresh) {
        this.log(`401 on ${url}, forcing token refresh...`);
        this.store.deleteToken(scopeKey(scope, this.tenant));
        didRefresh = true;
        forceRefresh = true;
        rejectedToken = usedToken;
        continue;
      }

      if (response.status === 429 && canRetryOnThrottle && throttleRetries < MAX_THROTTLE_RETRIES) {
        throttleRetries++;
        const waitMs = parseRetryAfterMs(retryAfter) ?? 2000 * throttleRetries;
        this.log(`429 throttled on ${url}, waiting ${waitMs}ms...`);
        await Bun.sleep(Math.min(waitMs, 30_000));
        continue;
      }

      let parsedBody: unknown;
      const text = await response.text();
      if (!text) {
        parsedBody = null;
      } else {
        try {
          parsedBody = JSON.parse(text);
        } catch {
          parsedBody = text;
        }
      }

      if (!response.ok) {
        throw new TeamsApiError(response.status, url, parsedBody);
      }

      return {
        status: response.status,
        headers: response.headers,
        body: parsedBody as T,
        retryAfter,
      };
    }
  }
}

function scopeMatches(granted: string[], wanted: Scope): boolean {
  if (wanted.name === ".default") return true;
  const full = `${wanted.resource}/${wanted.name}`.toLowerCase();
  const short = wanted.name.toLowerCase();
  return granted.some((g) => {
    const lower = g.toLowerCase();
    return (
      lower === full ||
      lower === `${full}.all` ||
      (wanted.resource.toLowerCase() === "https://graph.microsoft.com" &&
        (lower === short || lower === `${short}.all`))
    );
  });
}

function dedupeScopes(scopes: Scope[]): Scope[] {
  const seen = new Set<string>();
  const out: Scope[] = [];
  for (const s of scopes) {
    const k = `${s.resource.toLowerCase()}|${s.name.toLowerCase()}`;
    if (!seen.has(k)) {
      seen.add(k);
      out.push(s);
    }
  }
  return out;
}

function parseRetryAfterMs(header: string | null): number | null {
  if (!header) return null;
  const seconds = Number(header);
  if (Number.isFinite(seconds) && seconds >= 0) return seconds * 1000;
  const dateMs = Date.parse(header);
  if (Number.isFinite(dateMs)) return Math.max(0, dateMs - Date.now());
  return null;
}

export function extractRegionFromChatService(url?: string): string | null {
  if (!url) return null;
  try {
    const parsed = new URL(url);
    // e.g. https://emea.ng.msg.teams.microsoft.com or https://teams.cloud.microsoft/api/chatsvc/emea/...
    const hostFirst = parsed.hostname.split(".")[0]?.toLowerCase();
    if (hostFirst && ["emea", "amer", "apac", "uk", "de", "fr", "au", "jp", "in", "ca", "br"].includes(hostFirst)) {
      return hostFirst;
    }
    const match = parsed.pathname.match(/\/chatsvc\/([^/]+)/i);
    if (match?.[1]) return match[1].toLowerCase();
  } catch {
    // ignore
  }
  return null;
}

function extractHost(url?: string): string | null {
  if (!url) return null;
  try {
    return new URL(url).hostname.toLowerCase();
  } catch {
    return null;
  }
}
