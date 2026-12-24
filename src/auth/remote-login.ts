/**
 * `teams auth login --host <ssh-host>`: signs in teams-cli on another machine, such as a server
 * without a screen.
 *
 * This machine opens a browser window with a throwaway profile, so the user starts a new
 * Microsoft session that is separate from the local one. Only that session's persistent
 * Microsoft login cookies travel, on SSH's stdin, to `teams auth receive-login` on the host.
 * The host stores them in a staging profile, checks they work, and only then replaces its
 * own session. From there the silent SSO bounce in `session.ts` gets the host its own tokens.
 */
import { existsSync, mkdirSync, mkdtempSync, renameSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { basename, join } from "node:path";
import { GraphClient } from "../api/graph";
import { findBrowserBinary, launchBrowser, type ManagedBrowser } from "./browser";
import { CdpConnection, TEAMS_START_URL, findTeamsTab, listTargets, type CdpTarget } from "./cdp";
import { hasPersistentEntraSsoCookie, toCookieParam, type CdpCookie, type CdpCookieParam } from "./msal-key";
import { TeamsSession } from "./session";
import { TokenStore, withFileLock, type AccountMetadata } from "./store";

/** Bump when the payload or the `receive-login` replies change incompatibly. */
export const LOGIN_PROTOCOL = 1;

const LOGIN_COOKIE_DOMAIN = /^\.?login\.(microsoftonline|microsoft)\.com$/i;
const STAGING_DIR = "incoming-login";
const NOT_PERSISTENT_GRACE_MS = 15_000;

type Launcher = typeof launchBrowser;

export interface RemoteLoginResult {
  account: AccountMetadata;
  config_dir: string;
  session_expires_at: string;
}

const errorText = (err: unknown) => (err instanceof Error ? err.message : String(err));

/**
 * Runs `work` with a launcher that remembers its browsers. However it ends, Ctrl+C and
 * SIGTERM included, those browsers are closed before `cleanUp` deletes their profile.
 */
async function withBrowsers<T>(
  launcher: Launcher,
  work: (launch: Launcher, assertActive: () => void) => Promise<T>,
  cleanUp: () => void,
): Promise<T> {
  const launches: Promise<ManagedBrowser>[] = [];
  let ended = false;
  const assertActive = () => {
    if (ended) throw new Error("Sign-in was interrupted.");
  };
  const launch: Launcher = async (opts) => {
    assertActive();
    const started = launcher(opts);
    launches.push(started);
    return await started;
  };

  const signals = ["SIGINT", "SIGTERM", "SIGHUP"] as const;
  let onSignal = () => {};
  const interrupted = new Promise<never>((_, reject) => {
    onSignal = () => {
      ended = true;
      reject(new Error("Sign-in was interrupted."));
    };
  });
  for (const signal of signals) process.on(signal, onSignal);
  try {
    return await Promise.race([work(launch, assertActive), interrupted]);
  } finally {
    ended = true;
    for (const started of await Promise.allSettled(launches)) {
      if (started.status === "fulfilled") await started.value.close();
    }
    cleanUp();
    for (const signal of signals) process.off(signal, onSignal);
  }
}

// ─── This machine: sign in and send ──────────────────────────────────────────

/** Keeps only the cookies the host needs: Microsoft's own login ones that outlive a browser restart. */
export function selectLoginCookies(cookies: readonly CdpCookie[]): CdpCookie[] {
  return cookies.filter(
    (c) =>
      LOGIN_COOKIE_DOMAIN.test(c.domain ?? "") &&
      !c.session &&
      typeof c.expires === "number" &&
      c.expires > 0,
  );
}

/** Opens a browser window for a new Microsoft sign-in and returns its persistent login cookies. */
export async function captureLogin(opts: {
  browserPath?: string;
  timeoutMs: number;
  launchBrowser?: Launcher;
  notPersistentGraceMs?: number;
  pollMs?: number;
}): Promise<CdpCookie[]> {
  const graceMs = opts.notPersistentGraceMs ?? NOT_PERSISTENT_GRACE_MS;
  const pollMs = opts.pollMs ?? 1000;
  const profileDir = mkdtempSync(join(tmpdir(), "teams-cli-login-"));

  return await withBrowsers(
    opts.launchBrowser ?? launchBrowser,
    async (launch, assertActive) => {
      const browser = await launch({
        profileDir,
        headless: false,
        startUrl: TEAMS_START_URL,
        browserPath: opts.browserPath,
        manageProfile: true,
      });
      const deadline = Date.now() + opts.timeoutMs;
      let signedInSince: number | null = null;
      let seenPage = false;
      let pollsWithoutPage = 0;

      while (Date.now() < deadline) {
        await Bun.sleep(pollMs);
        assertActive();
        let targets: CdpTarget[] = [];
        let listed = true;
        try {
          targets = await listTargets(browser.endpoint);
        } catch {
          listed = false;
        }
        // On macOS the browser keeps running after its last window closes.
        if (targets.some((t) => t.type === "page")) {
          seenPage = true;
          pollsWithoutPage = 0;
        } else if (listed && seenPage) {
          pollsWithoutPage++;
        }
        if (browser.hasExited() || pollsWithoutPage >= 3) {
          throw new Error("The browser window was closed before the sign-in completed.");
        }

        const tab = findTeamsTab(targets);
        const cookies = tab?.webSocketDebuggerUrl ? await readCookies(tab.webSocketDebuggerUrl) : [];
        const signedIn = cookies.some(
          (c) => LOGIN_COOKIE_DOMAIN.test(c.domain ?? "") && c.name?.startsWith("ESTSAUTH"),
        );
        if (!signedIn) {
          signedInSince = null;
          continue;
        }
        const login = selectLoginCookies(cookies);
        if (hasPersistentEntraSsoCookie(login)) return login;
        signedInSince ??= Date.now();
        if (Date.now() - signedInSince >= graceMs) {
          throw new Error(
            'Microsoft did not save the sign-in. Run the command again and answer Yes to "Stay signed in?". ' +
              "If it never asks, your organization doesn't allow saved sign-ins and --host can't work.",
          );
        }
      }
      throw new Error("Timed out waiting for the Microsoft sign-in.");
    },
    () => rmSync(profileDir, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 }),
  );
}

async function readCookies(wsUrl: string): Promise<CdpCookie[]> {
  let cdp: CdpConnection | null = null;
  try {
    cdp = await CdpConnection.connect(wsUrl);
    return (await cdp.send<{ cookies?: CdpCookie[] }>("Storage.getCookies")).cookies ?? [];
  } catch {
    return []; // the tab went away mid-redirect; the next poll retries
  } finally {
    cdp?.close();
  }
}

export interface SshResult {
  code: number | null;
  stdout: string;
  stderr: string;
}
export type SshRunner = (host: string, command: string, input?: string) => Promise<SshResult>;

const runSsh: SshRunner = async (host, command, input) => {
  // -T: a terminal on the host would echo the cookies back.
  const args = ["-T", "-o", "ConnectTimeout=15", "-o", "ServerAliveInterval=15", "-o", "ClearAllForwardings=yes"];
  const proc = Bun.spawn(["ssh", ...args, "--", host, command], {
    stdin: input === undefined ? "ignore" : "pipe",
    stdout: "pipe",
    stderr: "pipe",
  });
  if (input !== undefined && proc.stdin) {
    try {
      proc.stdin.write(input);
      await proc.stdin.end();
    } catch {
      // ssh already exited; its exit code says why
    }
  }
  const [stdout, stderr] = await Promise.all([
    new Response(proc.stdout).text(),
    new Response(proc.stderr).text(),
  ]);
  await proc.exited;
  return { code: proc.exitCode, stdout, stderr };
};

const shellQuote = (value: string) => `'${value.replaceAll("'", `'\\''`)}'`;

/**
 * Builds the command line for the host. It goes through `sh` because the login shell may be
 * any shell, and it adds the usual install folders because a command run over SSH often
 * misses the PATH entries that an interactive shell gets.
 */
export function buildHostCommand(args: string, hostTeams?: string): string {
  const script = [
    'PATH="$PATH:$HOME/.local/bin:$HOME/.local/share/mise/shims:$HOME/.bun/bin:/home/linuxbrew/.linuxbrew/bin:/opt/homebrew/bin:/usr/local/bin"',
    "export PATH",
    'case "$1" in "~/"*) t="$HOME/${1#??}";; *) t="$1";; esac',
    'command -v "$t" >/dev/null 2>&1 || exit 127',
    `exec "$t" --json auth receive-login ${args}`,
  ].join("; ");
  return `sh -c ${shellQuote(script)} sh ${shellQuote(hostTeams ?? "teams")}`;
}

/** Finds the last JSON object printed on a line of its own, past any banner or shell noise. */
function lastJsonLine(text: string): Record<string, unknown> | null {
  for (const line of text.split(/\r?\n/).reverse()) {
    if (!line.trim().startsWith("{")) continue;
    try {
      return JSON.parse(line) as Record<string, unknown>;
    } catch {
      // not ours
    }
  }
  return null;
}

function hostFailure(result: SshResult): { code: string | null; message: string } {
  const reply = lastJsonLine(result.stderr);
  if (typeof reply?.error === "string") {
    return { code: reply.error, message: String(reply.message ?? "") };
  }
  return { code: null, message: result.stderr.trim().slice(-500) || `exit code ${result.code}` };
}

async function checkHost(ssh: SshRunner, host: string, hostTeams?: string): Promise<void> {
  const result = await ssh(host, buildHostCommand("--check", hostTeams));
  if (result.code === 0) {
    const protocol = lastJsonLine(result.stdout)?.protocol;
    if (protocol === LOGIN_PROTOCOL) return;
    throw new Error(`teams-cli on ${host} and on this machine are incompatible versions. Update both.`);
  }
  if (result.code === 127) {
    throw new Error(
      hostTeams
        ? `${hostTeams} was not found on ${host}.`
        : `teams-cli was not found on ${host}. Install it there, or pass its path with --host-teams.`,
    );
  }
  const failure = hostFailure(result);
  if (failure.code === "invalid_arguments") {
    throw new Error(`teams-cli on ${host} is too old to be signed in from another machine. Update it there and try again.`);
  }
  throw new Error(
    failure.code ? `${host} can't be signed in: ${failure.message}` : `Could not run teams-cli on ${host}: ${failure.message}`,
  );
}

export async function loginOnHost(opts: {
  host: string;
  hostTeams?: string;
  browserPath?: string;
  timeoutMs: number;
  onStatus: (msg: string) => void;
  runSsh?: SshRunner;
  capture?: typeof captureLogin;
}): Promise<RemoteLoginResult> {
  const { host, hostTeams } = opts;
  const ssh = opts.runSsh ?? runSsh;

  // Everything that can fail on the host fails here, before the user signs in.
  opts.onStatus(`Checking teams-cli on ${host}...`);
  await checkHost(ssh, host, hostTeams);

  opts.onStatus('Opening a browser window. Sign in to Microsoft there and answer Yes to "Stay signed in?".');
  const cookies = await (opts.capture ?? captureLogin)({
    browserPath: opts.browserPath,
    timeoutMs: opts.timeoutMs,
  });

  opts.onStatus(`Signed in. Setting up teams-cli on ${host}...`);
  const payload = JSON.stringify({ protocol: LOGIN_PROTOCOL, cookies });
  const result = await ssh(host, buildHostCommand("", hostTeams), payload);
  const reply = lastJsonLine(result.stdout);
  if (result.code === 0 && reply?.signed_in === true) {
    return {
      account: (reply.account ?? {}) as AccountMetadata,
      config_dir: String(reply.config_dir ?? ""),
      session_expires_at: String(reply.session_expires_at ?? ""),
    };
  }
  const failure = hostFailure(result);
  if (failure.code) {
    throw new Error(`${host} was not signed in, and any session it had is unchanged. ${failure.message}`);
  }
  throw new Error(
    `Lost contact with ${host} before it confirmed the sign-in (${failure.message}). Run \`teams me\` there to check.`,
  );
}

// ─── The other machine: receive, check, replace ──────────────────────────────

/** Rejects anything but Microsoft login cookies. Errors never quote the input, which is a credential. */
export function parseLoginPayload(text: string): { cookies: CdpCookieParam[]; expiresAt: string } {
  let payload: { protocol?: unknown; cookies?: unknown } | null = null;
  try {
    payload = JSON.parse(text);
  } catch {
    // reported below
  }
  if (payload?.protocol !== LOGIN_PROTOCOL || !Array.isArray(payload.cookies)) {
    throw new Error("Expected a sign-in from `teams auth login --host` on stdin.");
  }
  const received = payload.cookies as (CdpCookie | null)[];
  const valid = received.every(
    (c) =>
      typeof c?.name === "string" &&
      typeof c.value === "string" &&
      typeof c.domain === "string" &&
      LOGIN_COOKIE_DOMAIN.test(c.domain) &&
      typeof c.expires === "number",
  );
  if (!valid) throw new Error("The received sign-in contains something other than Microsoft login cookies.");

  const cookies = received as CdpCookie[];
  if (!hasPersistentEntraSsoCookie(cookies)) {
    throw new Error("The received sign-in has expired or was not saved by Microsoft.");
  }
  const sso = cookies.filter((c) => c.name === "ESTSAUTHPERSISTENT").map((c) => c.expires!);
  return {
    cookies: cookies.map((c) => toCookieParam(c, c.domain!, c.expires!)),
    expiresAt: new Date(Math.max(...sso) * 1000).toISOString(),
  };
}

export function receiveLoginCheck(opts: { browserPath?: string } = {}): { protocol: number } {
  if (process.env.TEAMS_CLI_ENDPOINT) {
    throw new Error("teams-cli there uses the browser in TEAMS_CLI_ENDPOINT, so it has no session of its own to set up.");
  }
  findBrowserBinary(opts.browserPath);
  return { protocol: LOGIN_PROTOCOL };
}

export async function receiveLogin(
  text: string,
  opts: {
    configDir?: string;
    browserPath?: string;
    launchBrowser?: Launcher;
    verify?: (session: TeamsSession) => Promise<unknown>;
  } = {},
): Promise<RemoteLoginResult & { signed_in: true }> {
  receiveLoginCheck(opts);
  const { cookies, expiresAt } = parseLoginPayload(text);
  const verify = opts.verify ?? ((session: TeamsSession) => new GraphClient(session).me());
  const live = new TokenStore(opts.configDir);
  // Inside the config folder: same filesystem, so the session can be moved into place.
  const stagingDir = join(live.configDir, STAGING_DIR);
  const backupDir = join(stagingDir, "previous");

  const cleanUp = () => {
    restoreBackup(live, backupDir);
    rmSync(stagingDir, { recursive: true, force: true, maxRetries: 5, retryDelay: 200 });
  };

  return await withFileLock(
    join(live.configDir, "login.lock"),
    async () => {
      cleanUp(); // left by a run that was killed
      mkdirSync(stagingDir, { recursive: true, mode: 0o700 });

      return await withBrowsers(
        opts.launchBrowser ?? launchBrowser,
        async (launch, assertActive) => {
          const staged = new TokenStore(stagingDir);
          await storeCookies(launch, staged.profileDir, cookies, opts.browserPath);

          // A second browser reads them back from disk, as every later refresh will.
          const session = new TeamsSession({
            configDir: stagingDir,
            browserPath: opts.browserPath,
            launchBrowser: launch,
          });
          try {
            await verify(session);
          } catch (err) {
            const reason = errorText(err).replace(/\s*Run `teams auth login`[^.]*\./g, "");
            throw new Error(`Microsoft or Teams did not accept the sign-in there: ${reason}`);
          }

          // The lock keeps a running refresh from using the profile while it moves.
          await withFileLock(live.refreshLockPath, async () => {
            assertActive();
            replaceSession(live, staged, backupDir);
          });
          return {
            signed_in: true as const,
            account: session.store.getAccount(),
            config_dir: live.configDir,
            session_expires_at: expiresAt,
          };
        },
        cleanUp,
      );
    },
    { timeoutMs: 2000, staleMs: 10 * 60_000 },
  );
}

async function storeCookies(
  launch: Launcher,
  profileDir: string,
  cookies: CdpCookieParam[],
  browserPath?: string,
): Promise<void> {
  const browser = await launch({
    profileDir,
    headless: true,
    startUrl: "about:blank",
    browserPath,
    manageProfile: true,
  });
  try {
    const page = (await listTargets(browser.endpoint)).find((t) => t.type === "page");
    if (!page?.webSocketDebuggerUrl) throw new Error("The headless browser opened no page.");
    const cdp = await CdpConnection.connect(page.webSocketDebuggerUrl);
    try {
      await cdp.send("Storage.setCookies", { cookies });
    } finally {
      cdp.close();
    }
  } finally {
    // Closing makes the browser write its cookies to disk.
    await browser.close();
  }
}

/** Moves the staged session into place, undoing every step if one fails. */
function replaceSession(live: TokenStore, staged: TokenStore, backupDir: string): void {
  mkdirSync(backupDir, { recursive: true, mode: 0o700 });
  const undo: (() => void)[] = [];
  const move = (from: string, to: string) => {
    if (!existsSync(from)) return;
    renameSync(from, to);
    undo.unshift(() => renameSync(to, from));
  };
  try {
    move(live.tokensPath, join(backupDir, basename(live.tokensPath)));
    move(live.profileDir, join(backupDir, basename(live.profileDir)));
    move(staged.profileDir, live.profileDir);
    move(staged.tokensPath, live.tokensPath);
  } catch (err) {
    for (const step of undo) step();
    throw err;
  }
}

/** Puts the previous session back if a run died after moving it away and before replacing it. */
function restoreBackup(live: TokenStore, backupDir: string): void {
  if (existsSync(live.profileDir)) return;
  for (const path of [live.profileDir, live.tokensPath]) {
    const backup = join(backupDir, basename(path));
    if (existsSync(backup) && !existsSync(path)) renameSync(backup, path);
  }
}
