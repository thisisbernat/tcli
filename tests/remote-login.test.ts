import { afterEach, describe, expect, test } from "bun:test";
import { chmodSync, existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { launchBrowser, type ManagedBrowser } from "../src/auth/browser";
import type { CdpCookie } from "../src/auth/msal-key";
import {
  LOGIN_PROTOCOL,
  buildHostCommand,
  captureLogin,
  loginOnHost,
  parseLoginPayload,
  receiveLogin,
  selectLoginCookies,
  type SshResult,
} from "../src/auth/remote-login";
import { parseSshHost } from "../src/cli-options";

const EXPIRES = Math.floor(Date.now() / 1000) + 90 * 86_400;
const SECRET = "fake-secret-cookie-value";
const SSO: CdpCookie = {
  name: "ESTSAUTHPERSISTENT",
  value: SECRET,
  domain: ".login.microsoftonline.com",
  path: "/",
  expires: EXPIRES,
  secure: true,
  httpOnly: true,
  session: false,
};
const HOST_ONLY: CdpCookie = { ...SSO, name: "buid", domain: "login.microsoftonline.com" };
const SESSION_ONLY: CdpCookie = { ...SSO, name: "ESTSAUTH", expires: -1, session: true };
const TEAMS: CdpCookie = { ...SSO, name: "authtoken", domain: "teams.cloud.microsoft" };
const payload = (cookies: unknown[]) => JSON.stringify({ protocol: LOGIN_PROTOCOL, cookies });

const cleanups: (() => void)[] = [];
afterEach(() => {
  for (const cleanup of cleanups.splice(0)) cleanup();
});

function tempDir(): string {
  const dir = mkdtempSync(join(tmpdir(), "teams-cli-remote-test-"));
  cleanups.push(() => rmSync(dir, { recursive: true, force: true }));
  return dir;
}

/** A browser stand-in that speaks just enough CDP and leaves a file in its profile. */
function fakeBrowser(opts: { url?: string; cookies?: CdpCookie[]; pages?: () => number } = {}) {
  const stored: unknown[] = [];
  const profiles: string[] = [];
  let open = 0;
  const server = Bun.serve({
    port: 0,
    fetch(req, srv) {
      if (new URL(req.url).pathname === "/json/list") {
        return Response.json(
          Array.from({ length: opts.pages?.() ?? 1 }, () => ({
            id: "p",
            type: "page",
            url: opts.url ?? "about:blank",
            webSocketDebuggerUrl: `ws://127.0.0.1:${srv.port}/ws`,
          })),
        );
      }
      return srv.upgrade(req) ? undefined : new Response(null, { status: 404 });
    },
    websocket: {
      message(ws, raw) {
        const msg = JSON.parse(String(raw));
        if (msg.method === "Storage.setCookies") stored.push(...msg.params.cookies);
        const result = msg.method === "Storage.getCookies" ? { cookies: opts.cookies ?? [] } : {};
        ws.send(JSON.stringify({ id: msg.id, result }));
      },
    },
  });
  cleanups.push(() => void server.stop(true));
  const launch = (async ({ profileDir }) => {
    open++;
    profiles.push(profileDir);
    mkdirSync(profileDir, { recursive: true });
    writeFileSync(join(profileDir, "owner"), "new");
    return {
      endpoint: `http://127.0.0.1:${server.port}`,
      port: server.port!,
      headless: true,
      hasExited: () => false,
      close: async () => void open--,
    } satisfies ManagedBrowser;
  }) as typeof launchBrowser;
  return { launch, stored, profiles, openCount: () => open };
}

function seedLiveSession(configDir: string): void {
  mkdirSync(join(configDir, "browser-profile"), { recursive: true });
  writeFileSync(join(configDir, "browser-profile", "owner"), "old");
  writeFileSync(join(configDir, "tokens.json"), '{"account":{"displayName":"Old"}}');
  writeFileSync(join(configDir, "unrelated.txt"), "keep me");
}
const liveOwner = (dir: string) => readFileSync(join(dir, "browser-profile", "owner"), "utf8");

describe("login cookies", () => {
  test("only persistent Microsoft login cookies are selected", () => {
    const lookalike = { ...SSO, domain: "login.microsoftonline.com.evil.example" };
    expect(selectLoginCookies([SSO, HOST_ONLY, SESSION_ONLY, TEAMS, lookalike])).toEqual([SSO, HOST_ONLY]);
  });

  test("the payload keeps domain and host-only cookies apart", () => {
    const { cookies, expiresAt } = parseLoginPayload(payload([SSO, HOST_ONLY]));
    expect(cookies[0]!.domain).toBe(".login.microsoftonline.com");
    expect(cookies[0]!.url).toBeUndefined();
    expect(cookies[1]!.domain).toBeUndefined();
    expect(cookies[1]!.url).toBe("https://login.microsoftonline.com/");
    expect(expiresAt).toBe(new Date(EXPIRES * 1000).toISOString());
  });

  test("bad payloads are refused without quoting them", () => {
    const bad = [
      "",
      SECRET,
      `{"protocol":1,"cookies":[${SECRET}]}`,
      JSON.stringify({ protocol: LOGIN_PROTOCOL + 1, cookies: [SSO] }),
      payload([SSO, TEAMS]),
      payload([SSO, null]),
      payload([HOST_ONLY]),
      payload([{ ...SSO, expires: 1000 }]),
    ];
    for (const text of bad) {
      let message = "";
      try {
        parseLoginPayload(text);
      } catch (err) {
        message = (err as Error).message;
      }
      expect(message).not.toBe("");
      expect(message).not.toContain(SECRET);
    }
  });
});

describe("captureLogin", () => {
  const base = { timeoutMs: 5000, pollMs: 5 };

  test("returns the login cookies once Teams has loaded, and deletes the profile", async () => {
    const browser = fakeBrowser({ url: "https://teams.cloud.microsoft/v2/", cookies: [SSO, SESSION_ONLY, TEAMS] });
    expect(await captureLogin({ ...base, launchBrowser: browser.launch })).toEqual([SSO]);
    expect(existsSync(browser.profiles[0]!)).toBe(false);
    expect(browser.openCount()).toBe(0);
  });

  test("explains a sign-in that Microsoft did not save", async () => {
    const browser = fakeBrowser({ url: "https://teams.cloud.microsoft/", cookies: [SESSION_ONLY] });
    await expect(
      captureLogin({ ...base, launchBrowser: browser.launch, notPersistentGraceMs: 20 }),
    ).rejects.toThrow("Stay signed in?");
    expect(existsSync(browser.profiles[0]!)).toBe(false);
  });

  test("stops when the window is closed or time runs out", async () => {
    let polls = 0;
    const closed = fakeBrowser({ pages: () => (polls++ === 0 ? 1 : 0) });
    await expect(captureLogin({ ...base, launchBrowser: closed.launch })).rejects.toThrow("window was closed");
    const idle = fakeBrowser({ url: "https://login.microsoftonline.com/", cookies: [SSO] });
    await expect(captureLogin({ ...base, timeoutMs: 40, launchBrowser: idle.launch })).rejects.toThrow("Timed out");
  });
});

describe("receiveLogin", () => {
  test("replaces the session, and nothing else, once the new one works", async () => {
    const configDir = tempDir();
    seedLiveSession(configDir);
    const browser = fakeBrowser();
    const result = await receiveLogin(payload([SSO]), {
      configDir,
      browserPath: process.execPath,
      launchBrowser: browser.launch,
      verify: async (session) => {
        expect(liveOwner(configDir)).toBe("old");
        expect(browser.openCount()).toBe(0); // closed first, so the cookies are on disk
        session.store.updateAccount({ displayName: "New" });
        session.store.save();
      },
    });
    expect(result.account.displayName).toBe("New");
    expect(JSON.stringify(result)).not.toContain(SECRET);
    expect(browser.stored).toHaveLength(1);
    expect(liveOwner(configDir)).toBe("new");
    expect(readFileSync(join(configDir, "tokens.json"), "utf8")).toContain("New");
    expect(readdirSync(configDir).sort()).toEqual(["browser-profile", "tokens.json", "unrelated.txt"]);
  });

  test("a failed check leaves the existing session as it was", async () => {
    const configDir = tempDir();
    seedLiveSession(configDir);
    await expect(
      receiveLogin(payload([SSO]), {
        configDir,
        browserPath: process.execPath,
        launchBrowser: fakeBrowser().launch,
        verify: async () => {
          throw new Error("session expired. Run `teams auth login` to sign in.");
        },
      }),
    ).rejects.toThrow(/did not accept the sign-in there: session expired\.$/);
    expect(liveOwner(configDir)).toBe("old");
    expect(readFileSync(join(configDir, "tokens.json"), "utf8")).toContain("Old");
    expect(readdirSync(configDir).sort()).toEqual(["browser-profile", "tokens.json", "unrelated.txt"]);
  });

  test("a session stranded by a killed run is put back", async () => {
    const configDir = tempDir();
    seedLiveSession(join(configDir, "incoming-login", "previous"));
    await expect(
      receiveLogin(payload([SSO]), {
        configDir,
        browserPath: process.execPath,
        launchBrowser: fakeBrowser().launch,
        verify: async () => {
          throw new Error("no");
        },
      }),
    ).rejects.toThrow();
    expect(liveOwner(configDir)).toBe("old");
    expect(readdirSync(configDir).sort()).toEqual(["browser-profile", "tokens.json"]);
  });

  test("SIGTERM closes the browser, removes the received sign-in and keeps the session", async () => {
    const configDir = tempDir();
    seedLiveSession(configDir);
    const browser = fakeBrowser();
    await expect(
      receiveLogin(payload([SSO]), {
        configDir,
        browserPath: process.execPath,
        launchBrowser: browser.launch,
        verify: async () => {
          process.kill(process.pid, "SIGTERM");
          await Bun.sleep(200);
        },
      }),
    ).rejects.toThrow("interrupted");
    await Bun.sleep(250); // let the abandoned work run on
    expect(liveOwner(configDir)).toBe("old");
    expect(readdirSync(configDir).sort()).toEqual(["browser-profile", "tokens.json", "unrelated.txt"]);
  });
});

describe("loginOnHost", () => {
  const ok = (body: unknown): SshResult => ({ code: 0, stdout: `banner\n${JSON.stringify(body)}\n`, stderr: "" });
  const failed = (code: number, stderr: string): SshResult => ({ code, stdout: "", stderr });

  function run(replies: SshResult[]) {
    const calls: { command: string; input?: string }[] = [];
    let captured = 0;
    const status: string[] = [];
    const done = loginOnHost({
      host: "server",
      timeoutMs: 1000,
      onStatus: (msg) => status.push(msg),
      runSsh: async (_host, command, input) => {
        calls.push({ command, input });
        return replies.shift()!;
      },
      capture: async () => {
        captured++;
        return [SSO];
      },
    });
    return { done, calls, status, captured: () => captured };
  }

  test("sends the cookies on stdin only", async () => {
    const r = run([
      ok({ protocol: LOGIN_PROTOCOL }),
      ok({ signed_in: true, account: { displayName: "Jane" }, config_dir: "/c", session_expires_at: "2027-01-01" }),
    ]);
    expect((await r.done).account.displayName).toBe("Jane");
    expect(r.calls[1]!.input).toContain(SECRET);
    expect(r.calls.map((c) => c.command).join() + r.status.join()).not.toContain(SECRET);
  });

  test.each([
    [failed(127, ""), "teams-cli was not found on server"],
    [failed(1, `{"error":"invalid_arguments","message":"unknown command 'receive-login'"}`), "too old"],
    [failed(1, `{"error":"error","message":"No Chromium-based browser found"}`), "No Chromium-based browser found"],
    [failed(255, "ssh: Could not resolve hostname server"), "Could not resolve hostname"],
    [ok({ protocol: LOGIN_PROTOCOL + 1 }), "incompatible versions"],
  ])("an unusable host is reported before anyone signs in (%#)", async (reply, message) => {
    const r = run([reply]);
    await expect(r.done).rejects.toThrow(message);
    expect(r.captured()).toBe(0);
  });

  test("claims the old session is intact only when the host said so", async () => {
    const check = ok({ protocol: LOGIN_PROTOCOL });
    await expect(run([check, failed(1, `{"error":"error","message":"nope"}`)]).done).rejects.toThrow("is unchanged. nope");
    await expect(run([check, failed(255, "Connection reset")]).done).rejects.toThrow("Lost contact");
  });
});

describe("host command", () => {
  function runCommand(command: string, home: string) {
    const proc = Bun.spawnSync(["sh", "-c", command], { env: { HOME: home, PATH: "/usr/bin:/bin" } });
    return { code: proc.exitCode, stdout: proc.stdout.toString().trim() };
  }
  function install(home: string, dir: string): void {
    mkdirSync(join(home, dir), { recursive: true });
    writeFileSync(join(home, dir, "teams"), '#!/bin/sh\necho "$0|$*"\n');
    chmodSync(join(home, dir, "teams"), 0o755);
  }

  test("finds teams-cli in the usual folders missing from PATH, or at the given path", () => {
    const home = tempDir();
    install(home, ".local/bin");
    install(home, "it's here");
    expect(runCommand(buildHostCommand("--check"), home).stdout).toBe(
      `${home}/.local/bin/teams|--json auth receive-login --check`,
    );
    expect(runCommand(buildHostCommand("", "~/it's here/teams"), home).stdout).toBe(
      `${home}/it's here/teams|--json auth receive-login`,
    );
    expect(runCommand(buildHostCommand("", "/nowhere/teams"), home).code).toBe(127);
  });

  test("a host that ssh would read as an option is refused", () => {
    expect(parseSshHost("user@server")).toBe("user@server");
    for (const bad of ["", "-oProxyCommand=x", "a b"]) expect(() => parseSshHost(bad)).toThrow();
  });
});

describe("auth login --host CLI", () => {
  const cli = resolve(import.meta.dir, "../src/cli.ts");
  const run = (args: string[], env: Record<string, string> = {}, stdin = "") => {
    const proc = Bun.spawnSync([process.execPath, cli, "--json", "auth", ...args], {
      env: { ...process.env, TEAMS_CLI_CONFIG_DIR: tempDir(), ...env },
      stdin: Buffer.from(stdin),
    });
    return { code: proc.exitCode, stdout: proc.stdout.toString(), stderr: proc.stderr.toString() };
  };

  test("runs the check on the host through ssh and relays its answer", () => {
    // Stands in for ssh: runs the command it is given here, where teams-cli is this checkout.
    const home = tempDir();
    const bin = join(home, ".local/bin");
    mkdirSync(bin, { recursive: true });
    writeFileSync(join(bin, "ssh"), `#!/bin/sh\nfor last; do :; done\nHOME='${home}' exec sh -c "$last"\n`, { mode: 0o755 });
    writeFileSync(join(bin, "teams"), `#!/bin/sh\nexec '${process.execPath}' '${cli}' "$@"\n`, { mode: 0o755 });
    const result = run(["login", "--host", "server"], {
      PATH: `${bin}:/usr/bin:/bin`,
      TEAMS_CLI_BROWSER: "/nowhere/browser",
    });
    expect(result.code).toBe(1);
    expect(JSON.parse(result.stderr).message).toBe(
      "server can't be signed in: Configured browser not found: /nowhere/browser",
    );
  });

  test("refuses options that don't apply, and hides the host's half", () => {
    expect(run(["login", "--host", "h", "--tenant", "t"]).stderr).toContain("can't be combined");
    expect(run(["login", "--host-teams", "/x"]).stderr).toContain("only works together with --host");
    expect(run(["--help"]).stdout).not.toContain("receive-login");
    const bad = run(["receive-login"], { TEAMS_CLI_BROWSER: process.execPath }, SECRET);
    expect(bad.code).toBe(1);
    expect(bad.stdout + bad.stderr).not.toContain(SECRET);
  });
});

describe("launchBrowser", () => {
  test("closes the browser through CDP, which flushes cookies, rather than with a signal", async () => {
    const dir = tempDir();
    const binary = join(dir, "browser");
    writeFileSync(
      binary,
      `#!${process.execPath}
const port = process.argv.find((a) => a.startsWith("--remote-debugging-port="))?.split("=")[1];
if (!port) process.exit(0);
Bun.serve({
  port: Number(port),
  hostname: "127.0.0.1",
  fetch: (req, srv) =>
    srv.upgrade(req) ? undefined : Response.json({ webSocketDebuggerUrl: "ws://127.0.0.1:" + port + "/browser" }),
  websocket: {
    async message(ws, raw) {
      await Bun.write(${JSON.stringify(join(dir, "closed-by"))}, JSON.parse(String(raw)).method);
      process.exit(0);
    },
  },
});
`,
      { mode: 0o755 },
    );
    const browser = await launchBrowser({
      profileDir: join(dir, "profile"),
      headless: true,
      startUrl: "about:blank",
      browserPath: binary,
    });
    await browser.close();
    expect(browser.hasExited()).toBe(true);
    expect(readFileSync(join(dir, "closed-by"), "utf8")).toBe("Browser.close");
  });
});
