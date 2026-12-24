import { existsSync } from "node:fs";
import { createServer } from "node:net";
import { spawn, type ChildProcess } from "node:child_process";
import { CdpConnection } from "./cdp";
import { prepareProfileDir } from "./store";

const MACOS_BROWSERS = [
  "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
  "/Applications/Google Chrome Canary.app/Contents/MacOS/Google Chrome Canary",
  "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser",
  "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
  "/Applications/Chromium.app/Contents/MacOS/Chromium",
  "/Applications/Vivaldi.app/Contents/MacOS/Vivaldi",
  "/Applications/Arc.app/Contents/MacOS/Arc",
];

const LINUX_BROWSERS = [
  "google-chrome",
  "google-chrome-stable",
  "chromium",
  "chromium-browser",
  "brave-browser",
  "microsoft-edge",
  "microsoft-edge-stable",
  "vivaldi",
];

const WINDOWS_BROWSERS = [
  "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe",
  "C:\\Program Files (x86)\\Google\\Chrome\\Application\\chrome.exe",
  "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe",
  "C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe",
  "C:\\Program Files\\BraveSoftware\\Brave-Browser\\Application\\brave.exe",
];

const FALLBACK_CHROME_MAJOR = 140;

const DISABLED_FEATURES = [
  "HardwareMediaKeyHandling",
  "Translate",
  "MediaRouter",
  "OptimizationHints",
  "WebUIOmniboxPopup",
  "WebUIOmniboxAimPopup",
];

const HEADLESS_EXTRA_FLAGS = [
  "--disable-background-networking",
  "--disable-component-update",
  "--disable-component-extensions-with-background-pages",
  "--disable-default-apps",
  "--disable-sync",
  "--disable-breakpad",
  "--disable-client-side-phishing-detection",
  "--disable-extensions",
  "--disable-gpu",
];

export function findBrowserBinary(override?: string): string {
  const explicit = override || process.env.TEAMS_CLI_BROWSER;
  if (explicit) {
    if (existsSync(explicit)) return explicit;
    const found = Bun.which(explicit);
    if (found) return found;
    throw new Error(`Configured browser not found: ${explicit}`);
  }

  if (process.platform === "darwin") {
    for (const candidate of MACOS_BROWSERS) {
      if (existsSync(candidate)) return candidate;
    }
  } else if (process.platform === "win32") {
    for (const candidate of WINDOWS_BROWSERS) {
      if (existsSync(candidate)) return candidate;
    }
  } else {
    for (const candidate of LINUX_BROWSERS) {
      const found = Bun.which(candidate);
      if (found) return found;
    }
  }

  throw new Error(
    "No Chromium-based browser found (Chrome, Chromium, Edge, Brave, Vivaldi). " +
      "Install one, pass --browser <path>, or connect to an existing debug port with --endpoint.",
  );
}

export function majorFromVersionOutput(output: string): number | null {
  let max: number | null = null;
  for (const token of output.split(/[\s()]+/)) {
    if (!token.includes(".")) continue;
    const parts = token.split(".");
    const first = Number.parseInt(parts[0] ?? "", 10);
    if (Number.isFinite(first) && first >= 80 && first <= 300) {
      max = max === null ? first : Math.max(max, first);
    }
  }
  return max;
}

export async function detectChromeMajor(binary: string): Promise<number> {
  try {
    const proc = Bun.spawn([binary, "--version"], {
      stdout: "pipe",
      stderr: "pipe",
    });
    const out = await new Response(proc.stdout).text();
    await proc.exited;
    return majorFromVersionOutput(out) ?? FALLBACK_CHROME_MAJOR;
  } catch {
    return FALLBACK_CHROME_MAJOR;
  }
}

export function buildUserAgent(major: number, platform: NodeJS.Platform = process.platform): string {
  const system =
    platform === "darwin"
      ? "Macintosh; Intel Mac OS X 10_15_7"
      : platform === "win32"
        ? "Windows NT 10.0; Win64; x64"
        : "X11; Linux x86_64";
  return `Mozilla/5.0 (${system}) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/${major}.0.0.0 Safari/537.36`;
}

export function buildChromeArgs(opts: {
  port: number;
  profileDir: string;
  headless: boolean;
  userAgent: string;
  startUrl: string;
}): string[] {
  const args = [
    `--remote-debugging-port=${opts.port}`,
    `--user-data-dir=${opts.profileDir}`,
    "--no-first-run",
    "--no-default-browser-check",
    "--mute-audio",
    `--disable-features=${DISABLED_FEATURES.join(",")}`,
  ];
  if (opts.headless) {
    args.push(
      "--headless=new",
      `--user-agent=${opts.userAgent}`,
      "--window-size=1400,1000",
      ...HEADLESS_EXTRA_FLAGS,
    );
  }
  args.push(opts.startUrl);
  return args;
}

export function findFreePort(): Promise<number> {
  return new Promise((resolve, reject) => {
    const server = createServer();
    server.unref();
    server.on("error", reject);
    server.listen(0, "127.0.0.1", () => {
      const address = server.address();
      if (!address || typeof address === "string") {
        server.close();
        reject(new Error("Could not allocate local debugging port"));
        return;
      }
      const { port } = address;
      server.close(() => resolve(port));
    });
  });
}

export interface ManagedBrowser {
  endpoint: string;
  port: number;
  headless: boolean;
  hasExited(): boolean;
  close(): Promise<void>;
}

export interface BrowserExitState {
  exited: boolean;
  code: number | null;
  signal: NodeJS.Signals | null;
  error: Error | null;
}

export async function waitForCdpReady(
  endpoint: string,
  timeoutMs: number,
  getExitState?: () => BrowserExitState,
): Promise<void> {
  const deadline = Date.now() + timeoutMs;
  let lastErr: unknown = null;

  const checkExited = () => {
    const state = getExitState?.();
    if (!state?.exited) return;
    if (state.error) throw state.error;
    const reason =
      state.signal !== null
        ? `signal ${state.signal}`
        : state.code !== null
          ? `code ${state.code}`
          : "unknown reason";
    throw new Error(
      `Browser exited before DevTools endpoint became ready (${reason}). ` +
        "Another browser process may already be using this profile.",
    );
  };

  while (Date.now() < deadline) {
    checkExited();
    try {
      const res = await fetch(`${endpoint}/json/version`, {
        signal: AbortSignal.timeout(1000),
      });
      if (res.ok) return;
    } catch (err) {
      lastErr = err;
    }
    checkExited();
    await Bun.sleep(150);
  }
  checkExited();
  throw new Error(
    `Timed out waiting for browser DevTools endpoint at ${endpoint}` +
      (lastErr ? `: ${String(lastErr)}` : ""),
  );
}

/** Asks the browser to quit through CDP. Returns false if it could not be asked. */
async function requestBrowserClose(endpoint: string): Promise<boolean> {
  try {
    const res = await fetch(`${endpoint}/json/version`, { signal: AbortSignal.timeout(1000) });
    const { webSocketDebuggerUrl } = (await res.json()) as { webSocketDebuggerUrl?: string };
    if (!webSocketDebuggerUrl) return false;
    const cdp = await CdpConnection.connect(webSocketDebuggerUrl, 1000);
    // The browser may drop the connection before it answers.
    await cdp.send("Browser.close", {}, 2000).catch(() => {});
    cdp.close();
    return true;
  } catch {
    return false;
  }
}

export async function launchBrowser(opts: {
  profileDir: string;
  headless: boolean;
  startUrl: string;
  browserPath?: string;
  readyTimeoutMs?: number;
  manageProfile?: boolean;
}): Promise<ManagedBrowser> {
  prepareProfileDir(opts.profileDir, Boolean(opts.manageProfile));

  const binary = findBrowserBinary(opts.browserPath);
  const major = await detectChromeMajor(binary);
  const port = await findFreePort();
  const userAgent = buildUserAgent(major);
  const args = buildChromeArgs({
    port,
    profileDir: opts.profileDir,
    headless: opts.headless,
    userAgent,
    startUrl: opts.startUrl,
  });

  const child: ChildProcess = spawn(binary, args, {
    stdio: "ignore",
    detached: false,
  });

  const exitState: BrowserExitState = {
    exited: false,
    code: null,
    signal: null,
    error: null,
  };
  child.once("error", (err) => {
    exitState.exited = true;
    exitState.error = err;
  });
  child.once("exit", (code, signal) => {
    exitState.exited = true;
    exitState.code = code;
    exitState.signal = signal;
  });

  const endpoint = `http://127.0.0.1:${port}`;
  try {
    await waitForCdpReady(endpoint, opts.readyTimeoutMs ?? 15_000, () => exitState);
  } catch (err) {
    if (!exitState.exited) {
      try {
        child.kill("SIGTERM");
      } catch {
        // ignore
      }
    }
    if (exitState.error) throw exitState.error;
    throw err;
  }

  return {
    endpoint,
    port,
    headless: opts.headless,
    hasExited() {
      return exitState.exited;
    },
    async close() {
      if (exitState.exited) return;
      // Browser.close flushes cookies & localStorage to disk. SIGTERM alone loses recent
      // cookies on some Linux builds, so it is only the fallback.
      if (!(await requestBrowserClose(endpoint))) {
        try {
          child.kill("SIGTERM");
        } catch {
          return;
        }
      }
      const deadline = Date.now() + 5000;
      while (!exitState.exited && Date.now() < deadline) {
        await Bun.sleep(100);
      }
      if (!exitState.exited) {
        try {
          child.kill("SIGKILL");
        } catch {
          // ignore
        }
      }
    },
  };
}
