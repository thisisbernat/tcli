import { hasPersistentEntraSsoCookie, persistedKeyCookies, type CdpCookie } from "./msal-key";

export const TEAMS_START_URL = "https://teams.cloud.microsoft/";
export const TEAMS_ORIGINS = [
  "https://teams.cloud.microsoft",
  "https://teams.microsoft.com",
] as const;

const LOGIN_ORIGINS = [
  "https://login.microsoftonline.com",
  "https://login.live.com",
];

const MCAS_SUFFIX = ".mcas.ms";

export interface CdpTarget {
  id: string;
  type: string;
  url: string;
  title?: string;
  webSocketDebuggerUrl?: string;
}

export function isTeamsAppUrl(rawUrl: string): boolean {
  let parsed: URL;
  try {
    parsed = new URL(rawUrl);
  } catch {
    return false;
  }
  if (parsed.protocol !== "https:") return false;
  const host = parsed.hostname.toLowerCase();
  const baseHost =
    host.length > MCAS_SUFFIX.length && host.endsWith(MCAS_SUFFIX)
      ? host.slice(0, -MCAS_SUFFIX.length)
      : host;
  return TEAMS_ORIGINS.some((origin) => origin === `https://${baseHost}`);
}

export function isLoginUrl(rawUrl: string): boolean {
  return LOGIN_ORIGINS.some((origin) => {
    if (!rawUrl.startsWith(origin)) return false;
    const next = rawUrl[origin.length];
    return next === undefined || next === "/" || next === "?" || next === "#";
  });
}

export function findTeamsTab(targets: CdpTarget[]): CdpTarget | undefined {
  return targets.find(
    (t) => t.type === "page" && Boolean(t.webSocketDebuggerUrl) && isTeamsAppUrl(t.url),
  );
}

export function hasLoginTab(targets: CdpTarget[]): boolean {
  return targets.some((t) => t.type === "page" && isLoginUrl(t.url));
}

export function findLoginTab(targets: CdpTarget[]): CdpTarget | undefined {
  return targets.find(
    (t) => t.type === "page" && Boolean(t.webSocketDebuggerUrl) && isLoginUrl(t.url),
  );
}

export async function listTargets(endpoint: string): Promise<CdpTarget[]> {
  const base = endpoint.replace(/\/+$/, "");
  const res = await fetch(`${base}/json/list`, { signal: AbortSignal.timeout(5000) });
  if (!res.ok) {
    throw new Error(`CDP /json/list failed with HTTP ${res.status}`);
  }
  return (await res.json()) as CdpTarget[];
}

export async function openTab(endpoint: string, url: string): Promise<CdpTarget> {
  const base = endpoint.replace(/\/+$/, "");
  const encoded = encodeURIComponent(url);
  // Chrome >= 111 accepts PUT /json/new?<url>; older accepts GET
  let res = await fetch(`${base}/json/new?${encoded}`, {
    method: "PUT",
    signal: AbortSignal.timeout(5000),
  });
  if (res.status === 405) {
    res = await fetch(`${base}/json/new?${encoded}`, {
      signal: AbortSignal.timeout(5000),
    });
  }
  if (!res.ok) {
    throw new Error(`CDP /json/new failed with HTTP ${res.status}`);
  }
  return (await res.json()) as CdpTarget;
}

interface PendingCall {
  resolve: (value: unknown) => void;
  reject: (err: Error) => void;
  timer: ReturnType<typeof setTimeout>;
}

export class CdpConnection {
  private ws: WebSocket;
  private nextId = 1;
  private pending = new Map<number, PendingCall>();
  private closed = false;

  private constructor(ws: WebSocket) {
    this.ws = ws;
    ws.addEventListener("message", (event) => {
      let msg: { id?: number; result?: unknown; error?: { message?: string; code?: number } };
      try {
        msg = JSON.parse(String(event.data));
      } catch {
        return;
      }
      if (typeof msg.id !== "number") return;
      const call = this.pending.get(msg.id);
      if (!call) return;
      this.pending.delete(msg.id);
      clearTimeout(call.timer);
      if (msg.error) {
        call.reject(new Error(msg.error.message || `CDP error ${msg.error.code ?? ""}`));
      } else {
        call.resolve(msg.result);
      }
    });
    ws.addEventListener("close", () => {
      this.closed = true;
      for (const [id, call] of this.pending) {
        clearTimeout(call.timer);
        call.reject(new Error("CDP WebSocket closed"));
        this.pending.delete(id);
      }
    });
    ws.addEventListener("error", () => {
      // close listener rejects pending calls
    });
  }

  static connect(wsUrl: string, timeoutMs = 10_000): Promise<CdpConnection> {
    return new Promise((resolve, reject) => {
      const ws = new WebSocket(wsUrl);
      const timer = setTimeout(() => {
        ws.close();
        reject(new Error(`Timed out connecting to CDP target ${wsUrl}`));
      }, timeoutMs);
      ws.addEventListener("open", () => {
        clearTimeout(timer);
        resolve(new CdpConnection(ws));
      });
      ws.addEventListener("error", (event) => {
        clearTimeout(timer);
        reject(new Error(`CDP WebSocket error: ${String((event as ErrorEvent).message ?? "connection failed")}`));
      });
    });
  }

  send<T = unknown>(
    method: string,
    params: Record<string, unknown> = {},
    timeoutMs = 30_000,
  ): Promise<T> {
    if (this.closed) {
      return Promise.reject(new Error("CDP connection is closed"));
    }
    const id = this.nextId++;
    return new Promise<T>((resolve, reject) => {
      const timer = setTimeout(() => {
        this.pending.delete(id);
        reject(new Error(`CDP ${method} timed out after ${timeoutMs}ms`));
      }, timeoutMs);
      this.pending.set(id, {
        resolve: resolve as (v: unknown) => void,
        reject,
        timer,
      });
      this.ws.send(JSON.stringify({ id, method, params }));
    });
  }

  async evaluate<T = unknown>(expression: string, timeoutMs = 45_000): Promise<T> {
    const res = await this.send<{
      result?: { value?: T; type?: string; description?: string };
      exceptionDetails?: { text?: string; exception?: { description?: string } };
    }>(
      "Runtime.evaluate",
      {
        expression,
        awaitPromise: true,
        returnByValue: true,
      },
      timeoutMs,
    );
    if (res.exceptionDetails) {
      const detail =
        res.exceptionDetails.exception?.description ||
        res.exceptionDetails.text ||
        "Runtime.evaluate failed";
      throw new Error(detail);
    }
    return res.result?.value as T;
  }

  async persistMsalKeyCookies(): Promise<boolean> {
    try {
      const res = await this.send<{ cookies?: CdpCookie[] }>("Storage.getCookies", {});
      const updated = persistedKeyCookies(res.cookies ?? []);
      if (!updated) return false;
      await this.send("Storage.setCookies", { cookies: updated });
      return true;
    } catch {
      return false;
    }
  }

  async hasPersistentEntraSsoCookie(): Promise<boolean> {
    try {
      const res = await this.send<{ cookies?: CdpCookie[] }>("Storage.getCookies", {});
      return hasPersistentEntraSsoCookie(res.cookies ?? []);
    } catch {
      return false;
    }
  }

  async clearOriginSession(origins: readonly string[], reloadUrl: string): Promise<void> {
    try {
      await this.evaluate(
        "(() => { try { localStorage.clear(); } catch {} try { sessionStorage.clear(); } catch {} })()",
        5_000,
      );
    } catch {
      // ignore if the page cannot be evaluated
    }
    for (const origin of new Set(origins)) {
      try {
        await this.send(
          "Storage.clearDataForOrigin",
          {
            origin,
            storageTypes: "cookies,local_storage,indexeddb,cache_storage,service_workers",
          },
          10_000,
        );
      } catch {
        // best-effort per origin
      }
    }
    await this.send("Page.navigate", { url: reloadUrl }, 15_000);
  }

  close(): void {
    if (!this.closed) {
      this.closed = true;
      try {
        this.ws.close();
      } catch {
        // ignore
      }
    }
  }
}
