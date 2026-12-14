import { randomUUID } from "node:crypto";
import { SCOPES } from "../auth/scopes";
import {
  AuthRequiredError,
  DEFAULT_TROUTER_HOST,
  type TeamsSession,
} from "../auth/session";
import { extractUserIdFromMri, parseChatsvcMessage, type RawChatsvcMessage } from "./message-parser";

const REGISTRAR_URL = "https://teams.cloud.microsoft/registrar/prod/V2/registrations";
const UI_VERSION = "1415/26091712213";
const CLIENT_VERSION = "2026.36.01.1";
const TROUTER_DOMAIN = ".trouter.teams.microsoft.com";
const DEFAULT_REGISTRATION_TTL_SECS = 3600;
const DEFAULT_PING_INTERVAL_MS = 30_000;
const DEFAULT_RECONNECT_BASE_MS = 2_000;
const DEFAULT_RECONNECT_MAX_MS = 30_000;

export interface WatchWebSocket {
  readonly readyState: number;
  send(data: string): void;
  close(code?: number, reason?: string): void;
  addEventListener(type: "open", listener: () => void): void;
  addEventListener(type: "message", listener: (ev: { data: unknown }) => void): void;
  addEventListener(type: "error", listener: () => void): void;
  addEventListener(type: "close", listener: (ev: { code?: number }) => void): void;
}

export interface WatchEvent {
  event_kind:
    | "connected"
    | "new_message"
    | "message_update"
    | "typing"
    | "read_receipt"
    | "pins_changed"
    | "thread_update"
    | "presence"
    | "other";
  resource_type?: string;
  conversation_id?: string;
  message_id?: string;
  sender?: string;
  sender_id?: string;
  text?: string;
  typing?: "start" | "clear";
  received_at: string;
  raw?: unknown;
}

export interface WatchOptions {
  conversationId?: string;
  timeoutSeconds?: number;
  once?: boolean;
  includeRaw?: boolean;
  signal?: AbortSignal;
  onEvent: (event: WatchEvent) => void;
  onStatus?: (msg: string) => void;
  /** Internal/test hooks */
  createWebSocket?: (url: string) => WatchWebSocket;
  registrationTtlSeconds?: number;
  renewIntervalMs?: number;
  pingIntervalMs?: number;
  reconnectBaseDelayMs?: number;
  maxReconnectDelayMs?: number;
  maxReconnectAttempts?: number;
}

export function isValidTrouterHost(host: string): boolean {
  return (
    host.length > TROUTER_DOMAIN.length &&
    host.endsWith(TROUTER_DOMAIN) &&
    /^[a-z0-9.-]+$/.test(host) &&
    !host.startsWith(".") &&
    !host.includes("..")
  );
}

export function parseTrouterFrame(text: string): { kind: string; data: string } | null {
  const c1 = text.indexOf(":");
  if (c1 !== 1) return null;
  const kind = text[0]!;
  if (kind < "0" || kind > "9") return null;
  const c2 = text.indexOf(":", c1 + 1);
  if (c2 < 0) return null;
  const c3 = text.indexOf(":", c2 + 1);
  if (c3 < 0) return null;
  return { kind, data: text.slice(c3 + 1) };
}

function extractConversationId(resource: Record<string, unknown>): string | undefined {
  for (const key of ["conversationLink", "to", "id"]) {
    const val = resource[key];
    if (typeof val !== "string" || !val) continue;
    const idx = val.indexOf("conversations/");
    const raw =
      idx >= 0
        ? val.slice(idx + "conversations/".length).split(/[;/?]/)[0] ?? ""
        : val.split(";")[0] ?? "";
    if (!raw) continue;
    try {
      return decodeURIComponent(raw);
    } catch {
      return raw;
    }
  }
  return undefined;
}

function classifyMessagingEvent(
  resourceType: string,
  messageType: string,
): WatchEvent["event_kind"] {
  if (resourceType === "NewMessage") {
    if (messageType.startsWith("Control/Typing") || messageType.startsWith("Control/ClearTyping")) {
      return "typing";
    }
    if (messageType === "ThreadActivity/MemberConsumptionHorizonUpdate") return "read_receipt";
    if (messageType === "ThreadActivity/PinnedItemsUpdate") return "pins_changed";
    if (messageType.startsWith("ThreadActivity/") || messageType.startsWith("Control/")) {
      return "other";
    }
    return "new_message";
  }
  if (resourceType === "MessageUpdate") return "message_update";
  if (resourceType === "ThreadUpdate") return "thread_update";
  return "other";
}

function requestPath(url: string): string {
  if (!url.startsWith("/v4/f/")) return url;
  const rest = url.slice("/v4/f/".length);
  const slash = rest.indexOf("/");
  return slash >= 0 ? rest.slice(slash + 1) : url;
}

function sleepAbortable(ms: number, signal: AbortSignal): Promise<void> {
  if (signal.aborted || ms <= 0) return Promise.resolve();
  return new Promise((resolve) => {
    const onAbort = () => {
      clearTimeout(timer);
      resolve();
    };
    const timer = setTimeout(() => {
      signal.removeEventListener("abort", onAbort);
      resolve();
    }, ms);
    signal.addEventListener("abort", onAbort, { once: true });
  });
}

export async function watchEvents(session: TeamsSession, opts: WatchOptions): Promise<void> {
  const endpointId = randomUUID();
  const ttlSeconds = opts.registrationTtlSeconds ?? DEFAULT_REGISTRATION_TTL_SECS;
  const renewIntervalMs =
    opts.renewIntervalMs ?? Math.max(60_000, Math.floor(ttlSeconds * 1000 * 0.75));
  const pingIntervalMs = opts.pingIntervalMs ?? DEFAULT_PING_INTERVAL_MS;
  const reconnectBaseMs = opts.reconnectBaseDelayMs ?? DEFAULT_RECONNECT_BASE_MS;
  const maxReconnectMs = opts.maxReconnectDelayMs ?? DEFAULT_RECONNECT_MAX_MS;
  const maxReconnectAttempts = opts.maxReconnectAttempts ?? Number.POSITIVE_INFINITY;
  const createWebSocket = opts.createWebSocket ?? ((url: string) => new WebSocket(url));

  const controller = new AbortController();
  let stopped = false;
  let timeoutTimer: ReturnType<typeof setTimeout> | null = null;

  const stopAll = () => {
    if (stopped) return;
    stopped = true;
    if (timeoutTimer) {
      clearTimeout(timeoutTimer);
      timeoutTimer = null;
    }
    controller.abort();
  };

  if (opts.signal) {
    if (opts.signal.aborted) {
      return;
    }
    opts.signal.addEventListener("abort", stopAll, { once: true });
  }

  if (opts.timeoutSeconds && opts.timeoutSeconds > 0) {
    timeoutTimer = setTimeout(stopAll, opts.timeoutSeconds * 1000);
  }

  const registerTrouter = async (surl: string): Promise<void> => {
    await session.request(REGISTRAR_URL, SCOPES.ic3, {
      method: "POST",
      idempotent: true,
      body: {
        clientDescription: {
          appId: "TeamsCDLWebWorker",
          aesKey: "",
          languageId: "en-US",
          platform: "chrome",
          templateKey: "TeamsCDLWebWorker_2.6",
          platformUIVersion: UI_VERSION,
        },
        registrationId: endpointId,
        nodeId: "",
        transports: {
          TROUTER: [{ context: "", path: surl, ttl: ttlSeconds }],
        },
      },
    });
  };

  let connectionNum = 0;
  let consecutiveFailures = 0;

  try {
    while (!stopped) {
      let host: string;
      let token: string;
      try {
        const authz = await session.getAuthz();
        host =
          authz.trouterHost && isValidTrouterHost(authz.trouterHost)
            ? authz.trouterHost
            : DEFAULT_TROUTER_HOST;
        token = await session.getToken(SCOPES.ic3);
      } catch (err) {
        if (err instanceof AuthRequiredError || stopped) {
          if (stopped) return;
          throw err;
        }
        consecutiveFailures++;
        if (consecutiveFailures > maxReconnectAttempts) {
          throw err;
        }
        const delayMs = Math.min(reconnectBaseMs * 2 ** (consecutiveFailures - 1), maxReconnectMs);
        opts.onStatus?.(
          `Realtime setup failed (${err instanceof Error ? err.message : String(err)}); retrying in ${Math.round(delayMs / 1000)}s...`,
        );
        await sleepAbortable(delayMs, controller.signal);
        continue;
      }

      if (stopped) return;

      const correlationId = randomUUID();
      const clientInfo = JSON.stringify({
        cv: CLIENT_VERSION,
        ua: "TeamsCDL",
        hr: "",
        v: UI_VERSION,
      });
      const wsUrl =
        `wss://${host}/v4/c?tc=${encodeURIComponent(clientInfo)}` +
        `&timeout=40&epid=${endpointId}&ccid=&cor_id=${correlationId}&con_num=${Date.now()}_${connectionNum++}`;

      const outcome = await runSingleConnection({
        wsUrl,
        host,
        token,
        opts,
        signal: controller.signal,
        createWebSocket,
        registerTrouter,
        pingIntervalMs,
        renewIntervalMs,
        onRegistered: () => {
          consecutiveFailures = 0;
        },
      });

      if (outcome.kind === "done" || stopped) {
        return;
      }
      if (outcome.kind === "fatal") {
        throw outcome.error;
      }

      consecutiveFailures++;
      if (consecutiveFailures > maxReconnectAttempts) {
        throw outcome.error ?? new Error("Trouter connection closed");
      }
      const delayMs = Math.min(reconnectBaseMs * 2 ** (consecutiveFailures - 1), maxReconnectMs);
      opts.onStatus?.(
        `Trouter disconnected (${outcome.reason}); reconnecting in ${Math.round(delayMs / 1000)}s...`,
      );
      await sleepAbortable(delayMs, controller.signal);
    }
  } finally {
    stopAll();
    if (opts.signal) {
      opts.signal.removeEventListener("abort", stopAll);
    }
  }
}

type ConnectionOutcome =
  | { kind: "done" }
  | { kind: "reconnect"; reason: string; error?: Error }
  | { kind: "fatal"; error: Error };

function runSingleConnection(params: {
  wsUrl: string;
  host: string;
  token: string;
  opts: WatchOptions;
  signal: AbortSignal;
  createWebSocket: (url: string) => WatchWebSocket;
  registerTrouter: (surl: string) => Promise<void>;
  pingIntervalMs: number;
  renewIntervalMs: number;
  onRegistered: () => void;
}): Promise<ConnectionOutcome> {
  const {
    wsUrl,
    host,
    token,
    opts,
    signal,
    createWebSocket,
    registerTrouter,
    pingIntervalMs,
    renewIntervalMs,
    onRegistered,
  } = params;

  return new Promise<ConnectionOutcome>((resolve) => {
    let settled = false;
    let ackCounter = 0;
    let pingTimer: ReturnType<typeof setInterval> | null = null;
    let renewTimer: ReturnType<typeof setInterval> | null = null;
    let renewing = false;

    const ws = createWebSocket(wsUrl);

    const finish = (outcome: ConnectionOutcome) => {
      if (settled) return;
      settled = true;
      if (pingTimer) clearInterval(pingTimer);
      if (renewTimer) clearInterval(renewTimer);
      signal.removeEventListener("abort", onAbort);
      try {
        ws.close();
      } catch {
        // ignore
      }
      resolve(outcome);
    };

    const onAbort = () => finish({ kind: "done" });
    if (signal.aborted) {
      finish({ kind: "done" });
      return;
    }
    signal.addEventListener("abort", onAbort, { once: true });

    ws.addEventListener("open", () => {
      pingTimer = setInterval(() => {
        if (ws.readyState === WebSocket.OPEN) {
          ackCounter++;
          try {
            ws.send(`5:${ackCounter}+::${JSON.stringify({ name: "ping", args: [] })}`);
          } catch {
            finish({ kind: "reconnect", reason: "ping send failed" });
          }
        }
      }, pingIntervalMs);
    });

    let inFlight: Promise<void> | null = null;
    const pendingMessages: string[] = [];

    const handleMessage = async (text: string): Promise<void> => {
      if (settled) return;
      try {
        const frame = parseTrouterFrame(text);
        if (!frame) return;

        if (frame.kind === "1") {
          const authPayload = {
            name: "user.authenticate",
            args: [
              {
                headers: {
                  "X-Ms-Test-User": "False",
                  Authorization: `Bearer ${token}`,
                  "X-MS-Migration": "True",
                },
              },
            ],
          };
          if (ws.readyState === WebSocket.OPEN) {
            ws.send(`5:::${JSON.stringify(authPayload)}`);
          }
          return;
        }

        if (frame.kind === "2") {
          if (ws.readyState === WebSocket.OPEN) {
            ws.send("2::");
          }
          return;
        }

        if (frame.kind === "5") {
          let parsed: { name?: string; args?: Array<{ surl?: string }> };
          try {
            parsed = JSON.parse(frame.data);
          } catch {
            return;
          }
          if (parsed.name === "trouter.connected") {
            const surl = parsed.args?.[0]?.surl;
            if (!surl) {
              finish({
                kind: "reconnect",
                reason: "trouter connected without surl",
                error: new Error("Trouter connected without surl"),
              });
              return;
            }
            try {
              await registerTrouter(surl);
              if (settled) return;
              onRegistered();
              opts.onStatus?.(`Connected to Teams realtime (${host})`);

              if (renewTimer) clearInterval(renewTimer);
              renewTimer = setInterval(async () => {
                if (settled || renewing) return;
                renewing = true;
                try {
                  await registerTrouter(surl);
                  opts.onStatus?.(`Renewed Teams realtime registration (${host})`);
                } catch (err) {
                  if (err instanceof AuthRequiredError) {
                    finish({ kind: "fatal", error: err });
                  } else {
                    const error = err instanceof Error ? err : new Error(String(err));
                    finish({
                      kind: "reconnect",
                      reason: `registration renewal failed: ${error.message}`,
                      error,
                    });
                  }
                } finally {
                  renewing = false;
                }
              }, renewIntervalMs);
            } catch (err) {
              if (err instanceof AuthRequiredError) {
                finish({ kind: "fatal", error: err });
              } else {
                const error = err instanceof Error ? err : new Error(String(err));
                finish({
                  kind: "reconnect",
                  reason: `registration failed: ${error.message}`,
                  error,
                });
              }
            }
          }
          return;
        }

        if (frame.kind === "3") {
          let req: { id?: number; url?: string; body?: unknown };
          try {
            req = JSON.parse(frame.data);
          } catch {
            return;
          }
          if (typeof req.id === "number" && ws.readyState === WebSocket.OPEN) {
            ws.send(
              `3:::${JSON.stringify({ id: req.id, status: 200, headers: {}, body: "" })}`,
            );
          }
          const path = requestPath(req.url ?? "");
          let body: Record<string, unknown> | null = null;
          if (typeof req.body === "string") {
            try {
              body = JSON.parse(req.body) as Record<string, unknown>;
            } catch {
              body = null;
            }
          } else if (req.body && typeof req.body === "object") {
            body = req.body as Record<string, unknown>;
          }
          if (!body) return;

          const now = new Date().toISOString();
          if (path === "unifiedPresenceService") {
            if (opts.conversationId) return;
            opts.onEvent({
              event_kind: "presence",
              received_at: now,
              ...(opts.includeRaw ? { raw: body } : {}),
            });
            if (opts.once) finish({ kind: "done" });
            return;
          }

          const resource = (body.resource ?? null) as RawChatsvcMessage | null;
          const resourceType = String(body.resourceType ?? (path || "unknown"));
          const messageType = String(resource?.messagetype ?? "");
          const eventKind =
            path === "messaging" ? classifyMessagingEvent(resourceType, messageType) : "other";
          const conversationId = resource
            ? extractConversationId(resource as Record<string, unknown>)
            : undefined;

          if (opts.conversationId && conversationId !== opts.conversationId) {
            return;
          }

          const event: WatchEvent = {
            event_kind: eventKind,
            resource_type: resourceType,
            ...(conversationId ? { conversation_id: conversationId } : {}),
            received_at: now,
          };

          if (resource && (eventKind === "new_message" || eventKind === "message_update")) {
            const parsedMsg = parseChatsvcMessage(resource);
            event.message_id = parsedMsg.message_id;
            if (parsedMsg.sender) event.sender = parsedMsg.sender;
            if (parsedMsg.sender_id) event.sender_id = parsedMsg.sender_id;
            if (parsedMsg.text) event.text = parsedMsg.text;
          } else if (resource && eventKind === "typing") {
            event.typing = messageType.startsWith("Control/ClearTyping") ? "clear" : "start";
            const senderId = extractUserIdFromMri(resource.from);
            if (senderId) event.sender_id = senderId;
            if (resource.imdisplayname) event.sender = resource.imdisplayname;
          }

          if (opts.includeRaw) {
            event.raw = body;
          }

          opts.onEvent(event);
          if (opts.once) finish({ kind: "done" });
        }
      } catch (err) {
        opts.onStatus?.(
          `Skipped malformed Trouter message: ${err instanceof Error ? err.message : String(err)}`,
        );
      }
    };

    const drainQueue = (): void => {
      if (inFlight || pendingMessages.length === 0) return;
      const next = pendingMessages.shift()!;
      inFlight = handleMessage(next).finally(() => {
        inFlight = null;
        drainQueue();
      });
    };

    ws.addEventListener("message", (ev) => {
      pendingMessages.push(String(ev.data));
      drainQueue();
    });

    ws.addEventListener("error", () => {
      finish({
        kind: "reconnect",
        reason: `WebSocket error (${host})`,
        error: new Error(`Trouter WebSocket connection failed (${host})`),
      });
    });

    ws.addEventListener("close", (ev) => {
      if (!settled) {
        const code = ev.code ?? 1006;
        finish({
          kind: "reconnect",
          reason: `WebSocket closed (code ${code})`,
          error: new Error(`Trouter WebSocket closed (code ${code})`),
        });
      }
    });
  });
}
