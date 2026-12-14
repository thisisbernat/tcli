import { randomUUID } from "node:crypto";
import { SCOPES } from "../auth/scopes";
import { DEFAULT_TROUTER_HOST, type TeamsSession } from "../auth/session";
import { extractUserIdFromMri, parseChatsvcMessage, type RawChatsvcMessage } from "./message-parser";

const REGISTRAR_URL = "https://teams.cloud.microsoft/registrar/prod/V2/registrations";
const UI_VERSION = "1415/26091712213";
const CLIENT_VERSION = "2026.36.01.1";
const TROUTER_DOMAIN = ".trouter.teams.microsoft.com";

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

export async function watchEvents(session: TeamsSession, opts: WatchOptions): Promise<void> {
  const authz = await session.getAuthz();
  const host =
    authz.trouterHost && isValidTrouterHost(authz.trouterHost)
      ? authz.trouterHost
      : DEFAULT_TROUTER_HOST;
  const token = await session.getToken(SCOPES.ic3);
  const endpointId = randomUUID();
  const correlationId = randomUUID();

  const clientInfo = JSON.stringify({
    cv: CLIENT_VERSION,
    ua: "TeamsCDL",
    hr: "",
    v: UI_VERSION,
  });
  const wsUrl =
    `wss://${host}/v4/c?tc=${encodeURIComponent(clientInfo)}` +
    `&timeout=40&epid=${endpointId}&ccid=&cor_id=${correlationId}&con_num=${Date.now()}_0`;

  let ackCounter = 0;

  await new Promise<void>((resolve, reject) => {
    let settled = false;
    let pingTimer: ReturnType<typeof setInterval> | null = null;
    let timeoutTimer: ReturnType<typeof setTimeout> | null = null;

    const ws = new WebSocket(wsUrl);

    const finish = (err?: Error) => {
      if (settled) return;
      settled = true;
      if (pingTimer) clearInterval(pingTimer);
      if (timeoutTimer) clearTimeout(timeoutTimer);
      try {
        ws.close();
      } catch {
        // ignore
      }
      if (err) reject(err);
      else resolve();
    };

    if (opts.signal) {
      if (opts.signal.aborted) {
        finish();
        return;
      }
      opts.signal.addEventListener("abort", () => finish(), { once: true });
    }

    if (opts.timeoutSeconds && opts.timeoutSeconds > 0) {
      timeoutTimer = setTimeout(() => finish(), opts.timeoutSeconds * 1000);
    }

    ws.addEventListener("open", () => {
      pingTimer = setInterval(() => {
        if (ws.readyState === WebSocket.OPEN) {
          ackCounter++;
          ws.send(`5:${ackCounter}+::${JSON.stringify({ name: "ping", args: [] })}`);
        }
      }, 30_000);
    });

    ws.addEventListener("message", async (ev) => {
      const text = String(ev.data);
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
        ws.send(`5:::${JSON.stringify(authPayload)}`);
        return;
      }

      if (frame.kind === "2") {
        ws.send("2::");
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
            finish(new Error("Trouter connected without surl"));
            return;
          }
          try {
            await session.request(REGISTRAR_URL, SCOPES.ic3, {
              method: "POST",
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
                  TROUTER: [{ context: "", path: surl, ttl: 3600 }],
                },
              },
            });
            opts.onStatus?.(`Connected to Teams realtime (${host})`);
          } catch (err) {
            finish(err instanceof Error ? err : new Error(String(err)));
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
        if (typeof req.id === "number") {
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
          if (opts.once) finish();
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
        if (opts.once) finish();
      }
    });

    ws.addEventListener("error", () => {
      finish(new Error(`Trouter WebSocket connection failed (${host})`));
    });

    ws.addEventListener("close", (ev) => {
      if (!settled) {
        if (ev.code === 1000) finish();
        else finish(new Error(`Trouter WebSocket closed (code ${ev.code})`));
      }
    });
  });
}
