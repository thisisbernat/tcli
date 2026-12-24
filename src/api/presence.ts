import { PRESENCE, SCOPES } from "../auth/scopes";
import type { TeamsSession } from "../auth/session";
import { decodeJwtClaims } from "../auth/store";
import { escapeHtml, htmlToReadableText } from "./markdown";

export const PRESENCE_STATES = [
  "available",
  "busy",
  "dnd",
  "brb",
  "away",
  "offline",
] as const;

export type PresenceState = (typeof PRESENCE_STATES)[number];

const WIRE_AVAILABILITY: Record<PresenceState, string> = {
  available: "Available",
  busy: "Busy",
  dnd: "DoNotDisturb",
  brb: "BeRightBack",
  away: "Away",
  offline: "Offline",
};

const MAX_STATUS_MESSAGE_LENGTH = 2000;
/** What the Teams web app sends for a status message that never expires. */
const NEVER_EXPIRES = "9999-12-31T00:00:00.000Z";

export interface PresenceView {
  availability: string;
  activity: string;
  /** Present when the state was set by hand rather than derived from activity and calendar. */
  manual_state?: { availability: string; expires_at?: string };
  status_message?: { text: string; expires_at?: string };
  out_of_office: boolean;
  last_active_at?: string;
}

export interface SetPresenceOptions {
  state?: PresenceState;
  message?: string;
  expiresAt?: Date;
}

interface RawPresenceEntry {
  mri?: string;
  presence?: {
    availability?: string;
    activity?: string;
    lastActiveTime?: string;
    forcedAvailability?: { availability?: string; expiry?: string } | null;
    note?: { message?: string; expiry?: string } | null;
    calendarData?: { isOutOfOffice?: boolean } | null;
  };
}

function finiteExpiry(expiry?: string): string | undefined {
  return expiry && !expiry.startsWith("9999-") ? expiry : undefined;
}

export function parsePresence(body: unknown, mri: string, now = Date.now()): PresenceView {
  const entries = Array.isArray(body) ? (body as RawPresenceEntry[]) : [];
  const presence = entries.find((e) => e?.mri?.toLowerCase() === mri.toLowerCase())?.presence;
  if (!presence?.availability) {
    throw new Error("Teams did not return your presence");
  }

  const view: PresenceView = {
    availability: presence.availability,
    activity: presence.activity ?? presence.availability,
    out_of_office: Boolean(presence.calendarData?.isOutOfOffice),
  };
  if (presence.lastActiveTime) view.last_active_at = presence.lastActiveTime;

  const forced = presence.forcedAvailability;
  if (forced?.availability) {
    const expiresAt = finiteExpiry(forced.expiry);
    view.manual_state = {
      availability: forced.availability,
      ...(expiresAt ? { expires_at: expiresAt } : {}),
    };
  }

  // Like the Teams clients, treat a note without a future expiry as gone.
  const note = presence.note;
  if (note?.message && note.expiry && Date.parse(note.expiry) > now) {
    const text = htmlToReadableText(note.message);
    const expiresAt = finiteExpiry(note.expiry);
    if (text) view.status_message = { text, ...(expiresAt ? { expires_at: expiresAt } : {}) };
  }
  return view;
}

export function statusMessageHtml(text: string): string {
  return text
    .trim()
    .split(/\r?\n/)
    .map((line) => `<p>${escapeHtml(line)}</p>`)
    .join("");
}

export class PresenceClient {
  constructor(private readonly session: TeamsSession) {}

  async get(): Promise<PresenceView> {
    // The token's own oid, not the cached account's: in a guest tenant the two differ.
    const oid = decodeJwtClaims(await this.session.getToken(SCOPES.presence))?.oid;
    if (!oid) throw new Error("Could not determine your user id from the presence token");
    const mri = `8:orgid:${oid}`;
    const res = await this.session.request(`${PRESENCE}/v1/presence/getpresence/`, SCOPES.presence, {
      method: "POST",
      body: [{ mri }],
      idempotent: true,
    });
    return parsePresence(res.body, mri);
  }

  async set(opts: SetPresenceOptions): Promise<void> {
    const message = opts.message?.trim();
    if (!opts.state && opts.message === undefined) {
      throw new Error("Nothing to set: pass a state, a --message, or both");
    }
    if (opts.message !== undefined && !message) {
      throw new Error("Status message is empty. Use `teams presence clear message` to remove it.");
    }
    if (opts.expiresAt && opts.expiresAt.getTime() <= Date.now()) {
      throw new Error("--expires must be in the future");
    }
    const html = message ? statusMessageHtml(message) : undefined;
    if (html && html.length > MAX_STATUS_MESSAGE_LENGTH) {
      throw new Error(`Status message is too long (Teams allows ${MAX_STATUS_MESSAGE_LENGTH} characters, HTML included)`);
    }
    const expiry = opts.expiresAt?.toISOString();

    if (opts.state) {
      await this.session.request(`${PRESENCE}/v1/me/forceavailability/`, SCOPES.presence, {
        method: "PUT",
        body: {
          availability: WIRE_AVAILABILITY[opts.state],
          ...(opts.state === "offline" ? { activity: "OffWork" } : {}),
          ...(expiry ? { desiredExpirationTime: expiry } : {}),
        },
      });
    }
    if (html) await this.putNote({ message: html, expiry: expiry ?? NEVER_EXPIRES });
  }

  /** Hands the state back to Teams, which derives it from activity and calendar again. */
  async clearState(): Promise<void> {
    await this.session.request(`${PRESENCE}/v1/me/forceavailability/`, SCOPES.presence, {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
    });
  }

  async clearMessage(): Promise<void> {
    await this.putNote({ message: "" });
  }

  private async putNote(note: { message: string; expiry?: string }): Promise<void> {
    await this.session.request(`${PRESENCE}/v1/me/publishnote`, SCOPES.presence, {
      method: "PUT",
      body: note,
    });
  }
}
