import { getPreferenceValues } from "@raycast/api";
import { execFile, spawn } from "node:child_process";
import { existsSync } from "node:fs";
import { homedir } from "node:os";
import { join } from "node:path";
import { parseTeamsError, TeamsError } from "./errors";
import type { Channel, Chat, Meeting, Message, Presence, SearchHit } from "./types";

// Long enough for teams-cli to renew expired tokens in its headless browser first.
const TIMEOUT_MS = 90_000;

function teamsPath(): string {
  const configured = getPreferenceValues<{ teamsPath?: string }>().teamsPath?.trim();
  const candidates = configured
    ? [configured.replace(/^~(?=\/)/, homedir())]
    : ["/opt/homebrew/bin/teams", "/usr/local/bin/teams", join(homedir(), ".local/bin/teams")];
  const found = candidates.find((path) => existsSync(path));
  if (!found) {
    throw new TeamsError("not_installed", `teams-cli was not found at ${candidates.join(", ")}`);
  }
  return found;
}

async function run<T>(
  args: string[],
  opts: { input?: string; signal?: AbortSignal } = {},
): Promise<T> {
  const path = teamsPath();
  return new Promise<T>((resolve, reject) => {
    const child = execFile(
      path,
      ["--json", ...args],
      { timeout: TIMEOUT_MS, maxBuffer: 64 * 1024 * 1024, signal: opts.signal },
      (error, stdout, stderr) => {
        if (error) {
          if (error.name === "AbortError") reject(error);
          else if (error.killed) reject(new TeamsError("timeout", "Teams took too long to answer"));
          else reject(parseTeamsError(stderr || error.message));
          return;
        }
        try {
          resolve(JSON.parse(stdout) as T);
        } catch {
          reject(new TeamsError("error", "teams-cli returned something that is not JSON"));
        }
      },
    );
    // Always close stdin. EPIPE only means teams-cli exited first, and its exit is reported above.
    child.stdin?.on("error", () => {});
    child.stdin?.end(opts.input ?? "");
  });
}

/** Opens teams-cli's sign-in window. Detached, so it outlives this Raycast command. */
export function startSignIn(): void {
  const child = spawn(teamsPath(), ["auth", "login"], { detached: true, stdio: "ignore" });
  child.on("error", () => {});
  child.unref();
}

export function getPresence(): Promise<Presence> {
  return run(["presence"]);
}

export function setPresence(opts: {
  state?: string;
  message?: string;
  expires?: string;
}): Promise<Presence> {
  return run([
    "presence",
    "set",
    ...(opts.state ? [opts.state] : []),
    ...(opts.message !== undefined ? [`--message=${opts.message}`] : []),
    ...(opts.expires ? [`--expires=${opts.expires}`] : []),
  ]);
}

export function clearPresence(what: "state" | "message"): Promise<Presence> {
  return run(["presence", "clear", what]);
}

export async function listChats(): Promise<Chat[]> {
  return (await run<{ chats: Chat[] }>(["chats", "--limit", "100"])).chats;
}

export async function listChannels(): Promise<Channel[]> {
  return (await run<{ channels: Channel[] }>(["channels"])).channels;
}

/** Newest first. */
export async function readMessages(opts: {
  conversationId: string;
  threadRootId?: string;
  before?: string;
  limit: number;
}): Promise<Message[]> {
  const { messages } = await run<{ messages: Message[] }>([
    "read",
    opts.conversationId,
    "--limit",
    String(opts.limit),
    ...(opts.threadRootId ? ["--thread", opts.threadRootId] : []),
    ...(opts.before ? ["--before", opts.before] : []),
  ]);
  return messages.reverse();
}

export async function searchMessages(query: string, signal?: AbortSignal): Promise<SearchHit[]> {
  const result = await run<{ messages: { items: SearchHit[] } }>(
    ["search", "--scope", "messages", "--limit", "40", "--", query],
    { signal },
  );
  return result.messages.items;
}

export async function listMeetings(start: string, end: string): Promise<Meeting[]> {
  return (await run<{ meetings: Meeting[] }>(["meetings", "--start", start, "--end", end]))
    .meetings;
}

/** The text goes through stdin, so nothing in it can be read as an option. */
export async function sendMessage(opts: {
  conversationId: string;
  text: string;
  replyTo?: string;
}): Promise<void> {
  await run(["send", opts.conversationId, ...(opts.replyTo ? ["--reply-to", opts.replyTo] : [])], {
    input: opts.text,
  });
}
