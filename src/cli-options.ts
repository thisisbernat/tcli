import { InvalidArgumentError } from "commander";
import type { SearchScope } from "./api/search";

export type RecentKind = "chat" | "channel" | "meeting";

const VALID_RECENT_KINDS: readonly RecentKind[] = ["chat", "channel", "meeting"];
const VALID_SEARCH_SCOPES: readonly SearchScope[] = [
  "messages",
  "all",
  "people",
  "chats",
  "channels",
  "files",
];

export function parseIntOption(min: number, max?: number): (raw: string) => number {
  const rangeText =
    max !== undefined ? `an integer between ${min} and ${max}` : `an integer >= ${min}`;
  return (raw: string): number => {
    if (!/^-?\d+$/.test(raw)) {
      throw new InvalidArgumentError(`must be ${rangeText}`);
    }
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value < min || (max !== undefined && value > max)) {
      throw new InvalidArgumentError(`must be ${rangeText}`);
    }
    return value;
  };
}

export function parseRecentKinds(raw: string): RecentKind[] {
  const parts = raw.split(",").map((part) => part.trim().toLowerCase());
  if (parts.length === 0 || parts.some((p) => p.length === 0)) {
    throw new InvalidArgumentError(
      `must be a comma-separated list of: ${VALID_RECENT_KINDS.join(", ")}`,
    );
  }
  const seen = new Set<RecentKind>();
  const result: RecentKind[] = [];
  for (const part of parts) {
    if (!(VALID_RECENT_KINDS as readonly string[]).includes(part)) {
      throw new InvalidArgumentError(
        `unknown kind "${part}". Valid kinds: ${VALID_RECENT_KINDS.join(", ")}`,
      );
    }
    const kind = part as RecentKind;
    if (!seen.has(kind)) {
      seen.add(kind);
      result.push(kind);
    }
  }
  return result;
}

export function parseSearchScope(raw: string): SearchScope {
  const normalized = raw.trim().toLowerCase();
  if (!(VALID_SEARCH_SCOPES as readonly string[]).includes(normalized)) {
    throw new InvalidArgumentError(`use one of: ${VALID_SEARCH_SCOPES.join(", ")}`);
  }
  return normalized as SearchScope;
}
