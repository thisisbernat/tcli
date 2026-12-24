export type TeamsErrorCode =
  "not_installed" | "timeout" | "auth_required" | "invalid_arguments" | "error" | `http_${number}`;

export class TeamsError extends Error {
  constructor(
    readonly code: TeamsErrorCode,
    message: string,
  ) {
    super(message);
    this.name = "TeamsError";
  }
}

/** teams-cli reports a failure as one JSON line on stderr; debug or warning lines may precede it. */
export function parseTeamsError(stderr: string): TeamsError {
  const lines = stderr.trim().split("\n").reverse();
  for (const line of lines) {
    try {
      const parsed = JSON.parse(line) as { error?: unknown; message?: unknown };
      if (typeof parsed.error === "string" && typeof parsed.message === "string") {
        return new TeamsError(parsed.error as TeamsErrorCode, parsed.message);
      }
    } catch {
      // not the JSON line
    }
  }
  return new TeamsError("error", stderr.trim() || "teams-cli failed without an error message");
}
