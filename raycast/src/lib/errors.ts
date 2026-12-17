export type TcliErrorCode =
  "not_installed" | "timeout" | "auth_required" | "invalid_arguments" | "error" | `http_${number}`;

export class TcliError extends Error {
  constructor(
    readonly code: TcliErrorCode,
    message: string,
  ) {
    super(message);
    this.name = "TcliError";
  }
}

/** tcli reports a failure as one JSON line on stderr; debug or warning lines may precede it. */
export function parseTcliError(stderr: string): TcliError {
  const lines = stderr.trim().split("\n").reverse();
  for (const line of lines) {
    try {
      const parsed = JSON.parse(line) as { error?: unknown; message?: unknown };
      if (typeof parsed.error === "string" && typeof parsed.message === "string") {
        return new TcliError(parsed.error as TcliErrorCode, parsed.message);
      }
    } catch {
      // not the JSON line
    }
  }
  return new TcliError("error", stderr.trim() || "tcli failed without an error message");
}
