export type TeamsErrorCode =
  | "not_installed"
  | "outdated"
  | "timeout"
  | "unconfirmed"
  | "auth_required"
  | "invalid_arguments"
  | "error"
  | `http_${number}`;

export class TeamsError extends Error {
  constructor(
    readonly code: TeamsErrorCode,
    message: string,
  ) {
    super(message);
    this.name = "TeamsError";
  }
}

// The extension only passes arguments teams-cli knows, unless the installed one is too old.
const UNKNOWN_ARGUMENTS = /^(unknown (command|option)|too many arguments) /;

/** teams-cli reports a failure as one JSON line on stderr; debug or warning lines may precede it. */
export function parseTeamsError(stderr: string): TeamsError {
  const lines = stderr.trim().split("\n").reverse();
  for (const line of lines) {
    try {
      const parsed = JSON.parse(line) as { error?: unknown; message?: unknown };
      if (typeof parsed.error === "string" && typeof parsed.message === "string") {
        if (parsed.error === "invalid_arguments" && UNKNOWN_ARGUMENTS.test(parsed.message)) {
          return new TeamsError(
            "outdated",
            "The installed teams-cli is too old for this. Update it, then try again",
          );
        }
        return new TeamsError(parsed.error as TeamsErrorCode, parsed.message);
      }
    } catch {
      // not the JSON line
    }
  }
  return new TeamsError("error", stderr.trim() || "teams-cli failed without an error message");
}
