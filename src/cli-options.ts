import { InvalidArgumentError } from "commander";
import { PRESENCE_STATES, type PresenceState } from "./api/presence";
import { WATCH_EVENT_KINDS, type WatchEventKind } from "./api/realtime";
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

function parseKinds<K extends string>(raw: string, valid: readonly K[]): K[] {
  const parts = raw.split(",").map((part) => part.trim().toLowerCase());
  if (parts.length === 0 || parts.some((p) => p.length === 0)) {
    throw new InvalidArgumentError(
      `must be a comma-separated list of: ${valid.join(", ")}`,
    );
  }
  const seen = new Set<K>();
  const result: K[] = [];
  for (const part of parts) {
    if (!(valid as readonly string[]).includes(part)) {
      throw new InvalidArgumentError(
        `unknown kind "${part}". Valid kinds: ${valid.join(", ")}`,
      );
    }
    const kind = part as K;
    if (!seen.has(kind)) {
      seen.add(kind);
      result.push(kind);
    }
  }
  return result;
}

export function parseRecentKinds(raw: string): RecentKind[] {
  return parseKinds(raw, VALID_RECENT_KINDS);
}

export function parseWatchKinds(raw: string): WatchEventKind[] {
  return parseKinds(raw, WATCH_EVENT_KINDS);
}

export function parseSearchScope(raw: string): SearchScope {
  const normalized = raw.trim().toLowerCase();
  if (!(VALID_SEARCH_SCOPES as readonly string[]).includes(normalized)) {
    throw new InvalidArgumentError(`use one of: ${VALID_SEARCH_SCOPES.join(", ")}`);
  }
  return normalized as SearchScope;
}

/** An SSH destination. A leading dash would reach ssh as an option. */
export function parseSshHost(raw: string): string {
  if (!raw || raw.startsWith("-") || /\s/.test(raw)) {
    throw new InvalidArgumentError("must be an SSH destination, such as user@server or a Host from ~/.ssh/config");
  }
  return raw;
}

const PRESENCE_STATE_ALIASES: Record<string, PresenceState> = {
  donotdisturb: "dnd",
  berightback: "brb",
};

export function parsePresenceState(raw: string): PresenceState {
  const normalized = raw.toLowerCase().replace(/[\s_-]+/g, "");
  const state = PRESENCE_STATE_ALIASES[normalized] ?? normalized;
  if (!(PRESENCE_STATES as readonly string[]).includes(state)) {
    throw new InvalidArgumentError(`use one of: ${PRESENCE_STATES.join(", ")}`);
  }
  return state as PresenceState;
}

/**
 * Checks whether `--json` appears as a flag in raw CLI args, stopping at `--`
 * and skipping values belonging to options that take an argument.
 */
export function hasJsonFlagInArgv(
  args: readonly string[],
  valueTakingFlags: ReadonlySet<string>,
): boolean {
  for (let i = 0; i < args.length; i++) {
    const token = args[i]!;
    if (token === "--") return false;
    if (token === "--json") return true;
    if (valueTakingFlags.has(token)) {
      i++;
    }
  }
  return false;
}
