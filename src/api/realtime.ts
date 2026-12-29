import { randomUUID } from "node:crypto";
import { SCOPES } from "../auth/scopes";
import {
  AuthRequiredError,
  DEFAULT_TROUTER_HOST,
  type TeamsSession,
} from "../auth/session";
import { userIdFromToken } from "../auth/store";
import {
  extractUserIdFromMri,
  isWrittenMessageType,
  parseChatsvcMessage,
  type RawChatsvcMessage,
} from "./message-parser";
import { fetchMissedMessages } from "./missed-messages";

const REGISTRAR_URL = "https://teams.cloud.microsoft/registrar/prod/V2/registrations";
const UI_VERSION = "1415/26091712213";
const CLIENT_VERSION = "2026.36.01.1";
const TROUTER_DOMAIN = ".trouter.teams.microsoft.com";
const DEFAULT_REGISTRATION_TTL_SECS = 3600;
const DEFAULT_PING_INTERVAL_MS = 30_000;
const DEFAULT_RECONNECT_BASE_MS = 2_000;
const DEFAULT_RECONNECT_MAX_MS = 30_000;
/** Teams answers each ping at once, so silence past the next one means a dead connection. */
const SILENT_PINGS_LIMIT = 1.5;
/** Covers messages Teams had stored but not delivered yet, and a clock slightly off from Teams'. */
const RECOVERY_MARGIN_MS = 10_000;
const RECOVERY_ATTEMPTS = 3;
const MAX_REMEMBERED_MESSAGES = 5_000;

export interface WatchWebSocket {
  readonly readyState: number;
  send(data: string): void;
  close(code?: number, reason?: string): void;
  addEventListener(type: "open", listener: () => void): void;
  addEventListener(type: "message", listener: (ev: { data: unknown }) => void): void;
  addEventListener(type: "error", listener: () => void): void;
  addEventListener(type: "close", listener: (ev: { code?: number }) => void): void;
}

export const WATCH_EVENT_KINDS = [
  "new_message",
  "message_update",
  "typing",
  "read_receipt",
  "pins_changed",
  "thread_update",
  "presence",
  "other",
] as const;

export type WatchEventKind = (typeof WATCH_EVENT_KINDS)[number];

export interface WatchEvent {
  /** The last three report on the connection itself: no filter hides them, and `once` ignores them. */
  event_kind: WatchEventKind | "connected" | "disconnected" | "recovered";
  resource_type?: string;
  conversation_id?: string;
  message_id?: string;
  sender?: string;
  sender_id?: string;
  text?: string;
  typing?: "start" | "clear";
  received_at: string;
  /** On a message that arrived while disconnected, with the time it was sent. */
  recovered?: true;
  sent_at?: string;
  /** On `disconnected`. */
  reason?: string;
  /** On connection events: when Teams was last known to be delivering. */
  gap_started_at?: string;
  /** On `recovered`: how many messages the catch-up emitted, and whether it may have missed any. */
  recovered_messages?: number;
  complete?: boolean;
  error?: string;
  raw?: unknown;
}

/** Whether an event reports on the connection rather than on something in Teams. */
export function isConnectionEvent(event: WatchEvent): boolean {
  return ["connected", "disconnected", "recovered"].includes(event.event_kind);
}

export interface WatchOptions {
  conversationId?: string;
  /** Only emit these kinds; all of them when omitted. */
  kinds?: readonly WatchEventKind[];
  /**
   * Skip the user's own new messages and typing. Updates to their messages still come through:
   * an update names the message's author, not whoever caused it.
   */
  notFromMe?: boolean;
  /**
   * Only emit the user's own new messages and typing. Nothing else passes, updates to their
   * messages included, because those can be someone else's doing.
   */
  fromMe?: boolean;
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

/** `kind:id:endpoint[:data]`. Teams leaves out the last colon when there is no data, as in `1::`. */
export function parseTrouterFrame(text: string): { kind: string; data: string } | null {
  const match = /^(\d):[^:]*:[^:]*(?::([\s\S]*))?$/.exec(text);
  return match ? { kind: match[1]!, data: match[2] ?? "" } : null;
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
): WatchEventKind {
  if (resourceType === "NewMessage") {
    if (messageType.startsWith("Control/Typing") || messageType.startsWith("Control/ClearTyping")) {
      return "typing";
    }
    if (messageType === "ThreadActivity/MemberConsumptionHorizonUpdate") return "read_receipt";
    if (messageType === "ThreadActivity/PinnedItemsUpdate") return "pins_changed";
    return isWrittenMessageType(messageType) ? "new_message" : "other";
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

  const startedAtMs = Date.now();
  let myUserId: string | undefined;
  let online: boolean | null = null;
  /** When Teams was last known to be delivering events. */
  let aliveAtMs = startedAtMs;
  /** Start of a gap whose messages haven't been recovered yet. */
  let gapStartMs: number | null = null;
  let recovery = Promise.resolve();
  /** Live events waiting for a catch-up: one list per pending catch-up, oldest first. */
  let held: WatchEvent[][] = [];
  const emittedMessages = new Set<string>();

  /** Returns whether the event passed the filters and hadn't been emitted before. */
  const emit = (event: WatchEvent): boolean => {
    if (stopped) return false;
    const { event_kind: kind } = event;
    const aboutConnection = isConnectionEvent(event);
    if (!aboutConnection) {
      if (opts.kinds && !(opts.kinds as readonly string[]).includes(kind)) return false;
      const mine =
        myUserId !== undefined &&
        (kind === "new_message" || kind === "typing") &&
        event.sender_id?.toLowerCase() === myUserId.toLowerCase();
      if (mine ? opts.notFromMe : opts.fromMe) return false;
      if (kind === "new_message" && event.message_id) {
        const key = `${event.conversation_id} ${event.message_id}`;
        if (emittedMessages.has(key)) return false;
        emittedMessages.add(key);
        if (emittedMessages.size > MAX_REMEMBERED_MESSAGES) {
          emittedMessages.delete(emittedMessages.values().next().value!);
        }
      }
    }
    opts.onEvent(event);
    if (opts.once && !aboutConnection) {
      // This was the one event asked for.
      held = [];
      stopAll();
    }
    return true;
  };

  /** Live events wait for the catch-ups before them, so that messages come out in order. */
  const deliver = (event: WatchEvent) => {
    const latest = held.at(-1);
    if (latest) latest.push(event);
    else emit(event);
  };

  const recover = async (sinceMs: number): Promise<void> => {
    const gapStartedAt = new Date(sinceMs).toISOString();
    for (let attempt = 1; !stopped; attempt++) {
      try {
        const missed = await fetchMissedMessages(session.withSignal(controller.signal), {
          conversationId: opts.conversationId,
          sinceMs: Math.max(startedAtMs, sinceMs - RECOVERY_MARGIN_MS),
        });
        // A stop partway leaves what was read so far, and none of it can go out any more.
        if (stopped) return;
        let count = 0;
        for (const m of missed.messages) {
          const emitted = emit({
            event_kind: "new_message",
            conversation_id: m.conversation_id,
            message_id: m.message_id,
            ...(m.sender ? { sender: m.sender } : {}),
            ...(m.sender_id ? { sender_id: m.sender_id } : {}),
            ...(m.text ? { text: m.text } : {}),
            sent_at: m.time,
            received_at: new Date().toISOString(),
            recovered: true,
          });
          if (emitted) count++;
        }
        emit({
          event_kind: "recovered",
          gap_started_at: gapStartedAt,
          recovered_messages: count,
          complete: missed.complete,
          received_at: new Date().toISOString(),
        });
        opts.onStatus?.(
          `Recovered ${count} message(s) missed since ${gapStartedAt}` +
            (missed.complete ? "" : "; there may be more, check with `teams recent`"),
        );
        return;
      } catch (err) {
        if (stopped) return;
        if (attempt < RECOVERY_ATTEMPTS && !(err instanceof AuthRequiredError)) {
          await sleepAbortable(reconnectBaseMs * 2 ** (attempt - 1), controller.signal);
          continue;
        }
        // The next reconnect tries this gap again.
        gapStartMs = Math.min(sinceMs, gapStartMs ?? sinceMs);
        const error = err instanceof Error ? err.message : String(err);
        emit({
          event_kind: "recovered",
          gap_started_at: gapStartedAt,
          recovered_messages: 0,
          complete: false,
          error,
          received_at: new Date().toISOString(),
        });
        opts.onStatus?.(`Could not recover messages missed since ${gapStartedAt}: ${error}`);
        return;
      }
    }
  };

  const onOffline = (reason: string) => {
    gapStartMs ??= aliveAtMs;
    if (online === false) return;
    online = false;
    emit({
      event_kind: "disconnected",
      reason,
      gap_started_at: new Date(gapStartMs).toISOString(),
      received_at: new Date().toISOString(),
    });
  };

  const onOnline = () => {
    online = true;
    aliveAtMs = Date.now();
    const sinceMs = gapStartMs;
    gapStartMs = null;
    emit({
      event_kind: "connected",
      ...(sinceMs !== null ? { gap_started_at: new Date(sinceMs).toISOString() } : {}),
      received_at: new Date().toISOString(),
    });
    if (sinceMs === null || (opts.kinds && !opts.kinds.includes("new_message"))) return;
    held.push([]);
    recovery = recovery
      .then(() => recover(sinceMs))
      .finally(() => held.shift()?.forEach(emit));
  };

  const stopAll = () => {
    if (stopped) return;
    const events = held.flat();
    held = [];
    events.forEach(emit);
    // Releasing an event can stop the watch by itself, with `once`.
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
        onOffline(`setup failed: ${err instanceof Error ? err.message : String(err)}`);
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

      myUserId = opts.notFromMe || opts.fromMe ? userIdFromToken(token) : undefined;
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
        deliver,
        signal: controller.signal,
        createWebSocket,
        registerTrouter,
        pingIntervalMs,
        renewIntervalMs,
        onRegistered: () => {
          consecutiveFailures = 0;
          onOnline();
        },
        onAlive: () => {
          aliveAtMs = Date.now();
        },
      });

      if (outcome.kind === "done" || stopped) {
        return;
      }
      if (outcome.kind === "fatal") {
        throw outcome.error;
      }

      consecutiveFailures++;
      onOffline(outcome.reason);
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
  deliver: (event: WatchEvent) => void;
  signal: AbortSignal;
  createWebSocket: (url: string) => WatchWebSocket;
  registerTrouter: (surl: string) => Promise<void>;
  pingIntervalMs: number;
  renewIntervalMs: number;
  onRegistered: () => void;
  /** Called for every frame once registered. */
  onAlive: () => void;
}): Promise<ConnectionOutcome> {
  const {
    wsUrl,
    host,
    token,
    opts,
    deliver,
    signal,
    createWebSocket,
    registerTrouter,
    pingIntervalMs,
    renewIntervalMs,
    onRegistered,
    onAlive,
  } = params;

  return new Promise<ConnectionOutcome>((resolve) => {
    let settled = false;
    let ackCounter = 0;
    let pingTimer: ReturnType<typeof setInterval> | null = null;
    let renewTimer: ReturnType<typeof setInterval> | null = null;
    let renewing = false;
    let registered = false;
    let lastFrameAtMs = Date.now();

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

    pingTimer = setInterval(() => {
      const silentMs = Date.now() - lastFrameAtMs;
      if (silentMs > pingIntervalMs * SILENT_PINGS_LIMIT) {
        finish({
          kind: "reconnect",
          reason: `no answer for ${Math.round(silentMs / 1000)}s`,
          error: new Error(`Trouter stopped answering (${host})`),
        });
        return;
      }
      if (ws.readyState === WebSocket.OPEN) {
        ackCounter++;
        try {
          ws.send(`5:${ackCounter}+::${JSON.stringify({ name: "ping", args: [] })}`);
        } catch {
          finish({ kind: "reconnect", reason: "ping send failed" });
        }
      }
    }, pingIntervalMs);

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
              registered = true;
              opts.onStatus?.(`Connected to Teams realtime (${host})`);
              onRegistered();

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
            deliver({
              event_kind: "presence",
              received_at: now,
              ...(opts.includeRaw ? { raw: body } : {}),
            });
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

          deliver(event);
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
      lastFrameAtMs = Date.now();
      if (registered && !settled) onAlive();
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
