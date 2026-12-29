import { afterEach, describe, expect, test } from "bun:test";
import {
  existsSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  rmSync,
  symlinkSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  AmsClient,
  isAllowedExternalImageUrl,
  readResponseBytesWithLimit,
} from "../src/api/ams";
import { ChatsClient } from "../src/api/chats";
import { fetchMissedMessages } from "../src/api/missed-messages";
import { isConnectionEvent, watchEvents, type WatchEvent, type WatchOptions, type WatchWebSocket } from "../src/api/realtime";
import { waitForCdpReady } from "../src/auth/browser";
import { SCOPES, scopeKey } from "../src/auth/scopes";
import {
  AuthRequiredError,
  TeamsApiError,
  TeamsSession,
  UnconfirmedWriteError,
} from "../src/auth/session";
import {
  PROFILE_MARKER_FILENAME,
  prepareProfileDir,
  TokenStore,
  withFileLock,
} from "../src/auth/store";
import { formatRecentMessages } from "../src/format";

const tempDirs: string[] = [];

function makeTempDir(): string {
  const dir = mkdtempSync(join(tmpdir(), "teams-cli-test-"));
  tempDirs.push(dir);
  return dir;
}

afterEach(() => {
  while (tempDirs.length > 0) {
    const dir = tempDirs.pop()!;
    rmSync(dir, { recursive: true, force: true });
  }
});

describe("TokenStore atomicity, merging, and file locking", () => {
  test("saves atomically without leaving temp files and merges concurrent writers", () => {
    const dir = makeTempDir();
    const storeA = new TokenStore(dir);
    const storeB = new TokenStore(dir);

    const future = Date.now() + 3_600_000;
    storeA.setToken("scopeA", { token: "tok-a", expiresAt: future, scopes: ["a"] });
    storeA.save();

    // storeB was constructed before storeA saved; saving storeB must preserve scopeA
    storeB.setToken("scopeB", { token: "tok-b", expiresAt: future, scopes: ["b"] });
    storeB.save();

    const files = readdirSync(dir);
    expect(files).toEqual(["tokens.json"]);

    const storeC = new TokenStore(dir);
    expect(storeC.getToken("scopeA")?.token).toBe("tok-a");
    expect(storeC.getToken("scopeB")?.token).toBe("tok-b");
  });

  test("withFileLock serializes concurrent callers and recovers stale dead-PID locks", async () => {
    const dir = makeTempDir();
    const lockPath = join(dir, "refresh.lock");

    // Seed a stale lock from a dead PID
    writeFileSync(
      lockPath,
      JSON.stringify({ pid: 999_999, owner: "dead", createdAt: Date.now() }),
      "utf8",
    );

    const order: string[] = [];
    const p1 = withFileLock(
      lockPath,
      async () => {
        order.push("start-1");
        await Bun.sleep(60);
        order.push("end-1");
        return 1;
      },
      { pollMs: 10, timeoutMs: 2000 },
    );

    await Bun.sleep(15);
    const p2 = withFileLock(
      lockPath,
      async () => {
        order.push("start-2");
        order.push("end-2");
        return 2;
      },
      { pollMs: 10, timeoutMs: 2000 },
    );

    const results = await Promise.all([p1, p2]);
    expect(results).toEqual([1, 2]);
    expect(order).toEqual(["start-1", "end-1", "start-2", "end-2"]);
  });
});

describe("browser waitForCdpReady", () => {
  test("stops immediately when the browser exits instead of waiting for full timeout", async () => {
    const start = Date.now();
    await expect(
      waitForCdpReady("http://127.0.0.1:1", 15_000, () => ({
        exited: true,
        code: 0,
        signal: null,
        error: null,
      })),
    ).rejects.toThrow(/Browser exited before DevTools endpoint became ready/);
    expect(Date.now() - start).toBeLessThan(500);
  });
});

describe("TeamsSession.request retry and redirect behavior", () => {
  test("resets forceRefresh after 401 so subsequent 429 retries do not re-refresh", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });

    const getTokenCalls: Array<{ forceRefresh?: boolean; rejectedToken?: string }> = [];
    let tokenSeq = 0;
    session.getToken = async (_scope, opts = {}) => {
      getTokenCalls.push({ forceRefresh: opts.forceRefresh, rejectedToken: opts.rejectedToken });
      if (opts.forceRefresh || tokenSeq === 0) tokenSeq++;
      return `tok-${tokenSeq}`;
    };

    const originalFetch = globalThis.fetch;
    let fetchCalls = 0;
    const statuses = [401, 429, 429, 200];
    globalThis.fetch = (async (_input: RequestInfo | URL, init?: RequestInit) => {
      expect(init?.redirect).toBe("manual");
      const status = statuses[fetchCalls++] ?? 200;
      const headers = new Headers();
      if (status === 429) headers.set("Retry-After", "0");
      return new Response(JSON.stringify({ ok: status === 200 }), { status, headers });
    }) as unknown as typeof fetch;

    try {
      const res = await session.request<{ ok: boolean }>(
        "https://graph.microsoft.com/v1.0/me",
        SCOPES.graphMe,
      );
      expect(res.body.ok).toBe(true);
      expect(fetchCalls).toBe(4);
      expect(getTokenCalls).toEqual([
        { forceRefresh: false, rejectedToken: undefined },
        { forceRefresh: true, rejectedToken: "tok-1" },
        { forceRefresh: false, rejectedToken: "tok-1" },
        { forceRefresh: false, rejectedToken: "tok-1" },
      ]);
    } finally {
      globalThis.fetch = originalFetch;
    }
  });

  test("handles 429 followed by 401 by still refreshing once", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });

    const forceFlags: boolean[] = [];
    let version = 1;
    session.getToken = async (_scope, opts = {}) => {
      forceFlags.push(Boolean(opts.forceRefresh));
      if (opts.forceRefresh) version++;
      return `tok-${version}`;
    };

    const originalFetch = globalThis.fetch;
    const statuses = [429, 401, 200];
    let idx = 0;
    globalThis.fetch = (async () => {
      const status = statuses[idx++] ?? 200;
      const headers = new Headers();
      if (status === 429) headers.set("Retry-After", "0");
      return new Response(JSON.stringify({ ok: true }), { status, headers });
    }) as unknown as typeof fetch;

    try {
      const res = await session.request<{ ok: boolean }>(
        "https://graph.microsoft.com/v1.0/me",
        SCOPES.graphMe,
      );
      expect(res.body.ok).toBe(true);
      expect(forceFlags).toEqual([false, false, true]);
    } finally {
      globalThis.fetch = originalFetch;
    }
  });

  test("refuses to follow 3xx redirects on credentialed requests", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getToken = async () => "tok-1";

    const originalFetch = globalThis.fetch;
    globalThis.fetch = (async () =>
      new Response(null, {
        status: 302,
        headers: { Location: "https://evil.example/steal" },
      })) as unknown as typeof fetch;

    try {
      await expect(
        session.request("https://graph.microsoft.com/v1.0/me", SCOPES.graphMe),
      ).rejects.toThrow(/Refusing to follow HTTP 302 redirect/);
    } finally {
      globalThis.fetch = originalFetch;
    }
  });
});

class FakeWebSocket implements WatchWebSocket {
  readyState = 1; // OPEN
  sent: string[] = [];
  private listeners: Record<string, Array<(ev: never) => void>> = {
    open: [],
    message: [],
    error: [],
    close: [],
  };

  addEventListener(type: "open", listener: () => void): void;
  addEventListener(type: "message", listener: (ev: { data: unknown }) => void): void;
  addEventListener(type: "error", listener: () => void): void;
  addEventListener(type: "close", listener: (ev: { code?: number }) => void): void;
  addEventListener(type: string, listener: (...args: never[]) => void): void {
    this.listeners[type]?.push(listener as (ev: never) => void);
  }

  send(data: string): void {
    this.sent.push(data);
  }

  close(code = 1000): void {
    if (this.readyState === 3) return;
    this.readyState = 3;
    this.emit("close", { code });
  }

  emit(type: string, ev: unknown = {}): void {
    for (const fn of [...(this.listeners[type] ?? [])]) {
      (fn as (arg: unknown) => void)(ev);
    }
  }
}

describe("watchEvents renewal, reconnect, and error resilience", () => {
  test("renews registration periodically, survives bad messages, and reconnects on close with fresh token", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getAuthz = async () => ({
      skypeToken: "sk",
      expiresAt: Date.now() + 3_600_000,
      region: "emea",
      trouterHost: "go-eu.trouter.teams.microsoft.com",
    });

    let tokenCount = 0;
    session.getToken = async () => `ic3-token-${++tokenCount}`;

    let registrationCalls = 0;
    session.request = (async () => {
      registrationCalls++;
      return { status: 200, headers: new Headers(), body: {}, retryAfter: null };
    }) as TeamsSession["request"];

    const sockets: FakeWebSocket[] = [];
    const events: WatchEvent[] = [];
    const ac = new AbortController();

    const watchPromise = watchEvents(session, {
      signal: ac.signal,
      renewIntervalMs: 35,
      pingIntervalMs: 5_000,
      reconnectBaseDelayMs: 20,
      maxReconnectDelayMs: 50,
      createWebSocket: () => {
        const ws = new FakeWebSocket();
        sockets.push(ws);
        return ws;
      },
      onEvent: (ev) => {
        if (isConnectionEvent(ev)) return;
        events.push(ev);
        if (events.length >= 2) {
          ac.abort();
        }
      },
    });

    // Wait for first socket
    await Bun.sleep(20);
    expect(sockets).toHaveLength(1);
    const ws1 = sockets[0]!;
    ws1.emit("open");
    ws1.emit("message", { data: "1::" });
    expect(ws1.sent.some((m) => m.includes("ic3-token-1"))).toBe(true);

    // Trigger trouter.connected -> initial registration + renewal after 35ms
    ws1.emit("message", {
      data: `5:::${JSON.stringify({ name: "trouter.connected", args: [{ surl: "https://surl/1" }] })}`,
    });
    await Bun.sleep(95);
    expect(registrationCalls).toBeGreaterThanOrEqual(2);

    // Send a message with an out-of-range entity AND a valid message
    ws1.emit("message", {
      data: `3:::${JSON.stringify({
        id: 1,
        url: "/v4/f/x/messaging",
        body: JSON.stringify({
          resourceType: "NewMessage",
          resource: {
            id: "1001",
            messagetype: "RichText/Html",
            conversationLink: "https://emea/conversations/19:chat1",
            imdisplayname: "Alice",
            content: "<p>Hello &#1114112; world</p>",
          },
        }),
      })}`,
    });
    await Bun.sleep(10);
    expect(events).toHaveLength(1);
    expect(events[0]?.text).toBe("Hello &#1114112; world");

    // Drop ws1 abnormally -> should reconnect with fresh ic3-token-2
    ws1.readyState = 3;
    ws1.emit("close", { code: 1006 });

    await Bun.sleep(60);
    expect(sockets).toHaveLength(2);
    const ws2 = sockets[1]!;
    ws2.emit("open");
    ws2.emit("message", { data: "1::" });
    expect(ws2.sent.some((m) => m.includes("ic3-token-2"))).toBe(true);

    ws2.emit("message", {
      data: `3:::${JSON.stringify({
        id: 2,
        url: "/v4/f/x/messaging",
        body: JSON.stringify({
          resourceType: "NewMessage",
          resource: {
            id: "1002",
            messagetype: "RichText/Html",
            conversationLink: "https://emea/conversations/19:chat1",
            imdisplayname: "Bob",
            content: "<p>After reconnect</p>",
          },
        }),
      })}`,
    });

    await watchPromise;
    expect(events).toHaveLength(2);
    expect(events[1]?.text).toBe("After reconnect");
  });

  test("stops immediately on AuthRequiredError instead of reconnecting", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getAuthz = async () => ({
      skypeToken: "sk",
      expiresAt: Date.now() + 3_600_000,
      region: "emea",
      trouterHost: "go-eu.trouter.teams.microsoft.com",
    });
    session.getToken = async () => {
      throw new AuthRequiredError("sign in required");
    };

    await expect(
      watchEvents(session, {
        reconnectBaseDelayMs: 10,
        onEvent: () => {},
      }),
    ).rejects.toThrow(AuthRequiredError);
  });
});

describe("ChatsClient recent paging, channel budgets, and mentions", () => {
  test("does not let 30 active chats starve channels and ranks active channels first", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.store.setToken(scopeKey(SCOPES.ic3), {
      token: "t",
      expiresAt: Date.now() + 3_600_000,
      scopes: [],
    });
    session.getRegion = async () => "emea";

    const now = Date.now();
    const rawConversations = [
      // 30 active chats
      ...Array.from({ length: 30 }, (_, i) => ({
        id: `19:chat-${i}@thread.v2`,
        threadProperties: { threadType: "chat", topic: `Chat ${i}` },
        lastMessage: {
          id: String(now - i * 1000),
          originalarrivaltime: new Date(now - i * 1000).toISOString(),
          messagetype: "Text",
          content: `msg ${i}`,
          imdisplayname: "Alice",
        },
      })),
      // Active channel #28 listed late in Graph but active right now in chatsvc
      {
        id: "19:chan-28@thread.tacv2",
        threadProperties: { threadType: "topic" },
        lastMessage: {
          id: String(now + 5000),
          originalarrivaltime: new Date(now + 5000).toISOString(),
          messagetype: "Text",
          content: "channel hello",
          imdisplayname: "Carol",
        },
      },
    ];

    session.request = (async (url: string) => {
      if (url.includes("/users/ME/conversations?")) {
        return {
          status: 200,
          headers: new Headers(),
          body: { conversations: rawConversations },
          retryAfter: null,
        };
      }
      if (url.includes("graph.microsoft.com/v1.0/me/joinedTeams")) {
        return {
          status: 200,
          headers: new Headers(),
          body: { value: [{ id: "team-1", displayName: "Eng" }] },
          retryAfter: null,
        };
      }
      if (url.includes("/teams/team-1/channels")) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            value: Array.from({ length: 30 }, (_, i) => ({
              id: `19:chan-${i}@thread.tacv2`,
              displayName: `Channel ${i}`,
            })),
          },
          retryAfter: null,
        };
      }
      if (url.includes(encodeURIComponent("19:chan-28@thread.tacv2"))) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            messages: [
              {
                id: String(now + 5000),
                originalarrivaltime: new Date(now + 5000).toISOString(),
                messagetype: "Text",
                content: "Important channel post",
                imdisplayname: "Carol",
              },
            ],
          },
          retryAfter: null,
        };
      }
      return {
        status: 200,
        headers: new Headers(),
        body: { messages: [] },
        retryAfter: null,
      };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    const res = await client.recentMessages({
      since: new Date(now - 3_600_000),
      limit: 10,
    });

    expect(res.messages.some((m) => m.kind === "channel" && m.conversation === "Eng / Channel 28")).toBe(
      true,
    );
    expect(res.truncated).toBe(true);
    expect(res.truncation).toEqual({
      chats_skipped: 5,
      channels_skipped: 5,
    });
  });

  test("flags conversation_list_capped only when a conversation left out was active in the window", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";

    const baseTime = Date.parse("2026-12-14T12:00:00.000Z");
    // 90 chats, newest activity first, one hour apart: more than the 80 recent scans.
    const conversations = Array.from({ length: 90 }, (_, i) => {
      const ts = baseTime - i * 3_600_000;
      return {
        id: `19:c${i}@thread.v2`,
        threadProperties: { threadType: "chat", topic: `Chat ${i}` },
        lastMessage: {
          id: String(ts),
          originalarrivaltime: new Date(ts).toISOString(),
          messagetype: "Text",
          content: `Last in ${i}`,
          imdisplayname: "Alice",
        },
      };
    });

    session.request = (async (url: string) => {
      if (url.includes("/users/ME/conversations?")) {
        return { status: 200, headers: new Headers(), body: { conversations }, retryAfter: null };
      }
      const conv = conversations.find((c) => url.includes(encodeURIComponent(c.id)));
      return {
        status: 200,
        headers: new Headers(),
        body: { messages: conv ? [conv.lastMessage] : [] },
        retryAfter: null,
      };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);

    // Window covers chats 0-2; the 10 left out are all older.
    const narrow = await client.recentMessages({ since: new Date(baseTime - 2.5 * 3_600_000), kinds: ["chat"] });
    expect(narrow.messages).toHaveLength(3);
    expect(narrow.truncation?.conversation_list_capped).toBeUndefined();

    // Window reaches chat 85, which the scan left out.
    const wide = await client.recentMessages({ since: new Date(baseTime - 86 * 3_600_000), kinds: ["chat"] });
    expect(wide.truncated).toBe(true);
    expect(wide.truncation?.conversation_list_capped).toBe(true);
  });

  test("pages past 25 messages in a busy chat using next_cursor", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";

    const baseTime = Date.parse("2026-12-14T12:00:00.000Z");
    // 40 messages newest-first split across two chatsvc pages of 20 each
    const allMsgs = Array.from({ length: 40 }, (_, i) => {
      const ts = baseTime - i * 1000;
      return {
        id: String(ts),
        originalarrivaltime: new Date(ts).toISOString(),
        messagetype: "Text",
        content: `Message #${i + 1}`,
        imdisplayname: "Alice",
      };
    });

    const convId = "19:busy@thread.v2";
    const baseUrl = "https://teams.cloud.microsoft/api/chatsvc/emea/v1/users/ME/conversations";

    session.request = (async (url: string) => {
      if (url.includes("/users/ME/conversations?")) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            conversations: [
              {
                id: convId,
                threadProperties: { threadType: "chat", topic: "Busy Chat" },
                lastMessage: allMsgs[0],
              },
            ],
          },
          retryAfter: null,
        };
      }
      if (url.includes("page=2")) {
        return {
          status: 200,
          headers: new Headers(),
          body: { messages: allMsgs.slice(20, 40) },
          retryAfter: null,
        };
      }
      return {
        status: 200,
        headers: new Headers(),
        body: {
          messages: allMsgs.slice(0, 20),
          _metadata: {
            backwardLink: `${baseUrl}/${encodeURIComponent(convId)}/messages?page=2`,
          },
        },
        retryAfter: null,
      };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    const since = new Date(baseTime - 60_000);

    const p1 = await client.recentMessages({ since, limit: 15, kinds: ["chat"] });
    expect(p1.messages).toHaveLength(15);
    expect(p1.messages[0]?.text).toBe("Message #1");
    expect(p1.messages[14]?.text).toBe("Message #15");
    expect(p1.next_cursor).not.toBeNull();

    const p2 = await client.recentMessages({ cursor: p1.next_cursor!, limit: 15, kinds: ["chat"] });
    expect(p2.messages).toHaveLength(15);
    expect(p2.messages[0]?.text).toBe("Message #16");
    expect(p2.messages[14]?.text).toBe("Message #30");
    expect(p2.next_cursor).not.toBeNull();

    const p3 = await client.recentMessages({ cursor: p2.next_cursor!, limit: 15, kinds: ["chat"] });
    expect(p3.messages).toHaveLength(10);
    expect(p3.messages[0]?.text).toBe("Message #31");
    expect(p3.messages[9]?.text).toBe("Message #40");
    expect(p3.next_cursor).toBeNull();
  });

  test("sendMessage dry-run populates not_mentioned and omits unmatched mentions", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";
    session.store.updateAccount({ userId: "me-1", displayName: "Me" });

    const client = new ChatsClient(session);
    const res = await client.sendMessage({
      conversationId: "19:abc@thread.v2",
      text: "Hello @Ada and `@Bob`",
      mentions: [
        { userId: "ada-1", name: "Ada" },
        { userId: "bob-1", name: "Bob" },
        { userId: "ghost-1", name: "Ghost" },
      ],
      dryRun: true,
    });

    expect(res.mentions).toEqual([{ user_id: "ada-1", name: "Ada" }]);
    expect(res.not_mentioned).toEqual(["Bob", "Ghost"]);
    expect(res.html).toContain("<code>@Bob</code>");
    expect(res.html).toContain('itemid="0">Ada</span>');
  });

  test("sendMessage auto-mentions a member whose display name has doubled spaces", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";
    session.store.updateAccount({ userId: "me-1", displayName: "Me" });

    const client = new ChatsClient(session);
    client.getChatAggregatorInfo = async () => ({
      members: [{ user_id: "jane-1", display_name: "Jane  Doe" }],
    });
    const res = await client.sendMessage({
      conversationId: "19:abc@unq.gbl.spaces",
      text: "Thanks @Jane Doe!",
      dryRun: true,
    });

    expect(res.mentions).toEqual([{ user_id: "jane-1", name: "Jane Doe" }]);
    expect(res.html).toContain('itemid="0">Jane Doe</span>');
  });

  test("recentMessages throws when all conversation retrievals fail", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";

    const now = Date.now();
    session.request = (async (url: string) => {
      if (url.includes("/users/ME/conversations?")) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            conversations: [
              {
                id: "19:chat-a@thread.v2",
                threadProperties: { threadType: "chat", topic: "Chat A" },
                lastMessage: {
                  id: String(now),
                  originalarrivaltime: new Date(now).toISOString(),
                  messagetype: "Text",
                  content: "hi",
                  imdisplayname: "Alice",
                },
              },
              {
                id: "19:chat-b@thread.v2",
                threadProperties: { threadType: "chat", topic: "Chat B" },
                lastMessage: {
                  id: String(now - 1000),
                  originalarrivaltime: new Date(now - 1000).toISOString(),
                  messagetype: "Text",
                  content: "hey",
                  imdisplayname: "Bob",
                },
              },
            ],
          },
          retryAfter: null,
        };
      }
      throw new TeamsApiError(503, url, "Service Unavailable");
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    let caught: unknown;
    try {
      await client.recentMessages({ since: new Date(now - 60_000), kinds: ["chat"] });
    } catch (err) {
      caught = err;
    }
    expect(caught).toBeInstanceOf(TeamsApiError);
    expect((caught as TeamsApiError).status).toBe(503);
  });

  test("recentMessages returns partial results and failed_conversations when some chats fail", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";

    const now = Date.now();
    session.request = (async (url: string) => {
      if (url.includes("/users/ME/conversations?")) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            conversations: [
              {
                id: "19:good@thread.v2",
                threadProperties: { threadType: "chat", topic: "Good Chat" },
                lastMessage: {
                  id: String(now),
                  originalarrivaltime: new Date(now).toISOString(),
                  messagetype: "Text",
                  content: "hello",
                  imdisplayname: "Alice",
                },
              },
              {
                id: "19:bad@thread.v2",
                threadProperties: { threadType: "chat", topic: "Broken Chat" },
                lastMessage: {
                  id: String(now - 1000),
                  originalarrivaltime: new Date(now - 1000).toISOString(),
                  messagetype: "Text",
                  content: "oops",
                  imdisplayname: "Bob",
                },
              },
            ],
          },
          retryAfter: null,
        };
      }
      if (url.includes(encodeURIComponent("19:bad@thread.v2"))) {
        throw new TeamsApiError(503, url, "Service Unavailable");
      }
      return {
        status: 200,
        headers: new Headers(),
        body: {
          messages: [
            {
              id: String(now),
              originalarrivaltime: new Date(now).toISOString(),
              messagetype: "Text",
              content: "Still works",
              imdisplayname: "Alice",
            },
          ],
        },
        retryAfter: null,
      };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    const res = await client.recentMessages({ since: new Date(now - 60_000), kinds: ["chat"] });

    expect(res.messages).toHaveLength(1);
    expect(res.messages[0]?.text).toBe("Still works");
    expect(res.failed_conversations).toHaveLength(1);
    expect(res.failed_conversations?.[0]?.conversation_id).toBe("19:bad@thread.v2");
    expect(res.failed_conversations?.[0]?.status).toBe(503);

    // Terminal formatter still surfaces failure warnings even when messages array is empty
    const formattedEmpty = formatRecentMessages([], null, false, undefined, res.failed_conversations);
    expect(formattedEmpty).toContain("No recent messages.");
    expect(formattedEmpty).toContain("Warning: failed to read 1 conversation(s): Broken Chat");
  });

  test("recentMessages rethrows AuthRequiredError immediately instead of treating it as partial", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";

    const now = Date.now();
    session.request = (async (url: string) => {
      if (url.includes("/users/ME/conversations?")) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            conversations: [
              {
                id: "19:ok@thread.v2",
                threadProperties: { threadType: "chat", topic: "OK" },
                lastMessage: {
                  id: String(now),
                  originalarrivaltime: new Date(now).toISOString(),
                  messagetype: "Text",
                  content: "hi",
                  imdisplayname: "Alice",
                },
              },
              {
                id: "19:authfail@thread.v2",
                threadProperties: { threadType: "chat", topic: "Expired" },
                lastMessage: {
                  id: String(now - 1000),
                  originalarrivaltime: new Date(now - 1000).toISOString(),
                  messagetype: "Text",
                  content: "hi",
                  imdisplayname: "Bob",
                },
              },
            ],
          },
          retryAfter: null,
        };
      }
      if (url.includes(encodeURIComponent("19:authfail@thread.v2"))) {
        throw new AuthRequiredError("Session expired");
      }
      return { status: 200, headers: new Headers(), body: { messages: [] }, retryAfter: null };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    await expect(
      client.recentMessages({ since: new Date(now - 60_000), kinds: ["chat"] }),
    ).rejects.toBeInstanceOf(AuthRequiredError);
  });

  test("recentMessages paginates cleanly at limit 200 with 201 messages", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";

    const baseTime = Date.parse("2026-12-14T12:00:00.000Z");
    const allMsgs = Array.from({ length: 201 }, (_, i) => {
      const ts = baseTime - i * 1000;
      return {
        id: String(ts),
        originalarrivaltime: new Date(ts).toISOString(),
        messagetype: "Text",
        content: `Msg #${i + 1}`,
        imdisplayname: "Alice",
      };
    });

    const convId = "19:busy201@thread.v2";
    const baseUrl = "https://teams.cloud.microsoft/api/chatsvc/emea/v1/users/ME/conversations";

    session.request = (async (url: string) => {
      if (url.includes("/users/ME/conversations?")) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            conversations: [
              {
                id: convId,
                threadProperties: { threadType: "chat", topic: "Busy 201" },
                lastMessage: allMsgs[0],
              },
            ],
          },
          retryAfter: null,
        };
      }
      if (url.includes("page=2")) {
        return {
          status: 200,
          headers: new Headers(),
          body: { messages: allMsgs.slice(200) },
          retryAfter: null,
        };
      }
      return {
        status: 200,
        headers: new Headers(),
        body: {
          messages: allMsgs.slice(0, 200),
          _metadata: {
            backwardLink: `${baseUrl}/${encodeURIComponent(convId)}/messages?page=2`,
          },
        },
        retryAfter: null,
      };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    const since = new Date(baseTime - 300_000);

    const p1 = await client.recentMessages({ since, limit: 200, kinds: ["chat"] });
    expect(p1.messages).toHaveLength(200);
    expect(p1.messages[0]?.text).toBe("Msg #1");
    expect(p1.messages[199]?.text).toBe("Msg #200");
    expect(p1.next_cursor).not.toBeNull();
    expect(p1.truncated).toBeUndefined();

    const p2 = await client.recentMessages({ cursor: p1.next_cursor!, limit: 200, kinds: ["chat"] });
    expect(p2.messages).toHaveLength(1);
    expect(p2.messages[0]?.text).toBe("Msg #201");
    expect(p2.next_cursor).toBeNull();
  });

  test("recentMessages breaks cursor ties using conversation_id without skipping messages", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";

    const sameTime = Date.parse("2026-12-14T12:00:00.000Z");
    const sameId = String(sameTime);
    const convA = "19:conv-a@thread.v2";
    const convB = "19:conv-b@thread.v2";

    session.request = (async (url: string) => {
      if (url.includes("/users/ME/conversations?")) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            conversations: [
              {
                id: convA,
                threadProperties: { threadType: "chat", topic: "Conv A" },
                lastMessage: {
                  id: sameId,
                  originalarrivaltime: new Date(sameTime).toISOString(),
                  messagetype: "Text",
                  content: "From A",
                  imdisplayname: "Alice",
                },
              },
              {
                id: convB,
                threadProperties: { threadType: "chat", topic: "Conv B" },
                lastMessage: {
                  id: sameId,
                  originalarrivaltime: new Date(sameTime).toISOString(),
                  messagetype: "Text",
                  content: "From B",
                  imdisplayname: "Bob",
                },
              },
            ],
          },
          retryAfter: null,
        };
      }
      if (url.includes(encodeURIComponent(convA))) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            messages: [
              {
                id: sameId,
                originalarrivaltime: new Date(sameTime).toISOString(),
                messagetype: "Text",
                content: "From A",
                imdisplayname: "Alice",
              },
            ],
          },
          retryAfter: null,
        };
      }
      return {
        status: 200,
        headers: new Headers(),
        body: {
          messages: [
            {
              id: sameId,
              originalarrivaltime: new Date(sameTime).toISOString(),
              messagetype: "Text",
              content: "From B",
              imdisplayname: "Bob",
            },
          ],
        },
        retryAfter: null,
      };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    const since = new Date(sameTime - 60_000);

    const p1 = await client.recentMessages({ since, limit: 1, kinds: ["chat"] });
    expect(p1.messages).toHaveLength(1);
    expect(p1.messages[0]?.conversation_id).toBe(convB);
    expect(p1.next_cursor).not.toBeNull();

    const p2 = await client.recentMessages({ cursor: p1.next_cursor!, limit: 1, kinds: ["chat"] });
    expect(p2.messages).toHaveLength(1);
    expect(p2.messages[0]?.conversation_id).toBe(convA);
    expect(p2.next_cursor).toBeNull();
  });

  test("recentMessages --unread excludes already-read and unknown channels", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";
    session.store.updateAccount({ userId: "me-1", displayName: "Me" });

    const now = Date.now();
    const unreadChannelId = "19:chan-unread@thread.tacv2";
    const readChannelId = "19:chan-read@thread.tacv2";
    const unknownChannelId = "19:chan-unknown@thread.tacv2";

    session.request = (async (url: string) => {
      if (url.includes("/users/ME/conversations?")) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            conversations: [
              {
                id: unreadChannelId,
                threadProperties: { threadType: "topic" },
                properties: { consumptionhorizon: `${now - 10_000};0;0` },
                lastMessage: {
                  id: String(now),
                  originalarrivaltime: new Date(now).toISOString(),
                  from: "https://emea.ng.msg.teams.microsoft.com/v1/users/ME/contacts/8:orgid:other-1",
                  messagetype: "Text",
                  content: "Unread channel post",
                  imdisplayname: "Carol",
                },
              },
              {
                id: readChannelId,
                threadProperties: { threadType: "topic" },
                properties: { consumptionhorizon: `${now + 5_000};0;0` },
                lastMessage: {
                  id: String(now),
                  originalarrivaltime: new Date(now).toISOString(),
                  from: "https://emea.ng.msg.teams.microsoft.com/v1/users/ME/contacts/8:orgid:other-2",
                  messagetype: "Text",
                  content: "Already read post",
                  imdisplayname: "Dave",
                },
              },
            ],
          },
          retryAfter: null,
        };
      }
      if (url.includes("graph.microsoft.com/v1.0/me/joinedTeams")) {
        return {
          status: 200,
          headers: new Headers(),
          body: { value: [{ id: "team-1", displayName: "Eng" }] },
          retryAfter: null,
        };
      }
      if (url.includes("/teams/team-1/channels")) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            value: [
              { id: unreadChannelId, displayName: "Unread" },
              { id: readChannelId, displayName: "Read" },
              { id: unknownChannelId, displayName: "Unknown" },
            ],
          },
          retryAfter: null,
        };
      }
      if (url.includes(encodeURIComponent(unreadChannelId))) {
        return {
          status: 200,
          headers: new Headers(),
          body: {
            messages: [
              {
                id: String(now),
                originalarrivaltime: new Date(now).toISOString(),
                messagetype: "Text",
                content: "Unread channel post",
                imdisplayname: "Carol",
              },
            ],
          },
          retryAfter: null,
        };
      }
      return {
        status: 200,
        headers: new Headers(),
        body: {
          messages: [
            {
              id: String(now),
              originalarrivaltime: new Date(now).toISOString(),
              messagetype: "Text",
              content: "Should not appear when --unread is set",
              imdisplayname: "Dave",
            },
          ],
        },
        retryAfter: null,
      };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    const res = await client.recentMessages({
      since: new Date(now - 60_000),
      unreadOnly: true,
      kinds: ["channel"],
    });

    expect(res.messages).toHaveLength(1);
    expect(res.messages[0]?.conversation_id).toBe(unreadChannelId);
    expect(res.messages[0]?.text).toBe("Unread channel post");
  });

  test("sendMessage refuses to send standalone message when quote-reply target cannot be retrieved", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";
    session.store.updateAccount({ userId: "me-1", displayName: "Me" });

    let postAttempted = false;
    session.request = (async (url: string, _scope: unknown, init?: { method?: string }) => {
      if (init?.method === "POST") {
        postAttempted = true;
      }
      throw new TeamsApiError(404, url, "Not Found");
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    let caught: unknown;
    try {
      await client.sendMessage({
        conversationId: "19:abc@thread.v2",
        text: "Yes, go ahead",
        replyToMessageId: "1700000000000",
      });
    } catch (err) {
      caught = err;
    }

    expect(caught).toBeInstanceOf(TeamsApiError);
    expect((caught as TeamsApiError).status).toBe(404);
    expect((caught as Error).message).toContain("Refusing to send as a standalone message");
    expect(postAttempted).toBe(false);
  });

  test("sendMessage refuses quote-reply when target message lacks sender metadata", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";
    session.store.updateAccount({ userId: "me-1", displayName: "Me" });

    let postAttempted = false;
    session.request = (async (_url: string, _scope: unknown, init?: { method?: string }) => {
      if (init?.method === "POST") {
        postAttempted = true;
      }
      return {
        status: 200,
        headers: new Headers(),
        body: { id: "1700000000000", content: "orphan" },
        retryAfter: null,
      };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    await expect(
      client.sendMessage({
        conversationId: "19:abc@thread.v2",
        text: "Yes",
        replyToMessageId: "1700000000000",
      }),
    ).rejects.toThrow("missing sender metadata");
    expect(postAttempted).toBe(false);
  });

  test("sendMessage dry-run validates images and includes attachment preview metadata", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";
    session.store.updateAccount({ userId: "me-1", displayName: "Me" });

    const client = new ChatsClient(session);

    // Invalid image bytes rejected on dry-run
    await expect(
      client.sendMessage({
        conversationId: "19:abc@thread.v2",
        text: "Chart attached",
        images: [{ bytes: new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]), filename: "bad.png" }],
        dryRun: true,
      }),
    ).rejects.toThrow("valid PNG, JPEG, GIF, or WebP");

    // Empty image rejected on dry-run
    await expect(
      client.sendMessage({
        conversationId: "19:abc@thread.v2",
        text: "Empty attached",
        images: [{ bytes: new Uint8Array(0), filename: "empty.png" }],
        dryRun: true,
      }),
    ).rejects.toThrow("Image size must be between");

    // Valid PNG header accepted on dry-run with metadata + preview HTML
    const pngBytes = new Uint8Array([
      0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d,
    ]);
    const res = await client.sendMessage({
      conversationId: "19:abc@thread.v2",
      text: "Chart attached",
      images: [{ bytes: pngBytes, filename: "chart.png" }],
      dryRun: true,
    });

    expect(res.dry_run).toBe(true);
    expect(res.images_uploaded).toBe(0);
    expect(res.images).toEqual([{ filename: "chart.png", mime_type: "image/png", bytes: 12 }]);
    expect(res.html).toContain('src="dry-run://chart.png"');
  });

  test("sendMessage constructs blockquote and qtdMsgs when quote-reply target succeeds", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";
    session.store.updateAccount({ userId: "me-1", displayName: "Me" });

    let postedBody: Record<string, unknown> | undefined;
    session.request = (async (_url: string, _scope: unknown, init?: { method?: string; body?: unknown }) => {
      if (init?.method === "POST") {
        postedBody = init.body as Record<string, unknown>;
        return {
          status: 201,
          headers: new Headers(),
          body: { OriginalArrivalTime: 1700000001000 },
          retryAfter: null,
        };
      }
      return {
        status: 200,
        headers: new Headers(),
        body: {
          id: "1700000000000",
          originalarrivaltime: "2026-12-14T10:00:00.000Z",
          from: "https://emea.ng.msg.teams.microsoft.com/v1/users/ME/contacts/8:orgid:alice-1",
          imdisplayname: "Alice",
          messagetype: "Text",
          content: "Should we ship?",
        },
        retryAfter: null,
      };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    const res = await client.sendMessage({
      conversationId: "19:abc@thread.v2",
      text: "Yes, go ahead",
      replyToMessageId: "1700000000000",
    });

    expect(res.message_id).toBe("1700000001000");
    expect(String(postedBody?.content)).toContain('<blockquote itemscope="" itemtype="http://schema.skype.com/Reply"');
    const props = postedBody?.properties as Record<string, unknown>;
    const qtd = JSON.parse(String(props.qtdMsgs)) as Array<{ messageId: string; sender: string }>;
    expect(qtd).toHaveLength(1);
    expect(qtd[0]?.messageId).toBe("1700000000000");
    expect(qtd[0]?.sender).toBe("8:orgid:alice-1");
  });

  test("recentMessages reports conversation_list_capped when >80 chats exist", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";

    const now = Date.now();
    const rawConversations = Array.from({ length: 85 }, (_, i) => ({
      id: `19:chat-${i}@thread.v2`,
      threadProperties: { threadType: "chat", topic: `Chat ${i}` },
      lastMessage: {
        id: String(now - i * 1000),
        originalarrivaltime: new Date(now - i * 1000).toISOString(),
        messagetype: "Text",
        content: `msg ${i}`,
        imdisplayname: "Alice",
      },
    }));

    session.request = (async (url: string) => {
      if (url.includes("/users/ME/conversations?")) {
        return {
          status: 200,
          headers: new Headers(),
          body: { conversations: rawConversations },
          retryAfter: null,
        };
      }
      return { status: 200, headers: new Headers(), body: { messages: [] }, retryAfter: null };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    const res = await client.recentMessages({
      since: new Date(now - 3_600_000),
      kinds: ["chat"],
    });

    expect(res.truncated).toBe(true);
    expect(res.truncation).toEqual({
      conversation_list_capped: true,
      chats_skipped: 55,
    });
  });

  test("listChannels caps concurrent teamChannels requests to 5", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });

    const teams = Array.from({ length: 12 }, (_, i) => ({
      id: `team-${i}`,
      displayName: `Team ${i}`,
    }));

    let inFlight = 0;
    let maxInFlight = 0;

    session.request = (async (url: string) => {
      if (url.includes("/me/joinedTeams")) {
        return { status: 200, headers: new Headers(), body: { value: teams }, retryAfter: null };
      }
      inFlight++;
      maxInFlight = Math.max(maxInFlight, inFlight);
      await Bun.sleep(15);
      inFlight--;
      const teamId = url.split("/teams/")[1]?.split("/")[0] ?? "team";
      return {
        status: 200,
        headers: new Headers(),
        body: { value: [{ id: `19:${teamId}@thread.tacv2`, displayName: "General" }] },
        retryAfter: null,
      };
    }) as TeamsSession["request"];

    const channels = await new ChatsClient(session).listChannels();
    expect(channels).toHaveLength(12);
    expect(maxInFlight).toBeLessThanOrEqual(5);
    expect(maxInFlight).toBeGreaterThan(1);
  });

  test("readMessages rejects non-numeric --before IDs before making network calls", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";
    let called = false;
    session.request = (async () => {
      called = true;
      return { status: 200, headers: new Headers(), body: { messages: [] }, retryAfter: null };
    }) as TeamsSession["request"];

    const client = new ChatsClient(session);
    await expect(
      client.readMessages({ conversationId: "19:abc@thread.v2", beforeMessageId: "not-numeric" }),
    ).rejects.toThrow("Expected a numeric Teams message ID");
    expect(called).toBe(false);
  });

  test("getMessageImage fails cleanly on empty/null response body", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getRegion = async () => "emea";
    session.request = (async () => ({
      status: 200,
      headers: new Headers(),
      body: null,
      retryAfter: null,
    })) as TeamsSession["request"];

    await expect(
      new ChatsClient(session).getMessageImage({
        conversationId: "19:abc@thread.v2",
        messageId: "1700000000000",
        imageId: "img-1",
      }),
    ).rejects.toThrow("not found or returned an empty response");
  });
});

describe("ChatsClient.editMessage", () => {
  const ME = "https://emea.ng.msg.teams.microsoft.com/v1/users/ME/contacts/8:orgid:me-1";
  const QUOTE =
    '<blockquote itemscope itemtype="http://schema.skype.com/Reply" itemid="1700000000000">' +
    '<strong itemprop="mri" itemid="8:orgid:alice-1">Alice</strong><p itemprop="preview">Ship?</p></blockquote>';
  const IMAGE =
    '<img itemtype="http://schema.skype.com/AMSImage" src="https://eu-api.asm.skype.com/v1/objects/img-9/views/imgo" itemid="img-9">';

  function setup(original: Record<string, unknown>) {
    const session = new TeamsSession({ configDir: makeTempDir() });
    session.getRegion = async () => "emea";
    session.getToken = async () =>
      `x.${Buffer.from(JSON.stringify({ oid: "me-1" })).toString("base64url")}.x`;
    session.store.updateAccount({ userId: "me-1", displayName: "Me" });
    const puts: Array<{ url: string; body: Record<string, any> }> = [];
    session.request = (async (url: string, _scope: unknown, init?: { method?: string; body?: any }) => {
      if (init?.method) puts.push({ url, body: init.body });
      return {
        status: 200,
        headers: new Headers(),
        body: init?.method
          ? null
          : { id: "1700000001000", from: ME, imdisplayname: "Me", messagetype: "RichText/Html", ...original },
        retryAfter: null,
      };
    }) as TeamsSession["request"];
    const client = new ChatsClient(session);
    client.getChatAggregatorInfo = async () => ({ members: [] });
    return { client, puts };
  }

  const edit = { conversationId: "19:abc@thread.v2", messageId: "1700000001000", text: "**new**" };

  test("replaces the text and carries over quote, images, files and subject", async () => {
    const { client, puts } = setup({
      clientmessageid: "42",
      content: `${QUOTE}<p>old ${IMAGE}<img itemtype="http://schema.skype.com/Emoji" src="https://x/emoticons/smile"></p>`,
      amsreferences: ["img-9"],
      properties: {
        subject: "Weekly",
        files: '[{"fileName":"a.pdf"}]',
        cards: [],
        qtdMsgs: [{ messageId: 1700000000000, sender: "8:orgid:alice-1", time: 1700000000000, validationResult: "Valid" }],
      },
    });

    const res = await client.editMessage(edit);

    expect(res.previous_text).toBe("old");
    expect(res.images_kept).toBe(1);
    expect(puts).toHaveLength(1);
    expect(puts[0]!.url).toEndWith("/19%3Aabc%40thread.v2/messages/1700000001000");
    const { body } = puts[0]!;
    expect(body.content).toBe(`${QUOTE}<p><strong>new</strong></p><p>${IMAGE}</p>`);
    expect(body.clientmessageid).toBe("42");
    expect(body.amsreferences).toEqual(["img-9"]);
    expect(body.properties.subject).toBe("Weekly");
    expect(body.properties.files).toBe('[{"fileName":"a.pdf"}]');
    expect(body.properties.cards).toBe("[]");
    expect(JSON.parse(body.properties.qtdMsgs)).toEqual([
      { messageId: "1700000000000", sender: "8:orgid:alice-1", time: 1700000000000 },
    ]);
  });

  test("addresses channel replies through their thread and re-mentions people by name", async () => {
    const { client, puts } = setup({
      content: "<p>hi</p>",
      properties: {
        mentions: JSON.stringify([
          { displayName: "Jane Doe", mri: "8:orgid:jane-1" },
          { displayName: "General", mri: "19:general@thread.tacv2" },
        ]),
      },
    });

    const res = await client.editMessage({
      ...edit,
      conversationId: "19:chan@thread.tacv2",
      threadRootId: "1700000000500",
      text: "Thanks @Jane Doe in @General",
    });

    expect(res.mentions).toEqual([{ user_id: "jane-1", name: "Jane Doe" }]);
    expect(puts[0]!.url).toContain(encodeURIComponent("19:chan@thread.tacv2;messageid=1700000000500"));
    expect(JSON.parse(puts[0]!.body.properties.mentions)[0].mri).toBe("8:orgid:jane-1");
  });

  test("dry-run returns the HTML without editing", async () => {
    const { client, puts } = setup({ content: "<p>old</p>" });
    const res = await client.editMessage({ ...edit, dryRun: true });
    expect(res).toMatchObject({ dry_run: true, html: "<p><strong>new</strong></p>", previous_text: "old" });
    expect(puts).toHaveLength(0);
  });

  test.each([
    ["someone else's message", { from: "8:orgid:alice-1" }, {}, "only edit your own"],
    ["a deleted message", { properties: { deletetime: 1 } }, {}, "it is deleted"],
    ["a call recording", { messagetype: "RichText/Media_CallRecording" }, {}, "only regular text"],
    ["a forwarded message", { properties: { forwardedMessages: '[{"originalMessageId":"1"}]' } }, {}, "only regular text"],
    ["empty text", {}, { text: "  " }, "cannot be empty"],
    ["a non-numeric message ID", {}, { messageId: "../x" }, "Invalid message ID"],
  ])("refuses %s", async (_label, original, opts, message) => {
    const { client, puts } = setup({ content: "<p>old</p>", ...original });
    await expect(client.editMessage({ ...edit, ...opts })).rejects.toThrow(message);
    expect(puts).toHaveLength(0);
  });
});

describe("Profile directory protection", () => {
  test("refuses to purge unmanaged --profile directories and never marks non-empty external dirs", () => {
    const configDir = makeTempDir();
    const foreignDir = makeTempDir();
    const userFile = join(foreignDir, "Local State");
    writeFileSync(userFile, "important chrome data", "utf8");

    expect(prepareProfileDir(foreignDir, false)).toBe(false);
    expect(existsSync(join(foreignDir, PROFILE_MARKER_FILENAME))).toBe(false);

    const store = new TokenStore(configDir, foreignDir);
    expect(store.isManagedProfile()).toBe(false);
    expect(() => store.purgeProfile()).toThrow(/not created by teams-cli/);
    expect(existsSync(userFile)).toBe(true);
  });

  test("marks and allows purging newly created custom profiles and default profiles", () => {
    const configDir = makeTempDir();
    const customDir = join(makeTempDir(), "fresh-profile");

    expect(prepareProfileDir(customDir, false)).toBe(true);
    expect(existsSync(join(customDir, PROFILE_MARKER_FILENAME))).toBe(true);

    const customStore = new TokenStore(configDir, customDir);
    expect(customStore.isManagedProfile()).toBe(true);
    customStore.purgeProfile();
    expect(existsSync(customDir)).toBe(false);

    // Default profile dir without marker (legacy) is still purgeable, unless it is a symlink
    const defaultStore = new TokenStore(configDir);
    mkdirSync(defaultStore.profileDir, { recursive: true });
    expect(defaultStore.isManagedProfile()).toBe(true);
    defaultStore.purgeProfile();
    expect(existsSync(defaultStore.profileDir)).toBe(false);

    const targetDir = makeTempDir();
    symlinkSync(targetDir, defaultStore.profileDir);
    expect(defaultStore.isManagedProfile()).toBe(false);
    expect(() => defaultStore.purgeProfile()).toThrow(/not created by teams-cli/);
    expect(existsSync(targetDir)).toBe(true);
  });
});

describe("AmsClient download security and streaming limits", () => {
  test("isAllowedExternalImageUrl allows only known HTTPS image CDNs", () => {
    expect(isAllowedExternalImageUrl("https://media.giphy.com/media/abc/giphy.gif")).toBe(true);
    expect(isAllowedExternalImageUrl("https://media.tenor.com/xyz/cat.gif")).toBe(true);
    expect(isAllowedExternalImageUrl("https://statics.teams.cdn.office.net/evergreen/a.png")).toBe(
      true,
    );

    expect(isAllowedExternalImageUrl("http://media.giphy.com/a.gif")).toBe(false);
    expect(isAllowedExternalImageUrl("https://169.254.169.254/latest/meta-data/")).toBe(false);
    expect(isAllowedExternalImageUrl("https://internal.corp.local/secret.png")).toBe(false);
    expect(isAllowedExternalImageUrl("https://evil-giphy.com/a.gif")).toBe(false);
    expect(isAllowedExternalImageUrl("https://user:pass@media.giphy.com/a.gif")).toBe(false);
    expect(isAllowedExternalImageUrl("https://media.giphy.com:8443/a.gif")).toBe(false);
  });

  test("downloadImage refuses untrusted hosts and external redirects without following them", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    const ams = new AmsClient(session);

    const originalFetch = globalThis.fetch;
    let fetchCalls = 0;
    globalThis.fetch = (async (_input: RequestInfo | URL, init?: RequestInit) => {
      fetchCalls++;
      expect(init?.redirect).toBe("manual");
      return new Response(null, {
        status: 302,
        headers: { Location: "https://169.254.169.254/latest/meta-data/" },
      });
    }) as unknown as typeof fetch;

    try {
      await expect(ams.downloadImage("https://internal.corp.local/secret.png")).rejects.toThrow(
        /untrusted external host/,
      );
      expect(fetchCalls).toBe(0);

      await expect(ams.downloadImage("https://media.giphy.com/media/1/giphy.gif")).rejects.toThrow(
        /Refusing to follow HTTP 302 redirect/,
      );
      expect(fetchCalls).toBe(1);
    } finally {
      globalThis.fetch = originalFetch;
    }
  });

  test("readResponseBytesWithLimit rejects oversized Content-Length and oversized streams", async () => {
    const declaredBig = new Response("small", {
      headers: { "content-length": "1000" },
    });
    await expect(readResponseBytesWithLimit(declaredBig, 100)).rejects.toThrow(
      /exceeds 100 byte limit/,
    );

    let chunksSent = 0;
    const stream = new ReadableStream<Uint8Array>({
      pull(controller) {
        chunksSent++;
        if (chunksSent > 10) {
          controller.close();
          return;
        }
        controller.enqueue(new Uint8Array(64));
      },
    });
    const streamedBig = new Response(stream);
    await expect(readResponseBytesWithLimit(streamedBig, 100)).rejects.toThrow(
      /exceeds 100 byte limit/,
    );
    expect(chunksSent).toBeLessThanOrEqual(3);
  });
});

describe("TeamsSession request cancellation", () => {
  test("an abort ends a pending request, a wait to retry, and any later request", async () => {
    const session = new TeamsSession({ configDir: makeTempDir() });
    session.getToken = async () => "tok-1";
    const url = "https://teams.cloud.microsoft/api/x";
    const originalFetch = globalThis.fetch;
    let fetchCalls = 0;
    const abortDuring = async (answer: (init?: RequestInit) => Promise<Response>) => {
      globalThis.fetch = (async (_input: RequestInfo | URL, init?: RequestInit) => {
        fetchCalls++;
        return answer(init);
      }) as unknown as typeof fetch;
      const ac = new AbortController();
      const stoppable = session.withSignal(ac.signal);
      const request = stoppable.request(url, SCOPES.ic3);
      setTimeout(() => ac.abort(), 10);
      await expect(request).rejects.toThrow(/abort/i);
      return stoppable;
    };
    try {
      await abortDuring(
        (init) =>
          new Promise((_, reject) => init?.signal?.addEventListener("abort", () => reject(init.signal!.reason))),
      );
      const stopped = await abortDuring(
        async () => new Response(null, { status: 429, headers: { "Retry-After": "30" } }),
      );
      expect(fetchCalls).toBe(2);
      await expect(stopped.request(url, SCOPES.ic3)).rejects.toThrow(/abort/i);
      expect(fetchCalls).toBe(2);
    } finally {
      globalThis.fetch = originalFetch;
    }
  });
});

describe("TeamsSession 429 retry idempotency", () => {
  test("does not retry non-idempotent POST on 429, but retries idempotent POST", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getToken = async () => "tok-1";

    const originalFetch = globalThis.fetch;
    let fetchCalls = 0;
    globalThis.fetch = (async () => {
      fetchCalls++;
      if (fetchCalls === 1) {
        return new Response("throttled", { status: 429, headers: { "Retry-After": "0" } });
      }
      return new Response(JSON.stringify({ id: "ev-1" }), { status: 201 });
    }) as unknown as typeof fetch;

    try {
      await expect(
        session.request("https://graph.microsoft.com/v1.0/me/events", SCOPES.graphCalendars, {
          method: "POST",
          body: { subject: "Sync" },
        }),
      ).rejects.toThrow(TeamsApiError);
      expect(fetchCalls).toBe(1);

      fetchCalls = 0;
      const res = await session.request<{ id: string }>(
        "https://teams.cloud.microsoft/api/chatsvc/emea/v1/users/ME/conversations/19:a/messages",
        SCOPES.ic3,
        {
          method: "POST",
          idempotent: true,
          body: { clientmessageid: "123", content: "hi" },
        },
      );
      expect(res.body.id).toBe("ev-1");
      expect(fetchCalls).toBe(2);
    } finally {
      globalThis.fetch = originalFetch;
    }
  });
});

describe("unconfirmed writes", () => {
  const post = async (respond: () => Response, unconfirmedMessage?: string): Promise<unknown> => {
    const session = new TeamsSession({ configDir: makeTempDir() });
    session.getToken = async () => "tok-1";
    const originalFetch = globalThis.fetch;
    let fetchCalls = 0;
    globalThis.fetch = (async () => {
      fetchCalls++;
      return respond();
    }) as unknown as typeof fetch;
    try {
      return await session
        .request("https://graph.microsoft.com/v1.0/me/events", SCOPES.graphCalendars, {
          method: "POST",
          body: {},
          unconfirmedMessage,
        })
        .catch((err: unknown) => err);
    } finally {
      globalThis.fetch = originalFetch;
      expect(fetchCalls).toBe(1);
    }
  };
  const fail = (code: string) => () => {
    throw Object.assign(new TypeError(code), { code });
  };

  test("a write that may have gone through is reported as such", async () => {
    const brokenBody = () =>
      new Response(new ReadableStream({ start: (c) => c.error(new Error("connection lost")) }), {
        status: 201,
      });
    for (const respond of [
      fail("ECONNRESET"),
      () => {
        throw new DOMException("The operation timed out.", "TimeoutError");
      },
      () => new Response("", { status: 503 }),
      () => new Response("", { status: 408 }),
      brokenBody,
    ]) {
      const err = await post(respond, "May have been sent.");
      expect(err).toBeInstanceOf(UnconfirmedWriteError);
      expect((err as Error).message).toStartWith("May have been sent. (");
    }
  });

  test("a write that certainly failed keeps its own error", async () => {
    expect(await post(() => new Response("", { status: 403 }), "x")).toBeInstanceOf(TeamsApiError);
    for (const code of ["ECONNREFUSED", "ENOTFOUND", "EHOSTUNREACH", "ENETUNREACH"]) {
      expect(await post(fail(code), "x")).toMatchObject({ code });
    }
    expect(await post(() => new Response("", { status: 503 }))).toBeInstanceOf(TeamsApiError);
  });
});

describe("watchEvents frame serialization", () => {
  test("serializes frames arriving while trouter.connected is awaiting registration", async () => {
    const dir = makeTempDir();
    const session = new TeamsSession({ configDir: dir });
    session.getToken = async () => "ic3-tok";
    session.getAuthz = async () => ({
      skypeToken: "skype-tok",
      expiresAt: Date.now() + 3_600_000,
      region: "emea",
      trouterHost: "trouter2-azsc-a-euno.trouter.teams.microsoft.com",
    });

    const timeline: string[] = [];
    session.request = (async (url: string) => {
      if (url.includes("registrar")) {
        timeline.push("register-start");
        await Bun.sleep(40);
        timeline.push("register-end");
      }
      return { status: 200, headers: new Headers(), body: {}, retryAfter: null };
    }) as TeamsSession["request"];

    const listeners: Record<string, Array<(ev: unknown) => void>> = {};
    const emit = (type: string, ev: unknown = {}) => {
      for (const fn of listeners[type] ?? []) fn(ev);
    };
    const fakeWs: WatchWebSocket = {
      readyState: WebSocket.OPEN,
      send() {},
      close() {},
      addEventListener(type: string, fn: (ev: never) => void) {
        (listeners[type] ??= []).push(fn as (ev: unknown) => void);
      },
    };

    const ac = new AbortController();
    const events: WatchEvent[] = [];

    const run = watchEvents(session, {
      once: true,
      signal: ac.signal,
      createWebSocket: () => fakeWs,
      onEvent: (ev) => {
        if (isConnectionEvent(ev)) return;
        timeline.push("event");
        events.push(ev);
      },
    });

    await Bun.sleep(10);
    emit("open");
    // Deliver trouter.connected and an immediate message frame back-to-back
    emit("message", {
      data: `5:::${JSON.stringify({ name: "trouter.connected", args: [{ surl: "https://trouter/s" }] })}`,
    });
    emit("message", {
      data: `3:::${JSON.stringify({
        id: 7,
        url: "/v1/users/ME/messaging",
        body: JSON.stringify({
          resourceType: "NewMessage",
          resource: {
            id: "1700000000001",
            conversationLink: "https://emea.ng.msg.teams.microsoft.com/v1/users/ME/conversations/19:c@thread.v2",
            messagetype: "Text",
            content: "hello",
            imdisplayname: "Alice",
          },
        }),
      })}`,
    });

    await run;
    expect(events).toHaveLength(1);
    expect(timeline).toEqual(["register-start", "register-end", "event"]);
  });
});

describe("watchEvents filters", () => {
  const ME = "aaaaaaaa-0000-0000-0000-000000000001";
  const ALICE = "bbbbbbbb-0000-0000-0000-000000000002";

  const from = (userId: string) =>
    `https://emea.ng.msg.teams.microsoft.com/v1/users/ME/contacts/8:orgid:${userId}`;
  const message = (id: string, userId: string, resourceType = "NewMessage") => ({
    resourceType,
    resource: { id, messagetype: "Text", content: id, from: from(userId), conversationLink: "x/conversations/19:c" },
  });
  const control = (messagetype: string, userId: string) => ({
    resourceType: "NewMessage",
    resource: { messagetype, from: from(userId), conversationLink: "x/conversations/19:c" },
  });

  /** Feeds the frames to a watch and returns what it emitted, as `kind` or `kind:message_id`. */
  async function watchFrames(
    opts: Partial<WatchOptions>,
    frames: Array<{ path?: string; body: unknown }>,
    oid: string | undefined = ME,
  ): Promise<string[]> {
    const session = new TeamsSession({ configDir: makeTempDir() });
    // The cached account is the home tenant's, which must not be what decides.
    session.store.updateAccount({ userId: ALICE });
    session.getToken = async () =>
      `x.${Buffer.from(JSON.stringify(oid ? { oid } : {})).toString("base64url")}.x`;
    session.getAuthz = async () => ({ skypeToken: "sk", expiresAt: Date.now() + 3_600_000, region: "emea" });

    const ws = new FakeWebSocket();
    const ac = new AbortController();
    const seen: string[] = [];
    const run = watchEvents(session, {
      ...opts,
      signal: ac.signal,
      createWebSocket: () => ws,
      onEvent: (ev) => seen.push(ev.message_id ? `${ev.event_kind}:${ev.message_id}` : ev.event_kind),
    });
    const settled = run.then(
      () => null,
      (err: unknown) => err,
    );
    await Bun.sleep(5);
    frames.forEach(({ path = "messaging", body }, id) =>
      ws.emit("message", { data: `3:::${JSON.stringify({ id, url: `/v4/f/x/${path}`, body: JSON.stringify(body) })}` }),
    );
    await Bun.sleep(10);
    ac.abort();
    const err = await settled;
    if (err) throw err;
    return seen;
  }

  test("notFromMe skips own messages and typing, but keeps updates to own messages", async () => {
    const frames = [
      { body: message("1", ME.toUpperCase()) },
      { body: control("Control/Typing", ME) },
      { body: control("Control/Typing", ALICE) },
      { body: message("2", ALICE) },
      { body: message("1", ME, "MessageUpdate") },
    ];
    expect(await watchFrames({ notFromMe: true }, frames)).toEqual(["typing", "new_message:2", "message_update:1"]);
    expect(await watchFrames({}, frames)).toHaveLength(5);
  });

  test("fromMe lets through only new messages and typing that are certainly the user's", async () => {
    const frames = [
      { path: "unifiedPresenceService", body: {} },
      { body: message("1", ALICE) },
      { body: control("Control/Typing", ALICE) },
      { body: { resourceType: "NewMessage", resource: { id: "2", messagetype: "Text", content: "no sender" } } },
      { body: message("3", ME, "MessageUpdate") },
      { body: control("Control/Typing", ME) },
      { body: message("4", ME.toUpperCase()) },
    ];
    expect(await watchFrames({ fromMe: true }, frames)).toEqual(["typing", "new_message:4"]);
    expect(await watchFrames({ fromMe: true, kinds: ["new_message"], once: true }, frames)).toEqual([
      "new_message:4",
    ]);
    await expect(watchFrames({ fromMe: true }, [], "")).rejects.toThrow("Could not determine your user ID");
  });

  test("kinds limits which events are emitted, presence included", async () => {
    const frames = [
      { path: "unifiedPresenceService", body: {} },
      { body: control("Control/Typing", ALICE) },
      { body: message("1", ALICE) },
    ];
    expect(await watchFrames({ kinds: ["new_message"] }, frames)).toEqual(["new_message:1"]);
    expect(await watchFrames({ kinds: ["presence", "typing"] }, frames)).toEqual(["presence", "typing"]);
  });

  test("once waits past filtered events for a reply", async () => {
    const frames = [
      { path: "unifiedPresenceService", body: {} },
      { body: message("1", ME) },
      { body: control("ThreadActivity/MemberConsumptionHorizonUpdate", ALICE) },
      { body: control("Control/Typing", ALICE) },
      { body: control("Event/Call", ALICE) },
      { body: message("2", ALICE) },
      { body: message("3", ALICE) },
    ];
    expect(await watchFrames({ kinds: ["new_message"], notFromMe: true, once: true }, frames)).toEqual([
      "new_message:2",
    ]);
  });

  test("notFromMe fails when the token doesn't say who the user is", async () => {
    await expect(watchFrames({ notFromMe: true }, [], "")).rejects.toThrow("Could not determine your user ID");
  });
});

describe("watchEvents gaps", () => {
  const ME = "aaaaaaaa-0000-0000-0000-000000000001";
  const ALICE = "bbbbbbbb-0000-0000-0000-000000000002";
  const CHAT = "19:c@thread.v2";
  const from = (userId: string) => `https://x/v1/users/ME/contacts/8:orgid:${userId}`;
  const stored = (id: string, userId = ALICE, atMs = Date.now()) => ({
    id,
    messagetype: "Text",
    content: `text ${id}`,
    from: from(userId),
    imdisplayname: "Alice",
    originalarrivaltime: new Date(atMs).toISOString(),
  });

  /** A watch on one chat, or on two without `conversationId`, whose history the test controls. */
  function startWatch(opts: Partial<WatchOptions> = {}, history: (signal?: AbortSignal) => unknown[] | Promise<unknown[]> = () => []) {
    const session = new TeamsSession({ configDir: makeTempDir() });
    session.getToken = async () => `x.${Buffer.from(JSON.stringify({ oid: ME })).toString("base64url")}.x`;
    session.getAuthz = async () => ({ skypeToken: "sk", expiresAt: Date.now() + 3_600_000, region: "emea" });
    let reads = 0;
    session.request = (async (url: string, _scope: unknown, opts?: { signal?: AbortSignal }) => {
      const reading = url.includes("/messages");
      if (reading) reads++;
      const conversations = [CHAT, "19:d@thread.v2"].map((id) => ({ id, threadProperties: { topic: id } }));
      const body = reading ? { messages: await history(opts?.signal) } : { conversations, value: [] };
      return { status: 200, headers: new Headers(), body, retryAfter: null };
    }) as TeamsSession["request"];

    const sockets: FakeWebSocket[] = [];
    const events: WatchEvent[] = [];
    const checkpoints: WatchEvent[] = [];
    const ac = new AbortController();
    const done = watchEvents(session, {
      conversationId: CHAT,
      reconnectBaseDelayMs: 5,
      ...opts,
      signal: ac.signal,
      createWebSocket: () => {
        const ws = new FakeWebSocket();
        sockets.push(ws);
        return ws;
      },
      onEvent: (ev) => (ev.event_kind === "checkpoint" ? checkpoints : events).push(ev),
    });
    const until = async (condition: () => boolean) => {
      for (let i = 0; i < 400 && !condition(); i++) await Bun.sleep(5);
      expect(condition()).toBe(true);
    };
    return {
      events,
      checkpoints,
      sockets,
      done,
      until,
      reads: () => reads,
      stop: () => (ac.abort(), done),
      kinds: () => events.map((e) => (e.message_id ? `${e.event_kind}:${e.message_id}` : e.event_kind)),
      connect: async (n: number) => {
        await until(() => sockets.length >= n);
        const before = events.filter((e) => e.event_kind === "connected").length;
        sockets[n - 1]!.emit("message", {
          data: `5:::${JSON.stringify({ name: "trouter.connected", args: [{ surl: "https://s" }] })}`,
        });
        await until(() => events.filter((e) => e.event_kind === "connected").length > before);
      },
      push: (n: number, message: { id: string }) =>
        sockets[n - 1]!.emit("message", {
          data: `3:::${JSON.stringify({
            id: 1,
            url: "/v4/f/x/messaging",
            body: JSON.stringify({
              resourceType: "NewMessage",
              resource: { ...message, conversationLink: `https://x/conversations/${CHAT}` },
            }),
          })}`,
        }),
    };
  }

  test("reports a gap and recovers what it missed, once and in order", async () => {
    let releaseHistory = () => {};
    const historyReady = new Promise<void>((resolve) => (releaseHistory = resolve));
    // Sent after the watch starts: anything older is left out.
    const sentAt = Date.now() + 1_000;
    const seen = stored("1", ALICE, sentAt);
    const missed = stored("2", ALICE, sentAt + 1);
    const live = stored("3", ALICE, sentAt + 2);
    const w = startWatch({}, async () => {
      await historyReady;
      return [live, missed, seen];
    });
    await w.connect(1);
    expect(w.reads()).toBe(0);
    w.push(1, seen);
    await w.until(() => w.events.length === 2);
    w.sockets[0]!.close(1006);
    await w.connect(2);
    // Arrives while the catch-up is still reading, which finds it too.
    w.push(2, live);
    await Bun.sleep(10);
    releaseHistory();
    await w.until(() => w.kinds().includes("recovered"));
    await w.stop();

    expect(w.kinds()).toEqual([
      "connected",
      "new_message:1",
      "disconnected",
      "connected",
      "new_message:2",
      "new_message:3",
      "recovered",
    ]);
    const [first, , lost, back, message, , recovered] = w.events;
    expect(first!.gap_started_at).toBeUndefined();
    expect(w.events[1]).toMatchObject({ sent_at: seen.originalarrivaltime });
    expect(w.events[1]!.recovered).toBeUndefined();
    expect(lost!.reason).toContain("1006");
    expect(back!.gap_started_at).toBe(lost!.gap_started_at!);
    expect(message).toMatchObject({
      recovered: true,
      conversation_id: CHAT,
      sender_id: ALICE,
      text: "text 2",
      sent_at: missed.originalarrivaltime,
    });
    expect(recovered).toMatchObject({ recovered_messages: 2, complete: true });
  });

  test("keeps the order when the connection drops again during a catch-up", async () => {
    let releaseHistory = () => {};
    const historyReady = new Promise<void>((resolve) => (releaseHistory = resolve));
    const sentAt = Date.now() + 1_000;
    const catchUps = [[stored("1", ALICE, sentAt)], [stored("3", ALICE, sentAt + 2)]];
    const w = startWatch({}, async () => {
      const messages = catchUps.shift()!;
      await historyReady;
      return messages;
    });
    await w.connect(1);
    w.sockets[0]!.close(1006);
    await w.connect(2);
    w.push(2, stored("2", ALICE, sentAt + 1));
    await Bun.sleep(10);
    w.sockets[1]!.close(1006);
    await w.connect(3);
    w.push(3, stored("4", ALICE, sentAt + 3));
    await Bun.sleep(10);
    releaseHistory();
    await w.until(() => w.kinds().includes("new_message:4"));
    await w.stop();
    expect(w.kinds().slice(5)).toEqual([
      "new_message:1",
      "recovered",
      "new_message:2",
      "new_message:3",
      "recovered",
      "new_message:4",
    ]);
  });

  test("once ends on a recovered reply, past connection events and own messages", async () => {
    const w = startWatch({ once: true, notFromMe: true, kinds: ["new_message"] }, () => [
      stored("2"),
      stored("1", ME),
    ]);
    await w.connect(1);
    w.sockets[0]!.close(1006);
    await w.connect(2);
    await w.done;
    expect(w.kinds()).toEqual(["connected", "disconnected", "connected", "new_message:2"]);
  });

  test("once ends on a recovered message without emitting one that arrived meanwhile", async () => {
    let releaseHistory = () => {};
    const historyReady = new Promise<void>((resolve) => (releaseHistory = resolve));
    const w = startWatch({ once: true }, async () => {
      await historyReady;
      return [stored("2")];
    });
    await w.connect(1);
    w.sockets[0]!.close(1006);
    await w.connect(2);
    w.push(2, stored("3"));
    await Bun.sleep(10);
    releaseHistory();
    await w.done;
    expect(w.kinds()).toEqual(["connected", "disconnected", "connected", "new_message:2"]);
  });

  test("fromMe applies to recovered messages", async () => {
    const w = startWatch({ fromMe: true }, () => [stored("2", ME), stored("1")]);
    await w.connect(1);
    w.sockets[0]!.close(1006);
    await w.connect(2);
    await w.until(() => w.kinds().includes("recovered"));
    await w.stop();
    expect(w.kinds()).toEqual(["connected", "disconnected", "connected", "new_message:2", "recovered"]);
    expect(w.events.at(-1)!.recovered_messages).toBe(1);
  });

  test("doesn't recover messages from before the watch started", async () => {
    const w = startWatch({}, () => [stored("1", ALICE, Date.now() - 5_000)]);
    await w.connect(1);
    w.sockets[0]!.close(1006);
    await w.connect(2);
    await w.until(() => w.kinds().includes("recovered"));
    await w.stop();
    expect(w.events.at(-1)).toMatchObject({ event_kind: "recovered", recovered_messages: 0, complete: true });
  });

  test("notices a connection that stopped answering, and leaves a quiet one alone", async () => {
    const w = startWatch({ pingIntervalMs: 40 });
    await w.connect(1);
    const answering = setInterval(() => w.sockets[0]!.emit("message", { data: '6:::1+["pong"]' }), 15);
    await Bun.sleep(200);
    expect(w.sockets).toHaveLength(1);
    clearInterval(answering);
    await w.until(() => w.kinds().includes("disconnected"));
    expect(w.events.at(-1)!.reason).toContain("no answer");
    await w.stop();
  });

  test("a frame after a long silence opens a gap from before the silence", async () => {
    const realNow = Date.now;
    let skippedMs = 0;
    Date.now = () => realNow() + skippedMs;
    try {
      const history: unknown[] = [];
      const w = startWatch({ checkpointIntervalMs: 15 }, () => history);
      await w.connect(1);
      const suspendedAt = Date.now();
      history.push(stored("1", ALICE, suspendedAt + 120_000));
      skippedMs = 300_000;
      w.sockets[0]!.emit("message", { data: '6:::1+["pong"]' });
      await w.until(() => w.kinds().includes("disconnected"));
      const lost = w.events.at(-1)!;
      expect(lost.reason).toContain("no answer");
      expect(Date.parse(lost.gap_started_at!)).toBeLessThanOrEqual(suspendedAt);
      for (const c of w.checkpoints) expect(Date.parse(c.delivered_until!)).toBeLessThanOrEqual(suspendedAt);
      await w.connect(2);
      await w.until(() => w.kinds().includes("recovered"));
      await w.stop();
      expect(w.kinds()).toContain("new_message:1");
    } finally {
      Date.now = realNow;
    }
  });

  test("reports a failed catch-up, and covers its gap on the next reconnect", async () => {
    let failing = true;
    const missed = stored("1", ALICE, Date.now() + 1_000);
    const w = startWatch({}, () => {
      if (failing) throw new Error("history down");
      return [missed];
    });
    await w.connect(1);
    w.sockets[0]!.close(1006);
    await w.connect(2);
    await w.until(() => w.kinds().includes("recovered"));
    expect(w.reads()).toBe(3);
    const failed = w.events.at(-1)!;
    expect(failed).toMatchObject({ complete: false, error: "history down" });

    failing = false;
    w.sockets[1]!.close(1006);
    await w.connect(3);
    await w.until(() => w.kinds().includes("new_message:1"));
    await w.until(() => w.events.at(-1)!.event_kind === "recovered");
    expect(w.events.at(-1)!.gap_started_at).toBe(failed.gap_started_at!);
    await w.stop();
  });

  test("stopping during a catch-up still emits the messages that arrived meanwhile", async () => {
    const w = startWatch({}, () => new Promise(() => {}));
    await w.connect(1);
    w.sockets[0]!.close(1006);
    await w.connect(2);
    w.push(2, stored("9"));
    await Bun.sleep(10);
    expect(w.kinds()).not.toContain("new_message:9");
    await w.stop();
    expect(w.kinds()).toContain("new_message:9");
  });

  test("stopping during a catch-up cancels its requests", async () => {
    const signals: Array<AbortSignal | undefined> = [];
    const w = startWatch({}, (signal) => {
      signals.push(signal);
      return new Promise(() => {});
    });
    await w.connect(1);
    w.sockets[0]!.close(1006);
    await w.connect(2);
    await w.until(() => signals.length === 1);
    expect(signals[0]?.aborted).toBe(false);
    await w.stop();
    expect(signals[0]?.aborted).toBe(true);
  });

  test("stopping with some chats already read reports no recovery", async () => {
    const statuses: string[] = [];
    let reads = 0;
    const w = startWatch({ conversationId: undefined, onStatus: (msg) => statuses.push(msg) }, (signal) => {
      if (++reads === 1) return [stored("1", ALICE, Date.now() + 1_000)];
      return new Promise((_, reject) => signal!.addEventListener("abort", () => reject(signal!.reason)));
    });
    await w.connect(1);
    w.sockets[0]!.close(1006);
    await w.connect(2);
    await w.until(() => reads === 2);
    await w.stop();
    await Bun.sleep(10);
    expect(statuses.filter((msg) => /recover/i.test(msg))).toEqual([]);
  });

  test("doesn't read messages when they are filtered out", async () => {
    const w = startWatch({ kinds: ["typing"] });
    await w.connect(1);
    w.sockets[0]!.close(1006);
    await w.connect(2);
    await Bun.sleep(20);
    await w.stop();
    expect(w.reads()).toBe(0);
    expect(w.kinds()).toEqual(["connected", "disconnected", "connected"]);
  });

  test("sinceMs catches up on start, with the margin and no further", async () => {
    const sinceMs = Date.now() - 60_000;
    const w = startWatch({ sinceMs }, () => [
      stored("4", ALICE, sinceMs + 30_000),
      stored("3", ALICE, sinceMs - 5_000),
      stored("2", ALICE, sinceMs - 15_000),
    ]);
    await w.connect(1);
    await w.until(() => w.checkpoints.length > 0);
    await w.stop();
    expect(w.kinds()).toEqual(["connected", "new_message:3", "new_message:4", "recovered"]);
    expect(w.events[0]!.gap_started_at).toBe(new Date(sinceMs).toISOString());
    expect(Date.parse(w.checkpoints[0]!.delivered_until!)).toBeGreaterThan(sinceMs + 59_000);
  });

  test("once shows messages up to sinceMs, but ends on the first one after it", async () => {
    const sinceMs = Date.now() - 60_000;
    const w = startWatch({ sinceMs, once: true, kinds: ["new_message"] }, () => [
      stored("4", ALICE, sinceMs + 20_000),
      stored("3", ALICE, sinceMs + 10_000),
      stored("2", ALICE, sinceMs),
      stored("1", ALICE, sinceMs - 5_000),
    ]);
    await w.connect(1);
    await w.done;
    expect(w.kinds()).toEqual(["connected", "new_message:1", "new_message:2", "new_message:3"]);
  });

  test("sends checkpoints whatever the filters, and none while disconnected", async () => {
    const w = startWatch({ checkpointIntervalMs: 15, kinds: ["typing"], once: true, reconnectBaseDelayMs: 80 });
    await w.connect(1);
    await w.until(() => w.checkpoints.length >= 3);
    w.sockets[0]!.close(1006);
    await w.until(() => w.kinds().includes("disconnected"));
    const before = w.checkpoints.length;
    await Bun.sleep(50);
    expect(w.checkpoints).toHaveLength(before);
    await w.connect(2);
    await w.until(() => w.checkpoints.length > before);
    await w.stop();
  });

  test("a failed catch-up holds checkpoints back and is retried without a reconnect", async () => {
    let failing = true;
    const w = startWatch({ sinceMs: Date.now() - 1_000, checkpointIntervalMs: 15, reconnectBaseDelayMs: 1 }, () => {
      if (failing) throw new Error("history down");
      return [stored("1")];
    });
    await w.connect(1);
    // Two rounds of three attempts, reported once.
    await w.until(() => w.reads() >= 6);
    w.push(1, stored("2", ALICE, Date.now() + 1_000));
    await w.until(() => w.kinds().includes("new_message:2"));
    expect(w.checkpoints).toHaveLength(0);
    expect(w.events.filter((e) => e.event_kind === "recovered")).toMatchObject([
      { complete: false, retrying: true, error: "history down" },
    ]);

    failing = false;
    await w.until(() => w.checkpoints.length > 0);
    await w.stop();
    expect(w.kinds()).toContain("new_message:1");
    expect(w.events.at(-1)).toMatchObject({ event_kind: "recovered", complete: true });
    expect(w.sockets).toHaveLength(1);
  });

  test("a gap over the limit is reported incomplete, and checkpoints go on", async () => {
    const sinceMs = Date.now() - 10_000;
    const w = startWatch({ sinceMs }, () =>
      Array.from({ length: 1_200 }, (_, i) => stored(String(5_000 - i), ALICE, sinceMs + 5_000 - i)),
    );
    await w.connect(1);
    await w.until(() => w.checkpoints.length > 0);
    await w.stop();
    const recovered = w.events.at(-1)!;
    expect(recovered).toMatchObject({ event_kind: "recovered", recovered_messages: 1_000, complete: false });
    expect(recovered.retrying).toBeUndefined();
  });

  test("retries only conversations that may work later", async () => {
    const original = ChatsClient.prototype.recentMessages;
    const failWith = (status?: number) => {
      ChatsClient.prototype.recentMessages = async () => ({
        messages: [],
        next_cursor: null,
        failed_conversations: [{ conversation_id: "c", conversation: "Chat", kind: "chat", error: "no", status }],
      });
      return fetchMissedMessages(new TeamsSession({ configDir: makeTempDir() }), { sinceMs: 0 });
    };
    try {
      expect(await failWith(403)).toEqual({ messages: [], complete: false });
      for (const status of [undefined, 401, 429, 503]) {
        expect(await failWith(status)).toMatchObject({ complete: false, retryableError: "Chat: no" });
      }
    } finally {
      ChatsClient.prototype.recentMessages = original;
    }
  });

  test("a refused conversation closes the gap as incomplete, and checkpoints go on", async () => {
    for (const status of [403, 404]) {
      const w = startWatch({ sinceMs: Date.now() - 1_000 }, () => {
        throw new TeamsApiError(status, "https://x", null);
      });
      await w.connect(1);
      await w.until(() => w.checkpoints.length > 0);
      await w.stop();
      expect(w.reads()).toBe(1);
      expect(w.events.at(-1)).toMatchObject({ event_kind: "recovered", complete: false });
      expect(w.events.at(-1)!.retrying).toBeUndefined();
    }
  });

  describe("catching up on all conversations", () => {
    const now = Date.now();
    /** `fail` gives the status a URL is refused with, if any. */
    const catchUp = (fail: (url: string) => number | undefined) => {
      const session = new TeamsSession({ configDir: makeTempDir() });
      session.getRegion = async () => "emea";
      session.request = (async (url: string) => {
        const status = fail(url);
        if (status) throw new TeamsApiError(status, url, null);
        const body = url.includes("/joinedTeams")
          ? { value: [{ id: "t1", displayName: "Team 1" }, { id: "t2", displayName: "Team 2" }] }
          : url.includes("/channels?")
            ? { value: [] }
            : url.includes("/messages?")
              ? { messages: [stored("1", ALICE, now)] }
              : {
                  conversations: ["a", "b"].map((id) => ({
                    id: `19:${id}@thread.v2`,
                    threadProperties: { threadType: "chat", topic: id },
                    lastMessage: stored("1", ALICE, now),
                  })),
                };
        return { status: 200, headers: new Headers(), body, retryAfter: null };
      }) as TeamsSession["request"];
      return fetchMissedMessages(session, { sinceMs: now - 60_000 });
    };

    test("gives up when every conversation is refused, even for different reasons", async () => {
      const res = await catchUp((url) => (url.includes("/messages?") ? (url.includes("19%3Aa") ? 403 : 404) : undefined));
      expect(res).toEqual({ messages: [], complete: false });
    });

    test("still reads the chats when the teams or their channels are refused", async () => {
      for (const path of ["/joinedTeams", "/channels?"]) {
        const res = await catchUp((url) => (url.includes(path) ? 403 : undefined));
        expect(res.messages).toHaveLength(2);
        expect(res).toMatchObject({ complete: false });
        expect(res.retryableError).toBeUndefined();
      }
    });

    test("keeps what it read and tries again when the teams fail for now", async () => {
      const res = await catchUp((url) => (url.includes("/joinedTeams") ? 503 : undefined));
      expect(res.messages).toHaveLength(2);
      expect(res.retryableError).toStartWith("Your teams: ");
    });
  });
});
