import { afterEach, describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { CalendarClient } from "../src/api/calendar";
import { ChatsClient } from "../src/api/chats";
import { GraphClient } from "../src/api/graph";
import { PresenceClient } from "../src/api/presence";
import { parseSubstrateQueryResults, SearchClient } from "../src/api/search";
import { parseTranscriptTurns, TranscriptsClient } from "../src/api/transcripts";
import { UnexpectedResponseError } from "../src/api/validate";
import { TeamsSession } from "../src/auth/session";

const ME = "00000000-0000-0000-0000-00000000000b";
const dirs: string[] = [];

function sessionReturning(body: unknown): TeamsSession {
  const dir = mkdtempSync(join(tmpdir(), "teams-cli-validate-"));
  dirs.push(dir);
  const session = new TeamsSession({ configDir: dir });
  session.getRegion = async () => "emea";
  session.getToken = async () =>
    `x.${Buffer.from(JSON.stringify({ oid: ME, tid: ME })).toString("base64url")}.x`;
  session.store.updateAccount({ userId: ME, homeTenantId: ME, displayName: "Me" });
  session.request = (async () => ({
    status: 200,
    headers: new Headers(),
    body,
    retryAfter: null,
  })) as unknown as TeamsSession["request"];
  return session;
}

afterEach(() => {
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true });
});

const READS: Array<[string, (s: TeamsSession) => Promise<unknown>]> = [
  ["chats", (s) => new ChatsClient(s).listChats()],
  ["channels", (s) => new ChatsClient(s).listChannels()],
  ["read", (s) => new ChatsClient(s).readMessages({ conversationId: "19:x@thread.v2" })],
  ["recent", (s) => new ChatsClient(s).recentMessages()],
  ["search", (s) => new SearchClient(s).search({ query: "x", scope: "messages" })],
  ["meetings", (s) => new CalendarClient(s).listMeetings()],
  [
    "availability",
    (s) =>
      new CalendarClient(s).findAvailability({
        attendees: ["a@example.com"],
        start: new Date(0),
        end: new Date(3_600_000),
      }),
  ],
  ["presence", (s) => new PresenceClient(s).get()],
  ["transcript", (s) => new TranscriptsClient(s).getTranscript("19:x@thread.v2")],
  ["me", (s) => new GraphClient(s).me()],
];

describe("a response teams-cli can't read is an error, not an empty result", () => {
  for (const [name, read] of READS) {
    test.each([
      ["a renamed field", { renamed: [] }],
      ["a web page", "<html></html>"],
      ["nothing", null],
    ])(`${name}: %s`, async (_label, body) => {
      await expect(read(sessionReturning(body))).rejects.toBeInstanceOf(UnexpectedResponseError);
    });
  }

  test("entries that all lost their ID", async () => {
    const chats = new ChatsClient(sessionReturning({ conversations: [{ threadId: "19:x" }] }));
    await expect(chats.listChats()).rejects.toThrow('an "id"');
  });

  test("a transcript without entries, and search hits without results", () => {
    expect(() => parseTranscriptTurns({ lines: [] })).toThrow(UnexpectedResponseError);
    const sets = (rs: object) => ({ EntitySets: [{ EntityType: "Message", ResultSets: [rs] }] });
    expect(() =>
      parseSubstrateQueryResults("x", "messages", sets({ Total: 9, MoreResultsAvailable: true })),
    ).toThrow(UnexpectedResponseError);
    // How Teams answers a search with no hits.
    const none = parseSubstrateQueryResults("x", "messages", sets({ Total: 0, MoreResultsAvailable: false }));
    expect(none.messages.items).toEqual([]);
  });

  test("genuinely empty lists stay empty", async () => {
    expect(await new ChatsClient(sessionReturning({ conversations: [] })).listChats()).toEqual([]);
    expect(await new CalendarClient(sessionReturning({ value: [] })).listMeetings()).toEqual([]);
  });
});
