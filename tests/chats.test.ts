import { afterEach, describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { ChatsClient } from "../src/api/chats";
import { TeamsApiError, TeamsSession } from "../src/auth/session";

const ME = "00000000-0000-0000-0000-00000000000b";
const JANE = "00000000-0000-0000-0000-00000000000a";
const JANE_CHAT = `19:${JANE}_${ME}@unq.gbl.spaces`;
const dirs: string[] = [];

type Call = { method: string; url: string; body?: any };

function setup(respond: (call: Call) => unknown) {
  const dir = mkdtempSync(join(tmpdir(), "teams-cli-chats-"));
  dirs.push(dir);
  const session = new TeamsSession({ configDir: dir });
  session.getRegion = async () => "emea";
  session.getToken = async () =>
    `x.${Buffer.from(JSON.stringify({ oid: ME })).toString("base64url")}.x`;
  session.store.updateAccount({ userId: ME, displayName: "Me" });
  const writes: Call[] = [];
  session.request = (async (url: string, _scope: unknown, init?: { method?: string; body?: any }) => {
    const call = { method: init?.method ?? "GET", url: decodeURIComponent(url), body: init?.body };
    if (call.method !== "GET") writes.push(call);
    return { status: 200, headers: new Headers(), body: respond(call), retryAfter: null };
  }) as TeamsSession["request"];
  const client = new ChatsClient(session);
  client.getChatAggregatorInfo = async () => ({ members: [] });
  return { client, writes };
}

afterEach(() => {
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true });
});

describe("deleting and restoring messages", () => {
  const target = { conversationId: "19:abc@thread.v2", messageId: "1700000001000" };

  /** A message that reacts to delete and undelete like Teams does. */
  function messageSetup(original: Record<string, unknown> = {}, restores = true) {
    let deleted = Boolean((original.properties as { deletetime?: number } | undefined)?.deletetime);
    return setup(({ method, url }) => {
      if (method === "DELETE") {
        deleted = url.includes("name=deletetime") ? !restores : true;
        return null;
      }
      return {
        id: target.messageId,
        from: `https://x/contacts/8:orgid:${ME}`,
        messagetype: "RichText/Html",
        ...original,
        content: deleted ? "" : "<p>oops</p>",
        properties: deleted ? { deletetime: 1700000002000 } : {},
      };
    });
  }

  test("deletes softly, returns the text, and restores it", async () => {
    const { client, writes } = messageSetup();
    const ids = { conversation_id: target.conversationId, message_id: target.messageId };
    expect(await client.deleteMessage(target)).toEqual({ ...ids, previous_text: "oops" });
    expect(await client.undeleteMessage(target)).toEqual({ ...ids, text: "oops" });
    expect(writes.map((w) => [w.method, w.url.split("/messages/")[1], w.body])).toEqual([
      ["DELETE", "1700000001000?behavior=softDelete", undefined],
      ["DELETE", "1700000001000/properties?name=deletetime", { deletetime: null }],
    ]);
  });

  test("addresses a channel reply through its thread", async () => {
    const { client, writes } = messageSetup();
    await client.deleteMessage({ ...target, threadRootId: "1700000000500" });
    expect(writes[0]!.url).toContain("19:abc@thread.v2;messageid=1700000000500/messages/1700000001000?");
  });

  test("a dry run deletes nothing", async () => {
    const { client, writes } = messageSetup();
    expect(await client.deleteMessage({ ...target, dryRun: true })).toMatchObject({
      dry_run: true,
      previous_text: "oops",
    });
    expect(writes).toEqual([]);
  });

  test("refuses other people's messages and messages already in that state", async () => {
    const others = messageSetup({ from: `8:orgid:${JANE}` });
    await expect(others.client.deleteMessage(target)).rejects.toThrow("only delete your own");
    await expect(others.client.undeleteMessage(target)).rejects.toThrow("only undelete your own");
    const live = messageSetup();
    await expect(live.client.undeleteMessage(target)).rejects.toThrow("not deleted");
    await expect(live.client.deleteMessage({ ...target, messageId: "../x" })).rejects.toThrow("Invalid");
    const gone = messageSetup({ properties: { deletetime: 1 } });
    await expect(gone.client.deleteMessage(target)).rejects.toThrow("already deleted");
    expect([...others.writes, ...live.writes, ...gone.writes]).toEqual([]);
  });

  test("says so when Teams accepts an undelete but doesn't restore the message", async () => {
    const { client } = messageSetup({ properties: { deletetime: 1 } }, false);
    await expect(client.undeleteMessage(target)).rejects.toThrow("did not restore");
  });
});
