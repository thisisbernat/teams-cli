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
  return { client, session, writes };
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
        properties: deleted ? { deletetime: 1700000002000 } : (original.properties ?? {}),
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

  test("returns the files of a message, which may have no text", async () => {
    const { client } = messageSetup({
      messagetype: "RichText/Html",
      properties: { files: '[{"fileName":"report.pdf","objectUrl":"https://x.sharepoint.com/report.pdf"}]' },
    });
    expect(await client.deleteMessage({ ...target, dryRun: true })).toMatchObject({
      files: [{ name: "report.pdf" }],
    });
  });

  test("returns the subject and cards of a message", async () => {
    const { client } = messageSetup({
      properties: { subject: "Weekly Sync", cards: '[{"content":{"title":"Build passed"}}]' },
    });
    expect(await client.deleteMessage(target)).toMatchObject({
      subject: "Weekly Sync",
      cards: ["Build passed"],
    });
  });

  test("recognizes your messages in a guest tenant, where your user ID differs", async () => {
    const { client, session } = messageSetup();
    session.store.updateAccount({ userId: JANE });
    expect(await client.deleteMessage(target)).toMatchObject({ previous_text: "oops" });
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

describe("sending to a person", () => {
  const jane = { id: JANE, displayName: "Jane Doe", mail: "jane@example.com" };

  function personSetup(opts: { user?: object | null; others?: object[]; chat?: boolean; creates?: boolean } = {}) {
    const { user = jane, creates = true } = opts;
    let chat = opts.chat ?? false;
    return setup(({ method, url }) => {
      if (url.includes("/v1.0/users?")) return { value: user ? [user, ...(opts.others ?? [])] : [] };
      if (url.includes("/v1.0/users/")) {
        if (!user) throw new TeamsApiError(404, url, null);
        return user;
      }
      if (url.includes("/threads/onetoone?")) {
        if (!chat) throw new TeamsApiError(404, url, null);
        return { id: JANE_CHAT };
      }
      if (method === "POST" && url.endsWith("/v1/threads")) {
        chat = creates;
        return null;
      }
      return { OriginalArrivalTime: 1700000001000 };
    });
  }

  test("uses the existing chat", async () => {
    const { client, writes } = personSetup({ chat: true });
    const res = await client.sendToPerson({ to: "jane@example.com", text: "Hi @Jane Doe" });
    expect(res).toMatchObject({
      conversation_id: JANE_CHAT,
      message_id: "1700000001000",
      to: { user_id: JANE, display_name: "Jane Doe", email: "jane@example.com" },
      new_chat: false,
      mentions: [{ user_id: JANE, name: "Jane Doe" }],
    });
    expect(writes).toHaveLength(1);
    expect(writes[0]!.url).toEndWith(`/${JANE_CHAT}/messages`);
  });

  test("starts the chat first when there is none", async () => {
    const { client, writes } = personSetup();
    const res = await client.sendToPerson({ to: JANE, text: "Hi" });
    expect(res).toMatchObject({ conversation_id: JANE_CHAT, new_chat: true });
    expect(writes).toHaveLength(2);
    expect(writes[0]!.url).toEndWith("/chatsvc/emea/v1/threads");
    expect(writes[0]!.body).toEqual({
      members: [
        { id: `8:orgid:${ME}`, role: "Admin" },
        { id: `8:orgid:${JANE}`, role: "Admin" },
      ],
      properties: { threadType: "chat", chatFilesIndexId: 2, fixedRoster: true, uniquerosterthread: true },
    });
    expect(writes[1]!.url).toEndWith(`/${JANE_CHAT}/messages`);
  });

  test("a dry run names the person and the chat, and creates nothing", async () => {
    const { client, writes } = personSetup();
    const res = await client.sendToPerson({ to: JANE, text: "Hi", dryRun: true });
    expect(res).toMatchObject({
      dry_run: true,
      new_chat: true,
      conversation_id: JANE_CHAT,
      to: { display_name: "Jane Doe" },
    });
    expect(writes).toEqual([]);
  });

  test("sends to yourself in the notes chat", async () => {
    const { client, writes } = personSetup({ user: { id: ME, displayName: "Me" } });
    await client.sendToPerson({ to: ME, text: "Note" });
    expect(writes.map((w) => w.url.split("/conversations/")[1])).toEqual(["48:notes/messages"]);
  });

  test("creates no chat for a bad recipient or message", async () => {
    const guest = { ...jane, userPrincipalName: "jane_other.com#EXT#@example.com" };
    for (const [opts, message, error] of [
      [{}, { to: "Jane Doe", text: "Hi" }, "not an email or user ID"],
      [{ user: null }, { to: "nobody@example.com", text: "Hi" }, "No one in your organization"],
      [{ user: null }, { to: JANE, text: "Hi" }, "No one in your organization"],
      [{ user: guest }, { to: JANE, text: "Hi" }, "is a guest"],
      [{}, { to: JANE, text: "  " }, "cannot be empty"],
    ] as const) {
      const { client, writes } = personSetup(opts);
      await expect(client.sendToPerson(message)).rejects.toThrow(error);
      expect(writes).toEqual([]);
    }
  });

  test("refuses an email that matches several people", async () => {
    const { client, writes } = personSetup({ others: [{ id: ME, displayName: "Jane Roe" }] });
    await expect(client.sendToPerson({ to: "jane@example.com", text: "Hi" })).rejects.toThrow(
      `Several people match "jane@example.com": Jane Doe (${JANE}), Jane Roe (${ME})`,
    );
    expect(writes).toEqual([]);
  });

  test("sends nothing when Teams doesn't create the chat", async () => {
    const { client, writes } = personSetup({ creates: false });
    await expect(client.sendToPerson({ to: JANE, text: "Hi" })).rejects.toThrow("was not sent");
    expect(writes).toHaveLength(1);
  });
});
