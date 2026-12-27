import { afterEach, expect, test } from "bun:test";
import { mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { FilesClient, safeFileName } from "../src/api/files";
import { TeamsApiError, type TeamsSession } from "../src/auth/session";

const LINK = "https://contoso-my.sharepoint.com/personal/jane/Documents/report.pdf";
const DOWNLOAD_URL = "https://contoso-my.sharepoint.com/download?tempauth=secret";
const originalFetch = globalThis.fetch;
const dirs: string[] = [];

function setup(item: unknown, respond: () => Response = () => new Response("content")) {
  const dir = mkdtempSync(join(tmpdir(), "teams-cli-files-"));
  dirs.push(dir);
  const fetched: Array<{ url: string; headers: unknown }> = [];
  globalThis.fetch = (async (url: string, init?: RequestInit) => {
    fetched.push({ url, headers: init?.headers });
    return respond();
  }) as unknown as typeof fetch;
  const requested: string[] = [];
  const session = {
    request: async (url: string) => {
      requested.push(url);
      if (item instanceof Error) throw item;
      return { status: 200, headers: new Headers(), body: item, retryAfter: null };
    },
  } as unknown as TeamsSession;
  return { client: new FilesClient(session), dir, fetched, requested };
}

const ITEM = {
  name: "report.pdf",
  file: { mimeType: "application/pdf" },
  "@content.downloadUrl": DOWNLOAD_URL,
};

afterEach(() => {
  globalThis.fetch = originalFetch;
  for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true });
});

test("saves into a folder under the file's own name, without sending a token", async () => {
  const { client, dir, fetched } = setup(ITEM);
  const path = join(dir, "report.pdf");
  expect(await client.download(LINK, dir)).toEqual({
    name: "report.pdf",
    path,
    bytes: 7,
    content_type: "application/pdf",
  });
  expect(readFileSync(path, "utf8")).toBe("content");
  expect(readdirSync(dir)).toEqual(["report.pdf"]);
  expect(fetched).toEqual([{ url: DOWNLOAD_URL, headers: undefined }]);
});

test("overwrites only a path the caller named", async () => {
  const { client, dir, fetched } = setup(ITEM);
  const path = join(dir, "report.pdf");
  writeFileSync(path, "mine");
  await expect(client.download(LINK, dir)).rejects.toThrow("already exists");
  expect(fetched).toEqual([]);
  expect(readFileSync(path, "utf8")).toBe("mine");
  await client.download(LINK, path);
  expect(readFileSync(path, "utf8")).toBe("content");
});

test("parallel downloads of the same name don't overwrite each other", async () => {
  let count = 0;
  const { client, dir } = setup(ITEM, () => new Response(`body ${++count}`));
  const results = await Promise.allSettled([client.download(LINK, dir), client.download(LINK, dir)]);
  expect(results.map((r) => r.status).sort()).toEqual(["fulfilled", "rejected"]);
  const rejected = results.find((r) => r.status === "rejected");
  expect(String(rejected?.reason)).toContain("already exists");
  expect(count).toBe(2);
  expect(readdirSync(dir)).toEqual(["report.pdf"]);
  const saved = results.findIndex((r) => r.status === "fulfilled") + 1;
  expect(readFileSync(join(dir, "report.pdf"), "utf8")).toBe(`body ${saved}`);
});

test("a download that breaks midway leaves the old file and no partial one", async () => {
  const { client, dir } = setup(ITEM, () => {
    let sent = false;
    return new Response(
      new ReadableStream({
        pull(controller) {
          if (sent) controller.error(new Error("connection lost"));
          else controller.enqueue(new TextEncoder().encode("par"));
          sent = true;
        },
      }),
    );
  });
  const path = join(dir, "report.pdf");
  writeFileSync(path, "mine");
  await expect(client.download(LINK, path)).rejects.toThrow("connection lost");
  expect(readFileSync(path, "utf8")).toBe("mine");
  expect(readdirSync(dir)).toEqual(["report.pdf"]);
});

test("refuses other hosts before sending anything", async () => {
  const { client, requested } = setup(ITEM);
  for (const link of [
    "https://sharepoint.com.evil.example/x",
    "https://evilsharepoint.com/x",
    "http://contoso.sharepoint.com/x",
    "report.pdf",
  ]) {
    await expect(client.download(link)).rejects.toThrow("not a SharePoint or OneDrive link");
  }
  expect(requested).toEqual([]);
});

test("explains folders, missing access and failed downloads without leaking the URL", async () => {
  await expect(setup({ name: "Docs", folder: {} }).client.download(LINK)).rejects.toThrow("folder");
  const denied = setup(new TeamsApiError(403, "u", null)).client.download(LINK);
  await expect(denied).rejects.toMatchObject({ status: 403, message: expect.stringContaining("access") });
  const { client, dir } = setup(ITEM, () => new Response("no", { status: 410 }));
  await expect(client.download(LINK, dir)).rejects.toThrow(/^File download failed \(HTTP 410\)\.$/);
});

test("safeFileName keeps a sender's name inside the folder and visible", () => {
  expect(safeFileName("../../.zshrc")).toBe("_.._.zshrc");
  expect(safeFileName(".env")).toBe("env");
  expect(safeFileName("a\u001b[31m.txt")).toBe("a_[31m.txt");
  expect(safeFileName("..")).toBe("file");
  expect(safeFileName("Año 1.pdf")).toBe("Año 1.pdf");
});
