import { randomUUID } from "node:crypto";
import { closeSync, existsSync, openSync, renameSync, rmSync, statSync } from "node:fs";
import { open } from "node:fs/promises";
import { basename, dirname, join } from "node:path";
import { scope } from "../auth/scopes";
import { TeamsApiError, type TeamsSession } from "../auth/session";
import { shareIdForUrl } from "./transcripts";

/** Large files may take long, so only a stalled download is given up on. */
const STALL_TIMEOUT_MS = 60_000;
const SHAREPOINT_HOST = /\.sharepoint(-df)?\.com(\.mcas\.ms)?$/i;

export interface DownloadedFile {
  name: string;
  path: string;
  bytes: number;
  content_type?: string;
}

function parseSharePointLink(link: string): URL {
  const url = URL.canParse(link) ? new URL(link) : null;
  if (url?.protocol !== "https:" || !SHAREPOINT_HOST.test(url.hostname)) {
    throw new Error(
      `"${link}" is not a SharePoint or OneDrive link. Pass files[].link from \`teams read\`, or a file's url from \`teams search --scope files\`.`,
    );
  }
  return url;
}

/** The sender picks the name, so it must not reach another folder or create a hidden file. */
export function safeFileName(name: string): string {
  return (
    name
      .replace(/[\u0000-\u001f\u007f-\u009f/\\:]/g, "_")
      .replace(/^[.\s]+/, "")
      .trim() || "file"
  );
}

interface Target {
  path: string;
  /** An explicit file path may be overwritten; a name taken from the message never overwrites. */
  overwrite: boolean;
}

function alreadyExists(path: string): Error {
  return new Error(`${path} already exists. Pass --output with a file path to choose where to save.`);
}

function resolveTarget(output: string | undefined, name: string): Target {
  const isFolder = output === undefined || (existsSync(output) && statSync(output).isDirectory());
  if (!isFolder) return { path: output, overwrite: true };
  const path = join(output ?? ".", safeFileName(name));
  if (existsSync(path)) throw alreadyExists(path);
  return { path, overwrite: false };
}

/** Takes the name with an empty file, failing if one appeared there during the download. */
function claim(path: string): void {
  try {
    closeSync(openSync(path, "wx"));
  } catch (err) {
    throw (err as { code?: unknown }).code === "EEXIST" ? alreadyExists(path) : err;
  }
}

/** Writes beside the target and renames, so a failed download never leaves a partial file there. */
async function saveBody(res: Response, target: Target, onProgress: () => void): Promise<number> {
  const temp = join(dirname(target.path), `.${basename(target.path).slice(0, 100)}.${randomUUID()}.part`);
  try {
    let bytes = 0;
    const file = await open(temp, "wx");
    try {
      if (res.body) {
        for await (const chunk of res.body) {
          onProgress();
          await file.writeFile(chunk);
          bytes += chunk.byteLength;
        }
      }
    } finally {
      await file.close();
    }
    if (!target.overwrite) claim(target.path);
    renameSync(temp, target.path);
    return bytes;
  } catch (err) {
    rmSync(temp, { force: true });
    throw err;
  }
}

export class FilesClient {
  constructor(private readonly session: TeamsSession) {}

  async download(link: string, output?: string): Promise<DownloadedFile> {
    const site = parseSharePointLink(link).origin;
    const url = `${site}/_api/v2.1/shares/${shareIdForUrl(link)}/driveItem?$select=id,name,file,folder,@content.downloadUrl`;
    const { body: item } = await this.session
      .request<{
        name?: string;
        file?: { mimeType?: string };
        folder?: unknown;
        "@content.downloadUrl"?: string;
      }>(url, scope(site, ".default"))
      .catch((err: unknown) => {
        if (err instanceof TeamsApiError && (err.status === 403 || err.status === 404)) {
          const reason =
            err.status === 403 ? "you don't have access to it" : "it was deleted or moved";
          throw new TeamsApiError(err.status, err.url, err.body, `Cannot download the file: ${reason}.`);
        }
        throw err;
      });

    if (item?.folder) throw new Error("The link points to a folder. Only single files can be downloaded.");
    const downloadUrl = item?.["@content.downloadUrl"];
    if (!item?.name || !downloadUrl) {
      throw new Error("SharePoint offers no download for this item.");
    }
    const target = resolveTarget(output, item.name);

    // The URL carries its own short-lived credential: send no token with it, and keep it out of errors.
    const abort = new AbortController();
    const stalled = () => abort.abort(new Error("The download stalled."));
    let timer = setTimeout(stalled, STALL_TIMEOUT_MS);
    const onProgress = () => {
      clearTimeout(timer);
      timer = setTimeout(stalled, STALL_TIMEOUT_MS);
    };
    try {
      const res = await fetch(downloadUrl, { signal: abort.signal });
      if (!res.ok) throw new Error(`File download failed (HTTP ${res.status}).`);
      const bytes = await saveBody(res, target, onProgress);
      return {
        name: item.name,
        path: target.path,
        bytes,
        ...(item.file?.mimeType ? { content_type: item.file.mimeType } : {}),
      };
    } finally {
      clearTimeout(timer);
    }
  }
}
