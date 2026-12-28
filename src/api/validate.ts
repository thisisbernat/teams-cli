/** Teams answered 2xx, but not in the shape teams-cli reads. Its web APIs change without notice. */
export class UnexpectedResponseError extends Error {
  constructor(what: string) {
    super(`Teams returned an unexpected response: expected ${what}. Its API may have changed, so update teams-cli.`);
    this.name = "UnexpectedResponseError";
  }
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === "object" && !Array.isArray(value);
}

/** Reads the list at `body[key]`. A missing list is an error, since it would look like "nothing there". */
export function listAt<T>(body: unknown, key: string, label: string): T[] {
  const list = isRecord(body) ? body[key] : undefined;
  if (!Array.isArray(list)) throw new UnexpectedResponseError(`a "${key}" list in ${label}`);
  return list as T[];
}

/** Like `listAt`, for lists whose entries all have an `id`. */
export function listWithIdsAt<T extends { id?: unknown }>(body: unknown, key: string, label: string): T[] {
  const list = listAt<T>(body, key, label);
  if (list.length > 0 && !list.some((item) => item?.id)) {
    throw new UnexpectedResponseError(`an "id" on the "${key}" of ${label}`);
  }
  return list;
}

export function withId<T extends { id?: unknown }>(body: T, label: string): T {
  if (!isRecord(body) || !body.id) throw new UnexpectedResponseError(`an "id" in ${label}`);
  return body;
}
