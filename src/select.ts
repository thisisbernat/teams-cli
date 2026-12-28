import { InvalidArgumentError, Option } from "commander";

type Json = Record<string, unknown>;
type FieldTree = Map<string, FieldTree | true>;

/** Lists that say what a result is missing. Always kept whole. */
const ALWAYS_WHOLE = new Set(["failed_conversations"]);

/** Parses `--select id,location.name` into field paths. */
export function parseSelect(raw: string): string[] {
  const fields = raw.split(",").map((f) => f.trim());
  if (fields.some((f) => f.split(".").some((part) => part === ""))) {
    throw new InvalidArgumentError("must be a comma-separated list of fields, such as id,location.name");
  }
  return [...new Set(fields)];
}

export function selectOption(example: string): Option {
  return new Option(
    "--select <fields>",
    `With --json: only these fields, comma-separated (e.g. ${example})`,
  ).argParser(parseSelect);
}

function isRecord(value: unknown): value is Json {
  return value !== null && typeof value === "object" && !Array.isArray(value);
}

function buildTree(fields: string[]): FieldTree {
  const root: FieldTree = new Map();
  for (const field of fields) {
    const parts = field.split(".");
    let node = root;
    for (const [i, part] of parts.entries()) {
      const existing = node.get(part);
      if (existing === true) break; // the whole field is already selected
      if (i === parts.length - 1) {
        node.set(part, true);
      } else {
        const child: FieldTree = existing ?? new Map();
        node.set(part, child);
        node = child;
      }
    }
  }
  return root;
}

function pick(value: unknown, tree: FieldTree): unknown {
  if (Array.isArray(value)) return value.map((item) => pick(item, tree));
  if (!isRecord(value)) return value;
  const out: Json = {};
  for (const [key, sub] of tree) {
    if (Object.hasOwn(value, key)) out[key] = sub === true ? value[key] : pick(value[key], sub);
  }
  return out;
}

/** Whether the path exists. An empty list or null on the way hides what is below it, so it counts. */
function hasPath(value: unknown, path: string[]): boolean {
  if (path.length === 0 || value === null) return true;
  if (Array.isArray(value)) return value.length === 0 || value.some((item) => hasPath(item, path));
  if (!isRecord(value)) return false;
  const [key, ...rest] = path as [string, ...string[]];
  return Object.hasOwn(value, key) && hasPath(value[key], rest);
}

function isRows(key: string, value: unknown): value is Json[] {
  return Array.isArray(value) && value.length > 0 && value.every(isRecord) && !ALWAYS_WHOLE.has(key);
}

/** The lists of records in a result, also inside nested objects (`groups.in`). */
function collectRows(value: Json): Json[][] {
  return Object.entries(value).flatMap(([key, v]) =>
    isRows(key, v) ? [v] : isRecord(v) ? collectRows(v) : [],
  );
}

/** Narrows every list to the selected fields, leaving out lists that have none of them. */
function pickRows(value: Json, tree: FieldTree, paths: string[][]): Json {
  const out: Json = {};
  for (const [key, v] of Object.entries(value)) {
    if (isRows(key, v)) {
      if (paths.some((path) => hasPath(v, path))) out[key] = pick(v, tree);
    } else {
      out[key] = isRecord(v) ? pickRows(v, tree, paths) : v;
    }
  }
  return out;
}

function keysAt(value: unknown, path: string[]): string[] {
  if (Array.isArray(value)) return value.flatMap((item) => keysAt(item, path));
  if (!isRecord(value)) return [];
  const [key, ...rest] = path;
  return key === undefined ? Object.keys(value) : keysAt(value[key], rest);
}

function hasEmptyList(value: Json): boolean {
  return Object.values(value).some((v) =>
    Array.isArray(v) ? v.length === 0 : isRecord(v) && hasEmptyList(v),
  );
}

/**
 * Keeps only `fields` of a command's JSON result. When they name fields of the listed records, those
 * are narrowed and everything around them (counts, cursors, `truncated`) stays. Otherwise they name
 * fields of the result itself. Throws when no field exists, naming the ones that do.
 */
export function selectFields(result: unknown, fields: string[], warn: (message: string) => void): unknown {
  if (!isRecord(result)) return result;
  const paths = fields.map((f) => f.split("."));
  const rows = collectRows(result);
  const inRows = paths.map((path) => rows.some((list) => hasPath(list, path)));
  const inResult = paths.map((path) => hasPath(result, path));

  const missing = fields.filter((_, i) => !inRows[i] && !inResult[i]);
  if (missing.length > 0) {
    // With nothing listed there are no records to check the names against.
    if (rows.length === 0 && hasEmptyList(result)) return result;
    const available = [
      ...new Set([
        ...keysAt([...rows.flat(), result], []),
        // For a wrong nested name, also what its parent does have.
        ...missing.flatMap((f) => {
          const parent = f.split(".").slice(0, -1);
          return keysAt([...rows.flat(), result], parent).map((key) => [...parent, key].join("."));
        }),
      ]),
    ].join(", ");
    const message = `--select found no ${missing.join(", ")}. Fields in this result: ${available}`;
    if (missing.length === fields.length) throw new InvalidArgumentError(message);
    warn(message);
  }

  const tree = buildTree(fields);
  const count = (found: boolean[]) => found.filter(Boolean).length;
  return count(inRows) > 0 && count(inRows) >= count(inResult)
    ? pickRows(result, tree, paths)
    : pick(result, tree);
}
