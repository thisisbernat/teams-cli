import { describe, expect, test } from "bun:test";
import { parseSelect, selectFields } from "../src/select";

function run(result: unknown, fields: string) {
  const warnings: string[] = [];
  return { out: selectFields(result, parseSelect(fields), (w) => warnings.push(w)), warnings };
}

describe("--select", () => {
  test("narrows the listed records and keeps what surrounds them", () => {
    const people = [
      { id: 1, name: "A", email: "a@x", location: { id: 7, name: "BCN" }, teams: [{ id: 3, name: "T" }] },
      { id: 2, name: "B", email: "b@x", location: null, teams: [] },
    ];
    expect(run({ count: 2, people, truncated: true }, "id, location.name,teams.name")).toEqual({
      out: {
        count: 2,
        people: [
          { id: 1, location: { name: "BCN" }, teams: [{ name: "T" }] },
          { id: 2, location: null, teams: [] },
        ],
        truncated: true,
      },
      warnings: [],
    });
  });

  test("reaches lists inside groups and leaves out lists without the fields", () => {
    const result = { groups: { in: [], out: [{ name: "A", id: 1 }] }, holidays: [{ date: "2026-12-25" }] };
    expect(run(result, "name").out).toEqual({ groups: { in: [], out: [{ name: "A" }] } });
  });

  test("picks from the result itself when the fields are its own", () => {
    const status = { state: "in", open: { minutes: 5, id: 1 }, breaks: [{ id: 1, name: "Lunch" }] };
    expect(run(status, "state,open.minutes").out).toEqual({ state: "in", open: { minutes: 5 } });
  });

  test("keeps the records when a field also exists around them", () => {
    const read = { conversation_id: "19:x", messages: [{ text: "hi", sender: "A" }] };
    expect(run(read, "conversation_id,text")).toEqual({
      out: { conversation_id: "19:x", messages: [{ text: "hi" }] },
      warnings: [],
    });
  });

  test("fails naming the real fields when none exist, and warns when only some do", () => {
    const result = { count: 1, people: [{ id: 1, name: "A" }] };
    expect(() => run(result, "nmae")).toThrow("Fields in this result: id, name, count, people");
    const { out, warnings } = run(result, "id,nmae");
    expect(out).toEqual({ count: 1, people: [{ id: 1 }] });
    expect(warnings).toEqual([expect.stringContaining("no nmae")]);
    const nested = { people: [{ id: 1, boss: { name: "B" } }] };
    expect(() => run(nested, "boss.nmae")).toThrow("id, boss, people, boss.name");
  });

  test("an empty list is not an error, since there is nothing to check the names against", () => {
    expect(run({ count: 0, people: [] }, "email").out).toEqual({ count: 0, people: [] });
  });

  test("keeps failed_conversations whole, so an incomplete result still says so", () => {
    const failed_conversations = [{ conversation_id: "19:y", error: "HTTP 403" }];
    const messages = [{ conversation_id: "19:x", text: "hi" }];
    expect(run({ messages, failed_conversations }, "text").out).toEqual({
      messages: [{ text: "hi" }],
      failed_conversations,
    });
  });

  test("parseSelect rejects empty fields", () => {
    expect(parseSelect("a, b.c,a")).toEqual(["a", "b.c"]);
    for (const bad of ["", "a,", ",", "a..b", ".a"]) expect(() => parseSelect(bad)).toThrow();
  });
});
