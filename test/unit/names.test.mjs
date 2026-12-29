// Names instead of ids: what is taken as clear, what is asked back, and which requests a lookup costs.
import { test } from "node:test";
import assert from "node:assert/strict";
import { isId, matches, Names, NotFoundError, resolveNames, similarity } from "../../dist/onenote/names.js";

const sec = (id, displayName) => ({ id, displayName });
const TREE = [
  { id: "n1", displayName: "Work", sections: [sec("s1", "Meeting notes"), sec("s2", "Ideas")], sectionGroups: [{ id: "g1", displayName: "Archive", sections: [sec("s3", "Ideas")] }] },
  { id: "n2", displayName: "📐 Calculus 1 (Fall)", sections: [sec("s4", "Übungen")] },
];
const PAGES = { s1: [["p1", "Monday"], ["p2", "Budget 12/26"]], s2: [["p3", "Monday"]], s3: [], s4: [["p4", "Series & limits"]] };

function setup({ indexed = [] } = {}) {
  const calls = [];
  const all = Object.entries(PAGES).flatMap(([s, list]) => list.map(([id, title]) => ({ id, title, parentSection: { id: s } })));
  const onenote = {
    createdTitles: new Map(),
    notebookTree: async (fresh) => (calls.push(fresh ? "tree!" : "tree"), TREE),
    getPageMeta: async (id) => (calls.push(`meta ${id}`), { id, title: all.find((p) => p.id === id)?.title }),
    listPages: async ({ sectionId, titleContains }) => {
      calls.push(sectionId ? `pages ${sectionId}` : `title ${titleContains}`);
      return all.filter((p) => (!sectionId || p.parentSection.id === sectionId) && (!titleContains || p.title.toLowerCase().includes(titleContains.toLowerCase())));
    },
  };
  return { names: new Names(onenote, () => indexed), calls, onenote };
}

test("ids of Graph and of desktop OneNote are told from names", () => {
  for (const id of [
    "0-3c1f0a5de8b24c7d9a1b2c3d4e5f6a7b!1-8F3C2B1A00D4E5F6!s0123456789abcdef0123456789abcdef", "0-8F3C2B1A00D4E5F6!sabc",
    "1-1c9f2a34-5b6d-4e7f-8a9b-0c1d2e3f4a5b", "{0A1B2C3D-0000-0000-0000-000000000000}{1}{B0}",
  ]) assert.ok(isId(id), id);
  for (const name of ["Monday", "1-Einführung", "12-24 Meeting", "Work / Ideas", "{draft}", "0-Allgemeines", "2026-12-29"]) assert.ok(!isId(name), name);
});

test("sections: by name, by path, without accents or emoji; a part of the name only where nothing is changed", async () => {
  const { names } = setup();
  assert.equal((await names.find("meeting NOTES", "section")).id, "s1");
  assert.equal((await names.find("Work / Archive / Ideas", "section")).id, "s3");
  assert.equal((await names.find("Work > Übungen", "section").catch((e) => e)).constructor, NotFoundError);
  assert.equal((await names.find("calculus 1 FALL/ubungen", "section")).id, "s4");
  assert.equal((await names.find("Calculus", "notebook", { loose: true })).id, "n2");
  assert.equal((await names.find("Meting notes", "section", { loose: true })).id, "s1");
  await assert.rejects(names.find("Meeting", "section"), /No section is called exactly "Meeting"\. Similar:\n- Work \/ Meeting notes\n  id: s1/);
});

test("several matches are listed with their place, and Claude is told to choose or ask", async () => {
  const { names } = setup();
  await assert.rejects(names.find("Ideas", "section"), /fits 2 sections:\n- Work \/ Ideas\n[\s\S]*- Work \/ Archive \/ Ideas\n[\s\S]*ask the user in one short question/);
});

test("a notebook given where a section is needed answers with its sections", async () => {
  const { names } = setup();
  await assert.rejects(names.find("Work", "section"), /"Work" is a notebook\. Its sections:[\s\S]*Meeting notes[\s\S]*Archive \/ Ideas/);
});

test("pages: a title alone, a path, and a title with a slash", async () => {
  const { names, calls } = setup();
  assert.equal((await names.find("Work / Meeting notes / Monday", "page")).id, "p1");
  assert.deepEqual(calls, ["tree", "pages s1"]);
  assert.equal((await names.find("Budget 12/26", "page")).id, "p2");
  assert.equal((await names.find("Work / Meeting notes / Budget 12/26", "page")).id, "p2");
  await assert.rejects(names.find("Monday", "page"), /"Monday" fits 2 pages/);
});

test("pages in the index need no list; before a write the title is checked, a renamed page is not used", async () => {
  const indexed = [{ id: "p4", title: "Series & limits", sectionId: "s4" }];
  const a = setup({ indexed });
  assert.equal((await a.names.find("series limits", "page", { loose: true })).id, "p4");
  assert.deepEqual(a.calls, ["tree"]);
  const b = setup({ indexed });
  assert.equal((await b.names.find("Series & limits", "page")).id, "p4");
  assert.deepEqual(b.calls, ["tree", "pages s4", "title Series & limits"]);
  const c = setup({ indexed: [{ id: "p1", title: "Old title", sectionId: "s1" }] });
  await assert.rejects(c.names.find("Old title", "page"), NotFoundError);
  // The index knows one of two pages with this title: a write asks, although the index alone is clear.
  const d = setup({ indexed: [{ id: "p1", title: "Monday", sectionId: "s1" }] });
  await assert.rejects(d.names.find("Monday", "page"), /fits 2 pages/);
  assert.equal((await d.names.find("Meeting notes / Monday", "page")).id, "p1");
});

test("before a write, a section that cannot be listed is an error, not an empty section", async () => {
  const { names, onenote } = setup();
  onenote.listPages = async () => { throw new Error("throttled"); };
  await assert.rejects(names.find("Work / Meeting notes / Monday", "page"), /throttled/);
  await assert.rejects(names.find("Work / Meeting notes / Monday", "page", { loose: true }), NotFoundError);
});

test("arguments of a tool: names become ids, ids stay, a section is looked up in its notebook", async () => {
  const { names } = setup();
  const args = { notebook_id: "Work", section_group_id: "Archive", section_id: "Ideas", page_ids: ["Work / Ideas / Monday", "1-1c9f2a34-5b6d-4e7f-8a9b-0c1d2e3f4a5b"], query: "Work" };
  assert.deepEqual(await resolveNames(names, args, true), ["Work", "Work / Archive", "Work / Archive / Ideas", "Work / Ideas / Monday"]);
  assert.deepEqual(args, { notebook_id: "n1", section_group_id: "g1", section_id: "s3", page_ids: ["p3", "1-1c9f2a34-5b6d-4e7f-8a9b-0c1d2e3f4a5b"], query: "Work" });
  // In a copy the notebook is where the section goes to, not where it is.
  const copy = { action: "copy", section_id: "Meeting notes", notebook_id: "Calculus 1 Fall" };
  await resolveNames(names, copy, false);
  assert.deepEqual(copy, { action: "copy", section_id: "s1", notebook_id: "n2" });
});

test("similarity and matching of short or symbol-only names", () => {
  assert.ok(similarity("Meeting notes", "Meeting ntoes") > 0.7);
  assert.equal(similarity("Work", "Ideas"), 0);
  const items = ["C", "C++", "C#", "📐"].map((n) => ({ path: [n] }));
  assert.deepEqual(matches("C++", items, true), [items[1]]);
  assert.deepEqual(matches("📐", items, true), [items[3]]);
  assert.deepEqual(matches("🎵", items, true), []);
});
