// Sketches, the user's own handwriting, flashcards, formulas from desktop OneNote, and index sync by desktop times.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { compile } from "../../dist/ink/expression.js";
import { sketch, SKETCH_HELP } from "../../dist/ink/sketch.js";
import { handwrite } from "../../dist/ink/handwriting.js";
import { findLetters, learnLetters, letterSheets, loadHand } from "../../dist/ink/own-hand.js";
import { ankiFile } from "../../dist/tools/study.js";
import { registerDesktopTools } from "../../dist/tools/desktop.js";
import { completeMath } from "../../dist/content/desktop-math.js";
import { parsePageHtml } from "../../dist/content/html.js";
import { desktopPageTimes, graphPageIds } from "../../dist/com/hierarchy.js";
import { openIndex, closeAllIndexes } from "../../dist/search/db.js";
import { syncIndex } from "../../dist/search/sync.js";

const BOX = { x: 50, y: 60, width: 300, height: 200 };
const strokesOf = (parts, color) => parts.filter((p) => !color || p.color === color).flatMap((p) => p.strokes);

test("expression: precedence, implicit products, functions, errors", () => {
  for (const [f, x, y] of [["2x^2", 3, 18], ["-x^2", 3, -9], ["2^-1", 0, 0.5], ["3sin(pi/2)", 0, 3], ["(x+1)(x-1)", 3, 8], ["2^3^2", 0, 512], ["1.5e", 0, 1.5 * Math.E], ["exp(-t)", 1, 1 / Math.E]])
    assert.ok(Math.abs(compile(f)(x) - y) < 1e-9, f);
  for (const bad of ["", "2+", "sin x", "foo(x)", "(x", "constructor(x)", "x)"]) assert.throws(() => compile(bad), /Cannot read the function/, bad);
});

test("sketch plot: the curve stays in its box, a pole splits it", () => {
  const parts = sketch({ functions: [{ f: "tan(x)", color: "#ff0000" }], x: [-3, 3], y: [-2, 2] }, BOX);
  const curves = strokesOf(parts, "#ff0000");
  assert.equal(curves.length, 3);
  for (const [x, y] of curves.flat()) assert.ok(x >= 50 - 1e-6 && x <= 350 + 1e-6 && y >= 60 - 1e-6 && y <= 260 + 1e-6);
  // Without y the range fits the values.
  const flat = strokesOf(sketch({ functions: ["sin(x)"] }, BOX), "#1f4e9e").flat().map((p) => p[1]);
  assert.ok(Math.max(...flat) - Math.min(...flat) > 150);
});

test("sketch phasors: true angles and lengths, chained start", () => {
  const parts = sketch({ phasors: [{ label: "U", r: 4, deg: 0, color: "#000001" }, { label: "I", r: 2, deg: 90, from: "U", color: "#000002" }] }, BOX);
  const shaft = (c) => strokesOf(parts, c)[0];
  const [u, i] = [shaft("#000001"), shaft("#000002")];
  const len = (s) => Math.hypot(s[2][0] - s[0][0], s[2][1] - s[0][1]);
  assert.deepEqual(i[0], u[2]);
  assert.ok(Math.abs(len(u) / len(i) - 2) < 1e-6);
  assert.ok(i[2][1] < i[0][1]); // 90 degrees points up
  assert.throws(() => sketch({ phasors: [{ r: 1, deg: 0, from: "X" }] }, BOX), /no earlier phasor/);
});

test("sketch circuit: every part type draws, wrong input is refused", () => {
  const two = ["wire", "R", "C", "L", "V", "I", "Z", "D", "switch", "lamp", "fuse", "motor"];
  const parts = two.map((type, k) => ({ type, from: [k * 2, 0], to: [k * 2 + 2, 0], label: "X_1", u: "U", i: "I" }));
  const drawn = sketch({ parts: [...parts, { type: "ground", from: [0, 0] }, { type: "node", from: [2, 0] }, { type: "terminal", from: [two.length * 2, 0], label: "a" }] }, { x: 20, y: 20, width: 900, height: 200 });
  assert.deepEqual(drawn.map((p) => p.color).sort(), ["#000000", "#1f4e9e", "#c00000"]);
  assert.ok(strokesOf(drawn).flat().every((p) => p.every(Number.isFinite)));
  assert.throws(() => sketch({ parts: [{ type: "transistor", from: [0, 0], to: [1, 0] }] }, BOX), /type must be one of/);
  assert.throws(() => sketch({ parts: [{ type: "R", from: [0, 0], to: [0, 0] }] }, BOX), /same point/);
  assert.throws(() => sketch({}, BOX), /functions, phasors or parts/);
});

test("sketch circuit: the fuse has a through wire and the motor M stays upright", () => {
  const draw = (type, to, label) => strokesOf(sketch({ parts: [{ type, from: [0, 0], to, label }] }, BOX));
  for (const type of ["fuse", "motor"]) {
    assert.ok(SKETCH_HELP.includes(type));
    assert.ok(draw(type, [2, 0], "X_1").length > draw(type, [2, 0]).length);
    assert.throws(() => draw(type, [0, 0]), /same point/);
  }
  const [wire, body] = draw("fuse", [2, 0]);
  assert.deepEqual(body[0], body.at(-1));
  assert.ok(wire[0][0] < body[0][0] && wire.at(-1)[0] > body[1][0]);
  for (const to of [[2, 0], [0, -2], [-2, 1]]) {
    const [left, right, circle, m] = draw("motor", to);
    const [ax, ay] = left.at(-1), [bx, by] = right[0];
    const x = (ax + bx) / 2, y = (ay + by) / 2, radius = Math.hypot(bx - ax, by - ay) / 2;
    assert.ok(circle.every(([a, b]) => Math.abs(Math.hypot(a - x, b - y) - radius) < 1e-6));
    assert.ok(m.every(([a, b]) => Math.hypot(a - x, b - y) < radius));
    assert.ok(m[0][1] > m[1][1] && m[1][1] < m[2][1] && m[2][1] > m[3][1] && m[3][1] < m[4][1]);
    assert.ok(m[1][0] < m[2][0] && m[2][0] < m[3][0]);
  }
});

const stroke = (...points) => ({ points: points.map(([x, y]) => ({ x, y })), color: "#000", width: 1, opacity: 1, highlighter: false });

test("own hand: strokes become letters, dots join, labels give glyphs that write_ink uses", async () => {
  // "l", a "t" of two strokes, an "i" with its dot, and a long underline.
  const page = [
    stroke([0, 0], [0, 40]), stroke([60, 0], [60, 40]), stroke([52, 15], [68, 15]), stroke([120, 15], [120, 40]), stroke([121, 6], [122, 7]), stroke([0, 80], [400, 80]),
  ];
  const letters = findLetters(page);
  assert.deepEqual(letters.map((l) => l.strokes.length), [1, 2, 2]);
  const sheets = await letterSheets(letters, 0, 2);
  assert.equal(sheets.length, 1);
  assert.deepEqual([sheets[0].first, sheets[0].last], [1, 3]);
  const hand = {};
  assert.deepEqual(learnLetters(hand, letters, { 1: "l", 2: "t" }), ["l", "t"]);
  assert.equal(hand.t[0].length, 3); // advance and two strokes
  assert.throws(() => learnLetters(hand, letters, { 9: "a" }), /no letter number 9/);
  assert.throws(() => learnLetters(hand, letters, { 1: "ab" }), /one character/);
  const o = { style: "casual", size: 20, width: 400, lineSpacing: 30 };
  assert.notDeepEqual(handwrite("t", { ...o, own: hand }), handwrite("t", o));
  assert.deepEqual(handwrite("a", { ...o, own: hand }).groups?.length, handwrite("a", o).groups?.length);
});

test("desktop tool: sketch help, sketch to ink with one color per group, own hand needs letters first", async () => {
  const calls = [];
  const run = async (op, args) => (calls.push([op, args]), op === "ink_isf" ? "SVNG" : "");
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "hand-"));
  let fn;
  registerDesktopTools({ tool: (n, c, f) => (fn = f), txt: (text) => ({ type: "text", text }) }, run, true, path.join(dir, "hand.json"));
  assert.match((await fn({ action: "sketch" })).content[0].text, /plot:/);
  await assert.rejects(fn({ action: "sketch", id: "{p1}", x: 1, y: 1, spec: "{" }), /not valid JSON/);
  await fn({ action: "sketch", id: "{p1}", x: 60, y: 60, spec: '{"functions":["x"]}' });
  const isf = calls.find((c) => c[0] === "ink_isf")[1];
  assert.equal(isf.merge, true);
  assert.equal(isf.colors.length, isf.groups.length);
  await assert.rejects(fn({ action: "write_ink", id: "{p1}", x: 1, y: 1, text: "a", hand: "own" }), /learn_hand/);
  assert.deepEqual(loadHand(path.join(dir, "none.json")), {});
});

test("flashcards: Anki fields keep MathJax, escape HTML, and never contain a raw tab or line end", () => {
  const t = ankiFile("Calculus 1::Sequences", [{ front: "Was ist\t$a<b$?\n**fett** <b>", back: "$$\\sum_k\n k$$", tags: ["Kapitel 1", "x"] }]);
  const row = t.split("\n").at(-2).split("\t");
  assert.match(t, /^#separator:tab\n#html:true\n#deck:Calculus 1::Sequences\n#tags column:3\n/);
  assert.deepEqual(row, ["Was ist \\(a&lt;b\\)?<br><b>fett</b> &lt;b&gt;", "\\[\\sum_k k\\]", "Kapitel_1 x"]);
});

const math = (inner) => `<math xmlns="http://www.w3.org/1998/Math/MathML">${inner}</math>`;

test("formulas that Graph leaves out come from the desktop page, in their place", () => {
  const binom = math(`<mrow><mo>(</mo><mfrac linethickness="0"><mi>n</mi><mi>k</mi></mfrac><mo>)</mo></mrow><mo>=</mo><mi>\u{1D6FC}</mi>`);
  const xml = `<one:Page><one:T><![CDATA[Vorher <!--[if mathML]>${math("<mi>x</mi>")}<![endif]--> und <!--[if mathML]>${binom}<![endif]--> danach]]></one:T></one:Page>`;
  const html = `<html><head><title>t</title></head><body><p>Vorher ${math("<mi>x</mi>")} und  danach</p></body></html>`;
  const md = parsePageHtml(completeMath(html, xml)).markdown;
  assert.match(md, /Vorher \$x\$ und \$\\binom\{n\}\{k\} = \\alpha ?\$ danach/);
  // Nothing missing: the page stays as it is.
  assert.equal(completeMath(html, xml.replace(/ und .*? danach/s, " und danach")), html);
});

test("desktop ids and times match Graph page ids", async () => {
  const link = "onenote:x&wdpartid={0B103955-1201-0073-28A4-7F1EE1CA1976}{1}/&wdsectionfileid=ABC!s1&";
  const run = async (op) => (op === "links" ? link : `<one:Notebooks xmlns:one="n"><one:Page ID="{p}" lastModifiedTime="2026-12-24T10:00:00.000Z"/></one:Notebooks>`);
  const key = "0b1039551201007328a47f1ee1ca1976!1-ABC!s1";
  assert.deepEqual([...(await desktopPageTimes(run))], [[key, "2026-12-24T10:00:00.000Z"]]);
  assert.deepEqual(await graphPageIds(run, "{p}"), [`0-${key}`, `1-${key}`]);
});

test("sync: a page whose desktop time moved is read again although Graph shows no change", async () => {
  const db = openIndex(fs.mkdtempSync(path.join(os.tmpdir(), "dt-")));
  const old = "2026-01-01T00:00:00Z";
  let time = "2026-01-01T00:00:00.000Z";
  let reads = 0;
  const fake = {
    graph: { hourlyBudgetLeft: 400 },
    listNotebooks: async () => [{ id: "nb", displayName: "NB", sections: [{ id: "S1", displayName: "S1", lastModifiedDateTime: old }] }],
    listPages: async () => [{ id: "0-p!1-S1", title: "t", lastModifiedDateTime: old }],
    getPageContent: async () => (reads++, { html: "<html><head><title>t</title></head><body><p>hi</p></body></html>", inkExpected: false }),
    desktopPageTimes: async () => new Map([["p!1-S1", time]]),
  };
  const sync = () => syncIndex(fake, db, { scope: {}, maxPages: 5 });
  await sync();
  await sync();
  assert.equal(reads, 1);
  time = "2026-02-01T00:00:00.000Z";
  assert.equal((await sync()).synced, 1);
  await sync();
  assert.equal(reads, 2);
  db.prepare("UPDATE pages SET desktop_modified = ''").run(); // what a desktop write leaves behind
  await sync();
  assert.equal(reads, 3);
  closeAllIndexes();
});
