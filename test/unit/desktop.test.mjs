// Desktop (COM) tests: fake ComRunner only, no PowerShell and no real OneNote.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { listBackups, openCopy } from "../../dist/com/backups.js";
import { registerDesktopTools, comEnabled } from "../../dist/tools/desktop.js";
import { ComUnavailableError, translateComError } from "../../dist/com/bridge.js";

// Real path: Windows may give the short form (RUNNER~1).
const TMP = await fs.realpath(os.tmpdir());
/** Tests with real local paths: the desktop tools exist on Windows only. */
const winOnly = { skip: process.platform !== "win32" };
const NS = 'xmlns:one="http://schemas.microsoft.com/office/onenote/2013/onenote"';
const TREE = `<one:Notebooks ${NS}><one:Notebook name="NB" ID="{nb}"><one:Section name="S1" ID="{s1}">
<one:Page ID="{p1}" name="A"/><one:Page ID="{p2}" name="B"/></one:Section><one:Section name="S2" ID="{s2}"/></one:Notebook></one:Notebooks>`;
const PAGE = `<one:Page ${NS} ID="{p1}"><one:Outline><one:OEChildren><one:OE><one:InkWord recognizedText="hello"/><one:InkWord recognizedText="world"/>
<one:Image><one:OCRData><one:OCRText><![CDATA[scanned text]]></one:OCRText></one:OCRData></one:Image></one:OE></one:OEChildren></one:Outline></one:Page>`;

function setup(over = {}) {
  const calls = [];
  const run = async (op, args) => {
    calls.push([op, args]);
    if (over[op]) return over[op](args, calls);
    if (op === "get_hierarchy") return args.scope === 0 ? `<one:Section ${NS} ID="${args.id}" name="S1"/>` : TREE;
    if (op === "get_page") return PAGE;
    return "";
  };
  let h;
  registerDesktopTools({ tool: (n, c, fn) => (h = { n, c, fn }), txt: (text) => ({ type: "text", text }) }, run, true, undefined, undefined, { attachDirs: [TMP], cacheDir: path.join(TMP, "cache") });
  return { calls, call: (a) => h.fn(a), h };
}

test("enabled only on win32 with ONENOTE_COM=on", () => {
  assert.equal(comEnabled({ ONENOTE_COM: "on" }, "win32"), true);
  assert.equal(comEnabled({ ONENOTE_COM: "on" }, "linux"), false);
  assert.equal(comEnabled({}, "win32"), false);
});

test("list shows tree with COM ids", async () => {
  const { call } = setup();
  const t = (await call({ action: "list" })).content[0].text;
  assert.match(t, /\[Notebook\] NB {2}id=\{nb\}/);
  assert.match(t, /^ {4}\[Page\] A {2}id=\{p1\}/m);
});

test("recognized_text returns ink words and OCR", async () => {
  const t = (await setup().call({ action: "recognized_text", id: "{p1}" })).content[0].text;
  assert.match(t, /hello world/);
  assert.match(t, /scanned text/);
});

test("rename sends UpdateHierarchy with escaped name", async () => {
  const { call, calls } = setup();
  await call({ action: "rename", id: "{s1}", name: 'A "x" & y' });
  const u = calls.find((c) => c[0] === "update_hierarchy")[1].xml;
  assert.match(u, /<one:Section .*ID="\{s1\}" name="A &quot;x&quot; &amp; y"\/>/);
});

test("delete and merge refuse without confirm", async () => {
  const { call, calls } = setup();
  await assert.rejects(call({ action: "delete", id: "{s1}" }), /confirm=true/);
  await assert.rejects(call({ action: "merge_sections", id: "{s1}", target_id: "{s2}" }), /confirm=true/);
  assert.equal(calls.length, 0);
});

test("delete goes to the recycle bin unless permanent", async () => {
  const { call, calls } = setup();
  const t = (await call({ action: "delete", id: "{s1}", confirm: true })).content[0].text;
  assert.match(t, /recycle bin/);
  assert.deepEqual(calls.find((c) => c[0] === "delete")[1], { id: "{s1}", permanent: false });
});

test("reorder validates the page set", async () => {
  const { call, calls } = setup({ get_hierarchy: () => TREE });
  await assert.rejects(call({ action: "reorder", id: "{s1}", page_ids: ["{p1}"] }), /every page/);
  await call({ action: "reorder", id: "{s1}", page_ids: ["{p2}", "{p1}"] });
  const x = calls.find((c) => c[0] === "update_hierarchy")[1].xml;
  assert.ok(x.indexOf("{p2}") < x.indexOf("{p1}"));
});

test("merge counts pages and fails when OneNote moved fewer", async () => {
  let n = 0;
  const hier = () => (++n <= 2 ? TREE : `<one:Section ${NS} ID="x"/>`);
  const { call } = setup({ get_hierarchy: hier });
  await assert.rejects(call({ action: "merge_sections", id: "{s1}", target_id: "{s2}", confirm: true }), /merged only/);
});

test("COM unavailable becomes a clear tool error", async () => {
  const { call } = setup({ get_hierarchy: () => { throw translateComError("COM_UNAVAILABLE 80040154"); } });
  const r = await call({ action: "list" });
  assert.equal(r.isError, true);
  assert.match(r.content[0].text, /not available/);
  assert.ok(translateComError("x") instanceof Error && !(translateComError("x") instanceof ComUnavailableError));
});

test("publish needs an absolute path", winOnly, async () => {
  const { call } = setup();
  await assert.rejects(call({ action: "publish", id: "{p1}", path: "out.pdf" }), /absolute/);
  await assert.rejects(call({ action: "publish", id: "{p1}", path: "C:\\x\\startup.bat" }), /must end in \.pdf/);
});

test("set_level rewrites pageLevel in the section XML through UpdateHierarchy", async () => {
  const SEC = `<one:Section ${NS} name="S1" ID="{s1}"><one:Page ID="{p1}" name="A" pageLevel="1"/><one:Page ID="{p2}" name="B" pageLevel="1"/></one:Section>`;
  const { call, calls } = setup({ get_hierarchy: (a) => (a.id === "{s1}" ? SEC : a.scope === 0 ? `<one:Page ${NS} ID="${a.id}" name="B"/>` : TREE) });
  const r = await call({ action: "set_level", id: "{p2}", level: 2 });
  assert.ok(!r.isError, r.content[0].text);
  const upd = calls.find(([op]) => op === "update_hierarchy");
  assert.match(upd[1].xml, /ID="\{p2\}" name="B" pageLevel="2"/);
  assert.match(upd[1].xml, /ID="\{p1\}" name="A" pageLevel="1"/);
});

test("CLIXML error output is reduced to the error text", () => {
  const raw = '#< CLIXML\r\n<Objs><Obj S="progress"><AV>Preparing modules</AV></Obj><S S="Error">Exception calling "X": "RPC failed."_x000D__x000A_</S></Objs>';
  const m = translateComError(raw).message;
  assert.match(m, /Exception calling "X": "RPC failed."/);
  assert.doesNotMatch(m, /CLIXML|Preparing/);
});

test("merge_sections says so when OneNote kept the pages in the source", async () => {
  const S = (id, n) => `<one:Section ${NS} name="${id}" ID="${id}">${Array.from({ length: n }, (_, i) => `<one:Page ID="${id}p${i}" name="x"/>`).join("")}</one:Section>`;
  let merged = false;
  const { call } = setup({
    get_hierarchy: (a) => (a.id === "{s1}" ? S("{s1}", 1) : S("{s2}", merged ? 3 : 2)),
    merge: () => { merged = true; return ""; },
  });
  const t = (await call({ action: "merge_sections", id: "{s1}", target_id: "{s2}", confirm: true })).content[0].text;
  assert.match(t, /Copied 1 page\(s\).*also keeps them in the source/);
});

test("recognized_text reads ink OneNote has no text for with Windows' recognizer in the asked language", async () => {
  const page = `<one:Page ${NS} ID="{p1}"><one:Outline><one:OEChildren><one:OE><one:InkParagraph><one:InkWord recognizedText=" "/></one:InkParagraph></one:OE></one:OEChildren></one:Outline></one:Page>`;
  const { calls, call } = setup({ get_page: () => page, recognize_ink: () => "Übung 3\r\n\r\nzwei" });
  assert.match((await call({ action: "recognized_text", id: "{p1}" })).content[0].text, /^Recognized ink text:\nÜbung 3\nzwei\n\nWindows reads words, not formulas/);
  const asked = () => new RegExp(calls.filter((c) => c[0] === "recognize_ink").at(-1)[1].language, "i");
  assert.match("Microsoft-Handschrifterkennung - Deutsch", asked());
  await call({ action: "recognized_text", id: "{p1}", language: "en-US" });
  assert.match("Microsoft English (US) Handwriting Recognizer", asked());
  assert.doesNotMatch("Microsoft-Handschrifterkennung - Deutsch", asked());

  const drawing = setup({ get_page: () => `<one:Page ${NS} ID="{p1}"><one:InkDrawing/></one:Page>` });
  assert.match((await drawing.call({ action: "recognized_text", id: "{p1}" })).content[0].text, /no readable handwriting/);
  const plain = setup();
  await plain.call({ action: "recognized_text", id: "{p1}" });
  assert.ok(!plain.calls.some((c) => c[0] === "recognize_ink"));
});

test("write_ink writes text as an InkParagraph with one InkWord per word", async () => {
  const { calls, call } = setup({ ink_isf: (a) => a.groups.map((_, i) => `ISF${i}`).join("\r\n") });
  const t = (await call({ action: "write_ink", id: "{p1}", text: "Größe über alles\nneue Zeile", x: 60, y: 120, color: "#1f3864" })).content[0].text;
  assert.match(t, /5 word\(s\) in 2 line\(s\)/);
  const isf = calls.find((c) => c[0] === "ink_isf")[1];
  assert.equal(isf.groups.length, 5);
  assert.ok(isf.groups.flat(2).every((p) => p.length === 3 && p.every(Number.isFinite)));
  const words = [0, 1, 2, 3, 4].map((i) => `<one:InkWord><one:Data>ISF${i}</one:Data></one:InkWord>`).join("");
  const xml = calls.find((c) => c[0] === "update_page")[1].xml;
  assert.ok(xml.endsWith(`<one:Outline><one:Position x="60" y="120"/><one:OEChildren><one:OE><one:InkParagraph>${words}</one:InkParagraph></one:OE></one:OEChildren></one:Outline></one:Page>`), xml);
  await assert.rejects(call({ action: "write_ink", id: "{p1}", text: "日本", x: 1, y: 1 }), /No handwriting glyph for: 日 本/);
});

test("handwriting wraps at the width, keeps the line spacing and is repeatable", async () => {
  const { handwrite } = await import("../../dist/ink/handwriting.js");
  const o = { style: "print", size: 20, width: 200, lineSpacing: 30 };
  const lines = handwrite("eins zwei drei vier fünf sechs sieben acht", o);
  assert.ok(lines.length > 1);
  assert.deepEqual(lines, handwrite("eins zwei drei vier fünf sechs sieben acht", o));
  const xs = lines.flat().flatMap((w) => w.strokes.flat()).map((p) => p[0]);
  assert.ok(Math.max(...xs) < 215 && Math.min(...xs) > -5);
  const bottom = (l) => Math.max(...l.flatMap((w) => w.strokes.flat()).map((p) => p[1]));
  const two = handwrite("nein\n\nnein", o);
  assert.equal(two.length, 2);
  assert.ok(Math.abs(bottom(two[1]) - bottom(two[0]) - 60) < 2);
  for (const style of ["casual", "print", "cursive"]) handwrite("ÄÖÜäöüß „Zitat“ – 50 % (x² + 3) = 7 € … é & @ #", { ...o, style });
});

test("handwriting lays out formulas: Greek letters, scripts, fractions, roots, matrices", async () => {
  const { handwrite } = await import("../../dist/ink/handwriting.js");
  const o = { style: "casual", size: 20, width: 600, lineSpacing: 30 };
  const box = (w) => {
    const y = w.strokes.flat().map((q) => q[1]);
    return { top: Math.min(...y), bottom: Math.max(...y), height: Math.max(...y) - Math.min(...y) };
  };
  const one = (t) => handwrite(t, o)[0][0];
  assert.ok(box(one("$\\frac{a}{b}$")).height > box(one("$a$")).height * 2);
  assert.ok(box(one("$x^2$")).height > box(one("$x$")).height);
  const formulas = [
    "\\sum_{k=0}^{n} \\binom{n}{k} a^k", "\\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}", "\\begin{pmatrix} 1 & 0 \\\\ 0 & 1 \\end{pmatrix}",
    "\\lim_{x \\to 0} f'(x)", "\\int_a^b \\vec{E}\\,dx", "\\sqrt[3]{x} \\in \\mathbb{R}", "\\forall \\varepsilon > 0\\ \\exists \\delta",
    "\\mathbf{x} \\notin \\mathcal{A} \\iff \\overline{z}",
  ];
  for (const style of ["casual", "print", "cursive"]) {
    for (const tex of formulas) {
      const p = handwrite(`$${tex}$`, { ...o, style })[0][0].strokes.flat();
      assert.ok(p.length && p.every((q) => q.every(Number.isFinite) && q[0] > -1 && q[1] > -1), `${style} ${tex}`);
    }
    handwrite("αβγδεζηθικλμνξοπρστυφχψω ΓΔΘΛΞΠΣΦΨΩ ϑ ϕ ∑ ∫ √ ∞ ≤ → ⇔ ±", { ...o, style });
  }
  // Text that touches a formula stays in its word, and a tall line pushes the next one down instead of touching it.
  assert.deepEqual(handwrite("falls $a \\neq 0$, dann", o)[0].map((w) => w.text), ["falls", "a \\neq 0,", "dann"]);
  const [first, second] = handwrite("$\\frac{\\frac{a}{b}}{\\frac{c}{d}}$\n$\\frac{\\frac{a}{b}}{\\frac{c}{d}}$", o);
  assert.ok(box(second[0]).top > box(first[0]).bottom);
  assert.throws(() => handwrite("$\\frac{a$", o), /Invalid LaTeX/);
  assert.equal(handwrite("$5 und $10", o)[0].length, 3);
});

test("Graph ids are translated to COM ids once; unknown ones are explained", async () => {
  const graph = "0-00112233445566778899aabbccddeeff!1-ABCD!s1234";
  const { call, calls } = setup({ com_id: (a) => (a.item === "ABCD!s1234" ? "{p1}" : "") });
  await call({ action: "open", id: graph });
  await call({ action: "open", id: graph });
  assert.deepEqual(calls, [
    ["com_id", { item: "ABCD!s1234", page: "{00112233-4455-6677-8899-AABBCCDDEEFF}{1}", nowait: false }], ["navigate", { id: "{p1}" }], ["navigate", { id: "{p1}" }],
  ]);
  await assert.rejects(call({ action: "open", id: "0-2B22!sffff" }), /no open page, section or notebook/);
});

test("insert_image places a base64 image at x/y; width alone keeps the aspect ratio", winOnly, async () => {
  const sharp = (await import("sharp")).default;
  const fs = await import("node:fs/promises");
  const f = path.join(TMP, `com-img-${process.pid}.png`);
  await fs.writeFile(f, await sharp({ create: { width: 200, height: 100, channels: 3, background: "#00f" } }).png().toBuffer());
  const { calls, call } = setup();
  const t = (await call({ action: "insert_image", id: "{p1}", source: f, x: 300, y: 120, width: 150 })).content[0].text;
  await fs.rm(f);
  assert.match(t, /x=300, y=120 pt \(150x75 pt\)/);
  const [op, args] = calls.find((c) => c[0] === "update_page");
  assert.equal(op, "update_page");
  assert.match(args.xml, /ID="\{p1\}"><one:Image format="png"><one:Position x="300" y="120"\/><one:Size width="150" height="75" isSetByUser="true"\/><one:Data>iVBOR/);
  await assert.rejects(call({ action: "insert_image", id: "{p1}", source: "rel.png", x: 1, y: 1 }), /absolute local image path/);
  await assert.rejects(call({ action: "insert_image", id: "{p1}", source: "\\\\host\\share\\a.png", x: 1, y: 1 }), /no network paths/);
});

test("draw_ink turns pt strokes into ISF via the bridge and places it at the stroke box", async () => {
  const { calls, call } = setup({ ink_isf: () => "SVNG" });
  const t = (await call({ action: "draw_ink", id: "{p1}", strokes: [[[100, 200], [160, 230]], [[130, 210], [130, 240]]], color: "#ff0000", pen_width: 2 })).content[0].text;
  assert.match(t, /2 stroke\(s\)/);
  const isf = calls.find((c) => c[0] === "ink_isf")[1];
  // One group; points are shifted to the box (pad = pen_width/2 = 1 pt) and converted from pt to DIP (x 4/3).
  assert.deepEqual(isf.groups[0][0], [[4 / 3, 4 / 3], [244 / 3, 124 / 3]]);
  assert.deepEqual([isf.colors, isf.merge], [["#ff0000"], true]);
  assert.equal(isf.width, 8 / 3);
  const xml = calls.find((c) => c[0] === "update_page")[1].xml;
  assert.match(xml, /ID="\{p1\}"><one:InkDrawing><one:Position x="99" y="199"\/><one:Size width="62" height="42"\/><one:Data>SVNG<\/one:Data><\/one:InkDrawing>/);
  await assert.rejects(call({ action: "draw_ink", id: "{p1}", strokes: [[[1, 1], [2, 2]]], color: "red" }), /color/);
  await assert.rejects(call({ action: "draw_ink", id: "{p1}", strokes: [[[1, -1], [2, 2]]] }), /negative/);
});

test("page_style sends only the parts given: color, ruled/grid lines, paper size", async () => {
  const { calls, call } = setup();
  const xmlOf = () => calls.filter((c) => c[0] === "update_page").at(-1)[1].xml;
  await call({ action: "page_style", id: "{p1}", page_color: "#fff8dc" });
  assert.match(xmlOf(), /ID="\{p1\}"><one:PageSettings color="#fff8dc"\/><\/one:Page>/);
  await call({ action: "page_style", id: "{p1}", page_color: "none", lines: "ruled" });
  assert.match(xmlOf(), /<one:PageSettings color="automatic"><one:RuleLines visible="true"><one:Horizontal color="#9DC3E6" spacing="21.6"\/><one:Margin color="#F4B183"\/><\/one:RuleLines><\/one:PageSettings>/);
  await call({ action: "page_style", id: "{p1}", lines: "grid", line_spacing: 14.2, line_color: "#cccccc" });
  assert.match(xmlOf(), /<one:RuleLines visible="true"><one:Horizontal color="#cccccc" spacing="14.2"\/><one:Vertical color="#cccccc" spacing="14.2"\/><\/one:RuleLines>/);
  await call({ action: "page_style", id: "{p1}", lines: "none", paper: "a4", landscape: true });
  assert.match(xmlOf(), /<one:PageSettings><one:PageSize><one:Orientation landscape="true"\/><one:Dimensions width="841.9" height="595.3"\/><one:Margins top="36" bottom="36" left="36" right="36"\/><\/one:PageSize><one:RuleLines visible="false"\/><\/one:PageSettings>/);
  await call({ action: "page_style", id: "{p1}", paper: "custom", width: 400, height: 300 });
  assert.match(xmlOf(), /<one:Dimensions width="400" height="300"\/>/);
  await call({ action: "page_style", id: "{p1}", paper: "auto" });
  assert.match(xmlOf(), /<one:PageSettings><one:PageSize><one:Automatic\/><\/one:PageSize><\/one:PageSettings>/);
  await assert.rejects(call({ action: "page_style", id: "{p1}" }), /page_color, lines or paper/);
  await assert.rejects(call({ action: "page_style", id: "{p1}", paper: "custom", width: 400 }), /width and height/);
  await assert.rejects(call({ action: "page_style", id: "{p1}", page_color: "red" }), /#rrggbb/);
});

const OL_PAGE = `<one:Page ${NS} ID="{p1}"><one:Title><one:OE><one:T><![CDATA[Title]]></one:T></one:OE></one:Title>
<one:Outline author="A" objectID="{o1}{1}{B0}"><one:Position x="36.0" y="90.0" z="3"/><one:Size width="72.0" height="13.4"/><one:OEChildren><one:OE objectID="{o1}{2}{B0}"><one:T><![CDATA[<span lang=de>Hello </span><span style='font-weight:bold'>world</span> &amp; more]]></one:T></one:OE></one:OEChildren></one:Outline>
<one:Outline objectID="{o2}{1}{B0}"><one:Position x="300.0" y="200.5" z="4"/><one:Size width="150.0" height="20.0" isSetByUser="true"/><one:OEChildren><one:OE><one:T><![CDATA[second]]></one:T></one:OE><one:OE><one:MediaFile pathCache="c" preferredName="a &amp; b.mp3"><one:MediaReference/></one:MediaFile></one:OE></one:OEChildren></one:Outline>
<one:Image format="png" objectID="{i1}"><one:Position x="10.0" y="20.0" z="1"/><one:Size width="100.0" height="50.0"/><one:CallbackID callbackID="{i1}"/></one:Image>
<one:InkDrawing objectID="{d1}"><one:Position x="5.0" y="6.0" z="2"/><one:Size width="30.0" height="40.0"/><one:CallbackID callbackID="{d1}"/></one:InkDrawing></one:Page>`;

test("add_text puts a text block at x/y; objects lists all blocks; move_object resends the whole element; delete_object needs confirm", async () => {
  const { calls, call } = setup({ get_page: () => OL_PAGE });
  await call({ action: "add_text", id: "{p1}", text: "a < b & c\nline ]]> two", x: 400, y: 120, width: 200 });
  const add = calls.filter((c) => c[0] === "update_page").at(-1)[1].xml;
  assert.match(add, /ID="\{p1\}"><one:Outline><one:Position x="400" y="120"\/><one:Size width="200" height="15" isSetByUser="true"\/><one:OEChildren><one:OE><one:T><!\[CDATA\[a &lt; b &amp; c\]\]><\/one:T><\/one:OE><one:OE><one:T><!\[CDATA\[line \]\]&gt; two\]\]><\/one:T><\/one:OE><\/one:OEChildren><\/one:Outline><\/one:Page>/);

  const list = (await call({ action: "objects", id: "{p1}" })).content[0].text;
  assert.match(list, /\[text\] \{o1\}\{1\}\{B0\}  x=36 y=90 width=72 height=13.4  "Hello world & more"/);
  assert.match(list, /\{o2\}\{1\}\{B0\}  x=300 y=200.5 width=150 height=20  "second \[file a & b.mp3\]"/);

  assert.match(list, /\[image\] \{i1\}  x=10 y=20 width=100 height=50$/m);
  assert.match(list, /\[ink\] \{d1\}  x=5 y=6 width=30 height=40$/m);
  await call({ action: "move_object", id: "{p1}", target_id: "{o1}{1}{B0}", x: 50, y: 500, width: 300 });
  const mv = calls.filter((c) => c[0] === "update_page").at(-1)[1].xml;
  assert.match(mv, /ID="\{p1\}"><one:Outline author="A" objectID="\{o1\}\{1\}\{B0\}"><one:Position x="50" y="500"\/><one:Size width="300" height="13.4" isSetByUser="true"\/><one:OEChildren><one:OE objectID="\{o1\}\{2\}\{B0\}">/);
  assert.ok(!mv.includes("{o2}"));
  await call({ action: "move_object", id: "{p1}", target_id: "{i1}", width: 50 });
  assert.match(calls.at(-1)[1].xml, /<one:Image format="png" objectID="\{i1\}"><one:Position x="10" y="20"\/><one:Size width="50" height="25" isSetByUser="true"\/>/);
  await call({ action: "move_object", id: "{p1}", target_id: "{d1}", x: 7, height: 20 });
  assert.match(calls.at(-1)[1].xml, /<one:InkDrawing objectID="\{d1\}"><one:Position x="7" y="6"\/><one:Size width="15" height="20"\/>/);
  await assert.rejects(call({ action: "move_object", id: "{p1}", target_id: "{o1}{1}{B0}", height: 5 }), /no free height/);
  await assert.rejects(call({ action: "move_object", id: "{p1}", target_id: "{nope}", x: 1, y: 1 }), /No object \{nope\}/);
  await assert.rejects(call({ action: "move_object", id: "{p1}", target_id: "{d1}" }), /Give x, y/);
  await assert.rejects(call({ action: "delete_object", id: "{p1}", target_id: "{i1}" }), /confirm=true/);
  await call({ action: "delete_object", id: "{p1}", target_id: "{i1}", confirm: true });
  assert.deepEqual(calls.at(-1), ["delete_object", { id: "{p1}", object: "{i1}" }]);
});

test("add_text with tag, highlight, font size and color; an existing TagDef of the same name is reused", async () => {
  const page = `<one:Page ${NS} ID="{p1}"><one:TagDef index="0" type="0" symbol="3" fontColor="automatic" highlightColor="none" name="To Do"/>
<one:TagDef index="4" type="99" symbol="51" fontColor="automatic" highlightColor="none" name="Prüfen"/></one:Page>`;
  const { calls, call } = setup({ get_page: () => page });
  const last = () => calls.filter((c) => c[0] === "update_page").at(-1)[1].xml;
  await call({ action: "add_text", id: "{p1}", text: "a\nb", x: 10, y: 20, tag: "To Do", highlight: "#ffff00", font_size: 14, color: "#c00000" });
  assert.match(last(), /ID="\{p1\}"><one:TagDef index="0" type="0" symbol="3" fontColor="automatic" highlightColor="none" name="To Do"\/><one:Outline>/);
  assert.match(last(), /<one:OE><one:Tag index="0" completed="false"\/><one:T><!\[CDATA\[<span style="font-size:14pt;background:#ffff00;color:#c00000">a<\/span>\]\]><\/one:T><\/one:OE><one:OE><one:Tag index="0" completed="false"\/>/);
  await call({ action: "add_text", id: "{p1}", text: "c", x: 10, y: 20, tag: "Mein & Tag", tag_symbol: 51 });
  assert.match(last(), /ID="\{p1\}"><one:TagDef index="5" type="99" symbol="51" fontColor="automatic" highlightColor="none" name="Mein &amp; Tag"\/><one:Outline>.*<one:Tag index="5" completed="false"\/><one:T><!\[CDATA\[c\]\]>/);
  await call({ action: "add_text", id: "{p1}", text: "d", x: 10, y: 20, tag: "Important" });
  assert.match(last(), /<one:TagDef index="5" type="1" symbol="13" fontColor="automatic" highlightColor="none" name="Important"\/>/);
  await assert.rejects(call({ action: "add_text", id: "{p1}", text: "e", x: 1, y: 1, highlight: "yellow" }), /#rrggbb/);
});

test("insert_media embeds a local audio/video file as a MediaFile at x/y; other types and network paths are refused", winOnly, async () => {
  const fs = await import("node:fs/promises");
  const f = path.join(TMP, `com-media-${process.pid} & x.mp3`);
  await fs.writeFile(f, "ID3");
  const { calls, call } = setup();
  const t = (await call({ action: "insert_media", id: "{p1}", source: f, x: 40, y: 600 })).content[0].text;
  await fs.rm(f);
  assert.match(t, /x=40, y=600/);
  const xml = calls.find((c) => c[0] === "update_page")[1].xml;
  const name = path.basename(f).replace("&", "&amp;");
  assert.ok(xml.includes(`ID="{p1}"><one:Outline><one:Position x="40" y="600"/><one:OEChildren><one:OE><one:MediaFile pathSource="${f.replace("&", "&amp;")}" preferredName="${name}"/></one:OE></one:OEChildren></one:Outline></one:Page>`), xml);
  await assert.rejects(call({ action: "insert_media", id: "{p1}", source: "C:\\x\\notes.txt", x: 1, y: 1 }), /audio or video/);
  await assert.rejects(call({ action: "insert_media", id: "{p1}", source: "\\\\host\\share\\a.mp3", x: 1, y: 1 }), /no network paths/);
  await assert.rejects(call({ action: "insert_media", id: "{p1}", source: "C:\\does\\not\\exist.mp3", x: 1, y: 1 }), /outside the folders/);
  await assert.rejects(call({ action: "insert_media", id: "{p1}", source: path.join(TMP, "no-such-file.mp3"), x: 1, y: 1 }), /not found/);
});

test("insert_pdf embeds the PDF and one printout image per page rendered by the bridge", winOnly, async () => {
  const fs = await import("node:fs/promises");
  const f = path.join(TMP, `com-pdf-${process.pid}.pdf`);
  await fs.writeFile(f, "%PDF-1.4");
  const { calls, call } = setup({ pdf_pages: () => "595.4 842 QUFB\n842 595.4 QkJC" });
  const t = (await call({ action: "insert_pdf", id: "{p1}", source: f, x: 40, y: 300 })).content[0].text;
  await fs.rm(f);
  assert.match(t, /2 page\(s\)/);
  assert.deepEqual(calls.find((c) => c[0] === "pdf_pages")[1], { file: f, max: 30 });
  const xml = calls.find((c) => c[0] === "update_page")[1].xml;
  assert.ok(xml.includes(`<one:Outline><one:Position x="40" y="300"/><one:OEChildren><one:OE><one:InsertedFile pathSource="${f}" preferredName="${path.basename(f)}"/></one:OE>` +
    `<one:OE><one:Image format="png" isPrintOut="true"><one:Size width="595.4" height="842" isSetByUser="true"/><one:Data>QUFB</one:Data></one:Image></one:OE>` +
    `<one:OE><one:Image format="png" isPrintOut="true"><one:Size width="842" height="595.4" isSetByUser="true"/><one:Data>QkJC</one:Data></one:Image></one:OE></one:OEChildren></one:Outline>`), xml);
  await assert.rejects(call({ action: "insert_pdf", id: "{p1}", source: "C:\\x\\a.docx", x: 1, y: 1 }), /PDF/);
  await assert.rejects(call({ action: "insert_pdf", id: "{p1}", source: "\\\\h\\s\\a.pdf", x: 1, y: 1 }), /no network paths/);
});

test("H7: create section / section group / notebook, set_color, notebook rename via nickname, close_notebook", async () => {
  const kinds = { "{nb}": "Notebook", "{sg}": "SectionGroup", "{s1}": "Section" };
  const { calls, call } = setup({
    get_hierarchy: (a) => `<one:${kinds[a.id] ?? "Section"} ${NS} ID="${a.id}" name="X"/>`,
    create_page: () => "{page}",
    open_hierarchy: (a) => (a.type === 1 ? "{newnb}" : "{new}"),
  });
  const opens = () => calls.filter((c) => c[0] === "open_hierarchy").map((c) => c[1]);
  assert.match((await call({ action: "create", kind: "section", id: "{sg}", name: "Kapitel 1" })).content[0].text, /id=\{new\}/);
  await call({ action: "create", kind: "section_group", id: "{nb}", name: "Gruppe" });
  await call({ action: "create", kind: "notebook", path: "C:\\Notes\\Neu", name: "ignored" });
  assert.deepEqual(opens(), [
    { path: "Kapitel 1.one", parent: "{sg}", type: 3 },
    { path: "Gruppe", parent: "{nb}", type: 2 },
    { path: "C:\\Notes\\Neu", parent: "", type: 1 },
  ]);
  await assert.rejects(call({ action: "create", kind: "notebook", path: "\\\\srv\\x" }), /local folder/);
  await assert.rejects(call({ action: "create", kind: "section", name: "a" }), /id is required/);
  await assert.rejects(call({ action: "create", kind: "section", id: "{s1}", name: "a" }), /notebook or section group/);
  await assert.rejects(call({ action: "create", kind: "page", id: "{nb}", name: "a" }), /into a section/);
  assert.match((await call({ action: "create", kind: "page", id: "{s1}", name: "Blatt & 1" })).content[0].text, /id=\{page\}/);
  assert.match(calls.at(-1)[1].xml, /ID="\{page\}"><one:Title><one:OE><one:T><!\[CDATA\[Blatt &amp; 1\]\]>/);
  for (const bad of ["\\\\srv\\share\\x", "C:\\x\\y", "../a", "..", "a/b"]) {
    await assert.rejects(call({ action: "create", kind: "section", id: "{nb}", name: bad }), /plain name/);
  }
  assert.equal(opens().length, 3);

  await call({ action: "set_color", id: "{s1}", color: "#ff8080" });
  assert.match(calls.filter((c) => c[0] === "update_hierarchy").at(-1)[1].xml, /<one:Section .*ID="\{s1\}" color="#ff8080"\/>/);
  await assert.rejects(call({ action: "set_color", id: "{sg}", color: "#ff8080" }), /sections and notebooks/);

  await call({ action: "rename", id: "{nb}", name: "Neu & gut" });
  assert.match(calls.filter((c) => c[0] === "update_hierarchy").at(-1)[1].xml, /<one:Notebook .*ID="\{nb\}" nickname="Neu &amp; gut"\/>/);

  assert.match((await call({ action: "close_notebook", id: "{nb}" })).content[0].text, /files stay/);
  assert.deepEqual(calls.find((c) => c[0] === "close_notebook")[1], { id: "{nb}" });
  await assert.rejects(call({ action: "close_notebook", id: "{s1}" }), /not a notebook/);
  await assert.rejects(call({ action: "delete", id: "{nb}", confirm: true }), /close_notebook/);
});

test("list shows a notebook's nickname", async () => {
  const { call } = setup({ get_hierarchy: () => `<one:Notebooks ${NS}><one:Notebook name="Folder" nickname="Shown" ID="{nb}"/></one:Notebooks>` });
  assert.match((await call({ action: "list" })).content[0].text, /\[Notebook\] Shown {2}id=\{nb\}/);
});

test("add_text writes $...$ LaTeX as native math (MathML in OneNote's own [if mathML] form); dollars in prices stay text", async () => {
  const { calls, call } = setup();
  await call({ action: "add_text", id: "{p1}", text: "Root: $x = \\frac{-b \\pm \\sqrt{b^2-4ac}}{2a}$ end\ncosts $5 and $10", x: 1, y: 1, font_size: 12 });
  const xml = calls.find((c) => c[0] === "update_page")[1].xml;
  assert.match(xml, /<one:T><!\[CDATA\[<span style="font-size:12pt">Root: <\/span><!--\[if mathML\]><math xmlns="http:\/\/www.w3.org\/1998\/Math\/MathML"><mi>x<\/mi>.*<mfrac>.*<msqrt>.*<\/math><!\[endif\]--><span style="font-size:12pt"> end<\/span>\]\]>/);
  assert.ok(!/class=|style="[^"]*display/.test(xml.split("<!--[if mathML]>")[1]));
  assert.match(xml, /CDATA\[<span style="font-size:12pt">costs \$5 and \$10<\/span>\]\]>/);
  await assert.rejects(call({ action: "add_text", id: "{p1}", text: "bad $\\frac{1}$", x: 1, y: 1 }), /Invalid LaTeX/);
});

test("link returns the app link of a page or paragraph, and the web link of a page", async () => {
  const { calls, call } = setup({ link: (a) => `onenote:x#${a.object}`, web_link: () => "https://onedrive.live.com/x" });
  assert.equal((await call({ action: "link", id: "{p1}" })).content[0].text, "OneNote app: onenote:x#\nWeb: https://onedrive.live.com/x");
  assert.equal((await call({ action: "link", id: "{p1}", target_id: "{o1}" })).content[0].text, "OneNote app: onenote:x#{o1}");
  assert.equal(calls.filter(([op]) => op === "web_link").length, 1);
});

test("paragraphs lists text with its last editor, taken from the outline where the paragraph names none", async () => {
  const oe = (id, attrs, t, inner = "") => `<one:OE objectID="${id}" lastModifiedTime="2026-12-17T21:31:45.000Z"${attrs}><one:T><![CDATA[${t}]]></one:T>${inner}</one:OE>`;
  const page = `<one:Page ${NS} ID="{p1}"><one:Outline author="Ann" lastModifiedBy="Ann"><one:OEChildren>${oe("{a}", "", "<b>one</b> &amp; two", `<one:OEChildren>${oe("{b}", ' lastModifiedBy="Ben"', "child")}</one:OEChildren>`)}${oe("{c}", "", "")}</one:OEChildren></one:Outline></one:Page>`;
  const t = (await setup({ get_page: () => page }).call({ action: "paragraphs", id: "{p1}" })).content[0].text;
  assert.equal(t, '{a}  2026-12-17T21:31  Ann  "one & two"\n{b}  2026-12-17T21:31  Ben  "child"');
});

test("list marks unread pages", async () => {
  const { call } = setup({ get_hierarchy: () => TREE.replace('ID="{p2}"', 'ID="{p2}" isUnread="true"') });
  assert.match((await call({ action: "list" })).content[0].text, /\] B \(unread\) {2}id=\{p2\}/);
});

test("backups are listed newest first and filtered; open_file opens a copy and leaves the original alone", async () => {
  const dir = await fs.mkdtemp(path.join(TMP, "onenote-backups-"));
  try {
    const old = path.join(dir, "NB", "Alt (Am 1-1-2026).one");
    await fs.mkdir(path.join(dir, "NB"));
    await fs.writeFile(old, "old");
    await fs.utimes(old, new Date("2026-01-01"), new Date("2026-01-01"));
    await fs.writeFile(path.join(dir, "NB", "Neu.one"), "new");
    await fs.writeFile(path.join(dir, "NB", "x.txt"), "");
    const opened = [];
    const run = async (op, a) => {
      if (op === "backup_folder") return dir;
      if (op === "open_hierarchy") return opened.push(a.path), "{copy}";
      return `<one:Notebook ${NS} ID="{copy}" name="c"><one:Section name="Alt" ID="{s}"><one:Page ID="{p}" name="A"/></one:Section></one:Notebook>`;
    };
    const all = await listBackups(run);
    assert.deepEqual(all.files.map((f) => path.basename(f.file)), ["Neu.one", "Alt (Am 1-1-2026).one"]);
    assert.equal((await listBackups(run, "alt")).files.length, 1);

    const into = path.join(dir, "opened");
    const r = await openCopy(run, old, into, 1);
    assert.equal(r.loaded, true);
    assert.equal(opened[0], path.join(into, "Alt (Am 1-1-2026)"));
    assert.equal(await fs.readFile(path.join(opened[0], "Alt (Am 1-1-2026).one"), "utf8"), "old");
    await openCopy(run, old, into, 1);
    assert.equal(opened[1], `${opened[0]} 2`);
    await assert.rejects(openCopy(run, path.join(dir, "NB", "x.txt"), into, 1), /must be a \.one file/);
    await assert.rejects(openCopy(run, path.join(dir, "gone.one"), into, 1), /Not found/);
  } finally {
    await fs.rm(dir, { recursive: true, force: true });
  }
  await assert.rejects(setup().call({ action: "open_file", path: "\\\\server\\x.one" }), /absolute local path/);
});
