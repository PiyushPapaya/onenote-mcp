// Page templates and page copies: fake ComRunner over a temp folder, no real OneNote.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { clonePageXml, deleteTemplate, listTemplates, pageFromTemplate, placeholders, saveTemplate } from "../../dist/com/templates.js";

const NS = 'xmlns:one="http://schemas.microsoft.com/office/onenote/2013/onenote"';
const PAGE =
  `<?xml version="1.0"?><one:Page ${NS} ID="{OLD}" name="Meeting" dateTime="2009-07-28T18:48:52.000Z" lastModifiedTime="x" pageLevel="2" stationeryName="Meeting" lang="en-US">` +
  `<one:PageSettings color="automatic"><one:RuleLines visible="false"/></one:PageSettings>` +
  `<one:Title><one:OE objectID="{T}"><one:T><![CDATA[<span style='font-weight:bold'>Meeting</span>]]></one:T></one:OE></one:Title>` +
  `<one:Outline objectID="{O}"><one:OEChildren><one:OE><one:T><![CDATA[With {{ Who }} on {{date}}, {{topic}}]]></one:T></one:OE>` +
  `<one:OE><one:InsertedFile pathCache="C:\\cache\\1.bin" pathSource="C:\\gone\\a.pdf" preferredName="a.pdf"/></one:OE></one:OEChildren></one:Outline></one:Page>`;

test("a cloned page has a new id, no old object ids or dates, its title in the old look and filled placeholders", () => {
  const out = clonePageXml(PAGE, "{NEW}", { title: "A & B $1", values: { who: "Ada <x>", date: "today" } });
  assert.match(out, /<one:Page ID="\{NEW\}" [^>]*lang="en-US">/);
  assert.doesNotMatch(out, /objectID|dateTime|lastModifiedTime|stationeryName|pageLevel|\{OLD\}/);
  assert.match(out, /<span style='font-weight:bold'>A &amp; B \$1<\/span>/);
  assert.match(out, /With Ada &lt;x&gt; on today, \{\{topic\}\}/);
  assert.match(out, /<one:InsertedFile pathSource="C:\\cache\\1\.bin" preferredName="a\.pdf"\/>/);
  assert.deepEqual(placeholders(out), ["topic"]);
  assert.match(clonePageXml(PAGE, "{NEW}", { template: 'My "one"' }), /stationeryName="My &quot;one&quot;"/);
});

test("a page without a title gets one after its settings", () => {
  const out = clonePageXml(PAGE.replace(/<one:Title>.*<\/one:Title>/, ""), "{NEW}", { title: "T" });
  assert.match(out, /<\/one:PageSettings><one:Title><one:OE><one:T><!\[CDATA\[T\]\]>/);
});

/** A OneNote with one notebook per opened folder; the pages of a section arrive one by one from the second look on. */
async function fake(t, { open = false } = {}) {
  const own = await fs.mkdtemp(path.join(os.tmpdir(), "onenote-tpl-"));
  t.after(() => fs.rm(own, { recursive: true, force: true }));
  await fs.writeFile(path.join(own, "My Templates.one"), "");
  const pages = [{ id: "p0", name: "Journal" }, { id: "p1", name: "Meeting" }];
  const calls = [];
  let looks = 0;
  const run = async (op, a) => {
    calls.push([op, a]);
    if (op === "get_hierarchy") {
      if (a.scope === 2) return `<one:Notebooks ${NS}>${open ? `<one:Notebook ID="nb" path="${own}\\"/>` : ""}</one:Notebooks>`;
      const list = looks++ ? pages.slice(0, looks - 1).map((p) => `<one:Page ID="${p.id}" name="x" stationeryName="${p.name}"/>`).join("") : "";
      return `<one:Notebook ${NS} ID="nb"><one:Section ID="s" name="My Templates"${looks < 3 ? ' areAllPagesAvailable="false"' : ""}>${list}</one:Section></one:Notebook>`;
    }
    if (op === "open_hierarchy") return a.parent ? "s" : "nb";
    if (op === "get_page") return PAGE;
    if (op === "create_page") return "new";
    if (op === "update_page" && run.fail) throw new Error("refused");
    return "";
  };
  return { run, calls, dirs: { own }, ops: () => calls.map(([op]) => op) };
}

test("templates are listed once their pages are loaded, and the folder is closed again", { skip: process.platform !== "win32" }, async (t) => {
  const f = await fake(t);
  assert.deepEqual((await listTemplates(f.run, f.dirs, 1)).map((x) => [x.name, x.group, x.id, x.own]), [["Journal", "My Templates", "p0", true], ["Meeting", "My Templates", "p1", true]]);
  assert.equal(f.ops().at(-1), "close_notebook");
  const g = await fake(t, { open: true });
  await listTemplates(g.run, g.dirs, 1);
  assert.ok(!g.ops().includes("close_notebook"), "a folder the user has open stays open");
});

test("create fills the template; an unknown name says so; a refused page is removed", async (t) => {
  const f = await fake(t);
  const r = await pageFromTemplate(f.run, f.dirs, "meeting", "sec", "Kick-off", { who: "Ada" }, 1);
  assert.deepEqual(r, { id: "new", open: ["topic"] });
  assert.match(f.calls.find(([op]) => op === "update_page")[1].xml, /Kick-off[\s\S]*With Ada on \d/);
  await assert.rejects(pageFromTemplate(f.run, f.dirs, "nope", "sec", "x", {}, 1), /No template "nope"/);
  f.run.fail = true;
  await assert.rejects(pageFromTemplate(f.run, f.dirs, "Meeting", "sec", "x", {}, 1), /refused/);
  assert.deepEqual(f.calls.at(-1), ["delete", { id: "new", permanent: true }]);
});

test("save keeps an existing template unless asked, and removes the old one only after the new one is stored", async (t) => {
  const f = await fake(t);
  await assert.rejects(saveTemplate(f.run, f.dirs, "Meeting", "page", false, 1), /already have/);
  assert.ok(!f.ops().includes("create_page"));
  await saveTemplate(f.run, f.dirs, "Meeting", "page", true, 1);
  const ops = f.ops();
  assert.ok(ops.lastIndexOf("update_page") < ops.lastIndexOf("delete"));
  assert.match(f.calls.find(([op]) => op === "update_page")[1].xml, /stationeryName="Meeting"/);
  assert.deepEqual(f.calls.findLast(([op]) => op === "delete")[1], { id: "p1", permanent: true });
  await assert.rejects(deleteTemplate(f.run, f.dirs, "Other", 1), /no own template/);
});
