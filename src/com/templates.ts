// Page templates and full page copies in desktop OneNote. Templates are pages in ordinary .one files: the user's own in
// %APPDATA%\Microsoft\Templates, the ones shipped with Office in its Stationery folder. The attribute stationeryName is
// the name OneNote shows in its template pane, so templates saved here appear there and the other way round.
import fs from "node:fs/promises";
import path from "node:path";
import * as cheerio from "../vendor/cheerio.js";
import type { ComRunner } from "./bridge.js";

const PAGES = 4;
const SECTION = 3;
/** GetPageContent with images, ink and files' data. */
const WITH_DATA = 1;
const escAttr = (s: string) => s.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");
const escText = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/\r?\n/g, "<br>");

export interface Template { name: string; group: string; id: string; own: boolean }
export interface TemplateFolders { own: string; office?: string }

export async function templateFolders(env: NodeJS.ProcessEnv = process.env): Promise<TemplateFolders> {
  const own = path.join(env.APPDATA ?? "", "Microsoft", "Templates");
  for (const root of [env.ProgramFiles, env["ProgramFiles(x86)"]]) {
    if (!root) continue;
    const base = path.join(root, "Microsoft Office", "root", "Templates");
    // One folder per language (1033 = English, 1031 = German, ...).
    const langs = (await fs.readdir(base).catch(() => [] as string[])).sort((a, b) => Number(b === "1033") - Number(a === "1033"));
    for (const l of langs) {
      const office = path.join(base, l, "ONENOTE", "16", "Stationery");
      if (await fs.stat(office).then((s) => s.isDirectory(), () => false)) return { own, office };
    }
  }
  return { own };
}

/** Opens a folder of .one files as a notebook, waits for its pages, and closes it again unless it was open before. */
async function withFolder<T>(run: ComRunner, folder: string, own: boolean, use: (list: Template[], notebook: string) => Promise<T>, waitMs = 700): Promise<T> {
  const same = (a: string, b: string) => path.normalize(`${a}/`).toLowerCase() === path.normalize(`${b}/`).toLowerCase();
  const before = cheerio.load(await run("get_hierarchy", { id: "", scope: 2 }), { xmlMode: true });
  const wasOpen = before("one\\:Notebook").toArray().some((n) => same(n.attribs.path ?? "", folder));
  const notebook = await run("open_hierarchy", { path: folder, parent: "", type: 0 });
  try {
    let list: Template[] = [];
    let ready = false;
    for (let i = 0; i < 25 && !ready; i++) {
      if (i) await new Promise((r) => setTimeout(r, waitMs));
      const $ = cheerio.load(await run("get_hierarchy", { id: notebook, scope: PAGES }), { xmlMode: true });
      const sections = $("one\\:Section").toArray().filter((s) => s.attribs.isInRecycleBin !== "true");
      const seen = list.length;
      list = sections.flatMap((s) =>
        $(s).children("one\\:Page").toArray().map((p) => ({ name: p.attribs.stationeryName || p.attribs.name, group: s.attribs.name, id: p.attribs.ID, own })));
      // OneNote reads the files in the background: sections and pages arrive bit by bit (seen on a real page: one of two templates),
      // so the list counts only when nothing is announced as missing and it no longer grows.
      const files = (await fs.readdir(folder)).filter((f) => /\.one$/i.test(f)).length;
      ready = sections.length >= files && list.length > 0 && list.length === seen && sections.every((s) => s.attribs.areAllPagesAvailable !== "false");
    }
    if (!ready) throw new Error("OneNote is still loading its templates. Try again in a moment.");
    return await use(list, notebook);
  } finally {
    if (!wasOpen) await run("close_notebook", { id: notebook });
  }
}

export async function listTemplates(run: ComRunner, dirs: TemplateFolders, waitMs?: number): Promise<Template[]> {
  const out: Template[] = [];
  if (await hasTemplates(dirs.own)) out.push(...(await withFolder(run, dirs.own, true, async (l) => l, waitMs)));
  if (dirs.office) out.push(...(await withFolder(run, dirs.office, false, async (l) => l, waitMs)));
  return out;
}

const hasTemplates = (dir: string) => fs.readdir(dir).then((f) => f.some((n) => /\.one$/i.test(n)), () => false);
const named = (list: Template[], name: string) => list.filter((t) => t.name.toLowerCase() === name.trim().toLowerCase());

export interface CloneOptions {
  title?: string;
  /** Name in the template pane; left out: the copy is an ordinary page. */
  template?: string;
  /** Texts for {{key}} placeholders. */
  values?: Record<string, string>;
}

/** Page XML of one page made fit to be written into the new page `id`. */
export function clonePageXml(xml: string, id: string, o: CloneOptions = {}): string {
  let out = xml
    .replace(/\sobjectID="[^"]*"/g, "")
    // Files are read again from OneNote's cache: the place they came from may be gone.
    .replace(/<one:(?:InsertedFile|MediaFile)\b[^>]*>/g, (tag) => {
      const cache = /\spathCache="([^"]*)"/.exec(tag)?.[1];
      return cache ? tag.replace(/\spath(?:Cache|Source)="[^"]*"/g, "").replace(/^<one:\w+/, (m) => `${m} pathSource="${cache}"`) : tag;
    })
    .replace(/<one:Page\b[^>]*>/, (tag) => {
      const bare = tag.replace(/\s(?:ID|name|dateTime|lastModifiedTime|pageLevel|stationeryName|isCurrentlyViewed|isUnread)="[^"]*"/g, "");
      return bare.replace(/^<one:Page/, () => `<one:Page ID="${escAttr(id)}"${o.template ? ` stationeryName="${escAttr(o.template)}"` : ""}`);
    });
  if (o.title !== undefined) {
    const text = escText(o.title);
    const titled = /(<one:Title\b[\s\S]*?<one:T\b[^>]*><!\[CDATA\[)([\s\S]*?)(\]\]>)/;
    // Keep the look of the template's title when it is one styled run.
    if (titled.test(out)) out = out.replace(titled, (_, a, old, b) => a + (/^<span\b[^>]*>[^<]*<\/span>$/.test(old) ? old.replace(/>[^<]*</, () => `>${text}<`) : text) + b);
    else out = out.replace(/<one:PageSettings\b[^>]*?(?:\/>|>[\s\S]*?<\/one:PageSettings>)/, (m) => `${m}<one:Title><one:OE><one:T><![CDATA[${text}]]></one:T></one:OE></one:Title>`);
  }
  if (o.values) {
    const values = new Map(Object.entries(o.values).map(([k, v]) => [k.trim().toLowerCase(), v]));
    out = out.replace(/<!\[CDATA\[[\s\S]*?\]\]>/g, (cdata) =>
      cdata.replace(/\{\{\s*([^{}<>]+?)\s*\}\}/g, (whole, key) => (values.has(key.toLowerCase()) ? escText(values.get(key.toLowerCase())!) : whole)));
  }
  return out;
}

/** Placeholders that are still in the text of a page. */
export const placeholders = (xml: string): string[] =>
  [...new Set([...xml.matchAll(/<!\[CDATA\[[\s\S]*?\]\]>/g)].flatMap(([c]) => [...c.matchAll(/\{\{\s*([^{}<>]+?)\s*\}\}/g)].map((m) => m[1])))];

/** Writes page XML into a new page at the end of a section; a page that OneNote refuses to fill does not stay behind. */
async function writeNewPage(run: ComRunner, section: string, xml: string, o: CloneOptions): Promise<{ id: string; open: string[] }> {
  const id = await run("create_page", { section });
  const filled = clonePageXml(xml, id, o);
  try {
    await run("update_page", { xml: filled });
  } catch (e) {
    await run("delete", { id, permanent: true }).catch(() => {});
    throw e;
  }
  return { id, open: placeholders(filled) };
}

const source = (run: ComRunner, id: string) => run("get_page", { id, info: WITH_DATA }, 120_000);

/** A full copy of a page (layout, ink, images, files) in another section. */
export const copyPage = async (run: ComRunner, page: string, section: string, title?: string) =>
  (await writeNewPage(run, section, await source(run, page), { title })).id;

export async function pageFromTemplate(run: ComRunner, dirs: TemplateFolders, name: string, section: string, title: string, values: Record<string, string>, waitMs?: number) {
  let xml: string | undefined;
  const read = async (list: Template[]) => {
    const hit = named(list, name)[0];
    if (hit) xml = await source(run, hit.id);
  };
  if (await hasTemplates(dirs.own)) await withFolder(run, dirs.own, true, read, waitMs);
  if (!xml && dirs.office) await withFolder(run, dirs.office, false, read, waitMs);
  if (!xml) throw new Error(`No template "${name}". See action=list.`);
  const now = new Date();
  const auto = { title, date: now.toLocaleDateString(), time: now.toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" }) };
  return writeNewPage(run, section, xml, { title, values: { ...auto, ...values } });
}

/** Saves a page as one of the user's own templates. */
export async function saveTemplate(run: ComRunner, dirs: TemplateFolders, name: string, page: string, replace: boolean, waitMs?: number): Promise<void> {
  const xml = await source(run, page);
  await fs.mkdir(dirs.own, { recursive: true });
  await withFolder(run, dirs.own, true, async (list, notebook) => {
    const old = named(list, name);
    if (old.length && !replace) throw new Error(`You already have a template "${old[0].name}". Pass replace=true to replace it.`);
    const file = (await fs.readdir(dirs.own)).find((f) => /\.one$/i.test(f)) ?? "My Templates.one";
    const section = await run("open_hierarchy", { path: file, parent: notebook, type: SECTION });
    await writeNewPage(run, section, xml, { template: name.trim() });
    // Only now that the new one is stored.
    for (const t of old) await run("delete", { id: t.id, permanent: true });
  }, waitMs);
}

export async function deleteTemplate(run: ComRunner, dirs: TemplateFolders, name: string, waitMs?: number): Promise<void> {
  const own = await hasTemplates(dirs.own);
  await (own ? withFolder(run, dirs.own, true, async (list) => {
    const hit = named(list, name);
    if (!hit.length) throw new Error(`You have no own template "${name}" (OneNote's built-in ones cannot be deleted).`);
    for (const t of hit) await run("delete", { id: t.id, permanent: true });
  }, waitMs) : Promise.reject(new Error("You have no own templates.")));
}
