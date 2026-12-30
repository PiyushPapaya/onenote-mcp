// Desktop hierarchy operations on top of a ComRunner. The calls (GetHierarchy / UpdateHierarchy / DeleteHierarchy /
// MergeSections) follow chrislin8848/onenote-com-mcp and Peteroooooooo/local-onenote-mcp (both MIT); code is new.
// COM ids are NOT Graph ids; toComId translates.
import * as cheerio from "../vendor/cheerio.js";
import type { ComRunner } from "./bridge.js";

const NS = "http://schemas.microsoft.com/office/onenote/2013/onenote";
export type Scope = "self" | "children" | "notebooks" | "sections" | "pages";
const SCOPE: Record<Scope, number> = { self: 0, children: 1, notebooks: 2, sections: 3, pages: 4 };
const KINDS = ["Notebook", "SectionGroup", "Section", "Page"];

export interface Node { kind: string; id: string; name: string; level: number; inRecycleBin: boolean; viewed: boolean; unread: boolean }

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");

/** Flat, depth-first list of notebooks, section groups, sections and pages with their COM ids. */
export function parseHierarchy(xml: string): Node[] {
  const $ = cheerio.load(xml, { xmlMode: true });
  const nodes: Node[] = [];
  const walk = (el: any, depth: number): void => {
    for (const c of el.children ?? []) {
      if (c.type !== "tag") continue;
      const kind = String(c.name).replace(/^one:/, "");
      if (!KINDS.includes(kind)) { walk(c, depth); continue; }
      const a = c.attribs ?? {};
      nodes.push({
        // A notebook shows its nickname (set by a rename); name is its folder name.
        kind, id: a.ID ?? "", name: a.nickname || a.name || "", level: depth,
        inRecycleBin: a.isRecycleBin === "true" || a.isInRecycleBin === "true",
        viewed: a.isCurrentlyViewed === "true",
        unread: a.isUnread === "true",
      });
      walk(c, depth + 1);
    }
  };
  walk($.root()[0], 0);
  return nodes;
}

const comIds = new Map<string, string>();

/** COM ids pass through; the Graph id of a page, section or notebook is looked up in the open notebooks. nowait: do not wait for a page that OneNote has yet to sync. */
export async function toComId(run: ComRunner, id: string, nowait = false): Promise<string> {
  const m = /^\d-(?:([0-9a-f]{8})([0-9a-f]{4})([0-9a-f]{4})([0-9a-f]{4})([0-9a-f]{12})!(\d+)-)?([^{}]+)$/i.exec(id.trim());
  if (!m) return id;
  const known = comIds.get(id);
  if (known) return known;
  const found = await run("com_id", { item: m[7], page: m[1] ? `{${m.slice(1, 6).join("-").toUpperCase()}}{${m[6]}}` : undefined, nowait });
  if (!found) throw new Error("Desktop OneNote has no open page, section or notebook with this Graph id (not opened or not synced yet). Use action=list to get COM ids.");
  comIds.set(id, found);
  return found;
}

export async function listHierarchy(run: ComRunner, id = "", scope: Scope = "pages"): Promise<Node[]> {
  return parseHierarchy(await run("get_hierarchy", { id, scope: SCOPE[scope] }));
}

const graphIds = new Map<string, string>();

const WEB_IDS = /wdpartid=\{([^}]+)\}\{(\d+)\}.*?&wdsectionfileid=([^&]+)&/i;

/** Graph ids of a page given by its COM id (none while OneNote has no web link for it, e.g. in a local notebook). */
export async function graphPageIds(run: ComRunner, comId: string): Promise<string[]> {
  const m = WEB_IDS.exec(await run("links", { ids: [comId] }));
  return m ? ["0", "1"].map((d) => `${d}-${m[1].replace(/-/g, "").toLowerCase()}!${m[2]}-${m[3]}`) : [];
}

/** Graph page id -> modified time (ISO) of every page in the open notebooks. The ids come from OneNote's web links. */
export async function desktopPageTimes(run: ComRunner): Promise<Map<string, string>> {
  const $ = cheerio.load(await run("get_hierarchy", { id: "", scope: SCOPE.pages }), { xmlMode: true });
  const pages = $("one\\:Page").toArray().map((e) => e.attribs).filter((a) => a.isInRecycleBin !== "true");
  const ids = pages.map((a) => a.ID).filter((id) => !graphIds.has(id));
  if (ids.length) {
    // One line per id, in order.
    (await run("links", { ids })).split("\n").forEach((link, i) => {
      const m = WEB_IDS.exec(link);
      graphIds.set(ids[i], m ? `${m[1].replace(/-/g, "").toLowerCase()}!${m[2]}-${m[3]}` : "");
    });
  }
  // Graph ids carry a digit in front (0- personal, 1- work accounts); callers compare without it.
  return new Map(pages.filter((a) => graphIds.get(a.ID)).map((a) => [graphIds.get(a.ID)!, new Date(a.lastModifiedTime).toISOString()]));
}

/** unread: the page has ink that OneNote holds no text for. Recognized ink text (all InkWord@recognizedText of a page, grouped per parent block) and image OCR text. */
export function extractRecognized(xml: string): { ink: string[]; ocr: string[]; drawings: number; unread: boolean } {
  const $ = cheerio.load(xml, { xmlMode: true });
  const groups = new Map<unknown, string[]>();
  const ocr: string[] = [];
  let drawings = 0;
  let words = 0;
  $("*").each((_, el: any) => {
    if (el.name === "one:InkDrawing") drawings++;
    if (el.name === "one:InkWord" && !el.attribs?.recognizedText?.trim()) words++;
    if (el.name === "one:InkWord" && el.attribs?.recognizedText?.trim()) {
      const g = groups.get(el.parent) ?? [];
      g.push(el.attribs.recognizedText);
      groups.set(el.parent, g);
    } else if (el.name === "one:OCRText") {
      const t = $(el).text().trim();
      if (t) ocr.push(t);
    }
  });
  return { ink: [...groups.values()].map((w) => w.join(" ")), ocr, drawings, unread: drawings + words > 0 };
}

async function selfNode(run: ComRunner, id: string): Promise<Node> {
  const n = (await listHierarchy(run, id, "self"))[0];
  if (!n) throw new Error(`No OneNote object with id ${id}. Use action=list to get COM ids.`);
  return n;
}

export async function renameNode(run: ComRunner, id: string, name: string): Promise<Node> {
  const n = await selfNode(run, id);
  if (n.kind === "Page") throw new Error("Pages are renamed by changing their title (onenote_update_page).");
  // A notebook's shown name is its nickname; OneNote ignores a new name attribute there.
  const attr = n.kind === "Notebook" ? "nickname" : "name";
  await run("update_hierarchy", { xml: `<one:${n.kind} xmlns:one="${NS}" ID="${esc(id)}" ${attr}="${esc(name)}"/>` });
  return { ...n, name };
}

export async function deleteNode(run: ComRunner, id: string, permanent: boolean): Promise<Node> {
  const n = await selfNode(run, id);
  if (n.kind === "Notebook") {
    throw new Error("OneNote cannot delete notebooks over COM (nor can Graph). Use action=close_notebook, then delete its folder or OneDrive files yourself.");
  }
  await run("delete", { id, permanent });
  return n;
}

export async function reorderPages(run: ComRunner, sectionId: string, pageIds: string[]): Promise<void> {
  const cur = (await listHierarchy(run, sectionId, "pages")).filter((n) => n.kind === "Page").map((n) => n.id);
  if (cur.length !== pageIds.length || cur.some((i) => !pageIds.includes(i))) {
    throw new Error("page_ids must list every page of the section exactly once (see action=list).");
  }
  const pages = pageIds.map((p) => `<one:Page ID="${esc(p)}"/>`).join("");
  await run("update_hierarchy", { xml: `<one:Section xmlns:one="${NS}" ID="${esc(sectionId)}">${pages}</one:Section>` });
}

/** The section XML (scope pages) that holds a page. Page ids usually start with their section's id. */
async function sectionXmlOf(run: ComRunner, pageId: string): Promise<string> {
  const has = (xml: string) => xml.includes(`ID="${esc(pageId)}"`);
  const guess = /^(\{[^}]+\}\{\d+\})/.exec(pageId)?.[1];
  if (guess) {
    const xml = await run("get_hierarchy", { id: `${guess}{B0}`, scope: SCOPE.pages }).catch(() => "");
    if (/^\s*(<\?xml[^>]*>\s*)?<one:Section[\s>]/.test(xml) && has(xml)) return xml;
  }
  const all = await listHierarchy(run, "", "pages");
  const at = all.findIndex((n) => n.kind === "Page" && n.id === pageId);
  const section = all.slice(0, Math.max(0, at)).reverse().find((n) => n.kind === "Section");
  if (at < 0 || !section) throw new Error(`No page with id ${pageId}. Use action=list to get COM ids.`);
  return run("get_hierarchy", { id: section.id, scope: SCOPE.pages });
}

/** Indents a page (1 = top level). OneNote only applies pageLevel through the section's hierarchy XML. */
export async function setPageLevel(run: ComRunner, pageId: string, level: number): Promise<void> {
  const xml = await sectionXmlOf(run, pageId);
  let found = false;
  const out = xml.replace(/<one:Page\b[^>]*>/g, (tag) => {
    if (!tag.includes(`ID="${esc(pageId)}"`)) return tag;
    found = true;
    return /\bpageLevel="\d+"/.test(tag) ? tag.replace(/\bpageLevel="\d+"/, `pageLevel="${level}"`) : tag.replace(/^<one:Page\b/, `<one:Page pageLevel="${level}"`);
  });
  if (!found) throw new Error(`No page with id ${pageId}. Use action=list to get COM ids.`);
  await run("update_hierarchy", { xml: out });
}

/** MergeSections copies the pages into `dest`; tests showed that they also stay in `source` (`left`). */
export async function mergeSections(run: ComRunner, source: string, dest: string): Promise<{ moved: number; left: number }> {
  if (source === dest) throw new Error("Source and destination are the same section.");
  const pages = (xml: string) => parseHierarchy(xml).filter((n) => n.kind === "Page").length;
  const moved = pages(await run("get_hierarchy", { id: source, scope: SCOPE.pages }));
  const before = pages(await run("get_hierarchy", { id: dest, scope: SCOPE.pages }));
  await run("merge", { source, dest });
  const after = pages(await run("get_hierarchy", { id: dest, scope: SCOPE.pages }));
  if (after < before + moved) throw new Error(`OneNote merged only ${after - before} of ${moved} pages; verify in OneNote.`);
  return { moved, left: pages(await run("get_hierarchy", { id: source, scope: SCOPE.pages })) };
}

const CREATE = { section: 3, section_group: 2, notebook: 1 } as const;

/** Creates a section or section group under `parent`, or a notebook in the local folder `parent`. Returns the new id. */
export async function createNode(run: ComRunner, kind: keyof typeof CREATE, parent: string, name: string): Promise<string> {
  if (kind === "notebook") return run("open_hierarchy", { path: parent, parent: "", type: CREATE.notebook });
  // OpenHierarchy also opens a full path (local or on a network share), so only a plain name goes through.
  if (!name.trim() || /[\\/:*?"<>|]/.test(name) || /^\.+$/.test(name.trim())) {
    throw new Error('name must be a plain name without \\ / : * ? " < > |.');
  }
  const p = await selfNode(run, parent);
  if (p.kind !== "Notebook" && p.kind !== "SectionGroup") throw new Error("A section or section group goes into a notebook or section group.");
  return run("open_hierarchy", { path: kind === "section" ? `${name}.one` : name, parent, type: CREATE[kind] });
}

/** A new page at the end of a section, with a title. */
export async function createPage(run: ComRunner, section: string, title: string): Promise<string> {
  const s = await selfNode(run, section);
  if (s.kind !== "Section") throw new Error("A page goes into a section.");
  const id = await run("create_page", { section });
  const text = title.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  await run("update_page", {
    xml: `<?xml version="1.0"?><one:Page xmlns:one="${NS}" ID="${esc(id)}"><one:Title><one:OE><one:T><![CDATA[${text}]]></one:T></one:OE></one:Title></one:Page>`,
  });
  return id;
}

export async function setColor(run: ComRunner, id: string, color: string): Promise<Node> {
  const n = await selfNode(run, id);
  if (n.kind !== "Section" && n.kind !== "Notebook") throw new Error("Only sections and notebooks have a color.");
  await run("update_hierarchy", { xml: `<one:${n.kind} xmlns:one="${NS}" ID="${esc(id)}" color="${color}"/>` });
  return n;
}

/** Removes a notebook from OneNote's list; its files stay. */
export async function closeNotebook(run: ComRunner, id: string): Promise<Node> {
  const n = await selfNode(run, id);
  if (n.kind !== "Notebook") throw new Error(`${n.name} is not a notebook.`);
  await run("close_notebook", { id });
  return n;
}
