import { GraphError } from "../graph/client.js";
import { operationLocation, pollOperation, type Operation } from "../graph/operations.js";
import { buildPageDocument, loadFragment } from "../content/html.js";
import { pageHasInk } from "../ink/detect.js";
import type { BinaryPart, OneNote, Page, Section, SectionGroup } from "./pages.js";
import { appendBatches, createPageHtml } from "./write.js";
import { planUpload } from "../content/outgoing.js";

const enc = encodeURIComponent;

export async function createSectionGroup(
  onenote: OneNote,
  opts: { notebookId?: string; sectionGroupId?: string; name: string },
): Promise<SectionGroup> {
  const parent = opts.sectionGroupId ? `sectionGroups/${enc(opts.sectionGroupId)}` : `notebooks/${enc(opts.notebookId!)}`;
  const pid = (opts.sectionGroupId ?? opts.notebookId)!;
  const g = await onenote.graph.json<SectionGroup>("POST", onenote.at(pid, `${parent}/sectionGroups`), { json: { displayName: opts.name } });
  onenote.inherit(g.id, pid);
  return g;
}

export async function deletePage(onenote: OneNote, pageId: string): Promise<void> {
  await onenote.beforeWrite?.(pageId, "delete");
  await onenote.graph.request("DELETE", onenote.at(pageId, `pages/${enc(pageId)}`));
  onenote.invalidate(pageId, true);
}

export interface CopyResult {
  status: "completed" | "running";
  /** New page/section id when completed. */
  id?: string;
  operation?: string;
  manual?: boolean;
  /** Manual copy dropped an image/attachment: the original must not be deleted. */
  lossy?: boolean;
  notes: string[];
}

function idOf(op: Operation): string | undefined {
  return op.resourceId ?? /\/(?:pages|sections)\/([^/?]+)/.exec(op.resourceLocation ?? "")?.[1];
}

/** Polls an operation (id or URL) once for up to 30 s. */
export async function operationStatus(onenote: OneNote, operation: string, kind = "page"): Promise<CopyResult> {
  const url = /^https?:\/\//i.test(operation) ? operation : `operations/${enc(operation)}`;
  const op = await pollOperation(onenote.graph, url);
  if (op.status?.toLowerCase() === "completed") return { status: "completed", id: idOf(op), notes: [] };
  return { status: "running", operation: url, notes: [`The ${kind} copy is still running.`] };
}

/** POST a copy call; 202 → poll the operation. A 501 is rethrown as GraphError for the caller's fallback. */
async function startCopy(onenote: OneNote, at: string, json: unknown, kind: string): Promise<CopyResult> {
  const res = await onenote.graph.request("POST", at, { json, accept: "application/json" });
  const loc = operationLocation(res);
  if (loc) return operationStatus(onenote, loc, kind);
  const text = await res.text();
  const body = text ? (JSON.parse(text) as { id?: string }) : {};
  return { status: "completed", id: body.id, notes: [] };
}

// ---------------------------------------------------------------- manual (501) page copy

/** Re-creates a page from its HTML with every image/file re-uploaded; ink cannot be carried over. */
export async function copyPageManually(
  onenote: OneNote,
  pageId: string,
  sectionId: string,
  opts: { allowInkLoss: boolean },
): Promise<{ page: Page; notes: string[]; lossy: boolean }> {
  const notes: string[] = [];
  const ink = await pageHasInk(onenote, pageId);
  if (ink && !opts.allowInkLoss) {
    throw new Error(
      "This page has handwriting (ink) and this account cannot copy pages server-side. " +
        "A manual copy would lose the ink. Pass allow_ink_loss: true to copy without it.",
    );
  }
  if (ink) notes.push("The handwriting (ink) was not copied.");

  const html = await onenote.graph.text(onenote.at(pageId, `pages/${enc(pageId)}/content`));
  const r = await recreatePage(onenote, html, sectionId, (url) => onenote.getResource(url));
  return { page: r.page, notes: [...notes, ...r.notes], lossy: r.lossy };
}

/**
 * Creates a new page from a page's HTML as Graph returned it: images and attachments are fetched with
 * `resource` and re-uploaded. Ink cannot be written through Graph and is never part of the result.
 */
export async function recreatePage(
  onenote: OneNote,
  html: string,
  sectionId: string,
  resource: (url: string) => Promise<{ data: Buffer; contentType: string }>,
): Promise<{ page: Page; notes: string[]; lossy: boolean }> {
  const notes: string[] = [];
  let lossy = false;
  const $ = loadFragment(html);
  const title = $("title").first().text();
  const created = $('meta[name="created"]').attr("content");
  const parts: BinaryPart[] = [];
  const download = async (url: string, fallbackType: string) => {
    const res = await resource(url);
    const name = `res${parts.length + 1}`;
    parts.push({ name, contentType: res.contentType.split(";")[0] || fallbackType, data: res.data });
    return name;
  };
  // Graph writes <object ... /> but HTML has no self-closing object: what follows it (a PDF's printout images,
  // further paragraphs) was parsed as its children, which OneNote would drop. Move them back after it.
  for (const el of $("body object").toArray()) $(el).after($(el).contents());
  for (const el of $("body img").toArray()) {
    const $el = $(el);
    const url = $el.attr("data-fullres-src") ?? $el.attr("src");
    if (!url || /^name:/.test(url)) continue;
    try {
      $el.attr("src", `name:${await download(url, "image/png")}`);
      $el.removeAttr("data-fullres-src").removeAttr("data-fullres-src-type").removeAttr("data-src-type");
    } catch (err) {
      $el.remove();
      lossy = true;
      notes.push(`An image could not be copied (${(err as Error).message}).`);
    }
  }
  for (const el of $("body object").toArray()) {
    const $el = $(el);
    const url = $el.attr("data");
    if (!url || /^name:/.test(url)) continue;
    try {
      $el.attr("data", `name:${await download(url, $el.attr("type") ?? "application/octet-stream")}`);
    } catch (err) {
      $el.remove();
      lossy = true;
      notes.push(`An attachment could not be copied (${(err as Error).message}).`);
    }
  }
  $("body [id]").removeAttr("id");
  const body = $("body").html() ?? "";
  // Graph writes the created meta in UTC without a zone ("2026-12-17T21:31:00.0000000"); Date would read it as local time.
  const when = created ? new Date(/(z|[+-]\d\d:?\d\d)$/i.test(created) ? created : `${created}Z`) : new Date();

  const plan = await planUpload(body, parts);
  const page = await createPageHtml(
    onenote,
    sectionId,
    buildPageDocument(title || "Untitled", plan.first.html, Number.isNaN(when.getTime()) ? new Date() : when),
    plan.first.parts,
  );
  await appendBatches(onenote, page.id, plan.more, true);
  return { page, notes, lossy };
}

// ---------------------------------------------------------------- copy / move

export interface CopyPageOpts {
  pageId: string;
  sectionId: string;
  groupId?: string;
  allowInkLoss?: boolean;
}

/** Copies a page (copyToSection, poll); on 501 falls back to the manual re-create. */
export async function copyPage(onenote: OneNote, o: CopyPageOpts): Promise<CopyResult> {
  try {
    return await startCopy(onenote, onenote.at(o.pageId, `pages/${enc(o.pageId)}/copyToSection`), { id: o.sectionId, ...(o.groupId ? { groupId: o.groupId } : {}) }, "page");
  } catch (err) {
    if (!(err instanceof GraphError) || err.status !== 501) throw err;
  }
  const { page, notes, lossy } = await copyPageManually(onenote, o.pageId, o.sectionId, { allowInkLoss: !!o.allowInkLoss });
  return { status: "completed", id: page.id, manual: true, lossy, notes: ["Copied manually (this account does not support server-side copy)", ...notes] };
}

export interface MoveResult extends CopyResult {
  deleted: boolean;
}

/** copy → poll → delete original. A page with ink on the manual path is copied only with allowInkLoss and never deleted. */
export async function movePage(onenote: OneNote, o: CopyPageOpts): Promise<MoveResult> {
  const copied = await copyPage(onenote, o);
  if (copied.status !== "completed") {
    return { ...copied, deleted: false, notes: [...copied.notes, "The original was NOT deleted yet; delete it with onenote_delete_page once the copy has finished."] };
  }
  if (!copied.id) {
    return { ...copied, deleted: false, notes: [...copied.notes, "The original was kept because the id of the copy could not be confirmed."] };
  }
  if (copied.lossy) {
    return { ...copied, deleted: false, notes: [...copied.notes, "The original was kept because the copy is missing images or attachments."] };
  }
  if (copied.manual && o.allowInkLoss && (await pageHasInk(onenote, o.pageId))) {
    return { ...copied, deleted: false, notes: [...copied.notes, "The original was kept because it holds handwriting that could not be copied."] };
  }
  await deletePage(onenote, o.pageId);
  return { ...copied, deleted: true };
}

/** Moves every page of a section into another one (merge). Deleting the emptied section is not possible via Graph. */
export async function mergeSections(
  onenote: OneNote,
  fromSectionId: string,
  toSectionId: string,
  allowInkLoss: boolean,
): Promise<{ moved: number; kept: string[]; failed?: string }> {
  const pages = await onenote.listPages({ sectionId: fromSectionId, limit: 500, order: "created_asc" });
  const kept: string[] = [];
  let moved = 0;
  for (const p of pages) {
    try {
      const r = await movePage(onenote, { pageId: p.id, sectionId: toSectionId, allowInkLoss });
      if (r.deleted) moved++;
      else kept.push(p.title ?? p.id);
    } catch (err) {
      return { moved, kept, failed: `"${p.title ?? p.id}": ${(err as Error).message}` };
    }
  }
  return { moved, kept };
}

// ---------------------------------------------------------------- section copy

export async function copySection(
  onenote: OneNote,
  o: { sectionId: string; notebookId?: string; groupId?: string; renameAs?: string; allowInkLoss?: boolean },
): Promise<CopyResult> {
  const json = { id: o.groupId ?? o.notebookId, ...(o.groupId ? { groupId: o.groupId } : {}), ...(o.renameAs ? { renameAs: o.renameAs } : {}) };
  const path = o.groupId ? "copyToSectionGroup" : "copyToNotebook";
  try {
    return await startCopy(onenote, onenote.at(o.sectionId, `sections/${enc(o.sectionId)}/${path}`), json, "section");
  } catch (err) {
    if (!(err instanceof GraphError) || err.status !== 501) throw err;
  }
  // Manual: new section, then every page re-created.
  const src = await onenote.graph.get<Section>(onenote.at(o.sectionId, `sections/${enc(o.sectionId)}`), { $select: "id,displayName" });
  const section = await onenote.createSection({ notebookId: o.notebookId, sectionGroupId: o.groupId, name: o.renameAs ?? src.displayName ?? "Copy" });
  const notes = ["Copied manually (this account does not support server-side copy)."];
  const pages = await onenote.listPages({ sectionId: o.sectionId, limit: 500, order: "created_asc" });
  for (const p of pages) {
    try {
      const r = await copyPageManually(onenote, p.id, section.id, { allowInkLoss: !!o.allowInkLoss });
      notes.push(...r.notes.map((n) => `"${p.title}": ${n}`));
    } catch (err) {
      notes.push(`"${p.title ?? p.id}" was not copied: ${(err as Error).message}`);
    }
  }
  return { status: "completed", id: section.id, manual: true, notes };
}
