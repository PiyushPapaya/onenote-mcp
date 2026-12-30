// Index sync: re-fetch only pages whose lastModified changed; resumable (the diff is recomputed each run);
// stops before the hourly request budget is gone.
import * as cheerio from "../vendor/cheerio.js";
import type { DatabaseSync } from "node:sqlite";
import { parsePageHtml } from "../content/html.js";
import { GraphError } from "../graph/client.js";
import { parseInk } from "../ink/parse.js";
import { getTranscript } from "../ink/transcripts.js";
import { flattenSections, mapLimit, type OneNote, type Page } from "../onenote/pages.js";

const BODY_CAP = 300_000;
/** Requests kept free for the user's own calls (default of `reserve`). */
const RESERVE = 20;
/** pages.length at which a section listing may be cut off (so absent pages are not proof of deletion). */
export const LIST_LIMIT = 2000;
/** Page fetches that fit into one call's deadline; listing stops once this much work is queued. */
const PAGES_PER_CALL = 30;
/** Ink drawn less than this ago may not have reached Graph yet: such a page is read again by the next run. */
const UPLOAD_LAG_MS = 15 * 60_000;

export interface SyncScope {
  notebookId?: string;
  sectionId?: string;
}

export interface SyncResult {
  sections: number;
  listed: number;
  changed: number;
  synced: number;
  deleted: number;
  remaining: number;
  inkPending: number;
  inkMissing: number;
  budgetLeft: number;
  /** Changed sections not listed in this run (time or budget); listed by the next run. */
  sectionsLeft: number;
  stoppedBy?: "max_pages" | "budget" | "throttle" | "time";
  failed: string[];
  errors: string[];
}

interface SectionRef {
  id: string;
  name: string;
  notebookId?: string;
  notebook?: string;
  /** Section lastModifiedDateTime from the notebook tree. */
  modified?: string;
}

/** Tag rows of a page: [tag, text, done]. */
export function extractTags(html: string): [string, string, number][] {
  const $ = cheerio.load(html);
  const out: [string, string, number][] = [];
  $("[data-tag]").each((_, el) => {
    const text = $(el).text().replace(/\s+/g, " ").trim().slice(0, 300);
    for (const raw of ($(el).attr("data-tag") ?? "").split(",")) {
      const t = raw.trim();
      if (!t) continue;
      const done = /:completed$/.test(t) ? 1 : 0;
      out.push([t.replace(/:completed$/, ""), text, done]);
    }
  });
  return out;
}

async function sectionsIn(onenote: OneNote, scope: SyncScope): Promise<SectionRef[]> {
  if (scope.sectionId) return [{ id: scope.sectionId, name: scope.sectionId }];
  if (scope.notebookId) {
    const nb = await onenote.getNotebookTree(scope.notebookId);
    return flattenSections(nb).map((s) => ({ id: s.id, name: s.path, notebookId: nb.id, notebook: nb.displayName, modified: s.lastModifiedDateTime }));
  }
  const notebooks = await onenote.listNotebooks(true);
  return notebooks.flatMap((nb) => flattenSections(nb).map((s) => ({ id: s.id, name: s.path, notebookId: nb.id, notebook: nb.displayName, modified: s.lastModifiedDateTime })));
}

export async function syncIndex(
  onenote: OneNote,
  db: DatabaseSync,
  opts: {
    scope: SyncScope; maxPages: number; signal?: AbortSignal; deadlineMs?: number; reserve?: number;
    /** false: do not ask desktop OneNote, which would start the app. What it would add is read by the next full sync. */
    desktop?: boolean;
  },
): Promise<SyncResult> {
  const res: SyncResult = { sections: 0, listed: 0, changed: 0, synced: 0, deleted: 0, remaining: 0, inkPending: 0, inkMissing: 0, budgetLeft: 0, sectionsLeft: 0, failed: [], errors: [] };
  const reserve = opts.reserve ?? RESERVE;
  const desktop = opts.desktop !== false;
  let sections: SectionRef[];
  try {
    sections = await sectionsIn(onenote, opts.scope);
  } catch (err) {
    if (!(err instanceof GraphError && err.status === 429)) throw err;
    res.errors.push(`notebook list: ${err.message}`);
    res.stoppedBy = "throttle";
    res.budgetLeft = onenote.graph.hourlyBudgetLeft;
    return res;
  }
  res.sections = sections.length;

  // 1. List the sections that changed since they were last fully indexed, and diff against the index.
  //    A section is marked done (sync_state "section:<id>" = its lastModifiedDateTime) only once all
  //    its changed pages are fetched, so an interrupted run re-lists it next time.
  const deadline = opts.deadlineMs ?? 40_000;
  const stopAt = Date.now() + deadline;
  const listStopAt = Date.now() + deadline * 0.6;
  const getState = db.prepare("SELECT value FROM sync_state WHERE key = ?");
  const setState = db.prepare("INSERT INTO sync_state(key, value) VALUES(?, ?) ON CONFLICT(key) DO UPDATE SET value = excluded.value");
  const stateKey = (id: string) => `section:${id}`;
  const toList = sections.filter((s) => !s.modified || (getState.get(stateKey(s.id)) as { value: string } | undefined)?.value !== s.modified);
  const pending = new Map<string, number>(); // listed section id -> pages not yet fetched
  const todo: { page: Page; section: SectionRef }[] = [];
  // List only what this run can fetch: a listed but unfinished section is listed again next time.
  const target = Math.min(opts.maxPages, PAGES_PER_CALL);
  await mapLimit(toList, 2, async (sec) => {
    if (todo.length >= target) {
      res.sectionsLeft++;
      return;
    }
    if (opts.signal?.aborted || Date.now() > listStopAt) {
      res.sectionsLeft++;
      res.stoppedBy ??= "time";
      return;
    }
    // Once Graph throttles, further requests only extend the penalty.
    if (res.stoppedBy === "throttle" || onenote.graph.hourlyBudgetLeft <= reserve) {
      res.sectionsLeft++;
      res.stoppedBy ??= "budget";
      return;
    }
    let pages: Page[];
    try {
      pages = await onenote.listPages({ sectionId: sec.id, limit: LIST_LIMIT, order: "modified_asc" });
    } catch (err) {
      res.errors.push(`section ${sec.name}: ${err instanceof Error ? err.message : String(err)}`);
      if (err instanceof GraphError && err.status === 429) res.stoppedBy = "throttle";
      // Password-protected sections stay unreadable: skip them until they change.
      if (err instanceof GraphError && err.status === 403 && sec.modified) setState.run(stateKey(sec.id), sec.modified);
      return;
    }
    let changed = 0;
    res.listed += pages.length;
    const known = new Map(
      (db.prepare("SELECT id, last_modified FROM pages WHERE section_id = ?").all(sec.id) as { id: string; last_modified: string | null }[]).map((r) => [r.id, r.last_modified]),
    );
    const seen = new Set<string>();
    for (const p of pages) {
      seen.add(p.id);
      if (known.get(p.id) !== (p.lastModifiedDateTime ?? null)) {
        todo.push({ page: p, section: sec });
        changed++;
      }
    }
    for (const id of known.keys()) {
      // A truncated listing proves nothing about the pages it left out.
      if (!seen.has(id) && pages.length < LIST_LIMIT) {
        forgetPage(db, id);
        res.deleted++;
      }
    }
    pending.set(sec.id, changed);
  });
  // Graph keeps a page's modified time when only its ink changed; desktop OneNote does not.
  const times = desktop ? await onenote.desktopPageTimes?.().catch(() => undefined) : undefined;
  const desktopTime = (pageId: string) => times?.get(pageId.replace(/^\d-/, ""));
  if (times?.size) {
    const byId = new Map(sections.map((s) => [s.id, s]));
    const queued = new Set(todo.map((t) => t.page.id));
    const rows = db.prepare("SELECT id, title, section_id, last_modified, created, web_url, synced_at, desktop_modified FROM pages").all() as Record<string, string | null>[];
    for (const r of rows) {
      const section = byId.get(r.section_id ?? "");
      const now = desktopTime(r.id!);
      if (!section || !now || queued.has(r.id!)) continue;
      if (r.desktop_modified === null ? now <= (r.synced_at ?? "") : now === r.desktop_modified) continue;
      const page: Page = {
        id: r.id!, title: r.title ?? undefined, lastModifiedDateTime: r.last_modified ?? undefined, createdDateTime: r.created ?? undefined,
        links: r.web_url ? { oneNoteWebUrl: { href: r.web_url } } : undefined,
      };
      todo.push({ page, section });
      if (pending.has(section.id)) pending.set(section.id, pending.get(section.id)! + 1);
    }
  }
  // Finish sections one by one (in listing order) so each can be marked done.
  const order = new Map(toList.map((s, i) => [s.id, i]));
  const rank = (t: (typeof todo)[number]) => order.get(t.section.id) ?? order.size;
  todo.sort((a, b) => rank(a) - rank(b));
  res.changed = todo.length;

  // 2. Fetch content of changed pages (oldest first) while the budget allows.
  let started = 0;
  const batch: typeof todo = [];
  for (const item of todo) {
    if (res.stoppedBy === "throttle") break;
    if (started >= opts.maxPages) {
      res.stoppedBy ??= "max_pages";
      break;
    }
    if (onenote.graph.hourlyBudgetLeft - batch.length <= reserve) {
      res.stoppedBy ??= "budget";
      break;
    }
    batch.push(item);
    started++;
  }
  await mapLimit(batch, 3, async ({ page, section }) => {
    if (res.stoppedBy === "throttle") return;
    if (opts.signal?.aborted || Date.now() > stopAt) {
      res.stoppedBy ??= "time";
      return;
    }
    try {
      const content = await onenote.getPageContent(page.id, desktop);
      if (desktop || !onenote.desktopXml) indexPage(db, page, section, content, res, desktopTime(page.id));
      else if (content.inkExpected && db.prepare("SELECT 1 FROM pages WHERE id = ?").get(page.id)) {
        // Part of the ink may be missing: keep what is known about it.
        updateText(db, page.id, content.html);
        db.prepare("UPDATE pages SET last_modified = ?, desktop_modified = '' WHERE id = ?").run(page.lastModifiedDateTime ?? null, page.id);
      } else indexPage(db, page, section, content, res, "");
      res.synced++;
      if (pending.has(section.id)) pending.set(section.id, pending.get(section.id)! - 1);
    } catch (err) {
      res.failed.push(`${page.title ?? page.id}: ${err instanceof Error ? err.message : String(err)}`);
      if (err instanceof GraphError && err.status === 429) res.stoppedBy = "throttle";
    }
  });

  for (const sec of toList) {
    if (sec.modified && pending.get(sec.id) === 0) setState.run(stateKey(sec.id), sec.modified);
  }
  res.remaining = res.changed - res.synced;
  res.inkPending = (db.prepare("SELECT COUNT(*) AS n FROM pages WHERE ink_pending = 1").get() as { n: number }).n;
  res.budgetLeft = onenote.graph.hourlyBudgetLeft;
  db.prepare("INSERT INTO sync_state(key, value) VALUES('last_sync', ?) ON CONFLICT(key) DO UPDATE SET value = excluded.value").run(new Date().toISOString());
  return res;
}

export function forgetPage(db: DatabaseSync, id: string): void {
  const row = db.prepare("SELECT docid FROM pages WHERE id = ?").get(id) as { docid: number } | undefined;
  if (row) db.prepare("DELETE FROM page_fts WHERE rowid = ?").run(row.docid);
  db.prepare("DELETE FROM pages WHERE id = ?").run(id);
  db.prepare("DELETE FROM tags WHERE page_id = ?").run(id);
}

function writeTags(db: DatabaseSync, pageId: string, html: string): void {
  const insTag = db.prepare("INSERT INTO tags(page_id, tag, text, done) VALUES(?,?,?,?)");
  for (const [tag, text, done] of extractTags(html)) insTag.run(pageId, tag, text, done);
}

/** Renews title, text and tags of an indexed page; what the index knows about its ink and times stays. */
export function updateText(db: DatabaseSync, pageId: string, html: string): void {
  const row = db.prepare("SELECT docid FROM pages WHERE id = ?").get(pageId) as { docid: number };
  const parsed = parsePageHtml(html);
  db.exec("BEGIN");
  try {
    db.prepare("UPDATE page_fts SET body = ? WHERE rowid = ?").run(parsed.markdown.slice(0, BODY_CAP), row.docid);
    if (parsed.title?.trim()) {
      db.prepare("UPDATE page_fts SET title = ? WHERE rowid = ?").run(parsed.title.trim(), row.docid);
      db.prepare("UPDATE pages SET title = ? WHERE docid = ?").run(parsed.title.trim(), row.docid);
    }
    db.prepare("DELETE FROM tags WHERE page_id = ?").run(pageId);
    writeTags(db, pageId, html);
    db.exec("COMMIT");
  } catch (err) {
    db.exec("ROLLBACK");
    throw err;
  }
}

export function indexPage(
  db: DatabaseSync,
  page: Page,
  section: SectionRef,
  content: { html: string; inkml?: string; inkExpected: boolean },
  res?: SyncResult,
  desktopModified?: string,
): void {
  const parsed = parsePageHtml(content.html);
  const title = (page.title ?? parsed.title ?? "").trim();
  const body = parsed.markdown.slice(0, BODY_CAP);
  const ink = content.inkml ? parseInk(content.inkml) : undefined;
  const hasStrokes = Boolean(ink && ink.strokes.length);
  if (!hasStrokes && content.inkExpected && res) res.inkMissing++;
  const transcript = hasStrokes ? getTranscript(db, page.id, ink!.inkHash) : undefined;

  db.exec("BEGIN");
  try {
    forgetPage(db, page.id);
    const r = db
      .prepare(
        "INSERT INTO pages(id, title, notebook_id, notebook, section_id, section, last_modified, created, web_url, ink_hash, ink_pending, synced_at, desktop_modified) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)",
      )
      .run(
        page.id,
        title,
        page.parentNotebook?.id ?? section.notebookId ?? null,
        page.parentNotebook?.displayName ?? section.notebook ?? null,
        section.id,
        page.parentSection?.displayName ?? section.name,
        page.lastModifiedDateTime ?? null,
        page.createdDateTime ?? null,
        page.links?.oneNoteWebUrl?.href ?? null,
        hasStrokes ? ink!.inkHash : null,
        hasStrokes && !transcript ? 1 : 0,
        new Date().toISOString(),
        desktopModified && Date.now() - Date.parse(desktopModified) < UPLOAD_LAG_MS ? "" : (desktopModified ?? null),
      );
    db.prepare("INSERT INTO page_fts(rowid, title, body, ink) VALUES(?,?,?,?)").run(Number(r.lastInsertRowid), title, body, transcript?.text ?? "");
    writeTags(db, page.id, content.html);
    db.exec("COMMIT");
  } catch (err) {
    db.exec("ROLLBACK");
    throw err;
  }
}
