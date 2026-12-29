// Keeps an existing index fresh between syncs: pages read or changed by the tools, and a small background sync.
import type { DatabaseSync } from "node:sqlite";
import type { Auth } from "../auth/msal.js";
import type { Config } from "../config.js";
import type { FetchedPage, OneNote, Page } from "../onenote/pages.js";
import type { IndexedTitle } from "../onenote/names.js";
import { accountDir } from "../storage.js";
import { openIndex } from "./db.js";
import { lastSync } from "./query.js";
import { forgetPage, indexPage, syncIndex, updateText } from "./sync.js";

const EVERY_MS = 30 * 60_000;

interface Row { section_id: string | null; section: string | null; notebook_id: string | null; notebook: string | null; ink_hash: string | null; desktop_modified: string | null }

const rowOf = (db: DatabaseSync, id: string) =>
  db.prepare("SELECT section_id, section, notebook_id, notebook, ink_hash, desktop_modified FROM pages WHERE id = ?").get(id) as Row | undefined;

/** Lets the next sync list the section again. */
const reopen = (db: DatabaseSync, sectionId: string | null | undefined) => {
  if (sectionId) db.prepare("DELETE FROM sync_state WHERE key = ?").run(`section:${sectionId}`);
};

/**
 * Indexes a page that was just fetched for reading. Without its ink (`content.inkml` was not asked for) a page with
 * handwriting only gets its text updated, so that the next sync still reads the ink.
 */
export function indexRead(db: DatabaseSync, page: Page, content: FetchedPage, withInk: boolean): void {
  const old = rowOf(db, page.id);
  const sectionId = page.parentSection?.id ?? old?.section_id;
  if (!sectionId) return;
  const section = { id: sectionId, name: old?.section ?? "", notebookId: old?.notebook_id ?? undefined, notebook: old?.notebook ?? undefined };
  const inkUnread = content.inkExpected ? !withInk || !content.inkml : !withInk && Boolean(old?.ink_hash);
  if (inkUnread && old) updateText(db, page.id, content.html);
  else indexPage(db, inkUnread ? { ...page, lastModifiedDateTime: undefined } : page, section, content, undefined, old?.desktop_modified ?? undefined);
}

/** A page made here is found at once; its time never equals Graph's, so the next sync reads it again. */
export function indexCreated(db: DatabaseSync, pageId: string, sectionId: string, html: string): void {
  const s = db.prepare("SELECT section, notebook_id, notebook FROM pages WHERE section_id = ? LIMIT 1").get(sectionId) as Row | undefined;
  const now = new Date().toISOString();
  indexPage(
    db, { id: pageId, createdDateTime: now, lastModifiedDateTime: now },
    { id: sectionId, name: s?.section ?? "", notebookId: s?.notebook_id ?? undefined, notebook: s?.notebook ?? undefined },
    { html, inkExpected: false },
  );
  reopen(db, sectionId);
}

export function markChanged(db: DatabaseSync, pageId: string, deleted: boolean): void {
  reopen(db, rowOf(db, pageId)?.section_id);
  if (deleted) forgetPage(db, pageId);
  else db.prepare("UPDATE pages SET last_modified = ? WHERE id = ?").run(new Date().toISOString(), pageId);
}

/** Pages of a section with this title in the index: Graph lists a new page without its title for some minutes. */
const titled = (db: DatabaseSync, sectionId: string, title: string) =>
  (db.prepare("SELECT id, title FROM pages WHERE section_id = ? ORDER BY created DESC").all(sectionId) as { id: string; title: string }[])
    .filter((p) => p.title.trim().toLowerCase() === title.trim().toLowerCase())
    .map((p) => p.id);

/** Every page title in the index, for finding a page by its name. */
export function indexedTitles(cfg: Config, auth: Auth): IndexedTitle[] {
  try {
    return openIndex(accountDir(cfg, auth.accountId))
      .prepare("SELECT id, title, section_id AS sectionId, notebook, section, last_modified AS modified FROM pages")
      .all() as unknown as IndexedTitle[];
  } catch {
    return []; // Microsoft Graph is asked instead.
  }
}

/** Connects the page layer to the index. Without a first onenote_sync_index nothing is indexed: a few pages would pass for all. */
export function connectIndex(cfg: Config, auth: Auth, onenote: OneNote): void {
  const withDb = <T>(fn: (db: DatabaseSync) => T): T | undefined => {
    try {
      const db = openIndex(accountDir(cfg, auth.accountId));
      return lastSync(db) ? fn(db) : undefined;
    } catch (err) {
      // The index only helps the search: a read or write must not fail because of it.
      console.error(`[onenote-mcp] Index not updated: ${(err as Error).message}`);
      return undefined;
    }
  };
  onenote.onRead = (page, content, withInk) => withDb((db) => indexRead(db, page, content, withInk));
  onenote.onCreated = (id, sectionId, html) => withDb((db) => indexCreated(db, id, sectionId, html));
  onenote.onChanged = (id, deleted) => withDb((db) => markChanged(db, id, deleted));
  onenote.indexedByTitle = (sectionId, title) => withDb((db) => titled(db, sectionId, title)) ?? [];
}

/** One small sync, unless a sync (of any process) ran in the last half hour. Uses at most half of the hourly requests. */
export async function backgroundSync(cfg: Config, auth: Auth, onenote: OneNote): Promise<boolean> {
  if (!(await auth.status()).signedIn) return false;
  const db = openIndex(accountDir(cfg, auth.accountId));
  const last = lastSync(db);
  if (!last) return false;
  const started = (db.prepare("SELECT value FROM sync_state WHERE key = 'auto_sync'").get() as { value: string } | undefined)?.value ?? "";
  if (Date.now() - Date.parse(started > last ? started : last) < EVERY_MS) return false;
  const reserve = Math.floor(cfg.hourlyRequestBudget / 2);
  if (onenote.graph.hourlyBudgetLeft <= reserve) return false;
  // Nobody asked for this request, so it must not open a sign-in window.
  if (!(await auth.canRefreshSilently())) return false;
  db.prepare("INSERT INTO sync_state(key, value) VALUES('auto_sync', ?) ON CONFLICT(key) DO UPDATE SET value = excluded.value").run(new Date().toISOString());
  await syncIndex(onenote, db, { scope: {}, maxPages: 25, reserve, desktop: false });
  return true;
}

/** Work that nobody waits for: the list of notebooks at the start, and the index now and then. */
export function startBackgroundSync(cfg: Config, auth: Auth, onenote: OneNote): void {
  if (!cfg.autoSync) return;
  const run = () => void backgroundSync(cfg, auth, onenote).catch((err: unknown) => console.error(`[onenote-mcp] Background sync: ${(err as Error).message}`));
  // The list of notebooks takes Graph seconds: have it ready before the first question.
  void (async () => {
    if ((await auth.status()).signedIn && (await auth.canRefreshSilently())) await onenote.notebookTree();
  })().catch(() => {});
  setTimeout(run, 5_000).unref();
  setInterval(run, EVERY_MS).unref();
}
