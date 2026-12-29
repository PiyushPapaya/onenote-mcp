// Per-account content cache on disk: page HTML keyed by (page id, lastModifiedDateTime) and
// resources (images, attachments) keyed by URL, which never change content. Saves Graph requests across
// sessions. Ink is never cached here (an ink-only edit may not bump lastModified).
import { DatabaseSync } from "node:sqlite";
import path from "node:path";

/** Total bytes kept; oldest entries are dropped beyond it. */
const MAX_BYTES = 300_000_000;

const SCHEMA = `
CREATE TABLE IF NOT EXISTS page_html (
  page_id TEXT NOT NULL, ids INTEGER NOT NULL, last_modified TEXT NOT NULL, html TEXT NOT NULL,
  size INTEGER NOT NULL, used_at INTEGER NOT NULL, PRIMARY KEY (page_id, ids)
);
CREATE TABLE IF NOT EXISTS resource (
  url TEXT PRIMARY KEY, content_type TEXT NOT NULL, data BLOB NOT NULL, size INTEGER NOT NULL, used_at INTEGER NOT NULL
);
`;

export class DiskCache {
  private db: DatabaseSync;

  constructor(file: string, private readonly maxBytes = MAX_BYTES) {
    this.db = new DatabaseSync(file);
    this.db.exec("PRAGMA journal_mode = WAL; PRAGMA busy_timeout = 3000;");
    this.db.exec(SCHEMA);
    // Version 1: HTML stored before 0.7 may lack formulas that Graph leaves out.
    if ((this.db.prepare("PRAGMA user_version").get() as { user_version: number }).user_version < 1) this.db.exec("DELETE FROM page_html; PRAGMA user_version = 1;");
  }

  getHtml(pageId: string, ids: boolean, lastModified: string): string | undefined {
    const row = this.db.prepare("SELECT html FROM page_html WHERE page_id = ? AND ids = ? AND last_modified = ?").get(pageId, ids ? 1 : 0, lastModified) as
      | { html: string }
      | undefined;
    if (row) this.db.prepare("UPDATE page_html SET used_at = ? WHERE page_id = ? AND ids = ?").run(Date.now(), pageId, ids ? 1 : 0);
    return row?.html;
  }

  /** Whether any version of the page is stored, perhaps an old one. */
  hasHtml(pageId: string, ids: boolean): boolean {
    return this.db.prepare("SELECT 1 FROM page_html WHERE page_id = ? AND ids = ?").get(pageId, ids ? 1 : 0) !== undefined;
  }

  setHtml(pageId: string, ids: boolean, lastModified: string, html: string): void {
    this.db
      .prepare("INSERT OR REPLACE INTO page_html(page_id, ids, last_modified, html, size, used_at) VALUES(?, ?, ?, ?, ?, ?)")
      .run(pageId, ids ? 1 : 0, lastModified, html, html.length * 2, Date.now());
    this.prune();
  }

  /** Drops a page's stored HTML (after the server changed it). */
  forgetHtml(pageId: string): void {
    this.db.prepare("DELETE FROM page_html WHERE page_id = ?").run(pageId);
  }

  getResource(url: string): { data: Buffer; contentType: string } | undefined {
    const row = this.db.prepare("SELECT content_type, data FROM resource WHERE url = ?").get(url) as { content_type: string; data: Uint8Array } | undefined;
    if (!row) return undefined;
    this.db.prepare("UPDATE resource SET used_at = ? WHERE url = ?").run(Date.now(), url);
    return { data: Buffer.from(row.data), contentType: row.content_type };
  }

  setResource(url: string, value: { data: Buffer; contentType: string }): void {
    if (value.data.length > this.maxBytes / 10) return;
    this.db
      .prepare("INSERT OR REPLACE INTO resource(url, content_type, data, size, used_at) VALUES(?, ?, ?, ?, ?)")
      .run(url, value.contentType, value.data, value.data.length, Date.now());
    this.prune();
  }

  private prune(): void {
    const total = () => (this.db.prepare("SELECT (SELECT COALESCE(SUM(size), 0) FROM page_html) + (SELECT COALESCE(SUM(size), 0) FROM resource) AS n").get() as { n: number }).n;
    let over = total() - this.maxBytes;
    while (over > 0) {
      const oldest = this.db
        .prepare(
          "SELECT 'page_html' AS t, rowid AS r, size, used_at FROM page_html UNION ALL SELECT 'resource', rowid, size, used_at FROM resource ORDER BY used_at LIMIT 1",
        )
        .get() as { t: string; r: number; size: number } | undefined;
      if (!oldest) return;
      this.db.prepare(`DELETE FROM ${oldest.t} WHERE rowid = ?`).run(oldest.r);
      over -= oldest.size;
    }
  }
}

const open = new Map<string, DiskCache>();

/** Opens <accountDir>/content-cache.sqlite. One handle per file. */
export function openDiskCache(accountDir: string): DiskCache {
  const file = path.join(accountDir, "content-cache.sqlite");
  let c = open.get(file);
  if (!c) {
    c = new DiskCache(file);
    open.set(file, c);
  }
  return c;
}
