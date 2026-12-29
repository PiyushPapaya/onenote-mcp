// Per-account SQLite file (node:sqlite): search index, tags, ink transcripts, sync state.
import { DatabaseSync } from "node:sqlite";
import path from "node:path";

const SCHEMA = `
CREATE TABLE IF NOT EXISTS pages (
  docid INTEGER PRIMARY KEY,
  id TEXT NOT NULL UNIQUE,
  title TEXT NOT NULL DEFAULT '',
  notebook_id TEXT, notebook TEXT, section_id TEXT, section TEXT,
  last_modified TEXT, created TEXT, web_url TEXT,
  ink_hash TEXT,
  ink_pending INTEGER NOT NULL DEFAULT 0,
  synced_at TEXT
);
CREATE INDEX IF NOT EXISTS pages_section ON pages(section_id);
CREATE INDEX IF NOT EXISTS pages_notebook ON pages(notebook_id);
CREATE VIRTUAL TABLE IF NOT EXISTS page_fts USING fts5(title, body, ink, tokenize = 'unicode61 remove_diacritics 2');
CREATE TABLE IF NOT EXISTS tags (
  page_id TEXT NOT NULL, tag TEXT NOT NULL, text TEXT NOT NULL DEFAULT '', done INTEGER NOT NULL DEFAULT 0
);
CREATE INDEX IF NOT EXISTS tags_page ON tags(page_id);
CREATE INDEX IF NOT EXISTS tags_tag ON tags(tag);
CREATE TABLE IF NOT EXISTS ink_transcripts (
  page_id TEXT PRIMARY KEY, ink_hash TEXT NOT NULL, last_modified TEXT, text TEXT NOT NULL, saved_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS sync_state (key TEXT PRIMARY KEY, value TEXT NOT NULL);
`;

const open = new Map<string, DatabaseSync>();

/** Opens (and migrates) <accountDir>/index.sqlite. One handle per file. */
export function openIndex(accountDir: string): DatabaseSync {
  const file = path.join(accountDir, "index.sqlite");
  let db = open.get(file);
  if (!db) {
    db = new DatabaseSync(file);
    db.exec("PRAGMA journal_mode = WAL; PRAGMA busy_timeout = 3000;");
    db.exec(SCHEMA);
    if (!db.prepare("SELECT 1 FROM pragma_table_info('pages') WHERE name = 'desktop_modified'").get()) db.exec("ALTER TABLE pages ADD COLUMN desktop_modified TEXT");
    open.set(file, db);
  }
  return db;
}

export function closeAllIndexes(): void {
  for (const db of open.values()) db.close();
  open.clear();
}
