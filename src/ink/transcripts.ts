// Ink transcript cache. Keyed by (pageId, inkHash), not by lastModified: an ink-only edit may not bump
// lastModifiedDateTime, but it always changes the stroke hash. Never auto-purged.
import type { DatabaseSync } from "node:sqlite";

export interface Transcript {
  text: string;
  savedAt: string;
  inkHash: string;
}

export function getTranscript(db: DatabaseSync, pageId: string, inkHash: string): Transcript | undefined {
  const row = db.prepare("SELECT text, saved_at, ink_hash FROM ink_transcripts WHERE page_id = ? AND ink_hash = ?").get(pageId, inkHash) as
    | { text: string; saved_at: string; ink_hash: string }
    | undefined;
  return row ? { text: row.text, savedAt: row.saved_at, inkHash: row.ink_hash } : undefined;
}

/** Stores a transcript (replacing an older one) and, if the page is indexed, its ink column. */
export function saveTranscript(db: DatabaseSync, pageId: string, inkHash: string, lastModified: string | undefined, text: string): void {
  db.prepare(
    "INSERT INTO ink_transcripts(page_id, ink_hash, last_modified, text, saved_at) VALUES(?,?,?,?,?) " +
      "ON CONFLICT(page_id) DO UPDATE SET ink_hash=excluded.ink_hash, last_modified=excluded.last_modified, text=excluded.text, saved_at=excluded.saved_at",
  ).run(pageId, inkHash, lastModified ?? null, text, new Date().toISOString());
  const row = db.prepare("SELECT docid FROM pages WHERE id = ?").get(pageId) as { docid: number } | undefined;
  if (row) {
    db.prepare("UPDATE page_fts SET ink = ? WHERE rowid = ?").run(text, row.docid);
    db.prepare("UPDATE pages SET ink_hash = ?, ink_pending = 0 WHERE docid = ?").run(inkHash, row.docid);
  }
}
