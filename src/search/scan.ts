// Fallback search without an index: Graph title filter plus a scan of the most recently modified pages.
import { mapLimit, sortPages, type OneNote, type Page } from "../onenote/pages.js";

export interface ScanHit {
  page: Page;
  why: string;
}

function snippet(text: string, term: string, radius = 90): string {
  const i = text.toLowerCase().indexOf(term);
  if (i < 0) return "";
  const start = Math.max(0, i - radius);
  const end = Math.min(text.length, i + term.length + radius);
  return `${start > 0 ? "..." : ""}${text.slice(start, end).replace(/\s+/g, " ").trim()}${end < text.length ? "..." : ""}`;
}

export async function scanSearch(
  onenote: OneNote,
  a: { query: string; sectionId?: string; notebookId?: string; content: boolean; maxScan: number; limit: number },
): Promise<{ hits: ScanHit[]; scanned: number; failed: number }> {
  const terms = a.query.toLowerCase().split(/\s+/).filter(Boolean);
  const hits = new Map<string, ScanHit>();
  const titleHits = await onenote.listPages({ sectionId: a.sectionId, notebookId: a.notebookId, titleContains: a.query, limit: a.limit });
  for (const p of titleHits) hits.set(p.id, { page: p, why: "title match" });

  let scanned = 0;
  let failed = 0;
  if (a.content && hits.size < a.limit) {
    const candidates = await onenote.listPages({ sectionId: a.sectionId, notebookId: a.notebookId, limit: a.maxScan });
    await mapLimit(candidates, 4, async (p) => {
      if (hits.has(p.id)) return;
      try {
        const parsed = await onenote.getParsedPage(p.id, p);
        scanned++;
        const hay = `${p.title ?? ""}\n${parsed.markdown}`.toLowerCase();
        if (terms.every((t) => hay.includes(t))) hits.set(p.id, { page: p, why: `text: "${snippet(parsed.markdown, terms[0])}"` });
      } catch {
        failed++;
      }
    });
  }
  const order = sortPages([...hits.values()].map((h) => h.page), "modified_desc").slice(0, a.limit);
  return { hits: order.map((p) => hits.get(p.id)!), scanned, failed };
}
