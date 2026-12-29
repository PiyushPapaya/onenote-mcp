import type { OneNote } from "../onenote/pages.js";

/** True if the page holds ink: one combined content read (no Accept header, R2) that carries an InkML part or the InkNode marker. */
export async function pageHasInk(onenote: OneNote, pageId: string): Promise<boolean> {
  const c = await onenote.getPageContent(pageId);
  return !!c.inkml || c.inkExpected;
}
