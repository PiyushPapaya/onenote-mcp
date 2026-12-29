// pdf / png export through the system browser (section pdf = one combined document, one page break per OneNote page).
import fs from "node:fs/promises";
import path from "node:path";
import type { OneNote } from "../onenote/pages.js";
import { htmlToFile, renderPageFragment, wrapDocument } from "./page-render.js";

export async function exportRendered(
  onenote: OneNote,
  pages: { id: string; title: string }[],
  dir: string,
  base: string,
  format: "pdf" | "png",
): Promise<{ files: string[]; notes: string[] }> {
  if (format === "png" && pages.length > 1) throw new Error("png export is for a single page; use target=page, or format=pdf for a section.");
  const notes: string[] = [];
  const fragments: string[] = [];
  for (const p of pages) {
    const r = await renderPageFragment(onenote, p.id);
    fragments.push(r.html);
    notes.push(...r.notes);
  }
  const data = await htmlToFile(wrapDocument(fragments), format);
  await fs.mkdir(dir, { recursive: true });
  let out = path.join(dir, `${base}.${format}`);
  for (let i = 2; await fs.stat(out).then(() => true, () => false); i++) out = path.join(dir, `${base}-${i}.${format}`);
  await fs.writeFile(out, data);
  return { files: [out], notes };
}
