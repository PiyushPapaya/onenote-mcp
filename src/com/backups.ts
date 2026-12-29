// OneNote's own backups and other .one files. They are opened as a copy, so that the original never changes: OneNote
// writes into every file it has open, and a single .one file cannot be closed again over COM, a folder can.
import fs from "node:fs/promises";
import path from "node:path";
import type { ComRunner } from "./bridge.js";
import { parseHierarchy, type Node } from "./hierarchy.js";

export interface Backup { file: string; saved: Date; bytes: number }

const isOne = (f: string) => /\.one$/i.test(f);
const exists = (p: string) => fs.access(p).then(() => true, () => false);

/** OneNote's automatic backups, newest first; filter matches the notebook, section or date in the path. */
export async function listBackups(run: ComRunner, filter = ""): Promise<{ folder: string; files: Backup[] }> {
  const folder = await run("backup_folder", {});
  const names = (await fs.readdir(folder, { recursive: true })).filter((f) => isOne(f) && f.toLowerCase().includes(filter.trim().toLowerCase()));
  const files = await Promise.all(names.map(async (f) => {
    const file = path.join(folder, f);
    const st = await fs.stat(file);
    return { file, saved: st.mtime, bytes: st.size };
  }));
  return { folder, files: files.sort((a, b) => b.saved.getTime() - a.saved.getTime()) };
}

/** Copies a .one file, or a folder of them, into a new folder in `into` and opens that as a notebook. */
export async function openCopy(run: ComRunner, source: string, into: string, waitMs = 700): Promise<{ id: string; folder: string; nodes: Node[]; loaded: boolean }> {
  const st = await fs.stat(source).catch(() => { throw new Error(`Not found: ${source}`); });
  const files = st.isDirectory() ? (await fs.readdir(source, { recursive: true })).filter(isOne) : isOne(source) ? [path.basename(source)] : [];
  if (!files.length) throw new Error("path must be a .one file or a folder with .one files.");
  const from = st.isDirectory() ? source : path.dirname(source);
  const base = path.join(into, path.basename(source).replace(/\.one$/i, ""));
  let folder = base;
  for (let i = 2; await exists(folder); i++) folder = `${base} ${i}`;
  for (const f of files) {
    await fs.mkdir(path.dirname(path.join(folder, f)), { recursive: true });
    await fs.copyFile(path.join(from, f), path.join(folder, f));
  }
  const id = await run("open_hierarchy", { path: folder, parent: "", type: 0 });
  // OneNote reads the files in the background: wait until every section is there and no more pages arrive.
  let nodes: Node[] = [];
  for (let i = 0; i < 20; i++) {
    if (i) await new Promise((r) => setTimeout(r, waitMs));
    const seen = nodes.length;
    nodes = parseHierarchy(await run("get_hierarchy", { id, scope: 4 }));
    if (nodes.length === seen && nodes.some((n) => n.kind === "Page") && nodes.filter((n) => n.kind === "Section").length >= files.length) return { id, folder, nodes, loaded: true };
  }
  return { id, folder, nodes, loaded: false };
}
