import fs from "node:fs/promises";
import path from "node:path";
import { spawnSync } from "node:child_process";
import { findOnPath } from "../programs.js";
import { loadPageImage } from "./outgoing.js";
import { extensionFor } from "../images/model-image.js";
import type { OneNote } from "../onenote/pages.js";

export function findPandoc(): string | undefined {
  const set = process.env.ONENOTE_PANDOC || "pandoc";
  const bin = path.isAbsolute(set) ? set : findOnPath(set);
  if (!bin) return undefined;
  const r = spawnSync(bin, ["--version"], { stdio: "ignore", windowsHide: true });
  return r.status === 0 ? bin : undefined;
}

/** Writes pages as one Markdown file (+ `<name>_files/` with the images) and optionally converts it to docx. */
export async function exportPages(
  onenote: OneNote,
  pages: { id: string; title: string; lastModifiedDateTime?: string }[],
  dir: string,
  base: string,
  format: "md" | "docx",
): Promise<{ files: string[]; notes: string[] }> {
  let pandoc: string | undefined;
  if (format === "docx") {
    pandoc = findPandoc();
    if (!pandoc) throw new Error("docx export needs pandoc, which was not found. Install it (https://pandoc.org) or set ONENOTE_PANDOC, or export as md.");
  }
  await fs.mkdir(dir, { recursive: true });
  // Never overwrite an earlier export (or its edited copy).
  const exists = (f: string) => fs.stat(path.join(dir, f)).then(() => true, () => false);
  const stem = base;
  for (let i = 2; (await exists(`${base}.md`)) || (await exists(`${base}.docx`)) || (await exists(`${base}_files`)); i++) base = `${stem}-${i}`;
  const assets = `${base}_files`;
  const notes: string[] = [];
  const chunks: string[] = [];
  const exported = new Set<string>();
  for (const p of pages) {
    const parsed = await onenote.getParsedPage(p.id, p);
    let md = parsed.markdown;
    for (const m of [...md.matchAll(/\[Image (\d+)[^\]]*\]/g)]) {
      try {
        const img = await loadPageImage(onenote, p.id, Number(m[1]));
        const file = `${pages.length > 1 ? `${chunks.length + 1}-` : ""}image-${m[1]}.${extensionFor(img.image.fullresType ?? img.image.srcType ?? img.contentType)}`;
        await fs.mkdir(path.join(dir, assets), { recursive: true });
        await fs.writeFile(path.join(dir, assets, file), img.data);
        md = md.replace(m[0], `![Image ${m[1]}](${assets}/${file})`);
        exported.add(`${assets}/${file}`);
      } catch (err) {
        notes.push(`${p.title} image ${m[1]}: ${(err as Error).message}`);
      }
    }
    chunks.push(`# ${p.title}\n\n${md.trim()}\n`);
  }
  const mdFile = path.join(dir, `${base}.md`);
  await fs.writeFile(mdFile, chunks.join("\n"), "utf8");
  if (format === "md") return { files: [mdFile], notes };
  const out = path.join(dir, `${base}.docx`);
  // Page text is untrusted: parse to pandoc's AST (no file IO), then keep only images we exported
  // ourselves, so no syntax (inline, reference, raw HTML) can make pandoc embed another local file or URL.
  const ast = spawnSync(pandoc!, ["-f", "markdown-raw_html-raw_attribute", "-t", "json"], {
    input: chunks.join("\n"),
    encoding: "utf8",
    windowsHide: true,
    maxBuffer: 256 * 1024 * 1024,
  });
  if (ast.status !== 0) throw new Error(`pandoc failed: ${ast.stderr?.slice(0, 300)}`);
  const strip = (node: unknown): unknown => {
    if (Array.isArray(node)) return node.map(strip);
    if (!node || typeof node !== "object") return node;
    const n = node as { t?: string; c?: unknown };
    if (n.t === "Image") {
      const [attr, alt, [target]] = n.c as [unknown, unknown, [string, string]];
      if (!exported.has(target)) return { t: "Span", c: [attr, strip(alt)] };
    }
    return Object.fromEntries(Object.entries(n).map(([k, v]) => [k, strip(v)]));
  };
  const r = spawnSync(pandoc!, ["-f", "json", "-o", out, "--resource-path", dir], {
    input: JSON.stringify(strip(JSON.parse(ast.stdout))),
    encoding: "utf8",
    windowsHide: true,
  });
  if (r.status !== 0) throw new Error(`pandoc failed: ${r.stderr?.slice(0, 300)}`);
  return { files: [out, mdFile], notes };
}
