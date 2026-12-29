// onenote_flashcards: writes cards as a text file that Anki imports (File > Import).
import fs from "node:fs/promises";
import path from "node:path";
import { z } from "zod";
import type { Config } from "../config.js";
import { INLINE_MATH } from "../content/compose.js";
import { escapeHtml } from "../content/html.js";
import { safeName } from "./read.js";
import type { WriteHelpers } from "./write.js";

export interface Card { front: string; back: string; tags?: string[] }

/** Markdown with $LaTeX$ -> a field in Anki's HTML with MathJax; tabs and line ends would split the field. */
function field(text: string): string {
  const math: string[] = [];
  const keep = (s: string) => `\ue000${math.push(escapeHtml(s.replace(/\s+/g, " "))) - 1}\ue001`;
  return escapeHtml(
    text
      .trim()
      .replace(/\$\$([\s\S]+?)\$\$/g, (_, t) => keep(`\\[${t.trim()}\\]`))
      .replace(INLINE_MATH, (_, t) => keep(`\\(${t}\\)`)),
  )
    .replace(/\*\*(.+?)\*\*/g, "<b>$1</b>")
    .replace(/\t/g, " ")
    .replace(/\r?\n/g, "<br>")
    .replace(/\ue000(\d+)\ue001/g, (_, i) => math[Number(i)]);
}

export function ankiFile(deck: string, cards: Card[]): string {
  const name = deck.replace(/\s+/g, " ").trim();
  const rows = cards.map((c) => [field(c.front), field(c.back), (c.tags ?? []).map((t) => t.trim().replace(/\s+/g, "_")).join(" ")].join("\t"));
  return `#separator:tab\n#html:true\n#deck:${name}\n#tags column:3\n${rows.join("\n")}\n`;
}

export function registerStudyTools(cfg: Pick<Config, "downloadDir">, { tool, txt }: Pick<WriteHelpers, "tool" | "txt">): void {
  tool(
    "onenote_flashcards",
    {
      title: "Save flashcards for Anki",
      description: "Writes cards to a file for Anki (File > Import) in the download folder. Same deck again: replaces the file.",
      inputSchema: {
        deck: z.string().min(1).max(100).describe("Subdecks with ::"),
        cards: z.array(z.object({ front: z.string().min(1), back: z.string().min(1), tags: z.array(z.string()).optional() })).min(1).max(1000).describe("Markdown with $LaTeX$"),
      },
      annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true },
    },
    async ({ deck, cards }) => {
      const dir = path.join(cfg.downloadDir, "Anki");
      await fs.mkdir(dir, { recursive: true });
      const file = path.join(dir, `${safeName(deck.replace(/::/g, " - "), "deck")}.txt`);
      await fs.writeFile(file, ankiFile(deck, cards), "utf8");
      return { content: [txt(`Saved ${cards.length} card(s) to ${file}. In Anki: File > Import.`)] };
    },
  );
}
