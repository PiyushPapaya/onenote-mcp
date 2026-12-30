// Optional renderer: the user's installed Chrome/Edge driven by playwright-core (no browser download).
// Idea after EDRipper/onenote-mcp src/diagrams.ts launcher (MIT); code is new.
import { createRequire } from "node:module";
import sharp from "sharp";

export class RendererUnavailableError extends Error {}

const HELP =
  "Install Google Chrome (or Edge) or set ONENOTE_BROWSER to the browser executable, and make sure the optional " +
  "dependency playwright-core is installed.";

type PW = typeof import("playwright-core");
export type Browser = import("playwright-core").Browser;

/** Launches the system browser headless. Throws RendererUnavailableError with install advice when none is usable. */
export async function launchBrowser(): Promise<Browser> {
  let pw: PW;
  try {
    pw = await import("playwright-core");
  } catch {
    throw new RendererUnavailableError(`The renderer needs playwright-core, which is not installed. ${HELP}`);
  }
  const exe = process.env.ONENOTE_BROWSER;
  const attempts = exe ? [{ executablePath: exe }] : [{ channel: "chrome" }, { channel: "msedge" }];
  let last = "";
  for (const o of attempts) {
    try {
      return await pw.chromium.launch({ ...o, headless: true });
    } catch (e) {
      last = (e as Error).message.split("\n")[0];
    }
  }
  throw new RendererUnavailableError(`No usable Chrome/Edge browser found (${last}). ${HELP}`);
}

/** New context that cannot reach any network: only data: and about: URLs load. */
export async function offlineContext(browser: Browser, js: boolean) {
  const ctx = await browser.newContext({ javaScriptEnabled: js, viewport: { width: 900, height: 1200 } });
  await ctx.route("**/*", (r) => (/^(data|about|blob):/i.test(r.request().url()) ? r.continue() : r.abort()));
  return ctx;
}

function mermaidFile(): string {
  try {
    return createRequire(import.meta.url).resolve("mermaid/dist/mermaid.min.js");
  } catch {
    throw new RendererUnavailableError("Mermaid diagrams need the package mermaid. Install it next to the server: npm install -g mermaid@12.3.0");
  }
}

const fence = /^```(mermaid|svg)[^\n]*\n([\s\S]*?)\n```[ \t]*$/gm;

/** Replaces ```mermaid / ```svg fences in Markdown by inline PNG images (data: URIs). No fence: no browser needed. */
export async function prerenderDiagrams(md: string): Promise<string> {
  const found = [...md.matchAll(fence)];
  if (!found.length) return md;
  const pngs = new Map<string, Buffer>();
  const mermaids = found.filter((m) => m[1] === "mermaid");
  if (mermaids.length) {
    const mermaid = mermaidFile();
    const browser = await launchBrowser();
    try {
      const ctx = await offlineContext(browser, true);
      const page = await ctx.newPage();
      await page.setContent('<html><body style="margin:0;background:#fff"><div id="out"></div></body></html>');
      await page.addScriptTag({ path: mermaid });
      await page.evaluate(() => (globalThis as any).mermaid.initialize({ startOnLoad: false, securityLevel: "strict" }));
      for (const [i, m] of mermaids.entries()) {
        try {
          await page.evaluate(
            async ([code, id]) => {
              const { svg } = await (globalThis as any).mermaid.render(id, code);
              (globalThis as any).document.getElementById("out").innerHTML = svg;
            },
            [m[2], `m${i}`] as const,
          );
        } catch (e) {
          throw new Error(`Mermaid diagram ${i + 1} is invalid: ${(e as Error).message.split("\n")[0]}`);
        }
        pngs.set(m[0], await page.locator("#out svg").screenshot({ type: "png" }));
      }
    } finally {
      await browser.close();
    }
  }
  for (const m of found.filter((f) => f[1] === "svg")) {
    pngs.set(m[0], await sharp(Buffer.from(m[2]), { density: 192 }).png().toBuffer());
  }
  return md.replace(fence, (all, kind: string) => `![${kind} diagram](data:image/png;base64,${pngs.get(all)!.toString("base64")})`);
}
