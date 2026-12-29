// Builds the animations of the README: node scripts/readme-media/build.mjs [read|report] (after npm run build).
// Needs Chrome or Edge, and ffmpeg on the PATH.
import { execFileSync } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { launchBrowser } from "../../dist/render/browser.js";

const here = path.dirname(fileURLToPath(import.meta.url));
const images = path.join(here, "../../docs/images");
const FPS = 20;
const png = (f) => `data:image/png;base64,${fs.readFileSync(f).toString("base64")}`;

const data = {
  read: () => ({ tile: png(path.join(here, "ink-tile.png")), transcript: fs.readFileSync(path.join(here, "transcript.md"), "utf8").trim() }),
  report: () => ({ page: png(path.join(images, "page-from-markdown.png")), markdown: fs.readFileSync(path.join(here, "report.md"), "utf8").trim() }),
};

const browser = await launchBrowser();
async function build(name) {
  const frames = fs.mkdtempSync(path.join(os.tmpdir(), `readme-${name}-`));
  const page = await browser.newPage({ viewport: { width: 1200, height: 680 } });
  page.on("pageerror", (e) => { throw e; });
  await page.goto(pathToFileURL(path.join(here, "scene.html")).href);
  const seconds = await page.evaluate(([n, d]) => start(n, d), [name, data[name]()]);
  for (let i = 0; i < seconds * FPS; i++) {
    await page.evaluate((t) => scene.draw(t), i / FPS);
    await page.screenshot({ path: path.join(frames, `${String(i).padStart(4, "0")}.png`) });
  }
  await page.close();
  const input = ["-y", "-loglevel", "error", "-framerate", String(FPS), "-i", path.join(frames, "%04d.png")];
  const target = path.join(images, `demo-${name}`);
  execFileSync("ffmpeg", [...input, "-vf", "split[a][b];[a]palettegen=max_colors=96:stats_mode=full[p];[b][p]paletteuse=dither=none:diff_mode=rectangle", `${target}.gif`]);
  execFileSync("ffmpeg", [...input, "-c:v", "libx264", "-crf", "20", "-pix_fmt", "yuv420p", "-movflags", "+faststart", `${target}.mp4`]);
  fs.rmSync(frames, { recursive: true });
}
const names = process.argv[2] ? [process.argv[2]] : Object.keys(data);
await Promise.all(names.map(build));
await browser.close();
