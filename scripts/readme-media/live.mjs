// Puts the screen recording of OneNote (onenote-recording.mp4) under a chat line: node scripts/readme-media/live.mjs (after npm run build).
// The strokes were sent to OneNote one after the other with draw_ink; the picture is slowed down so that the eye can follow.
import { execFileSync } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { launchBrowser } from "../../dist/render/browser.js";

const here = path.dirname(fileURLToPath(import.meta.url));
const target = path.join(here, "../../docs/images/demo-live");
const FPS = 20, SLOW = 2.4, START = 2.6, END = 16.5, DONE = 13.4;
const ask = "Sketch an RC low-pass on this page, with its transfer function and frequency response. Handwritten, please.";
const answer = "Done: the circuit, both formulas and the plot are on the page. It is real ink, so you can edit it with your pen.";

const browser = await launchBrowser();
const page = await browser.newPage({ viewport: { width: 1600, height: 1000 } });
await page.setContent(`<style>
  * { box-sizing:border-box; margin:0 } body { width:1600px; height:1000px; background:#e9eff8; font:25px/1.3 Inter,"Segoe UI",sans-serif; color:#1d2433; position:relative }
  #card { position:absolute; left:80px; right:80px; top:26px; height:84px; background:#fff; border:1px solid #e4e2dd; border-radius:14px; padding:0 26px; display:flex; align-items:center; gap:20px }
  b { color:#7719aa; font-weight:600; min-width:74px } #win { position:absolute; left:79px; top:131px; width:1442px; height:850px; border-radius:10px; box-shadow:0 10px 34px #1d243330; background:#fff }
</style><div id="card"><b id="who"></b><span id="t"></span></div><div id="win"></div>`);
await page.evaluate(() => document.fonts.ready);
const frames = fs.mkdtempSync(path.join(os.tmpdir(), "readme-live-"));
for (let i = 0; i < END * FPS; i++) {
  const t = i / FPS;
  const who = t < DONE ? "You" : "Claude";
  const text = t < DONE ? ask.slice(0, Math.round(ask.length * Math.min(1, Math.max(0, (t - 0.2) / 2)))) : answer;
  await page.evaluate(([w, s]) => { document.getElementById("who").textContent = w; document.getElementById("t").textContent = s; }, [who, text]);
  await page.screenshot({ path: path.join(frames, `${String(i).padStart(4, "0")}.png`) });
}
await browser.close();
const video = `[1:v]setpts=(PTS-STARTPTS)*${SLOW},fps=${FPS},scale=1440:848,tpad=start_mode=clone:start_duration=${START}:stop_mode=clone:stop_duration=20[w];[0:v][w]overlay=80:132:shortest=1`;
const input = ["-y", "-loglevel", "error", "-framerate", String(FPS), "-i", path.join(frames, "%04d.png"), "-i", path.join(here, "onenote-recording.mp4")];
execFileSync("ffmpeg", [...input, "-filter_complex", `${video}[v]`, "-map", "[v]", "-c:v", "libx264", "-crf", "20", "-preset", "slow", "-pix_fmt", "yuv420p", "-movflags", "+faststart", `${target}.mp4`]);
execFileSync("ffmpeg", ["-y", "-loglevel", "error", "-i", `${target}.mp4`, "-vf", "fps=12,scale=1200:-1:flags=lanczos,split[a][b];[a]palettegen=max_colors=96[p];[b][p]paletteuse=dither=none:diff_mode=rectangle", `${target}.gif`]);
execFileSync("ffmpeg", ["-y", "-loglevel", "error", "-sseof", "-0.2", "-i", `${target}.mp4`, "-frames:v", "1", `${target}.png`]);
fs.rmSync(frames, { recursive: true });
