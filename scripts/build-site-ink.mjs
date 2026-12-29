// Writes the handwriting of the website into site/ink with the server's own pen: npm run build && node scripts/build-site-ink.mjs
// Each stroke becomes one SVG path. --d and --t are its start and duration when the page plays the ink.
import fs from "node:fs";
import { handwrite } from "../dist/ink/handwriting.js";
import { sketch } from "../dist/ink/sketch.js";

const COLORS = { "#1f4e9e": "blue", "#c00000": "red", "#000000": "black" };
const moved = (strokes, dx, dy) => strokes.map((s) => s.map(([x, y]) => [x + dx, y + dy]));
const write = (text, x, y, size, color, style = "casual") => {
  const words = handwrite(text, { style, size, width: 900, lineSpacing: size * 1.5 }).flat();
  return { color, strokes: moved(words.flatMap((w) => w.strokes), x, y) };
};

/** parts: [{ color, strokes }] in the order they are written; speed in pt per second. */
function svg(name, label, parts, { start = 0.4, speed = 900, pad = 4 } = {}) {
  const all = parts.flatMap((p) => p.strokes.flat());
  const [x0, y0] = [0, 1].map((k) => Math.min(...all.map((p) => p[k])) - pad);
  const [x1, y1] = [0, 1].map((k) => Math.max(...all.map((p) => p[k])) + pad);
  let t = start;
  const paths = parts.flatMap(({ color, strokes }) => strokes.map((s) => {
    const kept = s.filter((p, i) => i === 0 || i === s.length - 1 || i % 2 === 0 || s.length < 12);
    let length = 0;
    for (let i = 1; i < s.length; i++) length += Math.hypot(s[i][0] - s[i - 1][0], s[i][1] - s[i - 1][1]);
    const time = Math.max(0.02, length / speed);
    const d = kept.map((p, i) => `${i ? "L" : "M"}${+(p[0] - x0).toFixed(1)} ${+(p[1] - y0).toFixed(1)}`).join("");
    const path = `<path class="${COLORS[color] ?? "blue"}" pathLength="1" style="--d:${t.toFixed(2)}s;--t:${time.toFixed(2)}s" d="${d}"/>`;
    t += time + 0.012;
    return path;
  }));
  const out = `<svg class="ink ink-${name}" viewBox="0 0 ${(x1 - x0).toFixed(1)} ${(y1 - y0).toFixed(1)}" role="img" aria-label="${label}">${paths.join("")}</svg>\n`;
  fs.writeFileSync(`site/ink/${name}.svg`, out);
  console.log(name, `${(out.length / 1024).toFixed(1)} kB, ${paths.length} strokes, ${t.toFixed(1)} s, ${(x1 - x0).toFixed(0)} x ${(y1 - y0).toFixed(0)}`);
}

svg("title", "Handwritten by the server: and it writes back, with an integral", [write("and it writes back $\\int_0^1 x^2\\,dx$", 0, 0, 30, "#1f4e9e")], { speed: 560 });

const circuit = sketch({ parts: [
  { type: "V", from: [0, 2], to: [0, 0], label: "U_1" }, { type: "wire", from: [0, 2], to: [1, 2] }, { type: "R", from: [1, 2], to: [3, 2], label: "R" },
  { type: "node", from: [3, 2] }, { type: "C", from: [3, 2], to: [3, 0], label: "C" }, { type: "wire", from: [3, 2], to: [4, 2] },
  { type: "wire", from: [0, 0], to: [4, 0] }, { type: "terminal", from: [4, 2] }, { type: "terminal", from: [4, 0] },
] }, { x: 0, y: 44, width: 230, height: 130 }, 13);
const plot = sketch({
  functions: [{ f: "1/sqrt(1+x^2)", label: "|H|", color: "#1f4e9e" }], x: [0, 5], y: [0, 1.1], x_label: "f/f_c", y_label: "|H|", points: [{ x: 1, y: 0.707, label: "f_c" }],
}, { x: 262, y: 56, width: 290, height: 200 }, 12);
svg("rc", "Written by the server as pen ink: an RC low-pass circuit, its transfer function, its cutoff frequency and a plot of the gain", [
  write("The capacitor shorts high frequencies to ground.", 0, 0, 19, "#1f4e9e"),
  ...circuit,
  write("$H(j\\omega)=\\frac{1}{1+j\\omega RC}$", 6, 188, 17, "#000000"),
  ...plot,
  write("at $f_c$ the gain is $\\frac{1}{\\sqrt{2}}$", 385, 104, 15, "#c00000"),
], { start: 2.6, speed: 2000 });
