// Draws the icon files from docs/images/icon.svg: node scripts/build-icon.mjs
import fs from "node:fs";
import sharp from "sharp";

const svg = fs.readFileSync("docs/images/icon.svg");
const png = (px) => sharp(svg, { density: 72 * (px / 64) }).resize(px, px).png({ compressionLevel: 9, palette: true }).toBuffer();
fs.writeFileSync("docs/images/icon.png", await png(512));
const small = await png(64);
fs.writeFileSync("src/icon.ts", `// Made by scripts/build-icon.mjs from docs/images/icon.svg. Inside the code, so that the server needs no network for it.
export const ICONS = [
  { src: "data:image/svg+xml;base64,${Buffer.from(svg.toString().trim()).toString("base64")}", mimeType: "image/svg+xml", sizes: ["any"] },
  { src: "data:image/png;base64,${small.toString("base64")}", mimeType: "image/png", sizes: ["64x64"] },
];
`);
