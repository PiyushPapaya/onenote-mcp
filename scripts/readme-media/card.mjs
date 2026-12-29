// The picture that links to the project show (1280x640): node scripts/readme-media/card.mjs (after npm run build).
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { launchBrowser } from "../../dist/render/browser.js";

const images = path.join(path.dirname(fileURLToPath(import.meta.url)), "../../docs/images");
const shot = fs.readFileSync(path.join(images, "page-handwriting.png")).toString("base64");
const browser = await launchBrowser();
const page = await browser.newPage({ viewport: { width: 1280, height: 640 } });
await page.setContent(`<style>* { margin:0; box-sizing:border-box } body { width:1280px; height:640px; overflow:hidden; background:#1f4e9e; color:#fff; font-family:"Segoe UI",sans-serif; position:relative }
  div { position:absolute; left:64px; top:112px; width:500px } h1 { font-size:66px; line-height:1.06; letter-spacing:-.025em; font-weight:650 } p { font-size:27px; line-height:1.4; margin-top:28px; color:#dce8fb }
  img { position:absolute; left:610px; top:56px; width:720px; border-radius:10px; transform:rotate(-2deg) }</style>
  <div><h1>Claude reads your OneNote. And writes back, in ink.</h1><p>OneNote MCP<br>Free and open source</p></div><img src="data:image/png;base64,${shot}">`);
await page.waitForFunction(() => document.images[0].complete);
await page.screenshot({ path: path.join(images, "social-card.png") });
await browser.close();
