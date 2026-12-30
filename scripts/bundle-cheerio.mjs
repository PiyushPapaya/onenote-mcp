// Bundles Cheerio into dist/vendor/cheerio.js. Cheerio 1.2.0 asks for versions of domutils and css-what with known vulnerabilities, and the
// "overrides" of package.json do not reach the users of a published package. Can go when Cheerio itself uses domutils >= 4.1.2 and css-what >= 8.1.0.
import fs from "node:fs";
import path from "node:path";
import { build } from "esbuild";

const OUT = "dist/vendor/cheerio.js";
const { metafile } = await build({
  stdin: { contents: 'export { load } from "cheerio";', resolveDir: "." },
  outfile: OUT,
  bundle: true,
  format: "esm",
  platform: "node",
  target: "node22",
  conditions: ["browser"], // Cheerio without fromURL and its network code (undici), which is not used here
  alias: { domutils: path.resolve("scripts/vendor/domutils.mjs") },
  metafile: true,
});

const dirs = new Set(Object.keys(metafile.inputs).map((f) => f.match(/^(.*node_modules\/(?:@[^/]+\/)?[^/]+)\//)?.[1]).filter(Boolean));
const texts = [...dirs].sort().map((d) => {
  const { name, version, license } = JSON.parse(fs.readFileSync(`${d}/package.json`, "utf8"));
  const file = fs.readdirSync(d).find((f) => /^licen[sc]e/i.test(f));
  return `${name} ${version} (${license})\n\n${file ? fs.readFileSync(`${d}/${file}`, "utf8").trim() : "The package has no license file."}\n`;
});
fs.writeFileSync("dist/vendor/cheerio.LICENSES.txt", texts.join(`\n${"-".repeat(80)}\n\n`));
