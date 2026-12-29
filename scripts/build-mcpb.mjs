// Builds the extension for Claude Desktop, onenote-mcp.mcpb, a zip file that is installed by a double click:
//   npm run build && node scripts/build-mcpb.mjs
// It holds the server, its dependencies and the image library (sharp) for every system in PLATFORMS.
import { execFileSync, execSync } from "node:child_process";
import { createHash } from "node:crypto";
import fs from "node:fs";
import path from "node:path";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";

const PLATFORMS = ["win32-x64", "win32-arm64", "darwin-arm64", "darwin-x64"];
const OUT = "_bundle";
const pkg = JSON.parse(fs.readFileSync("package.json", "utf8"));
const GUIDE = "https://github.com/PiyushPapaya/onenote-mcp/blob/main/docs/register-app.md";

fs.rmSync(OUT, { recursive: true, force: true });
fs.mkdirSync(OUT);
for (const f of ["dist", "licenses", "LICENSE", "NOTICE", "package-lock.json"]) fs.cpSync(f, path.join(OUT, f), { recursive: true });
fs.copyFileSync("docs/images/icon.png", path.join(OUT, "icon.png"));
// Of Mermaid only the one file that is used is packed (below); its dependencies are already in that file.
const { devDependencies: _d, optionalDependencies: _o, scripts: _s, ...rest } = pkg;
fs.writeFileSync(path.join(OUT, "package.json"), JSON.stringify(rest, null, 2));
execSync("npm install --omit=dev --ignore-scripts --no-audit --no-fund", { cwd: OUT, stdio: "inherit" });

fs.cpSync("node_modules/playwright-core", path.join(OUT, "node_modules/playwright-core"), { recursive: true });
for (const f of ["package.json", "LICENSE", "dist/mermaid.min.js"]) fs.cpSync(path.join("node_modules/mermaid", f), path.join(OUT, "node_modules/mermaid", f));

// npm installs sharp for this system only.
const sharp = JSON.parse(fs.readFileSync(path.join(OUT, "node_modules/sharp/package.json"), "utf8")).optionalDependencies;
const locked = JSON.parse(fs.readFileSync("package-lock.json", "utf8")).packages;
const img = path.join(OUT, "node_modules/@img");
for (const d of fs.readdirSync(img)) if (/^sharp-/.test(d)) fs.rmSync(path.join(img, d), { recursive: true });
for (const name of Object.keys(sharp).filter((n) => PLATFORMS.some((p) => n.endsWith(`-${p}`)))) {
  const tgz = execSync(`npm pack ${name}@${sharp[name]} --silent`, { cwd: OUT, encoding: "utf8" }).trim().split("\n").pop();
  const sum = `sha512-${createHash("sha512").update(fs.readFileSync(path.join(OUT, tgz))).digest("base64")}`;
  if (sum !== locked[`node_modules/${name}`]?.integrity) throw new Error(`${name} is not the file named in package-lock.json.`);
  const dir = path.join(OUT, "node_modules", name);
  fs.mkdirSync(dir, { recursive: true });
  execFileSync("tar", ["xzf", tgz, "-C", path.relative(OUT, dir).replaceAll("\\", "/"), "--strip-components=1"], { cwd: OUT });
  fs.rmSync(path.join(OUT, tgz));
}
for (const f of fs.readdirSync(path.join(OUT, "node_modules"), { recursive: true })) if (/\.(map|d\.[mc]?ts)$/.test(f)) fs.rmSync(path.join(OUT, "node_modules", f));

const client = new Client({ name: "build", version: "1" });
await client.connect(new StdioClientTransport({ command: process.execPath, args: [path.join(OUT, "dist/index.js")], env: { ...process.env, ONENOTE_CACHE_DIR: path.resolve(OUT, "none"), ONENOTE_AUTO_SYNC: "off" } }));
const { tools } = await client.listTools();
await client.close();
fs.rmSync(path.join(OUT, "none"), { recursive: true, force: true });

fs.writeFileSync(path.join(OUT, "manifest.json"), JSON.stringify({
  manifest_version: "0.3",
  name: "onenote-mcp",
  display_name: "OneNote",
  version: pkg.version,
  description: "Read, search and write your Microsoft OneNote, handwriting and screenshots included.",
  long_description: `Ask in your own words: "Look in my Work notebook and add this to Monday's notes." Claude finds the page, reads text, screenshots and handwriting, and writes back.\n\nYou need the client ID of a free Microsoft app registration of your own. [Step by step](${GUIDE}).\n\nThe server runs on your computer and talks to Microsoft only.`,
  author: { name: pkg.author, url: "https://github.com/PiyushPapaya" },
  repository: { type: "git", url: "https://github.com/PiyushPapaya/onenote-mcp" },
  homepage: pkg.homepage,
  documentation: GUIDE,
  support: pkg.bugs,
  icon: "icon.png",
  license: pkg.license,
  keywords: pkg.keywords,
  privacy_policies: ["https://privacy.microsoft.com/privacystatement"],
  server: {
    type: "node",
    entry_point: "dist/index.js",
    mcp_config: {
      command: "node",
      args: ["${__dirname}/dist/index.js"],
      env: { ONENOTE_CLIENT_ID: "${user_config.client_id}", ONENOTE_TENANT_ID: "${user_config.tenant}", ONENOTE_COM: "${user_config.onenote_app}" },
    },
  },
  tools: tools.map((t) => ({ name: t.name, description: t.title })),
  tools_generated: true, // two more with the OneNote desktop app
  prompts_generated: true,
  compatibility: { platforms: ["win32", "darwin"], runtimes: { node: pkg.engines.node } },
  user_config: {
    client_id: { type: "string", title: "Application (client) ID", description: `From your own free Microsoft app registration. How to get it: ${GUIDE}`, required: true },
    tenant: { type: "string", title: "Account", description: "consumers for a personal account (Outlook, Hotmail, Live). For work or school: the Directory (tenant) ID.", default: "consumers", required: true },
    onenote_app: { type: "boolean", title: "Use the OneNote desktop app", description: "Windows with OneNote installed: also write by hand, draw, rename and use templates.", default: false },
  },
}, null, 2));
execSync(`npx --no-install mcpb pack ${OUT} onenote-mcp.mcpb`, { stdio: "inherit" });
