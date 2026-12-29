// Builds the website into _site: node scripts/build-site.mjs. The guides come from docs/, the start page from site/.
import fs from "node:fs";
import { Marked } from "marked";

const URL_ = "https://piyushpapaya.github.io/onenote-mcp/", REPO = "https://github.com/PiyushPapaya/onenote-mcp";
const DOCS = {
  "register-app": ["Register your Microsoft app", "Step by step: a free Microsoft Entra app registration for OneNote, for personal, work and school accounts."],
  "claude-desktop": ["Claude Desktop", "Connect the Claude Desktop app to Microsoft OneNote: extension, setup command, and how to talk to it."],
  setup: ["Setup", "How to connect Claude to OneNote: sign-in, Claude Code, work accounts, team notebooks and sign-in errors."],
  tools: ["Tools", "Every tool of the OneNote MCP server, how to write content, and how the search index works."],
  desktop: ["OneNote desktop and handwriting", "Let Claude write handwriting, circuits and plots into OneNote on Windows."],
  configuration: ["Configuration", "All settings and environment variables of the OneNote MCP server."],
  limits: ["Limits", "What the Microsoft Graph OneNote API cannot do, and the workarounds in this server."],
  architecture: ["Architecture", "How the OneNote MCP server is built."],
};
const { version } = JSON.parse(fs.readFileSync("package.json", "utf8"));
const date = new Date().toISOString().slice(0, 10);
const footer = `<footer><div class="wrap">Version ${version}. MIT licensed, by <a href="https://github.com/PiyushPapaya">PiyushPapaya</a>. ${Object.entries(DOCS).map(([f, [t]]) => `<a href="${f}.html">${t}</a>`).join(" · ")}<br>Independent project, not affiliated with Microsoft or Anthropic.</div></footer>`;

fs.rmSync("_site", { recursive: true, force: true });
fs.cpSync("site", "_site", { recursive: true });
fs.cpSync("docs/images", "_site/images", { recursive: true });
const fill = (f) => fs.writeFileSync(f, fs.readFileSync(f, "utf8").replaceAll("{{version}}", version).replaceAll("{{date}}", date).replaceAll("{{footer}}", footer));
fill("_site/index.html");

const slug = (s) => s.toLowerCase().replace(/<[^>]+>|&[^;]+;/g, "").replace(/[^\p{L}\p{N}\s_-]/gu, "").trim().replace(/\s/g, "-");
const marked = new Marked({
  renderer: {
    heading({ tokens, depth }) { const html = this.parser.parseInline(tokens); return `<h${depth} id="${slug(html)}">${html}</h${depth}>\n`; },
    table(token) { return `<div class="scroll">${new Marked().parser([token])}</div>`; },
  },
  walkTokens(t) {
    if (t.type !== "link" || /^(https?:|#)/.test(t.href)) return;
    const doc = /^([\w-]+)\.md(#.*)?$/.exec(t.href);
    t.href = doc && DOCS[doc[1]] ? `${doc[1]}.html${doc[2] ?? ""}` : `${REPO}/blob/main/${t.href.replace(/^\.\.\//, "")}`;
  },
});
for (const [f, [title, description]] of Object.entries(DOCS)) {
  fs.writeFileSync(`_site/${f}.html`, `<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>${title} | OneNote MCP</title><meta name="description" content="${description}"><link rel="canonical" href="${URL_}${f}.html"><link rel="alternate" type="text/markdown" href="${f}.md"><link rel="icon" href="images/icon.svg" type="image/svg+xml"><link rel="stylesheet" href="style.css"></head>
<body><header class="wrap bar"><a class="name" href="./"><img src="images/icon.svg" width="26" height="26" alt="">OneNote MCP</a>${Object.entries(DOCS).slice(1, 6).map(([k, [t]]) => `<a href="${k}.html">${t.split(" and ")[0]}</a>`).join("")}<a href="${REPO}">GitHub</a></header>
<main class="wrap doc">${marked.parse(fs.readFileSync(`docs/${f}.md`, "utf8"))}</main>${footer}</body></html>`);
}
// For AI tools: a short overview, everything in one file, and each guide as Markdown next to its page.
for (const f of Object.keys(DOCS)) fs.copyFileSync(`docs/${f}.md`, `_site/${f}.md`);
fs.copyFileSync("llms-install.md", "_site/llms-install.md");
const about = fs.readFileSync("_site/llms.txt", "utf8");
fs.writeFileSync("_site/llms-full.txt", [about, ...Object.keys(DOCS).map((f) => fs.readFileSync(`docs/${f}.md`, "utf8"))].join("\n\n---\n\n"));
fs.writeFileSync("_site/robots.txt", `User-agent: *\nAllow: /\n\nSitemap: ${URL_}sitemap.xml\n`);
fs.writeFileSync("_site/sitemap.xml", `<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">${["", ...Object.keys(DOCS).map((f) => `${f}.html`)].map((p) => `<url><loc>${URL_}${p}</loc><lastmod>${date}</lastmod></url>`).join("")}</urlset>\n`);
