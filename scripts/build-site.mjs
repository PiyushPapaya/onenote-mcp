// Builds the website into _site: node scripts/build-site.mjs. The site is a notebook: every guide in docs/ is a page, site/index.html is the first one.
import { execFileSync } from "node:child_process";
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
// The sections of the notebook: name, color class, pages.
const SECTIONS = [
  ["Overview", "purple", ["index"]],
  ["Set up", "blue", ["register-app", "claude-desktop", "setup", "configuration"]],
  ["Use it", "orange", ["tools", "desktop"]],
  ["Background", "green", ["limits", "architecture"]],
];
const ORDER = SECTIONS.flatMap(([, , pages]) => pages);
const { version } = JSON.parse(fs.readFileSync("package.json", "utf8"));
const read = (f) => fs.readFileSync(f, "utf8");
const href = (p) => (p === "index" ? "./" : `${p}.html`);
const name = (p) => (p === "index" ? "Welcome" : DOCS[p][0]);
const source = (p) => (p === "index" ? "site/index.html" : `docs/${p}.md`);
const strip = (html) => html.replace(/<[^>]+>/g, " ").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, "&").replace(/\s+/g, " ").trim();
const esc = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;");

/** The day a page was last changed, from git. The workflow checks out the whole history for this. */
const changed = (p) => execFileSync("git", ["log", "-1", "--format=%cs", "--", source(p)], { encoding: "utf8" }).trim() || new Date().toISOString().slice(0, 10);

fs.rmSync("_site", { recursive: true, force: true });
fs.cpSync("site", "_site", { recursive: true, filter: (f) => !/[\\/](ink|icons\.svg)$/.test(f) });
fs.cpSync("docs/images", "_site/images", { recursive: true });

// The window around a page.
const icon = (id) => `<svg class="i" aria-hidden="true"><use href="#i-${id}"/></svg>`;
const link = (to, i, label) => `<a class="tool" href="${to}">${icon(i)}<span>${label}</span></a>`;
const button = (act, i, label, more = "") => `<button class="tool needs-js" type="button" data-do="${act}"${more}>${icon(i)}<span>${label}</span></button>`;
const group = (label, ...tools) => `<div class="group" role="group" aria-label="${label}"><div class="tools">${tools.join("")}</div><div class="group-name" aria-hidden="true">${label}</div></div>`;
const choice = (key, value, i, label) => button("set", i, label, ` data-key="${key}" data-value="${value}" aria-pressed="false"`);
const pen = (value, i, label) => button("pen", i, label, ` data-value="${value}" aria-pressed="false"`);
const COMMAND = "npm install -g @piyushpapaya/onenote-mcp\nonenote-mcp setup";
const PROMPT = "Set up OneNote MCP for me, in Claude Desktop and in Claude Code.\nFollow https://raw.githubusercontent.com/PiyushPapaya/onenote-mcp/main/llms-install.md";

const ribbon = (p) => {
  const md = p === "index" ? "llms.txt" : `${p}.md`;
  return {
    File: [
      group("This page", button("copy-page", "copy", "Copy as Markdown", ` data-src="${md}"`), link(md, "file", "Open as Markdown"), button("print", "print", "Print or PDF")),
      group("Download", link(`${REPO}/releases/latest/download/onenote-mcp.mcpb`, "download", "Claude extension")),
    ],
    Home: [
      group("Get started", link("register-app.html", "key", "Register app"), link("./#install", "install", "Install"), link("tools.html", "wrench", "Tools")),
      group("Copy to clipboard", button("copy", "terminal", "Setup command", ` data-text="${esc(COMMAND)}"`), button("copy", "prompt", "Prompt for Claude Code", ` data-text="${esc(PROMPT)}"`)),
      group("Good to know", link("./#faq", "question", "Questions"), link("limits.html", "file", "Limits")),
    ],
    Draw: [
      group("Tools", pen("", "text", "Read"), pen("eraser", "eraser", "Eraser")),
      group("Pens", pen("blue", "pen", "Blue"), pen("black", "pen", "Black"), pen("red", "pen", "Red"), pen("marker", "marker", "Highlighter")),
      group("Your ink", button("undo", "undo", "Undo", " disabled"), button("clear", "bin", "Clear", " disabled")),
      ...(p === "index" ? [group("Server's ink", button("replay", "replay", "Write it again"))] : []),
    ],
    View: [
      group("Rule lines", choice("paper", "grid", "grid", "Grid"), choice("paper", "ruled", "ruled", "Ruled"), choice("paper", "blank", "blank", "None")),
      group("Colors", choice("theme", "system", "system", "System"), choice("theme", "light", "sun", "Light"), choice("theme", "dark", "moon", "Dark")),
      group("Window", button("full", "full", "Full page")),
    ],
    Help: [
      group("Get help", link(`${REPO}/discussions`, "prompt", "Discussions"), link(`${REPO}/issues/new?template=bug_report.md`, "bug", "Report a problem")),
      group("Project", link(REPO, "code", "Source code"), link(`${REPO}/blob/main/CHANGELOG.md`, "history", "What's new")),
    ],
  };
};

/** The headings below a page's title, as its subpages in the page list. */
const headings = (html) => [...html.matchAll(/<h2 id="([^"]+)">(.*?)<\/h2>/g)].map(([, id, t]) => [id, strip(t)]);
const pageList = (section, current, subs) => section[2].map((p) => `<li><a href="${href(p)}"${p === current ? ' aria-current="page"' : ""}>${name(p)}</a>${p === current ? `<ul>${subs.map(([id, t]) => `<li><a href="#${id}">${esc(t)}</a></li>`).join("")}</ul>` : ""}</li>`).join("");

function shell(p, html) {
  const subs = headings(html), section = SECTIONS.find(([, , pages]) => pages.includes(p)), tabs = Object.entries(ribbon(p));
  const next = ORDER[ORDER.indexOf(p) + 1];
  const date = changed(p);
  const top = `${read("site/icons.svg").replace(/>\n\s*/g, ">")}<a class="skip" href="#page">Skip to the page</a>
<header class="app ${section[1]}">
<div class="titlebar"><a class="home" href="./"><img src="images/icon.svg" width="22" height="22" alt="OneNote MCP, start page"></a><button class="ic needs-js" type="button" data-do="back" aria-label="Back" title="Back">${icon("back")}</button><span class="caption">${name(p)} - OneNote MCP</span>
<form class="search needs-js" role="search">${icon("search")}<input type="search" id="q" placeholder="Search" aria-label="Search this notebook" role="combobox" aria-expanded="false" aria-controls="results" aria-autocomplete="list" autocomplete="off" spellcheck="false"><kbd aria-hidden="true">/</kbd><div class="results" hidden><ul id="results" role="listbox" aria-label="Search results"></ul><p role="status"></p></div></form></div>
<div class="tabs"><div class="needs-js" role="tablist" aria-label="Ribbon">${tabs.map(([t]) => `<button role="tab" type="button" id="tab-${t}" aria-controls="ribbon-${t}" aria-selected="${t === "Home"}"${t === "Home" ? "" : ' tabindex="-1"'}>${t}</button>`).join("")}</div>
<a class="outlined" href="${REPO}">${icon("code")}GitHub</a><a class="filled" href="./#install">${icon("install")}Install</a></div>
<div class="ribbon">${tabs.map(([t, groups]) => `<div class="panel" role="tabpanel" id="ribbon-${t}" aria-labelledby="tab-${t}"${t === "Home" || t === "Help" ? "" : " data-js-only"}>${groups.join("")}</div>`).join("")}<button class="ic fold needs-js" type="button" data-do="fold" aria-label="Collapse the ribbon" title="Collapse the ribbon">${icon("down")}</button></div>
<div class="sections"><details class="notebook"><summary>${icon("notebook")}<span>OneNote MCP</span>${icon("down")}</summary><nav aria-label="All pages">${SECTIONS.map((s) => `<div class="${s[1]}"><b>${s[0]}</b><ul>${pageList(s, p, s === section ? subs : [])}</ul></div>`).join("")}</nav></details>
<nav class="section-tabs" aria-label="Sections">${SECTIONS.map((s) => `<a class="${s[1]}" href="${href(s[2][0])}"${s === section ? ' aria-current="true"' : ""}>${s[0]}</a>`).join("")}</nav></div>
</header>
<div class="workspace"><main id="page" class="canvas" tabindex="-1"><button class="ic full needs-js" type="button" data-do="full" aria-pressed="false" aria-label="Full page view" title="Full page view">${icon("full")}</button><div class="content">`;
  const bottom = `<footer>${next ? `<p>Next page: <a href="${href(next)}">${name(next)}</a></p>` : ""}<p>Version ${version}. MIT licensed, by <a href="https://github.com/PiyushPapaya">PiyushPapaya</a>. For AI tools: <a href="llms.txt">llms.txt</a>.<br>Independent project, not affiliated with Microsoft or Anthropic.</p></footer></div><svg class="drawing" aria-hidden="true"></svg></main>
<nav class="pages" aria-label="Pages in this section"><a class="edit" href="${REPO}/edit/main/${source(p)}">${icon("edit")}Edit this page</a><ul>${pageList(section, p, subs)}</ul></nav></div>
<div class="sr" role="status" id="say"></div><script src="app.js" defer></script>`;
  const stamp = `<p class="stamp"><time datetime="${date}">${new Date(date).toLocaleDateString("en-US", { dateStyle: "full", timeZone: "UTC" })}</time><span>Version ${version}</span></p>`;
  return { top, bottom, stamp, date };
}
// Runs before the first paint, so that saved settings do not flash.
const boot = `<meta name="color-scheme" content="light dark"><script>{const h=document.documentElement;h.classList.add("js");try{for(const k of["theme","paper","ribbon","tab"]){const v=localStorage.getItem("onenote-mcp."+k);if(v)h.dataset[k]=v}}catch{}}</script>`;

const slug = (s) => s.toLowerCase().replace(/<[^>]+>|&[^;]+;/g, "").replace(/[^\p{L}\p{N}\s_-]/gu, "").trim().replace(/\s/g, "-");
let tables = 0;
const marked = new Marked({
  renderer: {
    heading({ tokens, depth }) { const html = this.parser.parseInline(tokens); return depth === 1 ? `<div class="title"><h1 id="${slug(html)}">${html}</h1>{{stamp}}</div>\n` : `<h${depth} id="${slug(html)}">${html}</h${depth}>\n`; },
    code({ text }) { return `<pre tabindex="0"><code>${esc(text)}</code></pre>\n`; },
    table(token) { return `<div class="scroll" tabindex="0" role="region" aria-label="Table ${++tables}: ${esc(token.header.map((h) => h.text).join(", "))}">${new Marked().parser([token])}</div>`; },
  },
  walkTokens(t) {
    if (t.type !== "link" || /^(https?:|#)/.test(t.href)) return;
    const doc = /^([\w-]+)\.md(#.*)?$/.exec(t.href);
    t.href = doc && DOCS[doc[1]] ? `${doc[1]}.html${doc[2] ?? ""}` : `${REPO}/blob/main/${t.href.replace(/^\.\.\//, "")}`;
  },
});

const index = [], dates = {};
/** One entry per heading or question: [page, anchor, page title, heading, text]. */
function addToSearch(p, html) {
  const parts = html.split(/(?=<h[1-3] id="|<details id=")/).filter((s) => /^<(h[1-3]|details) id="/.test(s));
  for (const s of parts) {
    const [, anchor] = /id="([^"]+)"/.exec(s), [title] = /<(h[1-3]|summary)[ >].*?<\/\1>/s.exec(s);
    index.push([href(p), anchor, name(p), strip(title), strip(s.replace(title, " ").replace(/<svg.*?<\/svg>/gs, " "))]);
  }
}
function write(p, html, body) {
  const s = shell(p, body);
  dates[p] = s.date;
  addToSearch(p, body);
  const out = html.replaceAll("{{top}}", () => s.top).replaceAll("{{bottom}}", () => s.bottom).replaceAll("{{stamp}}", () => s.stamp).replaceAll("{{boot}}", () => boot).replaceAll("{{date}}", s.date).replaceAll("{{version}}", version);
  fs.writeFileSync(`_site/${p}.html`, out);
}

const home = read("site/index.html").replace(/\{\{ink:(\w+)\}\}/g, (_, n) => read(`site/ink/${n}.svg`).trim());
const faq = [...home.matchAll(/<summary>(.*?)<\/summary><p>(.*?)<\/p><\/details>/g)].map(([, q, a]) => ({ "@type": "Question", name: strip(q), acceptedAnswer: { "@type": "Answer", text: strip(a) } }));
write("index", home.replace("{{faq_ld}}", () => `<script type="application/ld+json">\n${JSON.stringify({ "@context": "https://schema.org", "@type": "FAQPage", mainEntity: faq })}\n</script>`), home.split("{{top}}")[1].split("{{bottom}}")[0]);

for (const [f, [title, description]] of Object.entries(DOCS)) {
  tables = 0;
  const body = marked.parse(read(`docs/${f}.md`));
  write(f, `<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>${title} | OneNote MCP</title><meta name="description" content="${description}"><link rel="canonical" href="${URL_}${f}.html"><link rel="alternate" type="text/markdown" href="${f}.md"><link rel="icon" href="images/icon.svg" type="image/svg+xml"><link rel="stylesheet" href="style.css">${"{{boot}}"}</head>
<body>{{top}}${body}{{bottom}}</body></html>`, body);
}
fs.writeFileSync("_site/search.json", JSON.stringify(index));

// For AI tools: a short overview, everything in one file, and each guide as Markdown next to its page.
for (const f of Object.keys(DOCS)) fs.copyFileSync(`docs/${f}.md`, `_site/${f}.md`);
fs.copyFileSync("llms-install.md", "_site/llms-install.md");
const about = read("_site/llms.txt");
fs.writeFileSync("_site/llms-full.txt", [about, ...Object.keys(DOCS).map((f) => read(`docs/${f}.md`))].join("\n\n---\n\n"));
fs.writeFileSync("_site/robots.txt", `User-agent: *\nAllow: /\n\nSitemap: ${URL_}sitemap.xml\n`);
fs.writeFileSync("_site/sitemap.xml", `<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">${["index", ...Object.keys(DOCS)].map((p) => `<url><loc>${URL_}${p === "index" ? "" : `${p}.html`}</loc><lastmod>${dates[p]}</lastmod></url>`).join("")}</urlset>\n`);
