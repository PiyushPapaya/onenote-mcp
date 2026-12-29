// The notebook window: ribbon, search, drawing and the settings under View. Without this file the pages stay readable and linked.
const $ = (s, el = document) => el.querySelector(s), $$ = (s, el = document) => [...el.querySelectorAll(s)];
const root = document.documentElement, app = $(".app"), calm = matchMedia("(prefers-reduced-motion:reduce)");
const say = (text) => { $("#say").textContent = ""; setTimeout(() => ($("#say").textContent = text), 50); };
const store = { get: (k) => { try { return localStorage.getItem(`onenote-mcp.${k}`); } catch { return null; } }, set: (k, v) => { try { localStorage.setItem(`onenote-mcp.${k}`, v); } catch {} } };

// Ribbon tabs. A collapsed ribbon opens over the page for one use, as in OneNote.
const tabs = $$("[role=tab]"), small = matchMedia("(max-width:860px)");
if (small.matches && !root.dataset.ribbon) root.dataset.ribbon = "closed";
const closed = () => root.dataset.ribbon === "closed";
function peek(open) { app.classList.toggle("peek", open); label(); }
function label() {
  const text = closed() ? "Keep the ribbon open" : "Collapse the ribbon";
  $(".fold").ariaLabel = $(".fold").title = text;
}
function pick(tab) {
  for (const t of tabs) {
    const on = t === tab;
    t.ariaSelected = on; t.tabIndex = on ? 0 : -1;
    $(`#${t.getAttribute("aria-controls")}`).hidden = !on;
  }
  store.set("tab", tab.textContent);
}
pick(tabs.find((t) => t.textContent === root.dataset.tab) ?? $("#tab-Home"));
label();
for (const t of tabs) {
  t.onclick = () => { const same = t.ariaSelected === "true"; pick(t); if (closed()) peek(!(same && app.classList.contains("peek"))); };
  t.ondblclick = () => act.fold();
  t.onkeydown = (e) => {
    const to = { ArrowRight: tabs.indexOf(t) + 1, ArrowLeft: tabs.indexOf(t) - 1 + tabs.length, Home: 0, End: tabs.length - 1 }[e.key];
    if (to === undefined) return;
    e.preventDefault(); const next = tabs[to % tabs.length]; next.focus(); pick(next);
  };
}

// Settings under View
const now = { theme: () => root.dataset.theme ?? "system", paper: () => root.dataset.paper ?? "grid" };
const showSettings = () => $$("[data-do=set]").forEach((b) => (b.ariaPressed = now[b.dataset.key]() === b.dataset.value));
showSettings();

// Drawing on the page
const sheet = $(".drawing"), NS = "http://www.w3.org/2000/svg";
let stroke, points;
function choosePen(value) {
  if (value) root.dataset.pen = value; else delete root.dataset.pen;
  $$("[data-do=pen]").forEach((b) => (b.ariaPressed = b.dataset.value === value));
}
const showInk = () => $$("[data-do=undo],[data-do=clear]").forEach((b) => (b.disabled = !sheet.childElementCount));
const spot = (e) => { const r = sheet.getBoundingClientRect(); return [+(e.clientX - r.left).toFixed(1), +(e.clientY - r.top).toFixed(1)]; };
function erase(e) {
  const [x, y] = spot(e);
  for (const p of [...sheet.children]) if (p.points.some(([a, b]) => Math.hypot(a - x, b - y) < 12)) p.remove();
  showInk();
}
sheet.onpointerdown = (e) => {
  if (e.button || !e.isPrimary) return;
  e.preventDefault(); sheet.setPointerCapture(e.pointerId);
  if (root.dataset.pen === "eraser") { stroke = "eraser"; return erase(e); }
  stroke = document.createElementNS(NS, "path"); stroke.setAttribute("class", root.dataset.pen);
  stroke.points = points = [spot(e)]; stroke.setAttribute("d", `M${points[0]}l.1 0`); sheet.append(stroke); showInk();
};
sheet.onpointermove = (e) => {
  if (!stroke) return;
  if (stroke === "eraser") return erase(e);
  for (const m of e.getCoalescedEvents?.() ?? [e]) points.push(spot(m));
  stroke.setAttribute("d", points.reduce((d, p, i) => { const n = points[i + 1]; return i === 0 ? `M${p}` : n ? `${d}Q${p} ${(p[0] + n[0]) / 2},${(p[1] + n[1]) / 2}` : `${d}L${p}`; }, ""));
};
sheet.onpointerup = sheet.onpointercancel = () => { stroke = undefined; };
choosePen("");

async function copy(button, text) {
  let done = "Copied";
  try { await navigator.clipboard.writeText(await text); } catch { done = "Copying failed"; }
  const span = $("span", button) ?? button, old = (button.dataset.label ??= span.textContent);
  span.textContent = done; say(done); clearTimeout(button.timer); button.timer = setTimeout(() => (span.textContent = old), 1600);
}
const act = {
  back: () => history.back(),
  print: () => print(),
  copy: (b) => copy(b, b.dataset.text),
  "copy-page": (b) => copy(b, fetch(b.dataset.src).then((r) => { if (!r.ok) throw r; return r.text(); })),
  fold() { root.dataset.ribbon = closed() ? "open" : "closed"; store.set("ribbon", root.dataset.ribbon); peek(false); },
  set(b) {
    const { key, value } = b.dataset;
    root.dataset[key] = value; store.set(key, value); if (value === "system") delete root.dataset.theme;
    showSettings();
  },
  pen: (b) => choosePen(b.dataset.value),
  "try-pen"() { pick($("#tab-Draw")); if (closed()) peek(true); choosePen("blue"); say("Blue pen. Press Escape to stop drawing."); },
  undo() { sheet.lastElementChild?.remove(); showInk(); },
  clear() { sheet.replaceChildren(); showInk(); },
  replay() {
    const ink = $$(".ink"); if (!ink.length) return;
    ink[0].scrollIntoView({ block: "center", behavior: calm.matches ? "auto" : "smooth" });
    for (const a of ink.flatMap((s) => s.getAnimations({ subtree: true }))) { a.cancel(); a.play(); }
  },
  full(b) {
    const on = root.toggleAttribute("data-full"); choosePen(""); $$("[data-do=full]").forEach((x) => (x.ariaPressed = on));
    const corner = $(".full"); corner.title = corner.ariaLabel = on ? "Leave full page view" : "Full page view"; if (b) corner.focus();
  },
};
document.addEventListener("click", (e) => {
  const b = e.target.closest("[data-do]");
  if (b) act[b.dataset.do](b);
  const book = $(".notebook");
  if (book.open && (!book.contains(e.target) || e.target.closest("a"))) book.open = false;
  if (app.classList.contains("peek") && (!e.target.closest(".ribbon,.tabs,[data-do=try-pen]") || e.target.closest(".tool"))) peek(false);
  if (!e.target.closest(".search")) closeResults();
});
document.addEventListener("keydown", (e) => {
  if (e.key === "Escape") {
    if (root.dataset.pen) choosePen(""); else if (root.hasAttribute("data-full")) act.full(); else if (app.classList.contains("peek")) peek(false);
    if ($(".notebook").open) { $(".notebook").open = false; $(".notebook summary").focus(); }
  }
  if (e.key === "/" && !e.ctrlKey && !e.metaKey && !e.altKey && !e.target.closest("input,textarea") && !root.hasAttribute("data-full")) { e.preventDefault(); box.focus(); }
});

// Search: every word has to occur in the page title, the heading or the text below it.
const box = $("#q"), list = $("#results"), panel = $(".results"), status = $("p", panel);
let entries, chosen = -1;
const plain = (s) => s.normalize("NFD").replace(/\p{M}/gu, "").toLowerCase();
const load = () => (entries ??= fetch("search.json").then((r) => { if (!r.ok) throw r; return r.json(); }).then((all) => all.map(([page, id, title, head, text]) => ({ url: `${page}#${id}`, title, head, text, t: plain(title), h: plain(head), x: plain(text) }))));
function closeResults() { panel.hidden = true; box.ariaExpanded = false; box.removeAttribute("aria-activedescendant"); chosen = -1; }
function choose(i) {
  chosen = i;
  [...list.children].forEach((li, n) => { li.ariaSelected = n === i; if (n === i) { li.scrollIntoView({ block: "nearest" }); box.setAttribute("aria-activedescendant", li.id); } });
}
function marked(el, text, words) {
  const low = plain(text), hits = low.length === text.length ? words : [];
  for (let i = 0; i < text.length;) {
    const next = hits.map((w) => [low.indexOf(w, i), w.length]).filter(([p]) => p >= 0).sort((a, b) => a[0] - b[0] || b[1] - a[1])[0];
    if (!next) { el.append(text.slice(i)); break; }
    const m = document.createElement("mark"); m.textContent = text.slice(next[0], next[0] + next[1]);
    el.append(text.slice(i, next[0]), m); i = next[0] + next[1];
  }
  return el;
}
async function find() {
  const words = plain(box.value).split(/\s+/).filter(Boolean);
  if (!words.length) return closeResults();
  let all;
  try { all = await load(); } catch { entries = undefined; list.replaceChildren(); status.textContent = "The search could not be loaded. Check your connection and type again."; panel.hidden = false; return; }
  if (plain(box.value).split(/\s+/).filter(Boolean).join(" ") !== words.join(" ")) return;
  const score = (e) => words.reduce((s, w) => (e.h.includes(w) || e.t.includes(w) || e.x.includes(w) ? s + (e.h.includes(w) ? 6 : 0) + (e.h.startsWith(w) ? 3 : 0) + (e.t.includes(w) ? 2 : 0) + Math.min(3, e.x.split(w).length - 1) : NaN), 0);
  const found = all.map((e) => [score(e), e]).filter(([s]) => s > 0).sort((a, b) => b[0] - a[0]).slice(0, 12);
  list.replaceChildren(...found.map(([, e], i) => {
    const li = document.createElement("li"); li.role = "option"; li.id = `r${i}`; li.dataset.url = e.url; li.ariaSelected = false;
    const where = document.createElement("small"); where.textContent = e.title === e.head ? "" : e.title;
    const at = Math.max(0, Math.min(...words.map((w) => e.x.indexOf(w)).filter((p) => p >= 0), e.text.length) - 40), from = at ? e.text.indexOf(" ", at) + 1 : 0;
    const start = from >= e.text.length || !words.some((w) => e.x.includes(w)) ? 0 : from;
    li.append(marked(document.createElement("b"), e.head, words), where, marked(document.createElement("p"), `${start ? "… " : ""}${e.text.slice(start).replace(/^(.{110}\S*)\s.*$/s, "$1 …")}`, words));
    return li;
  }));
  status.textContent = found.length ? "" : `Nothing found for “${box.value.trim()}”. Try fewer or shorter words.`;
  panel.hidden = false; box.ariaExpanded = true; choose(found.length ? 0 : -1); if (found.length) say(`${found.length} results`);
}
function go(li) { if (!li) return; const to = li.dataset.url; closeResults(); box.blur(); location.href = to; }
box.onfocus = () => { load().catch(() => (entries = undefined)); if (box.value) find(); };
box.oninput = find;
box.onkeydown = (e) => {
  const n = list.childElementCount;
  if (e.key === "Escape") { e.stopPropagation(); if (panel.hidden) box.blur(); closeResults(); }
  else if (n && !panel.hidden && (e.key === "ArrowDown" || e.key === "ArrowUp")) { e.preventDefault(); choose((chosen + (e.key === "ArrowDown" ? 1 : n - 1)) % n); }
};
$(".search").onsubmit = (e) => { e.preventDefault(); go(list.children[chosen]); };
list.onclick = (e) => go(e.target.closest("li"));

// The page itself
for (const pre of $$("pre")) {
  const wrap = document.createElement("div"), b = document.createElement("button");
  wrap.className = "pre"; b.type = "button"; b.textContent = "Copy"; b.onclick = () => copy(b, pre.textContent.trimEnd());
  pre.replaceWith(wrap); wrap.append(pre, b);
}
for (const c of $$("[data-step]")) { c.checked = store.get(`step.${c.dataset.step}`) === "1"; c.onchange = () => store.set(`step.${c.dataset.step}`, c.checked ? "1" : "0"); }
const openTarget = () => { const d = location.hash.length > 1 && document.getElementById(decodeURIComponent(location.hash.slice(1))); if (d?.tagName === "DETAILS") { d.open = true; d.scrollIntoView(); } };
addEventListener("hashchange", openTarget); openTarget();
if (!calm.matches) {
  const seen = new IntersectionObserver((all) => { for (const { target: v, isIntersecting } of all) if (isIntersecting) v.play().catch(() => {}); else v.pause(); }, { threshold: 0.4 });
  $$("[data-play]").forEach((v) => seen.observe(v));
}
// The page list shows which heading you are at.
const heads = $$("h2[id]");
let waiting;
const here = () => { waiting = 0; const y = app.offsetHeight + 90, last = heads.filter((h) => h.getBoundingClientRect().top < y).at(-1); $$(".pages li li a").forEach((a) => a.classList.toggle("here", !!last && a.hash === `#${last.id}`)); };
addEventListener("scroll", () => (waiting ||= requestAnimationFrame(here)), { passive: true }); here();
