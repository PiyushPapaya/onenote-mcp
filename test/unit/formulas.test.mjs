import assert from "node:assert/strict";
import test from "node:test";
import { composeBody, composeTranscript } from "../../dist/content/compose.js";
import { parsePageHtml } from "../../dist/content/html.js";
import { escapeFormulas } from "../../dist/onenote/write.js";

const read = (body) => parsePageHtml(`<html><body><div>${body}</div></body></html>`).markdown.replace(/\s+/g, " ").trim();
const letters = (s) => [...s].map((c) => `<mi>${c}</mi>`).join("");
const decode = (s) => s.replace(/&(amp|lt|gt);/g, (_, n) => ({ amp: "&", lt: "<", gt: ">" })[n]);

test("formula text is escaped twice for Graph, however often it passes the writer", () => {
  const html = composeBody("Aus $x < 1$ folgt", "markdown");
  assert.match(html, /<mo>&amp;lt;<\/mo>/);
  assert.match(html, /<\/math>(?:&nbsp;|&#xa0;|\u00a0)folgt/);
  assert.equal(escapeFormulas(html), html);
  assert.equal(
    escapeFormulas("<p>a &lt; b</p><math><mo>&lt;</mo><mo>&amp;</mo></math>"),
    "<p>a &lt; b</p><math><mo>&amp;lt;</mo><mo>&amp;amp;</mo></math>",
  );
});

test("markup in the text of a transcript's formula is still text after Graph's first decoding", () => {
  for (const tex of ["\\text{<img src=x>}", "\\text{\\&lt;img src=x\\&gt;}"]) {
    assert.doesNotMatch(decode(escapeFormulas(composeTranscript(`$${tex}$`))), /<img/);
  }
});

test("scripts, fractions and roots get a formula element of their own; a sum keeps its operand, a matrix its bracket", () => {
  const groups = (tex) => composeBody(`$${tex}$`, "markdown").match(/<math.*?<\/math>/g).map((m) => m.replace(/<[^>]+>/g, ""));
  assert.deepEqual(groups("x = \\frac{\\pi}{2} + k"), ["x=", "&#x3c0;2", "+k"]);
  assert.deepEqual(groups("\\sum_{k=1}^{n} k^2"), ["&#x2211;k=1nk2"]);
  assert.deepEqual(groups("f = \\begin{cases} 1 & x \\end{cases}"), ["f=", "{1x"]);
  assert.deepEqual(groups("f(x) = f(x_0) + 1"), ["f(x)=f", "x0", "+1"]);
  const nested = composeBody("$g(f(x_0)) \\binom{n}{k}$", "markdown");
  assert.equal(nested.match(/<mfenced open="\(" close="\)"><mrow>/g).length, 3);
  assert.match(nested, /<mfenced[^>]*><mrow><mi>f<\/mi><mfenced/);
});

test("read: a formula that Graph sends with brackets as attributes is not taken for a missing one", async () => {
  const { completeMath } = await import("../../dist/content/desktop-math.js");
  const math = (s) => `<math xmlns="http://www.w3.org/1998/Math/MathML">${s}</math>`;
  const graph = [math('<mi>f</mi><mfenced><mi>x</mi></mfenced>'), math("<mi>f</mi><mo>(</mo><mi>x</mi><mo>)</mo>")];
  const html = `<html><body>${graph.map((m, i) => `<p>${i} ${m} end</p>`).join("")}</body></html>`;
  const xml = [0, 1].map((i) => `<one:T><![CDATA[${i} <!--[if mathML]>${graph[1]}<![endif]--> end]]></one:T>`).join("");
  assert.equal(completeMath(html, xml), html);
});

test("an overline is written as an accent, a list keeps its start number", () => {
  assert.match(composeBody("$0{,}\\overline{27}$", "markdown"), /<mover><mn>27<\/mn><mo>(?:\u00af|&#xaf;)<\/mo><\/mover>/);
  assert.match(composeBody("3. drei\n4. vier", "markdown"), /<ol>\s*<li value="3">drei/);
});

test("read: brackets, functions, bars and fractions as Graph sends them", () => {
  const cases = [
    [`<mfenced open=""><mrow><mi>n</mi><mo fence="false">(</mo><mi>n</mi><mo>+</mo><mn>1</mn></mrow></mfenced>`, "$n \\left(n + 1\\right)$"],
    [`<msup><mrow>${letters("sin")}</mrow><mn>2</mn></msup><mo>&#160;</mo><mi>x</mi>`, "$\\sin^{2} x$"],
    [`${letters("arccos")}<mo>&#160;</mo><mfrac><mi>x</mi></mfrac><mi>r</mi>`, "$\\arccos \\frac{x}{r}$"],
    ["<mover><mn>27</mn><mo>\u00af</mo></mover>", "$\\overline{27}$"],
    ['<mfenced open="{" close=""><mrow><mi>x</mi><mo>|</mo></mrow></mfenced><msup><mi>x</mi><mn>2</mn></msup><mfenced open="" close="}"><mrow><mo>&lt;</mo><mn>2</mn></mrow></mfenced>', "$\\{ x | x^{2} < 2 \\}$"],
    ['<mfenced><mrow><mfrac linethickness="0"><mrow><mi>n</mi><mo>+</mo><mn>1</mn></mrow><mi>k</mi></mfrac></mrow></mfenced>', "$\\binom{n + 1}{k}$"],
    ["<munder><mi>Z</mi><mo>_</mo></munder>", "$\\underline{Z}$"],
    ["<mo>\ufdd0</mo><mi>x</mi><mo>\ufdee</mo><mn>2</mn><mo>\ufdef</mo>", "$\\frac{x}{2}$"],
  ];
  for (const [mathml, want] of cases) assert.equal(read(`<p><math>${mathml}</math></p>`), want);
});

test("read: a formula that is a whole list item is not shown a second time beside the list", () => {
  const f = "<math><mi>a</mi><mo>=</mo><mi>b</mi></math>";
  assert.equal(read(`${f}<ul><li>${f}</li></ul>`).split("a = b").length, 2);
  assert.equal(read(`${f}<p>Text</p>`), "$a = b$ Text");
  assert.equal(read('<ol><li value="7">sieben</li></ol>'), "7. sieben");
});
