import fs from "node:fs";
import { DEFAULT_SNIPPETS } from "../dist/src/core/default-snippets.js";
import { sortSnippets, expandAtCaret } from "../dist/src/core/snippet.js";
import { parseLatex, toHtml } from "../dist/src/core/latex.js";

const snippets = sortSnippets(DEFAULT_SNIPPETS);

const regexSamples = [
  { match: (s) => s.includes("dot"), input: "xdot" },
  { match: (s) => s.includes("hat"), input: "xhat" },
  { match: (s) => s.includes("bar"), input: "xbar" },
  { match: (s) => s.includes("vec"), input: "xvec" },
  { match: (s) => s.includes("tilde"), input: "xtilde" },
  { match: (s) => s.includes("beg"), input: " x beg" },
  { match: (s) => s.includes("_\\{"), input: "x_{1}2" },
  { match: (s) => s.includes("int"), input: "xint" },
  { match: (s) => s.includes("\\d"), input: "x1" },
  { match: (s) => s.includes("GREEK"), input: "a1" },
];

function sampleFor(trigger) {
  const src = trigger.source;
  const found = regexSamples.find((entry) => entry.match(src));
  return found ? found.input : null;
}

function escapeHtml(s) {
  return String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

const rows = [];
const problems = [];

for (const snippet of snippets) {
  if (snippet.action) continue;
  const isRegex = snippet.trigger instanceof RegExp;
  const input = isRegex ? sampleFor(snippet.trigger) : snippet.trigger;
  if (!input) continue;

  const expansion = expandAtCaret(input, input.length, snippets);
  const expanded = expansion ? expansion.text : null;
  let preview = "";
  let error = "";

  if (!expansion) {
    error = "no expansion";
  } else {
    if (expanded.includes("$")) error = "leftover $";
    try {
      const nodes = parseLatex(expanded.trim());
      preview = toHtml(nodes);
      const text = preview.replace(/<[^>]+>/g, "").replace(/\s/g, "");
      const templateOnly = /\{\}|_\{\}|\\text\{\}/.test(expanded) && text === "";
      if (!text && !templateOnly) error = error || "empty preview";
    } catch (e) {
      error = "parse error: " + e.message;
    }
  }

  if (error) problems.push({ trigger: String(snippet.trigger), input, expanded, error });
  rows.push({
    trigger: isRegex ? "/" + snippet.trigger.source + "/" : snippet.trigger,
    input,
    expanded,
    preview,
    error,
    options: snippet.options || "",
  });
}

const css = fs.readFileSync("src/taskpane/styles.css", "utf8");
const chunkSize = 50;
const chunks = Math.ceil(rows.length / chunkSize);

for (let c = 0; c < chunks; c++) {
  const part = rows.slice(c * chunkSize, (c + 1) * chunkSize);
  const cards = part
    .map(
      (r) => `<div class="card ${r.error ? "bad" : ""}">
  <div class="head"><code>${escapeHtml(r.trigger)}</code><span class="opt">${escapeHtml(r.options)}</span></div>
  <div class="input">输入 <code>${escapeHtml(r.input)}</code></div>
  <div class="latex"><code>${escapeHtml(r.expanded ?? "")}</code></div>
  <div class="preview">${r.preview || '<span class="err">（占位符，待输入）</span>'}</div>
  ${r.error ? `<div class="err">${escapeHtml(r.error)}</div>` : ""}
</div>`,
    )
    .join("\n");

  const html = `<!doctype html><html><head><meta charset="utf-8"><title>LaTeX Suite audit ${c + 1}</title>
<style>
${css}
body { font-family: "Segoe UI", sans-serif; margin: 14px; background: #fff; }
.grid { display: grid; grid-template-columns: repeat(4, 1fr); gap: 8px; }
.card { border: 1px solid #ddd; border-radius: 8px; padding: 7px; font-size: 12px; }
.card.bad { border-color: #d33; background: #fff5f5; }
.head { display:flex; justify-content:space-between; align-items:center; margin-bottom:3px; }
.head code { font-size: 13px; font-weight: 600; }
.opt { color:#888; font-size:10px; }
.input, .latex { color:#555; margin: 2px 0; word-break: break-all; }
.preview { font-family: var(--math); font-size: 17px; min-height: 26px; padding: 3px 0; }
.err { color:#c00; font-size: 11px; }
h1 { font-size: 17px; }
</style></head><body>
<h1>LaTeX Suite 简写审计 ${c + 1}/${chunks} · 失败 ${problems.length}</h1>
<div class="grid">
${cards}
</div>
</body></html>`;
  fs.writeFileSync(`build/audit-${c + 1}.html`, html, "utf8");
}

fs.writeFileSync("build/audit-problems.json", JSON.stringify(problems, null, 2), "utf8");
console.log(JSON.stringify({ total: rows.length, chunks, problems: problems.length, list: problems }, null, 2));
