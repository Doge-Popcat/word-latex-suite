#!/usr/bin/env node
/**
 * Convert an Obsidian LaTeX Suite snippet file (data.json -> snippets string)
 * into the Word LaTeX Suite snippet format.
 *
 * Usage:
 *   node tools/convert-obsidian-snippets.mjs <data.json> [out.js]
 *
 * The Obsidian snippet file is JavaScript: `export default [ ... ]`.
 * It is evaluated in a vm sandbox (the file is local and trusted) so that
 * string snippets and function snippets can be told apart.
 */
import fs from "node:fs";
import path from "node:path";
import vm from "node:vm";

const [, , inputPath, outputPathArg] = process.argv;
if (!inputPath) {
  console.error("usage: node tools/convert-obsidian-snippets.mjs <data.json> [out.js]");
  process.exit(2);
}

const data = JSON.parse(fs.readFileSync(inputPath, "utf8"));
const source = data.snippets ?? "";
const sandbox = { require: () => ({ snippetVariables: {} }), console };
let list;
try {
  list = vm.runInNewContext(source.replace(/^\s*export\s+default\s+/, ""), sandbox, {
    timeout: 2000,
  });
} catch (err) {
  console.error("Failed to evaluate snippet source:", err.message);
  process.exit(1);
}
if (!Array.isArray(list)) {
  console.error("Snippet source did not evaluate to an array");
  process.exit(1);
}

const quote = (value) => JSON.stringify(value);
const isRegExp = (value) => Object.prototype.toString.call(value) === "[object RegExp]";

/** Turn one Obsidian snippet into a Word snippet, or null to skip it. */
function classify(snippet) {
  const options = snippet.options ?? "";
  if (options.includes("v")) return null; // visual snippets: not ported (yet)
  if (typeof snippet.replacement === "function") return null; // JS helpers

  let trigger = snippet.trigger;
  if (!(typeof trigger === "string" || isRegExp(trigger))) return null;

  // Regex triggers must be VBScript-compatible: no lookbehind, no grouped lookahead.
  let isRegex = false;
  if (isRegExp(trigger)) {
    if (trigger.source.includes("(?<") || trigger.source.includes("(?=")) return null;
    if (/\bdm$/.test(trigger.source) && trigger.source.includes("\\S")) return null;
    trigger = `/${trigger.source}/${trigger.flags.replace(/[gy]/g, "")}`;
    isRegex = true;
  } else if (/[rR]/.test(options)) {
    // LaTeX Suite marks string triggers as regex through the "r" option.
    isRegex = true;
  }

  let replacement = snippet.replacement;
  if (typeof replacement !== "string") return null;
  const description = typeof snippet.description === "string" ? snippet.description : "";

  const trig = typeof trigger === "string" ? trigger : "";

  // dm / mk: open a Word equation instead of inserting Markdown delimiters.
  if (trig === "dm" && replacement.includes("$$")) {
    const inner = replacement
      .replace(/^\s*\$\$\s*\n?/, "")
      .replace(/\n?\s*\$\$\s*$/, "")
      .trim();
    return { trigger: "dm", replacement: inner || "$0", options: "tA", action: "display", description: description || "Display math" };
  }
  if (trig === "mk" && /^(\\\(|\$)/.test(replacement)) {
    let inner = replacement;
    if (/^\\\(/.test(inner)) inner = inner.replace(/^\\\(/, "").replace(/\\\)\s*$/, "");
    else inner = inner.replace(/^\$/, "").replace(/\$\s*$/, "");
    inner = inner.replace(/^\{\}\$0\{\}$/, "$0");
    return { trigger: "mk", replacement: inner || "$0", options: "tA", action: "inline", description: description || "Inline math" };
  }

  return {
    trigger,
    isRegex,
    replacement,
    options,
    priority: typeof snippet.priority === "number" ? snippet.priority : 0,
    description,
  };
}

const converted = [];
const skipped = [];
for (const snippet of list) {
  if (!snippet || typeof snippet !== "object") continue;
  const result = classify(snippet);
  if (!result) {
    skipped.push(String(snippet.trigger ?? "?"));
    continue;
  }
  // The upstream `exists` snippet uses a broken escape and corrupts "exists".
  if (typeof result.replacement === "string" && result.replacement.includes("exists")) continue;
  // Differential d should be upright/bold like the rest of the suite.
  if (typeof result.replacement === "string" && /^\\int|\\oint|\\iint/.test(result.replacement)) {
    result.replacement = result.replacement.replace(/\, d/g, "\\, \\mathbf{d}");
  }
  converted.push(result);
}

// A symbol macro typed in front of a letter would merge into one command
// ("\ointx"), so give these a trailing space.
const symbolTriggers = new Set(["oint", "iint", "iiint", "\\oint", "\\iint", "\\iiint"]);
for (const snippet of converted) {
  if (typeof snippet.replacement === "string") {
    // Upstream uses "\\," (double backslash) in a few differentials; that is a
    // line break followed by a comma, not a thin space.
    snippet.replacement = snippet.replacement.replace(/\\\\,/g, "\\,");
  }
  // `sum` should give the limits template directly, without a Tab.
  if (snippet.trigger === "sum" || snippet.trigger === "\\sum") {
    snippet.replacement = "\\sum_{${0:i}=${1:1}}^{${2:N}} $3";
    snippet.options = "mA";
  }
  if (
    typeof snippet.trigger === "string" &&
    symbolTriggers.has(snippet.trigger) &&
    typeof snippet.replacement === "string" &&
    !snippet.replacement.endsWith(" ")
  ) {
    snippet.replacement += " ";
  }
}

// Deduplicate: a literal trigger may only have one snippet; regex triggers may repeat.
const seen = new Set();
// Snippets the Obsidian config only has as regex/function variants, but the
// pane needs as plain literals (typed on their own).
const extras = [
  {
    trigger: "int",
    replacement: "\\int_{${0:}}^{${1:}} $2 \\, \\mathbf{d}${3:x} $4",
    options: "mA",
    description: "Integral with differential",
  },
  { trigger: "mu", replacement: "\\mu", options: "mA" },
  { trigger: "nu", replacement: "\\nu", options: "mA" },
  { trigger: "pi", replacement: "\\pi", options: "mA" },
  { trigger: "rho", replacement: "\\rho", options: "mA" },
  { trigger: "tau", replacement: "\\tau", options: "mA" },
  { trigger: "sigma", replacement: "\\sigma", options: "mA" },
  { trigger: "lambda", replacement: "\\lambda", options: "mA" },
  { trigger: "omega", replacement: "\\omega", options: "mA" },
  { trigger: "gamma", replacement: "\\gamma", options: "mA" },
  { trigger: "delta", replacement: "\\delta", options: "mA" },
  { trigger: "theta", replacement: "\\theta", options: "mA" },
  { trigger: ":p", replacement: "\\varphi", options: "mA" },
  { trigger: "simeq", replacement: "\\simeq", options: "mA" },
  { trigger: "exists", replacement: "\\exists", options: "mA" },
  // mhchem bond shorthands: --1 / --2 / --3 / --~ / --= / ---
  { trigger: "--1", replacement: "\\bond{1}", options: "mA" },
  { trigger: "--2", replacement: "\\bond{2}", options: "mA" },
  { trigger: "--3", replacement: "\\bond{3}", options: "mA" },
  { trigger: "--~", replacement: "\\bond{~}", options: "mA" },
  { trigger: "--=", replacement: "\\bond{~=}", options: "mA" },
  { trigger: "---", replacement: "\\bond{~-}", options: "mA" },
  {
    trigger: /([A-Za-z])(\d)/,
    replacement: "[[0]]_{[[1]]}",
    options: "rmA",
    priority: -2,
    description: "Auto letter subscript, e.g. a1 -> a_{1}",
  },
  {
    trigger: /([A-Za-z])_\{(\d+)\}(\d)/,
    replacement: "[[0]]_{[[1]][[2]]}",
    options: "rmA",
    priority: -1,
    description: "Extend a subscript: a_{1}2 -> a_{12}",
  },
];

const unique = [];
for (const s of [...converted, ...extras]) {
  const key = `${typeof s.trigger === "string" ? "s:" + s.trigger : "r:" + s.trigger}|${s.action ?? ""}`;
  if (seen.has(key)) continue;
  seen.add(key);
  unique.push(s);
}

// Priority first (desc), stable otherwise.
unique.forEach((s, i) => (s._i = i));
unique.sort((a, b) => (b.priority ?? 0) - (a.priority ?? 0) || a._i - b._i);

const lines = [
  "// Word LaTeX Suite - default snippets",
  "// Converted from Obsidian LaTeX Suite by artisticat1",
  "//   https://github.com/artisticat1/obsidian-latex-suite",
  "//",
  "// Syntax: {trigger: \"..\", replacement: \"..\", options: \"mA\"}",
  "//   trigger  : literal text, or /regex/ (VBScript flavour)",
  "//   options  : m = math only, t = text only, w = word boundary",
  "//   action   : \"display\" | \"inline\" opens a Word equation",
  "//   $0 $1 ${0:default} are tabstops; [[0]] inserts a regex capture",
  "//   replacement is LaTeX; it is converted to a Word equation on expansion",
  "export default [",
];

for (const s of unique) {
  const fields = [];
  if (s.trigger instanceof RegExp) {
    fields.push(`trigger: /${s.trigger.source}/${s.trigger.flags.replace(/[gy]/g, "")}`);
  } else if (s.isRegex && typeof s.trigger === "string") {
    // Emit a real regex literal: /pattern/flags
    const body = s.trigger.replace(/^\//, "").replace(/\/[a-z]*$/, "");
    const flags = (s.trigger.match(/\/([a-z]*)$/) || [, ""])[1];
    fields.push(`trigger: /${body}/${flags}`);
  } else {
    fields.push(`trigger: ${quote(s.trigger)}`);
  }
  fields.push(`replacement: ${quote(s.replacement)}`);
  if (s.options) fields.push(`options: ${quote(s.options)}`);
  if (s.priority) fields.push(`priority: ${s.priority}`);
  if (s.action) fields.push(`action: ${quote(s.action)}`);
  if (s.description) fields.push(`description: ${quote(s.description)}`);
  lines.push(`  {${fields.join(", ")}},`);
}
lines.push("];", "");

const outputPath = outputPathArg ?? path.join("addin", "snippets", "snippets.js");
fs.writeFileSync(outputPath, lines.join("\n"), "utf8");
console.log(
  `Wrote ${unique.length} snippets to ${outputPath}\nSkipped ${skipped.length}: ${skipped.join(", ")}`,
);


