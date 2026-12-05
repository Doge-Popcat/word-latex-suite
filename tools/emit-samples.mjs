import fs from "node:fs";
import path from "node:path";
import { parseLatex, toOoxml } from "../dist/src/core/latex.js";

const samples = [
  { name: "frac", latex: "\\frac{a}{b}", display: true },
  { name: "integral", latex: "\\int_{0}^{1} x \\, dx", display: true },
  { name: "sum", latex: "\\sum_{i=1}^{N} i", display: true },
  { name: "matrix", latex: "\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}", display: true },
  { name: "greek", latex: "\\alpha + \\beta = \\gamma", display: true },
  { name: "accents", latex: "\\hat{x} + \\vec{v} + \\bar{y}", display: true },
  { name: "sqrt", latex: "\\sqrt[3]{x^{2} + 1}", display: true },
  { name: "text", latex: "\\text{hello world} + x", display: true },
  { name: "lim", latex: "\\lim_{x \\to 0} \\frac{\\sin x}{x}", display: true },
  { name: "inline", latex: "E = mc^{2}", display: false },
];

const out = samples.map((sample) => ({
  ...sample,
  ooxml: toOoxml(parseLatex(sample.latex), sample.display),
}));

const dir = path.resolve("build");
fs.mkdirSync(dir, { recursive: true });
fs.writeFileSync(path.join(dir, "samples.json"), JSON.stringify(out, null, 2), "utf8");
console.log(`Wrote ${out.length} OOXML samples to build/samples.json`);
