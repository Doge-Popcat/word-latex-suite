import fs from "node:fs";
import path from "node:path";
import { parseLatex, toWordFragment } from "../dist/src/core/latex.js";

const root = path.resolve("build/omml-doc");
fs.rmSync(root, { recursive: true, force: true });
fs.mkdirSync(path.join(root, "_rels"), { recursive: true });
fs.mkdirSync(path.join(root, "word"), { recursive: true });

const samples = [
  ["frac", "\\frac{a}{b}"],
  ["integral", "\\int_{0}^{1} x \\, dx"],
  ["sum", "\\sum_{i=1}^{N} i"],
  ["matrix", "\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}"],
  ["greek", "\\alpha + \\beta = \\gamma"],
  ["accents", "\\hat{x} + \\vec{v} + \\bar{y}"],
  ["sqrt", "\\sqrt[3]{x^{2} + 1}"],
  ["text", "\\text{hello world} + x"],
  ["lim", "\\lim_{x \\to 0} \\frac{\\sin x}{x}"],
  ["inline", "E = mc^{2}"],
];

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const M = "http://schemas.openxmlformats.org/officeDocument/2006/math";

const esc = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

const body = samples
  .map(([, latex]) => {
    const fragment = toWordFragment(parseLatex(latex), true);
    return fragment.replace(/<w:p [^>]*>/, `<w:p><w:r><w:t>${esc(latex)}</w:t></w:r></w:p><w:p>`);
  })
  .join("\n");

const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W}" xmlns:m="${M}"><w:body>
${body}
<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
</w:body></w:document>`;

fs.writeFileSync(
  path.join(root, "[Content_Types].xml"),
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`,
  "utf8",
);

fs.writeFileSync(
  path.join(root, "_rels/.rels"),
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`,
  "utf8",
);

fs.writeFileSync(path.join(root, "word/document.xml"), documentXml, "utf8");
console.log("Wrote build/omml-doc");
