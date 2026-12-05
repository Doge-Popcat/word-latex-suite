import { ACCENTS, DELIMS, FUNCTIONS, NARY, SYMBOLS, escapeXml } from "./symbols.js";
const STOP = Symbol("stop");
/** Parse a LaTeX fragment into an AST. */
export function parseLatex(src) {
    return new Parser(src).parseAll();
}
class Parser {
    constructor(src) {
        this.src = src;
        this.pos = 0;
    }
    parseAll() {
        return this.parseSeq(false);
    }
    parseSeq(stopOnRight) {
        const nodes = [];
        while (this.pos < this.src.length) {
            const ch = this.src[this.pos];
            if (ch === "}")
                break;
            if (stopOnRight && this.src.startsWith("\\right", this.pos))
                break;
            if (ch === "\\") {
                const node = this.parseCommand();
                if (node === STOP)
                    break;
                if (Array.isArray(node))
                    nodes.push(...node);
                else if (node)
                    nodes.push(node);
            }
            else if (ch === "{") {
                this.pos++;
                const body = this.parseSeq(false);
                if (this.src[this.pos] === "}")
                    this.pos++;
                nodes.push({ type: "group", body });
            }
            else if (ch === "^" || ch === "_") {
                this.pos++;
                const arg = this.parseArg();
                this.attachScript(nodes, ch, arg);
            }
            else if (ch === "&") {
                this.pos++;
                nodes.push({ type: "cellsep" });
            }
            else if (ch === "~") {
                this.pos++;
                pushText(nodes, " ");
            }
            else if (ch === "\n" || ch === "\r") {
                this.pos++;
                pushText(nodes, " ");
            }
            else {
                this.pos++;
                pushText(nodes, ch);
            }
        }
        return nodes;
    }
    attachScript(nodes, kind, arg) {
        let base = nodes.pop();
        if (base && base.type === "run" && base.text.length > 1) {
            const last = base.text.slice(-1);
            base.text = base.text.slice(0, -1);
            nodes.push(base);
            base = { type: "run", text: last };
        }
        if (base && base.type === "script") {
            if (kind === "^")
                base.sup = arg;
            else
                base.sub = arg;
            nodes.push(base);
            return;
        }
        nodes.push({
            type: "script",
            base: base ? [base] : [],
            sub: kind === "_" ? arg : undefined,
            sup: kind === "^" ? arg : undefined,
        });
    }
    parseArg() {
        this.skipSpaces();
        if (this.pos >= this.src.length)
            return [];
        const ch = this.src[this.pos];
        if (ch === "{") {
            this.pos++;
            const body = this.parseSeq(false);
            if (this.src[this.pos] === "}")
                this.pos++;
            return body;
        }
        if (ch === "\\") {
            const node = this.parseCommand();
            if (!node || node === STOP || Array.isArray(node))
                return [];
            return [node];
        }
        this.pos++;
        return [{ type: "run", text: ch }];
    }
    parseCommand() {
        this.pos++; // backslash
        const name = this.readName();
        switch (name) {
            case "frac":
            case "dfrac":
            case "tfrac": {
                const num = this.parseArg();
                const den = this.parseArg();
                return { type: "frac", num, den };
            }
            case "sqrt": {
                let deg;
                if (this.src[this.pos] === "[") {
                    this.pos++;
                    deg = this.parseUntil("]");
                }
                return { type: "rad", deg, body: this.parseArg() };
            }
            case "text":
            case "textrm":
            case "mbox":
            case "textnormal": {
                const raw = this.readRawGroup();
                return { type: "run", text: raw.replace(/\\ /g, " ").replace(/\\\\/g, " "), style: "text" };
            }
            case "mathrm":
            case "operatorname":
            case "operatorname*": {
                return { type: "group", body: applyStyle(this.parseArg(), "upright") };
            }
            case "mathbf":
            case "bm":
            case "boldsymbol": {
                return { type: "group", body: applyStyle(this.parseArg(), "bold") };
            }
            case "mathbb": {
                return { type: "group", body: applyStyle(this.parseArg(), "double-struck") };
            }
            case "mathcal":
            case "mathscr": {
                return { type: "group", body: applyStyle(this.parseArg(), "script") };
            }
            case "mathfrak": {
                return { type: "group", body: applyStyle(this.parseArg(), "fraktur") };
            }
            case "hat":
            case "widehat":
            case "bar":
            case "overline":
            case "vec":
            case "overrightarrow":
            case "dot":
            case "ddot":
            case "tilde":
            case "widetilde":
            case "underline": {
                const chr = ACCENTS[name];
                if (name === "overline")
                    return { type: "bar", pos: "top", body: this.parseArg() };
                if (name === "underline")
                    return { type: "bar", pos: "bot", body: this.parseArg() };
                return { type: "acc", chr, body: this.parseArg() };
            }
            case "left": {
                const begin = this.readDelimiter();
                const body = this.parseSeq(true);
                if (this.src.startsWith("\\right", this.pos))
                    this.pos += "\\right".length;
                const end = this.readDelimiter();
                return { type: "delim", begin, end, body };
            }
            case "right":
                return STOP;
            case "begin": {
                const env = this.readRawGroup().trim();
                const raw = this.readEnvironment(env);
                return this.buildEnvironment(env, raw);
            }
            case "end":
                this.readRawGroup();
                return null;
            case "bra": {
                return { type: "delim", begin: "⟨", end: "|", body: this.parseArg() };
            }
            case "ket": {
                return { type: "delim", begin: "|", end: "⟩", body: this.parseArg() };
            }
            case "braket": {
                return { type: "delim", begin: "⟨", end: "⟩", body: this.parseArg() };
            }
            case "ce":
            case "pu": {
                return { type: "run", text: this.readRawGroup(), style: "upright" };
            }
            case "cancel":
            case "cancelto": {
                return this.parseArg();
            }
            case "not": {
                return this.parseNot();
            }
            case "quad":
            case "qquad":
            case "enspace":
            case "thinspace":
            case " ":
            case ",":
            case ";":
            case ":":
            case "!": {
                return { type: "run", text: " " };
            }
            case "\\":
                return { type: "rowbreak" };
            case "%":
            case "$":
            case "&":
            case "#":
            case "_":
            case "{":
            case "}":
                return { type: "run", text: name };
            case "|":
                return { type: "run", text: "‖" };
            default:
                break;
        }
        if (NARY[name]) {
            const spec = NARY[name];
            let sub;
            let sup;
            while (this.src[this.pos] === "_" || this.src[this.pos] === "^") {
                const kind = this.src[this.pos];
                this.pos++;
                const arg = this.parseArg();
                if (kind === "_")
                    sub = arg;
                else
                    sup = arg;
            }
            return {
                type: "nary",
                chr: spec.chr,
                sub,
                sup,
                body: this.parseNaryBody(),
                limLoc: spec.limLoc,
            };
        }
        if (name === "lim") {
            let sub;
            if (this.src[this.pos] === "_") {
                this.pos++;
                sub = this.parseArg();
            }
            return { type: "func", name: "lim", sub, body: this.parseNaryBody() };
        }
        if (FUNCTIONS.has(name)) {
            return { type: "run", text: name, style: "upright" };
        }
        if (SYMBOLS[name] !== undefined) {
            return { type: "run", text: SYMBOLS[name] };
        }
        // Unknown macro: keep it visible so the author notices the typo.
        return { type: "run", text: "\\" + name, style: "upright" };
    }
    parseNot() {
        this.skipSpaces();
        if (this.src[this.pos] === "\\") {
            const save = this.pos;
            const node = this.parseCommand();
            const text = node && !Array.isArray(node) && node !== STOP ? node : null;
            if (text && text.type === "run") {
                const map = {
                    "∈": "∉", "=": "≠", "≡": "≢", "⊂": "⊄", "⊆": "⊈", ">": "≯", "<": "≮",
                };
                return { type: "run", text: map[text.text] ?? text.text };
            }
            this.pos = save;
        }
        return { type: "run", text: "¬" };
    }
    parseNaryBody() {
        const nodes = [];
        const stopChars = "+-=<>,;";
        while (this.pos < this.src.length) {
            const ch = this.src[this.pos];
            if (ch === "}" || ch === "&")
                break;
            if (this.src.startsWith("\\right", this.pos) || this.src.startsWith("\\end", this.pos))
                break;
            if (stopChars.includes(ch))
                break;
            if (ch === "\\") {
                const node = this.parseCommand();
                if (node === STOP)
                    break;
                if (Array.isArray(node))
                    nodes.push(...node);
                else if (node)
                    nodes.push(node);
            }
            else if (ch === "^" || ch === "_") {
                this.pos++;
                this.attachScript(nodes, ch, this.parseArg());
            }
            else if (ch === "{") {
                this.pos++;
                const body = this.parseSeq(false);
                if (this.src[this.pos] === "}")
                    this.pos++;
                nodes.push({ type: "group", body });
            }
            else {
                this.pos++;
                pushText(nodes, ch);
            }
        }
        return nodes;
    }
    parseUntil(stopChar) {
        const nodes = [];
        while (this.pos < this.src.length) {
            const ch = this.src[this.pos];
            if (ch === stopChar) {
                this.pos++;
                break;
            }
            if (ch === "\\") {
                const node = this.parseCommand();
                if (node === STOP)
                    break;
                if (Array.isArray(node))
                    nodes.push(...node);
                else if (node)
                    nodes.push(node);
            }
            else if (ch === "{") {
                this.pos++;
                const body = this.parseSeq(false);
                if (this.src[this.pos] === "}")
                    this.pos++;
                nodes.push({ type: "group", body });
            }
            else {
                this.pos++;
                pushText(nodes, ch);
            }
        }
        return nodes;
    }
    readName() {
        const start = this.pos;
        while (this.pos < this.src.length && /[A-Za-z]/.test(this.src[this.pos]))
            this.pos++;
        if (this.pos === start) {
            const ch = this.src[this.pos] ?? "";
            this.pos++;
            return ch;
        }
        return this.src.slice(start, this.pos);
    }
    readRawGroup() {
        this.skipSpaces();
        if (this.src[this.pos] !== "{")
            return "";
        this.pos++;
        const start = this.pos;
        let depth = 1;
        while (this.pos < this.src.length) {
            const ch = this.src[this.pos];
            if (ch === "\\") {
                this.pos += 2;
            }
            else if (ch === "{") {
                depth++;
                this.pos++;
            }
            else if (ch === "}") {
                depth--;
                if (depth === 0) {
                    const text = this.src.slice(start, this.pos);
                    this.pos++;
                    return text;
                }
                this.pos++;
            }
            else {
                this.pos++;
            }
        }
        return this.src.slice(start);
    }
    readDelimiter() {
        this.skipSpaces();
        if (this.pos >= this.src.length)
            return "";
        const ch = this.src[this.pos];
        if (ch === ".") {
            this.pos++;
            return "";
        }
        if (ch === "\\") {
            this.pos++;
            const name = this.readName();
            return DELIMS[name] ?? name;
        }
        this.pos++;
        return ch;
    }
    readEnvironment(env) {
        const endToken = `\\end{${env}}`;
        const idx = this.src.indexOf(endToken, this.pos);
        if (idx === -1) {
            const raw = this.src.slice(this.pos);
            this.pos = this.src.length;
            return raw;
        }
        const raw = this.src.slice(this.pos, idx);
        this.pos = idx + endToken.length;
        return raw;
    }
    buildEnvironment(env, raw) {
        const inner = new Parser(raw).parseAll();
        const rows = [];
        let row = [];
        let cell = [];
        for (const node of inner) {
            if (node.type === "cellsep") {
                row.push(cell);
                cell = [];
            }
            else if (node.type === "rowbreak") {
                row.push(cell);
                rows.push(row);
                row = [];
                cell = [];
            }
            else {
                cell.push(node);
            }
        }
        row.push(cell);
        rows.push(row);
        const wrapped = rows.map((r) => r.map((c) => (c.length ? c : [{ type: "run", text: "" }])));
        const envName = env.toLowerCase();
        switch (envName) {
            case "pmatrix":
                return { type: "matrix", rows: wrapped, begin: "(", end: ")" };
            case "bmatrix":
                return { type: "matrix", rows: wrapped, begin: "[", end: "]" };
            case "Bmatrix":
                return { type: "matrix", rows: wrapped, begin: "{", end: "}" };
            case "vmatrix":
                return { type: "matrix", rows: wrapped, begin: "|", end: "|" };
            case "Vmatrix":
                return { type: "matrix", rows: wrapped, begin: "‖", end: "‖" };
            case "cases":
                return { type: "matrix", rows: wrapped, begin: "{", end: "" };
            default:
                return { type: "matrix", rows: wrapped, begin: "", end: "" };
        }
    }
    skipSpaces() {
        while (this.pos < this.src.length && /\s/.test(this.src[this.pos]))
            this.pos++;
    }
}
function pushText(nodes, text) {
    const last = nodes[nodes.length - 1];
    if (last && last.type === "run" && !last.style) {
        last.text += text;
    }
    else {
        nodes.push({ type: "run", text });
    }
}
function applyStyle(nodes, style) {
    return nodes.map((node) => {
        switch (node.type) {
            case "run":
                return { ...node, style };
            case "group":
                return { type: "group", body: applyStyle(node.body, style) };
            case "frac":
                return { ...node, num: applyStyle(node.num, style), den: applyStyle(node.den, style) };
            case "script":
                return {
                    ...node,
                    base: applyStyle(node.base, style),
                    sub: node.sub ? applyStyle(node.sub, style) : undefined,
                    sup: node.sup ? applyStyle(node.sup, style) : undefined,
                };
            default:
                return node;
        }
    });
}
// ---------------------------------------------------------------- OMML output
const RUN_PROPS = `<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>`;
function runXml(text, style) {
    if (!text)
        return "";
    let rpr = "";
    switch (style) {
        case "text":
            rpr = "<m:rPr><m:nor/></m:rPr>";
            break;
        case "upright":
            rpr = '<m:rPr><m:sty m:val="p"/></m:rPr>';
            break;
        case "bold":
            rpr = '<m:rPr><m:sty m:val="b"/></m:rPr>';
            break;
        case "double-struck":
            rpr = '<m:rPr><m:scr m:val="double-struck"/><m:sty m:val="p"/></m:rPr>';
            break;
        case "script":
            rpr = '<m:rPr><m:scr m:val="script"/></m:rPr>';
            break;
        case "fraktur":
            rpr = '<m:rPr><m:scr m:val="fraktur"/></m:rPr>';
            break;
        default:
            break;
    }
    return `<m:r>${rpr}${RUN_PROPS}<m:t xml:space="preserve">${escapeXml(text)}</m:t></m:r>`;
}
/** Serialize AST nodes to OMML (contents of m:oMath). */
export function toOmml(nodes) {
    return nodes.map(emit).join("");
}
function emit(node) {
    switch (node.type) {
        case "run":
            return runXml(node.text, node.style);
        case "group":
            return toOmml(node.body);
        case "frac":
            return `<m:f><m:num>${toOmml(node.num)}</m:num><m:den>${toOmml(node.den)}</m:den></m:f>`;
        case "rad": {
            if (node.deg && node.deg.length) {
                return `<m:rad><m:radPr/><m:deg>${toOmml(node.deg)}</m:deg><m:e>${toOmml(node.body)}</m:e></m:rad>`;
            }
            return `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${toOmml(node.body)}</m:e></m:rad>`;
        }
        case "script": {
            const base = `<m:e>${toOmml(node.base)}</m:e>`;
            if (node.sub && node.sup) {
                return `<m:sSubSup>${base}<m:sub>${toOmml(node.sub)}</m:sub><m:sup>${toOmml(node.sup)}</m:sup></m:sSubSup>`;
            }
            if (node.sub) {
                return `<m:sSub>${base}<m:sub>${toOmml(node.sub)}</m:sub></m:sSub>`;
            }
            return `<m:sSup>${base}<m:sup>${toOmml(node.sup ?? [])}</m:sup></m:sSup>`;
        }
        case "nary": {
            const hideSub = node.sub && node.sub.length ? "" : '<m:subHide m:val="1"/>';
            const hideSup = node.sup && node.sup.length ? "" : '<m:supHide m:val="1"/>';
            return (`<m:nary><m:naryPr><m:chr m:val="${escapeXml(node.chr)}"/><m:limLoc m:val="${node.limLoc}"/>${hideSub}${hideSup}</m:naryPr>` +
                `<m:sub>${toOmml(node.sub ?? [])}</m:sub><m:sup>${toOmml(node.sup ?? [])}</m:sup><m:e>${toOmml(node.body)}</m:e></m:nary>`);
        }
        case "delim":
            return (`<m:d><m:dPr><m:begChr m:val="${escapeXml(node.begin)}"/><m:endChr m:val="${escapeXml(node.end)}"/></m:dPr>` +
                `<m:e>${toOmml(node.body)}</m:e></m:d>`);
        case "acc":
            return `<m:acc><m:accPr><m:chr m:val="${escapeXml(node.chr)}"/></m:accPr><m:e>${toOmml(node.body)}</m:e></m:acc>`;
        case "bar":
            return `<m:bar><m:barPr><m:pos m:val="${node.pos}"/></m:barPr><m:e>${toOmml(node.body)}</m:e></m:bar>`;
        case "matrix": {
            const cols = Math.max(1, ...node.rows.map((r) => r.length));
            const mc = `<m:mc><m:mcPr><m:count m:val="${cols}"/><m:mcJc m:val="center"/></m:mcPr></m:mc>`;
            const rows = node.rows
                .map((r) => `<m:mr>${r.map((cell) => `<m:e>${toOmml(cell)}</m:e>`).join("")}</m:mr>`)
                .join("");
            const matrix = `<m:m><m:mPr><m:mcs>${mc}</m:mcs></m:mPr>${rows}</m:m>`;
            if (node.begin || node.end) {
                return `<m:d><m:dPr><m:begChr m:val="${escapeXml(node.begin)}"/><m:endChr m:val="${escapeXml(node.end)}"/></m:dPr><m:e>${matrix}</m:e></m:d>`;
            }
            return matrix;
        }
        case "func": {
            const name = node.sub && node.sub.length
                ? `<m:fName><m:limLow><m:e>${runXml(node.name, "upright")}</m:e><m:lim>${toOmml(node.sub)}</m:lim></m:limLow></m:fName>`
                : `<m:fName>${runXml(node.name, "upright")}</m:fName>`;
            return `<m:func><m:funcPr/>${name}<m:e>${toOmml(node.body)}</m:e></m:func>`;
        }
        case "rowbreak":
        case "cellsep":
            return "";
    }
}
const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";
/** Build the WordprocessingML fragment (a single paragraph). */
export function toWordFragment(nodes, display) {
    const inner = toOmml(nodes);
    const math = display
        ? `<m:oMathPara><m:oMath>${inner}</m:oMath></m:oMathPara>`
        : `<m:oMath>${inner}</m:oMath>`;
    return `<w:p xmlns:w="${W_NS}" xmlns:m="${M_NS}">${math}</w:p>`;
}
/**
 * Build a flat OPC package (the format `Word.Range.insertOoxml` expects).
 * A bare `<w:p>` fragment cannot be inserted with COM's InsertXML and is not
 * reliably accepted by Office.js, so we always ship a complete package.
 */
export function toOoxml(nodes, display) {
    const paragraph = toWordFragment(nodes, display)
        .replace(/^<w:p[^>]*>/, "<w:p>")
        .replace(/<\/w:p>$/, "");
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml" pkg:padding="512">
<pkg:xmlData>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
</pkg:xmlData>
</pkg:part>
<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
<pkg:xmlData>
<w:document xmlns:w="${W_NS}" xmlns:m="${M_NS}"><w:body>${paragraph}</w:body></w:document>
</pkg:xmlData>
</pkg:part>
</pkg:package>`;
}
/** Convenience: LaTeX -> WordprocessingML fragment. */
export function latexToOoxml(latex, display) {
    return toOoxml(parseLatex(latex), display);
}
// ---------------------------------------------------------------- HTML preview
/** Render the AST to a small HTML preview (no external typesetting dependency). */
export function toHtml(nodes) {
    return nodes.map(htmlNode).join("");
}
function htmlText(text) {
    return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}
function htmlNode(node) {
    switch (node.type) {
        case "run":
            return `<span class="mr ${node.style ?? ""}">${htmlText(node.text)}</span>`;
        case "group":
            return toHtml(node.body);
        case "frac":
            return `<span class="mf"><span class="mnum">${toHtml(node.num)}</span><span class="mden">${toHtml(node.den)}</span></span>`;
        case "rad": {
            const deg = node.deg && node.deg.length ? `<span class="mdeg">${toHtml(node.deg)}</span>` : "";
            return `<span class="mrad">${deg}√<span class="mradbody">${toHtml(node.body)}</span></span>`;
        }
        case "script": {
            const sup = node.sup && node.sup.length ? `<sup>${toHtml(node.sup)}</sup>` : "";
            const sub = node.sub && node.sub.length ? `<sub>${toHtml(node.sub)}</sub>` : "";
            return `<span class="mscript">${toHtml(node.base)}${sup}${sub}</span>`;
        }
        case "nary": {
            const limits = `<span class="msub">${toHtml(node.sub ?? [])}</span>` +
                `<span class="msup">${toHtml(node.sup ?? [])}</span>`;
            return `<span class="mnary"><span class="mop">${htmlText(node.chr)}</span><span class="mlimits ${node.limLoc}">${limits}</span><span class="mbody">${toHtml(node.body)}</span></span>`;
        }
        case "delim":
            return `<span class="mdelim"><span class="mopen">${htmlText(node.begin)}</span>${toHtml(node.body)}<span class="mclose">${htmlText(node.end)}</span></span>`;
        case "acc":
            return `<span class="macc"><span class="maccbody">${toHtml(node.body)}</span><span class="maccmark">${htmlText(node.chr)}</span></span>`;
        case "bar":
            return `<span class="mbar ${node.pos}">${toHtml(node.body)}</span>`;
        case "matrix": {
            const rows = node.rows
                .map((r) => `<tr>${r.map((c) => `<td>${toHtml(c)}</td>`).join("")}</tr>`)
                .join("");
            return `<span class="mmatrix"><span class="mopen">${htmlText(node.begin)}</span><table>${rows}</table><span class="mclose">${htmlText(node.end)}</span></span>`;
        }
        case "func": {
            const sub = node.sub && node.sub.length ? `<span class="mfuncsub">${toHtml(node.sub)}</span>` : "";
            return `<span class="mfunc"><span class="mfuncname">${htmlText(node.name)}${sub}</span><span class="mfuncbody">${toHtml(node.body)}</span></span>`;
        }
        default:
            return "";
    }
}
