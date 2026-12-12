import { ACCENTS, DELIMS, FUNCTIONS, NARY, SYMBOLS, escapeXml } from "./symbols.js?v=mxjwv3vm";
import { FLAT_OPC_TEMPLATE } from "./word-flatopc-template.js?v=mxjwv3vm";
function isEmptyNode(node) {
    if (node.type === "run")
        return node.text === "";
    if (node.type === "group")
        return node.body.length === 0;
    return false;
}
const STOP = Symbol("stop");
/** Arrows that mhchem emits (not all are in SYMBOLS). */
const RELATION_ARROWS = {
    longrightleftharpoons: "⇌",
    rightleftharpoons: "⇌",
    leftrightharpoons: "⇋",
    longleftarrow: "⟵",
    longrightarrow: "⟶",
    longleftrightarrow: "⟷",
    rightleftarrows: "⇄",
    leftrightarrows: "⇆",
    rightrightarrows: "⇉",
    leftleftarrows: "⇇",
    uparrow: "↑",
    downarrow: "↓",
    mapsto: "↦",
};
// ---------------------------------------------------------------- mhchem
let mhchemParser = null;
/** Load the vendored mhchem parser (browser/Node ESM). Safe to call twice. */
export async function loadMhchem() {
    if (mhchemParser)
        return;
    try {
        // @ts-ignore vendored at runtime (dist/vendor), not part of the TS project
        const mod = await import("../../vendor/mhchemParser.mjs");
        mhchemParser = mod.mhchemParser ?? mod.default ?? null;
    }
    catch {
        mhchemParser = null;
    }
}
/** Map mhchem bond syntax to the closest Unicode character. */
function bondChar(kind) {
    const key = kind.replace(/\s+/g, "");
    switch (key) {
        case "1":
        case "-":
            return "-";
        case "2":
        case "=":
            return "=";
        case "3":
            return "≡";
        case "~":
            return "~";
        case "~=":
            return "≅";
        case "~-":
            return "≃";
        case "-~-":
            return "≂";
        default:
            return key.replace(/[^=~-]/g, "");
    }
}
/** Remove mhchem's zero-width layout helpers and bond wrappers. */
function cleanMhchem(tex) {
    return tex
        .replace(/\\(?:mskip|mkern|hspace|mspace)\s*[-+]?\d*\.?\d*\s*(?:mu|em|pt)?/g, "")
        .replace(/\\[rl]lap\{([^{}]*)\}/g, "$1")
        .replace(/\\[rl]lap/g, "")
        .replace(/\\(?:raise|lower)\s*[-+]?\d*\.?\d*\s*(?:em|pt|ex)/g, "")
        .replace(/\\vphantom\{[^{}]*\}/g, "")
        .replace(/\\smash\[[a-z]\]\{([^{}]*)\}/g, "$1")
        .replace(/\\smash\{([^{}]*)\}/g, "$1")
        .replace(/\\tripledash/g, "≡")
        .replace(/\\bond\{([^{}]*)\}/g, (_, kind) => bondChar(kind))
        .replace(/\\dbond/g, "=")
        .replace(/\\tbond/g, "≡")
        .replace(/\\sbond/g, "-")
        .replace(/~+/g, "\\ ");
}
function markChem(nodes) {
    return nodes.map((node) => {
        switch (node.type) {
            case "run":
                // Keep pure punctuation/operator runs as math so they do not merge
                // into the surrounding chemistry text.
                return /[A-Za-z0-9]/.test(node.text) ? { ...node, chem: true } : node;
            case "group":
                return { type: "group", body: markChem(node.body) };
            case "frac":
                return { ...node, num: markChem(node.num), den: markChem(node.den) };
            case "rad":
                return { ...node, deg: node.deg ? markChem(node.deg) : undefined, body: markChem(node.body) };
            case "script":
                return {
                    ...node,
                    base: markChem(node.base),
                    sub: node.sub ? markChem(node.sub) : undefined,
                    sup: node.sup ? markChem(node.sup) : undefined,
                };
            case "nary":
                return {
                    ...node,
                    sub: node.sub ? markChem(node.sub) : undefined,
                    sup: node.sup ? markChem(node.sup) : undefined,
                    body: markChem(node.body),
                };
            case "delim":
                return { ...node, body: markChem(node.body) };
            case "matrix":
                return { ...node, rows: node.rows.map((row) => row.map((cell) => markChem(cell))) };
            case "func":
                return {
                    ...node,
                    sub: node.sub ? markChem(node.sub) : undefined,
                    body: markChem(node.body),
                };
            case "acc":
                return { ...node, body: markChem(node.body) };
            case "under":
            case "over":
                return { ...node, body: markChem(node.body), annotation: markChem(node.annotation) };
            case "bar":
                return { ...node, body: markChem(node.body) };
            default:
                return node;
        }
    });
}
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
        // mhchem emits "\mathrm{H}{}_{2}": the "_" attaches to the empty group, so
        // move it onto the preceding run instead.
        if (base && isEmptyNode(base)) {
            const previous = nodes.pop();
            if (previous)
                base = previous;
        }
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
            case "pu":
            case "ce": {
                // mhchem-style chemistry: let the parser add subscripts/charges/units.
                const raw = this.readRawGroup();
                // Bond shorthand: --1 / --2 / --3 / --~ / --= / --- become mhchem bonds.
                // Resonance bonds are mapped to a single glyph; plain bonds are left to
                // mhchem, which draws them properly.
                const withBonds = raw
                    .replace(/---/g, "\\bond{~-}")
                    .replace(/--=/g, "\\bond{~=}")
                    .replace(/--~/g, "\\bond{~}")
                    .replace(/--([123])/g, "\\bond{$1}")
                    .replace(/\\bond\{([^{}]*)\}/g, (_, kind) => kind.indexOf("~") >= 0 ? bondChar(kind) : "\\bond{" + kind + "}");
                if (mhchemParser) {
                    try {
                        let tex = cleanMhchem(mhchemParser.toTex(withBonds, name === "ce" ? "ce" : "pu"));
                        if (name === "pu") {
                            // Word's UnicodeMath turns "m/s" into a stacked fraction; use a
                            // division slash glyph so units stay on one line.
                            tex = tex.replace(/\//g, "∕");
                        }
                        return { type: "group", body: markChem(parseLatex(tex)) };
                    }
                    catch {
                        /* fall through to plain text */
                    }
                }
                const plain = raw.replace(/[_^]\{([^{}]*)\}/g, "$1").replace(/\\ /g, " ");
                return { type: "run", text: plain, style: "text", chem: true };
            }
            case "mathrm":
            case "operatorname":
            case "operatorname*": {
                return { type: "group", body: applyStyle(this.parseArg(), "upright") };
            }
            case "mathrel": {
                return { type: "group", body: this.parseArg() };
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
            case "boxed": {
                return this.parseArg();
            }
            case "cancelto": {
                const annotation = this.parseArg();
                const body = this.parseArg();
                return { type: "over", body, annotation, brace: false };
            }
            case "underset": {
                const annotation = this.parseArg();
                const body = this.parseArg();
                return { type: "under", body, annotation, brace: false };
            }
            case "overset": {
                const annotation = this.parseArg();
                const body = this.parseArg();
                return { type: "over", body, annotation, brace: false };
            }
            case "underbrace":
            case "overbrace": {
                const body = this.parseArg();
                let annotation = [];
                if (this.src[this.pos] === "_" || this.src[this.pos] === "^") {
                    this.pos++;
                    annotation = this.parseArg();
                }
                return {
                    type: name === "underbrace" ? "under" : "over",
                    body,
                    annotation,
                    brace: true,
                };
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
        if (RELATION_ARROWS[name] !== undefined) {
            return { type: "run", text: RELATION_ARROWS[name] };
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
let chemistryFont = "Cambria Math";
let mathFont = "Cambria Math";
/** Font used for ordinary math runs. */
export function setMathFont(font) {
    mathFont = font && font.trim() ? font.trim() : "Cambria Math";
}
/** Font used for mhchem-style \pu{} / \ce{} text. */
export function setChemistryFont(font) {
    chemistryFont = font && font.trim() ? font.trim() : "Cambria Math";
}
function runXml(text, style, chem) {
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
    const font = escapeXml(chem ? chemistryFont : mathFont);
    const fonts = `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}"/></w:rPr>`;
    return `<m:r>${rpr}${fonts}<m:t xml:space="preserve">${escapeXml(text)}</m:t></m:r>`;
}
/** Serialize AST nodes to OMML (contents of m:oMath). */
export function toOmml(nodes) {
    return nodes.map(emit).join("");
}
function emit(node) {
    switch (node.type) {
        case "run":
            return runXml(node.text, node.style, node.chem);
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
            // With no operand body Word would show a dotted placeholder box. Emit a
            // plain operator with its limits instead, so an empty integral/sum is
            // allowed and later typing is ordinary math.
            if (!node.body.length) {
                const base = `<m:r><m:t>${escapeXml(node.chr)}</m:t></m:r>`;
                if (!(node.sub && node.sub.length) && !(node.sup && node.sup.length)) {
                    return base;
                }
                return (`<m:sSubSup><m:sSubSupPr><m:ctrlPr><w:rPr><w:rFonts w:ascii="${escapeXml(mathFont)}" w:hAnsi="${escapeXml(mathFont)}"/><w:i/></w:rPr></m:ctrlPr></m:sSubSupPr>` +
                    `<m:e>${base}</m:e>` +
                    `<m:sub>${node.sub && node.sub.length ? toOmml(node.sub) : ""}</m:sub>` +
                    `<m:sup>${node.sup && node.sup.length ? toOmml(node.sup) : ""}</m:sup>` +
                    `</m:sSubSup>`);
            }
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
        case "under":
        case "over": {
            const under = node.type === "under";
            const chr = under ? "⏟" : "⏞";
            const pos = under ? "bot" : "top";
            const vert = under ? "top" : "bottom";
            const inner = toOmml(node.body);
            const grouped = node.brace === false
                ? inner
                : `<m:groupChr><m:groupChrPr><m:chr m:val="${chr}"/><m:pos m:val="${pos}"/><m:vertJc m:val="${vert}"/></m:groupChrPr>` +
                    `<m:e>${inner}</m:e></m:groupChr>`;
            if (under) {
                return `<m:limLow><m:e>${grouped}</m:e><m:lim>${toOmml(node.annotation)}</m:lim></m:limLow>`;
            }
            return `<m:limUpp><m:e>${grouped}</m:e><m:lim>${toOmml(node.annotation)}</m:lim></m:limUpp>`;
        }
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
 * Build a flat OPC package (the format `insertOoxml` expects).
 *
 * The skeleton comes from Word itself (Range.WordOpenXML of a document with an
 * equation) so the package has exactly the parts, relationships and processing
 * instructions the host produces; only the body is replaced.
 */
export function toOoxml(nodes, display) {
    const paragraph = toWordFragment(nodes, display).replace(/^<w:p[^>]*>/, "<w:p>");
    return FLAT_OPC_TEMPLATE.replace(/^\uFEFF/, "").replace("__BODY__", paragraph);
}
/** Wrap a WordprocessingML paragraph in the Word flat-OPC package skeleton. */
export function wrapPackage(paragraphXml) {
    return FLAT_OPC_TEMPLATE.replace("__BODY__", paragraphXml);
}
/** Convenience: LaTeX -> WordprocessingML fragment. */
export function latexToOoxml(latex, display) {
    return toOoxml(parseLatex(latex), display);
}
// ---------------------------------------------------------------- UnicodeMath
/** UnicodeMath (linear) form, used by the native add-in's inline insertion. */
export function toUnicodeMath(nodes) {
    const merged = mergeTextRuns(nodes);
    let out = "";
    for (let i = 0; i < merged.length; i++) {
        const node = merged[i];
        out += linearNode(node);
        const next = merged[i + 1];
        // Word otherwise swallows the following text run into the subscript; not
        // needed for chemistry scripts, which are already plain Unicode glyphs.
        if (node.type === "script" && !isChemNode(node) && next)
            out += " ";
    }
    return out.replace(/""/g, "");
}
const SUB_DIGITS = "₀₁₂₃₄₅₆₇₈₉";
const SUP_DIGITS = "⁰¹²³⁴⁵⁶⁷⁸⁹";
function toUnicodeScript(text, digits, plus, minus) {
    let out = "";
    for (const ch of text) {
        if (ch >= "0" && ch <= "9")
            out += digits[ch.charCodeAt(0) - 48];
        else if (ch === "+")
            out += plus;
        else if (ch === "-")
            out += minus;
        else
            out += ch;
    }
    return out;
}
function isChemNode(node) {
    switch (node.type) {
        case "run":
            return node.chem === true;
        case "group":
            return node.body.some(isChemNode);
        case "script":
            return node.base.some(isChemNode) || (node.sub ?? []).some(isChemNode) || (node.sup ?? []).some(isChemNode);
        default:
            return false;
    }
}
function plainText(nodes) {
    let out = "";
    for (const node of nodes) {
        if (node.type === "run")
            out += node.text;
        else if (node.type === "group")
            out += plainText(node.body);
        else if (node.type === "script")
            out += plainText(node.base);
    }
    return out;
}
function isTextRun(node) {
    return node.type === "run" && (node.chem === true || node.style === "text");
}
function mergeTextRuns(nodes) {
    const out = [];
    for (const node of nodes) {
        const last = out[out.length - 1];
        if (isTextRun(node) && last && isTextRun(last)) {
            out[out.length - 1] = { ...last, text: last.text + node.text };
            continue;
        }
        out.push(node);
    }
    return out;
}
function linearWrap(value) {
    // Word's UnicodeMath uses parentheses for grouping; braces are literal text.
    return value.length <= 1 ? value : "(" + value + ")";
}
function linearText(text) {
    const trimmed = text.replace(/\s+/g, " ").trim();
    if (!trimmed)
        return "";
    if (!/[A-Za-z]/.test(trimmed))
        return trimmed;
    return '"' + trimmed.replace(/"/g, "") + '"';
}
function linearNode(node) {
    switch (node.type) {
        case "run":
            if (node.chem || node.style === "text")
                return linearText(node.text);
            return node.text;
        case "group":
            return toUnicodeMath(node.body);
        case "frac":
            return linearWrap(toUnicodeMath(node.num)) + "/" + linearWrap(toUnicodeMath(node.den));
        case "rad":
            return "√(" + toUnicodeMath(node.body) + ")";
        case "script": {
            if (isChemNode(node)) {
                // Chemistry: use Unicode sub/superscript glyphs as plain text so Word
                // never shows the grouping braces.
                const base = plainText(node.base);
                const sub = node.sub ? toUnicodeScript(plainText(node.sub), SUB_DIGITS, "₊", "₋") : "";
                const sup = node.sup ? toUnicodeScript(plainText(node.sup), SUP_DIGITS, "⁺", "⁻") : "";
                const combined = base + sub + sup;
                return /[A-Za-z]/.test(combined) ? '"' + combined + '"' : combined;
            }
            const base = toUnicodeMath(node.base);
            const sub = node.sub && node.sub.length ? "_" + linearWrap(toUnicodeMath(node.sub)) : "";
            const sup = node.sup && node.sup.length ? "^" + linearWrap(toUnicodeMath(node.sup)) : "";
            return base + sub + sup;
        }
        case "nary": {
            const sub = node.sub && node.sub.length ? "_" + linearWrap(toUnicodeMath(node.sub)) : "";
            const sup = node.sup && node.sup.length ? "^" + linearWrap(toUnicodeMath(node.sup)) : "";
            const body = toUnicodeMath(node.body).trimStart();
            // Empty operand: emit the operator as literal text so Word does not
            // create a nary with an empty (dotted) operand slot.
            if (!body)
                return (sub || sup) ? node.chr + sub + sup : '"' + node.chr + '"';
            // Exactly one space before the operand; extra spaces make Word bind the
            // space as the operand and leave an empty nary slot behind.
            return node.chr + sub + sup + " " + body;
        }
        case "delim":
            return node.begin + toUnicodeMath(node.body) + node.end;
        case "matrix": {
            const rows = node.rows
                .map((row) => row.map((cell) => toUnicodeMath(cell)).join("&"))
                .join("@");
            // Word builds a bracketless matrix from ■(...); wrap it in the original
            // delimiters so inline matrices keep their parentheses/brackets.
            return node.begin + "■(" + rows + ")" + node.end;
        }
        case "func": {
            const sub = node.sub && node.sub.length ? "_" + linearWrap(toUnicodeMath(node.sub)) : "";
            return node.name + sub + "(" + toUnicodeMath(node.body) + ")";
        }
        case "acc":
            return toUnicodeMath(node.body) + node.chr;
        case "under":
        case "over":
            // Inline UnicodeMath cannot express a brace; main.ts forces the OMML
            // path for these formulas, so this is only a fallback.
            return toUnicodeMath(node.body);
        case "bar":
            return toUnicodeMath(node.body);
        default:
            return "";
    }
}
// ---------------------------------------------------------------- HTML preview
/** Render the AST to a small HTML preview (no external typesetting dependency). */
export function toHtml(nodes) {
    return nodes.map(htmlNode).join("");
}
function htmlText(text) {
    return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}
/** Map ASCII to Unicode math alphanumerics for the preview (mathbb/mathcal). */
function styledPreview(text, style) {
    if (!style || (style !== "double-struck" && style !== "script"))
        return text;
    const doubleStruck = {
        C: "ℂ", H: "ℍ", N: "ℕ", P: "ℙ", Q: "ℚ", R: "ℝ", Z: "ℤ",
    };
    const script = {
        B: "ℬ", E: "ℰ", F: "ℱ", H: "ℋ", I: "ℐ", L: "ℒ", M: "ℳ", R: "ℛ",
    };
    let out = "";
    for (const ch of text) {
        const code = ch.codePointAt(0) ?? 0;
        if (style === "double-struck") {
            if (doubleStruck[ch])
                out += doubleStruck[ch];
            else if (code >= 65 && code <= 90)
                out += String.fromCodePoint(0x1d538 + (code - 65));
            else if (code >= 97 && code <= 122)
                out += String.fromCodePoint(0x1d552 + (code - 97));
            else if (code >= 48 && code <= 57)
                out += String.fromCodePoint(0x1d7d8 + (code - 48));
            else
                out += ch;
        }
        else {
            if (script[ch])
                out += script[ch];
            else if (code >= 65 && code <= 90)
                out += String.fromCodePoint(0x1d49c + (code - 65));
            else if (code >= 97 && code <= 122)
                out += String.fromCodePoint(0x1d4b6 + (code - 97));
            else
                out += ch;
        }
    }
    return out;
}
function htmlNode(node) {
    switch (node.type) {
        case "run":
            return `<span class="mr ${node.style ?? ""} ${node.chem ? "chem" : ""}"${node.chem ? ` style="font-family: ${htmlText(chemistryFont)}"` : ""}>${htmlText(styledPreview(node.text, node.style))}</span>`;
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
            const sub = `<span class="msub">${toHtml(node.sub ?? [])}</span>`;
            const sup = `<span class="msup">${toHtml(node.sup ?? [])}</span>`;
            const op = `<span class="mop">${htmlText(node.chr)}</span>`;
            if (node.limLoc === "undOvr") {
                return `<span class="mnary undOvr"><span class="mstack">${sup}${op}${sub}</span><span class="mbody">${toHtml(node.body)}</span></span>`;
            }
            return `<span class="mnary subSup">${op}<span class="mlimits">${sub}${sup}</span><span class="mbody">${toHtml(node.body)}</span></span>`;
        }
        case "delim":
            return `<span class="mdelim"><span class="mopen">${htmlText(node.begin)}</span>${toHtml(node.body)}<span class="mclose">${htmlText(node.end)}</span></span>`;
        case "acc":
            return `<span class="macc"><span class="maccbody">${toHtml(node.body)}</span><span class="maccmark">${htmlText(node.chr)}</span></span>`;
        case "under":
        case "over": {
            const brace = node.type === "under" ? "⏟" : "⏞";
            const cls = node.type === "under" ? "munder" : "mover";
            const ann = node.annotation.length ? toHtml(node.annotation) : "";
            const braceMarkup = node.brace === false ? "" : `<span class="${cls}brace">${brace}</span>`;
            return `<span class="${cls}"><span class="${cls}body">${toHtml(node.body)}</span>` +
                `${braceMarkup}<span class="${cls}ann">${ann}</span></span>`;
        }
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
