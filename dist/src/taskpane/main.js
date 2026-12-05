import { DEFAULT_SNIPPETS } from "../core/default-snippets.js?v=mxabecq4";
import { expandAtCaret, nextTabstop, sortSnippets } from "../core/snippet.js?v=mxabecq4";
import { loadMhchem, parseLatex, setChemistryFont, toHtml, toUnicodeMath, toWordFragment, } from "../core/latex.js?v=mxabecq4";
import { bytesToBase64, equationDocx } from "../core/docx.js?v=mxabecq4";
setChemistryFont(localStorage.getItem("ls-chemistry-font") || "Cambria Math");
void loadMhchem();
const snippets = sortSnippets(DEFAULT_SNIPPETS);
const BUILD = "b32";
const input = document.getElementById("input");
const preview = document.getElementById("preview");
const statusEl = document.getElementById("status");
const insertBtn = document.getElementById("insert");
const convertBtn = document.getElementById("convert");
const modeInline = document.getElementById("mode-inline");
const modeDisplay = document.getElementById("mode-display");
const instantEl = document.getElementById("instant");
let mode = "inline";
let instant = localStorage.getItem("ls-instant") !== "0";
let tabstops = [];
let tabIndex = -1;
let lastValue = "";
let officeReady = false;
let renderQueued = false;
function setStatus(message, isError = false) {
    statusEl.textContent = message;
    statusEl.classList.toggle("error", isError);
}
function setMode(next) {
    mode = next;
    modeInline.classList.toggle("is-active", next === "inline");
    modeDisplay.classList.toggle("is-active", next === "display");
}
function scheduleRender() {
    if (renderQueued)
        return;
    renderQueued = true;
    requestAnimationFrame(() => {
        renderQueued = false;
        render();
    });
}
function render() {
    const latex = input.value.trim();
    if (!latex) {
        preview.innerHTML = "";
        return;
    }
    try {
        preview.innerHTML = toHtml(parseLatex(latex));
    }
    catch (error) {
        preview.textContent = "解析失败";
        console.error(error);
    }
}
const hostBridge = window.chrome && window.chrome.webview ? window.chrome.webview : null;
let applying = false;
/** Replace the whole input while keeping the browser undo stack usable. */
function replaceInput(text, caret) {
    input.focus();
    input.setSelectionRange(0, input.value.length);
    applying = true;
    try {
        let inserted = false;
        try {
            inserted = document.execCommand("insertText", false, text);
        }
        catch {
            inserted = false;
        }
        if (!inserted)
            input.value = text;
    }
    finally {
        applying = false;
    }
    input.setSelectionRange(caret, caret);
}
function selectTabstop(tabstop) {
    input.focus();
    input.setSelectionRange(tabstop.start, tabstop.end);
}
function applyExpansion(expansion, suffix = "") {
    if (!expansion)
        return;
    if (expansion.action) {
        setMode(expansion.action);
        replaceInput(expansion.text + suffix, expansion.caret);
        lastValue = input.value;
        tabstops = [];
        tabIndex = -1;
        setStatus(expansion.action === "display"
            ? "行间公式模式：输入内容后按 Enter"
            : "行内公式模式：输入内容后按 Enter");
        scheduleRender();
        return;
    }
    replaceInput(expansion.text + suffix, expansion.caret);
    lastValue = input.value;
    tabstops = expansion.tabstops;
    tabIndex = tabstops.length ? tabstops[0].index : -1;
    if (tabstops.length) {
        selectTabstop(tabstops[0]);
        setStatus(`${expansion.snippet.trigger.toString()} → ${tabstops.length} 个占位符，Tab 跳转`);
    }
    else {
        input.setSelectionRange(expansion.caret, expansion.caret);
        setStatus(`${expansion.snippet.trigger.toString()} 已展开`);
    }
    scheduleRender();
}
/** Snippets with the `A` option (or an action) expand without pressing Tab. */
/**
 * 默认立即展开；只把会与普通单词冲突的触发词排除在外。
 * 修改方式：
 *   1. 直接改下面的数组，然后重新构建；或
 *   2. 在面板控制台执行
 *      localStorage.setItem("ls-instant-exceptions", JSON.stringify(["par"]))
 *      再刷新面板。
 */
const INSTANT_EXCEPTIONS = new Set((() => {
    try {
        const stored = localStorage.getItem("ls-instant-exceptions");
        if (stored)
            return JSON.parse(stored);
    }
    catch {
        /* ignore */
    }
    return ["par", "paab"];
})());
function isAutoSnippet(snippet) {
    if (snippet.action)
        return true;
    const trigger = typeof snippet.trigger === "string" ? snippet.trigger : "";
    if (INSTANT_EXCEPTIONS.has(trigger))
        return false;
    return true;
}
/** Bond shorthands (--1, --2, ...) are only valid inside \ce{}/\pu{}. */
function isBondTrigger(snippet) {
    return typeof snippet.trigger === "string" && snippet.trigger.startsWith("--");
}
/** True while the caret is inside \ce{...} or \pu{...} (mhchem keeps raw text). */
function insideChem(value, caret) {
    const before = value.slice(0, caret);
    for (const command of ["\\ce{", "\\pu{"]) {
        const at = before.lastIndexOf(command);
        if (at < 0)
            continue;
        let depth = 1;
        for (let i = at + command.length; i < before.length; i++) {
            if (before[i] === "{")
                depth++;
            else if (before[i] === "}")
                depth--;
            if (depth === 0)
                break;
        }
        if (depth > 0)
            return true;
    }
    return false;
}
function adjustTabstops(editStart, removed, inserted) {
    if (!tabstops.length)
        return;
    const delta = inserted - removed;
    tabstops = tabstops.map((tabstop) => {
        if (tabstop.start >= editStart + removed) {
            return { ...tabstop, start: tabstop.start + delta, end: tabstop.end + delta };
        }
        if (tabstop.start <= editStart && tabstop.end >= editStart) {
            return { ...tabstop, end: Math.max(tabstop.start, tabstop.end + delta) };
        }
        return tabstop;
    });
}
input.addEventListener("input", () => {
    const value = input.value;
    if (applying) {
        lastValue = value;
        return;
    }
    let prefix = 0;
    while (prefix < lastValue.length && prefix < value.length && lastValue[prefix] === value[prefix]) {
        prefix++;
    }
    let suffix = 0;
    while (suffix < lastValue.length - prefix &&
        suffix < value.length - prefix &&
        lastValue[lastValue.length - 1 - suffix] === value[value.length - 1 - suffix]) {
        suffix++;
    }
    const removed = lastValue.length - prefix - suffix;
    const inserted = value.length - prefix - suffix;
    adjustTabstops(prefix, removed, inserted);
    lastValue = value;
    // Typing outside the active placeholder ends the snippet.
    if (tabstops.length && !caretInTabstop()) {
        tabstops = [];
        tabIndex = -1;
    }
    if (inserted > 0 && removed === 0) {
        if (!tryInstantExpand())
            autoExpand();
    }
    if (!value) {
        tabstops = [];
        tabIndex = -1;
    }
    scheduleRender();
});
/**
 * Optional "instant" mode: expand as soon as a literal trigger is complete,
 * without waiting for a space or Tab.
 */
function tryInstantExpand() {
    if (!instant)
        return false;
    const value = input.value;
    const caret = input.selectionStart ?? value.length;
    if (caret === 0)
        return false;
    if (value[caret - 1] === "/" && tryFractionSugar())
        return true;
    const expansion = expandAtCaret(value, caret, snippets);
    if (!expansion || !isAutoSnippet(expansion.snippet))
        return false;
    // Bond shorthands (--1, --2, ...) only work inside \ce{}/\pu{}; every other
    // snippet only works outside a chemistry group.
    const bond = isBondTrigger(expansion.snippet);
    if (insideChem(value, caret) !== bond)
        return false;
    const start = expansion.matchStart;
    // Do not expand a match that a longer literal trigger could still extend
    // (typing "iint" must not expand before the final "t" of "iiint").
    const matched = value.slice(start, caret);
    const extendable = snippets.some((snippet) => typeof snippet.trigger === "string" &&
        snippet.trigger.length > matched.length &&
        snippet.trigger.startsWith(matched));
    if (extendable)
        return false;
    applyExpansion(expansion);
    return true;
}
/** True while the caret sits inside the placeholder currently being edited. */
function caretInTabstop() {
    if (!tabstops.length)
        return false;
    const current = tabstops.find((tabstop) => tabstop.index === tabIndex);
    if (!current)
        return false;
    const caret = input.selectionStart ?? 0;
    return caret >= current.start && caret <= current.end;
}
// Leaving the active placeholder ends the snippet: stale ranges must not block
// later expansions.
document.addEventListener("selectionchange", () => {
    if (document.activeElement !== input || !tabstops.length)
        return;
    if (!caretInTabstop()) {
        tabstops = [];
        tabIndex = -1;
    }
});
/**
 * `1//2` → `\frac{1}{2}`: when `//` is typed right after a token, take that
 * token as the numerator. With a space before `//` the token stays outside.
 */
function tryFractionSugar() {
    const value = input.value;
    const caret = input.selectionStart ?? value.length;
    const match = /([A-Za-z0-9]|\{[^{}]*\})\/\/$/.exec(value.slice(0, caret));
    if (!match)
        return false;
    const token = match[1];
    const start = caret - 2 - token.length;
    const replacement = `\\frac{${token}}{}`;
    input.value = value.slice(0, start) + replacement + value.slice(caret);
    lastValue = input.value;
    tabstops = [];
    tabIndex = -1;
    const caretPos = start + replacement.length - 1;
    input.setSelectionRange(caretPos, caretPos);
    setStatus(`${token}// → \\frac{${token}}{}`);
    scheduleRender();
    return true;
}
/**
 * LaTeX Suite style "type and it becomes math" behaviour:
 *  - typing a space after a snippet trigger expands it (the space is eaten);
 *  - triggers that end in punctuation (`//`, `_`, `->`, ...) expand as soon as
 *    that character is typed.
 */
function autoExpand() {
    if (caretInTabstop())
        return;
    const value = input.value;
    const caret = input.selectionStart ?? value.length;
    if (caret === 0)
        return;
    if (insideChem(value, caret))
        return;
    const last = value[caret - 1];
    if (last === "/" && tryFractionSugar())
        return;
    if (last === " ") {
        const before = value.slice(0, caret - 1);
        const expansion = expandAtCaret(before, before.length, snippets);
        if (expansion && isAutoSnippet(expansion.snippet) && !isBondTrigger(expansion.snippet)) {
            applyExpansion(expansion, value.slice(caret));
            return;
        }
    }
    if (/^[^A-Za-z0-9\s]$/.test(last)) {
        const expansion = expandAtCaret(value, caret, snippets);
        if (expansion && isAutoSnippet(expansion.snippet) && !isBondTrigger(expansion.snippet)) {
            const trigger = expansion.snippet.trigger;
            if (typeof trigger === "string" && trigger.endsWith(last)) {
                applyExpansion(expansion);
            }
        }
    }
}
input.addEventListener("keydown", (event) => {
    const key = event.key;
    const caret = input.selectionStart ?? input.value.length;
    if (key === "Tab") {
        event.preventDefault();
        if (tabstops.length) {
            const next = nextTabstop(tabstops, tabIndex, event.shiftKey);
            if (next) {
                tabIndex = next.index;
                selectTabstop(next.tabstop);
                return;
            }
            // Snippet finished: do not run another expansion from the same Tab.
            tabstops = [];
            tabIndex = -1;
            return;
        }
        if (event.shiftKey)
            return;
        if (tryFractionSugar())
            return;
        const expansion = expandAtCaret(input.value, caret, snippets);
        if (expansion && !isBondTrigger(expansion.snippet) && !insideChem(input.value, caret)) {
            applyExpansion(expansion);
            return;
        }
        input.setRangeText("  ", caret, caret, "end");
        lastValue = input.value;
        scheduleRender();
        return;
    }
    if (key === "Enter") {
        event.preventDefault();
        // "dm" / "mk" on their own switch mode instead of inserting the letters.
        const whole = expandAtCaret(input.value, input.value.length, snippets);
        if (whole && whole.action && whole.text === "") {
            applyExpansion(whole);
            return;
        }
        void insertEquation(event.ctrlKey || event.metaKey ? "display" : mode);
        return;
    }
    if (key === "Escape") {
        event.preventDefault();
        input.value = "";
        lastValue = "";
        tabstops = [];
        tabIndex = -1;
        setStatus("已清空");
        scheduleRender();
    }
});
modeInline.addEventListener("click", () => setMode("inline"));
modeDisplay.addEventListener("click", () => setMode("display"));
instantEl.checked = instant;
instantEl.addEventListener("change", () => {
    instant = instantEl.checked;
    localStorage.setItem("ls-instant", instant ? "1" : "0");
});
insertBtn.addEventListener("click", () => void insertEquation(mode));
convertBtn.addEventListener("click", () => void convertSelection());
function errorText(error) {
    if (error instanceof Error)
        return error.message;
    return String(error);
}
/** Insert an equation at the current selection, as native Word OMML. */
async function insertAtSelection(latex, display) {
    const fragment = toWordFragment(parseLatex(latex), display);
    // Inline equations must be inserted at run level; a .docx always brings a
    // paragraph, which would turn inline math into its own line. Try the OOXML
    // route first for inline, and fall back to the .docx when the host refuses.
    if (!display) {
        const inline = fragment.replace(/^<w:p[^>]*>/, "").replace(/<\/w:p>$/, "");
        try {
            await Word.run(async (context) => {
                context.document.getSelection().insertOoxml(inline, "Replace");
                await context.sync();
            });
            return;
        }
        catch (error) {
            console.warn("inline insertOoxml failed", error);
        }
    }
    // insertFileFromBase64 is reliable for block-level equations, so wrap the
    // OMML in a tiny .docx.
    const base64 = bytesToBase64(equationDocx(fragment, display));
    try {
        await Word.run(async (context) => {
            const selection = context.document.getSelection();
            selection.insertFileFromBase64(base64, "Replace");
            await context.sync();
            // The inserted .docx ends with an empty paragraph: move the caret to its
            // start so it is outside the equation and normal typing works.
            try {
                const last = context.document.body.paragraphs.getLast();
                last.getRange("Start").select();
                await context.sync();
            }
            catch {
                // Leave Word's default selection if the host lacks these APIs.
            }
            try {
                // Best effort: ask Word to activate the document window.
                context.document.activate?.();
                await context.sync();
            }
            catch {
                // Not available in every host.
            }
        });
        // Release the pane's focus, then re-select a few times: some WebView2
        // builds hand the keyboard back only after the pane loses focus.
        document.activeElement?.blur();
        for (const delay of [50, 300, 800]) {
            setTimeout(() => {
                void Word.run(async (context) => {
                    try {
                        const last = context.document.body.paragraphs.getLast();
                        last.getRange("Start").select();
                        await context.sync();
                    }
                    catch {
                        // ignore
                    }
                });
            }, delay);
        }
        return;
    }
    catch (error) {
        console.warn("selection.insertFileFromBase64 failed", error);
    }
    await Word.run(async (context) => {
        context.document.body.insertFileFromBase64(base64, "End");
        await context.sync();
    });
}
async function insertEquation(target) {
    if (!officeReady && !hostBridge) {
        setStatus("请在 Word 中打开此加载项后再插入", true);
        return;
    }
    const latex = input.value.trim();
    if (!latex) {
        setStatus("先输入一个 LaTeX 公式", true);
        return;
    }
    // VSTO host: hand the formula to the native add-in, which inserts it and
    // gives the keyboard back to the document.
    if (hostBridge) {
        try {
            const display = target === "display";
            const fragment = toWordFragment(parseLatex(latex), display);
            const base64 = bytesToBase64(equationDocx(fragment, display));
            const linear = toUnicodeMath(parseLatex(latex));
            hostBridge.postMessage({ type: "insert", latex, linear, display, docx: base64 });
            input.value = "";
            lastValue = "";
            tabstops = [];
            tabIndex = -1;
            setStatus("已发送到 Word");
            scheduleRender();
        }
        catch (error) {
            console.error(error);
            setStatus(`插入失败：${errorText(error)}`, true);
        }
        return;
    }
    // Hand focus back to the document before inserting.
    input.blur();
    document.activeElement?.blur();
    try {
        await insertAtSelection(latex, target === "display");
        input.value = "";
        lastValue = "";
        tabstops = [];
        tabIndex = -1;
        setStatus(target === "display"
            ? "已插入行间公式（若光标不响应，请点一下文档）"
            : "已插入行内公式（若光标不响应，请点一下文档）");
        scheduleRender();
    }
    catch (error) {
        console.error(error);
        setStatus(`插入失败：${errorText(error)}`, true);
    }
}
async function convertSelection() {
    if (!officeReady) {
        setStatus("请在 Word 中打开此加载项", true);
        return;
    }
    try {
        const selected = await Word.run(async (context) => {
            const range = context.document.getSelection();
            range.load("text");
            await context.sync();
            return String(range.text ?? "");
        });
        if (!selected.trim()) {
            setStatus("请先在文档中选中 LaTeX 文本", true);
            return;
        }
        await insertAtSelection(selected.trim(), false);
        setStatus("已把选中的 LaTeX 转换为 Word 公式");
    }
    catch (error) {
        console.error(error);
        setStatus(`转换失败：${errorText(error)}`, true);
    }
}
// ---------------------------------------------------------------- bootstrap
const selfTest = expandAtCaret("iiint", 5, snippets)?.text ?? "无";
const readyStatus = `${snippets.length} 条片段 · ${BUILD} · 自检 iiint→${selfTest}`;
setStatus(readyStatus);
if (hostBridge) {
    hostBridge.addEventListener("message", (event) => {
        const data = event && event.data ? event.data : null;
        if (!data || data.type !== "open")
            return;
        setMode(data.mode === "display" ? "display" : "inline");
        if (data.chemFont) {
            setChemistryFont(String(data.chemFont));
            localStorage.setItem("ls-chemistry-font", String(data.chemFont));
        }
        input.value = "";
        lastValue = "";
        tabstops = [];
        tabIndex = -1;
        input.focus();
        setStatus(data.mode === "display" ? "行间公式：输入后按 Enter" : "行内公式：输入后按 Enter");
        scheduleRender();
    });
    hostBridge.postMessage({ type: "ready" });
    setStatus("Word 侧边栏模式，等待 dm / mk");
}
if (typeof Office !== "undefined") {
    Office.onReady((info) => {
        if (info && info.host === Office.HostType.Word) {
            officeReady = true;
            setStatus(readyStatus);
        }
        else {
            setStatus("浏览器预览模式：插入功能需在 Word 中运行");
        }
    });
}
else {
    setStatus("浏览器预览模式：插入功能需在 Word 中运行");
}
