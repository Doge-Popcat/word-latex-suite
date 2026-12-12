import { DEFAULT_SNIPPETS } from "../core/default-snippets.js?v=mxk0tkna";
import { expandAtCaret, nextTabstop, sortSnippets } from "../core/snippet.js?v=mxk0tkna";
import { loadMhchem, parseLatex, setChemistryFont, setMathFont, toHtml, toUnicodeMath, toWordFragment, } from "../core/latex.js?v=mxk0tkna";
import { bytesToBase64, equationDocx } from "../core/docx.js?v=mxk0tkna";
setChemistryFont(localStorage.getItem("ls-chemistry-font") || "Cambria Math");
setMathFont(localStorage.getItem("ls-math-font") || "Cambria Math");
void loadMhchem();
function triggerToString(trigger) {
    if (typeof trigger === "string")
        return trigger;
    return "/" + trigger.source + "/" + trigger.flags;
}
function triggerFromString(text) {
    const trimmed = text.trim();
    if (trimmed.length > 2 && trimmed.startsWith("/")) {
        const last = trimmed.lastIndexOf("/");
        if (last > 0) {
            try {
                return new RegExp(trimmed.slice(1, last), trimmed.slice(last + 1));
            }
            catch {
                return trimmed;
            }
        }
    }
    return trimmed;
}
function loadSnippets() {
    const raw = localStorage.getItem("ls-snippets-v1");
    if (!raw)
        return DEFAULT_SNIPPETS.slice();
    try {
        const stored = JSON.parse(raw);
        const list = stored.map((item) => ({
            trigger: triggerFromString(String(item.trigger ?? "")),
            replacement: String(item.replacement ?? ""),
            options: String(item.options ?? ""),
            priority: Number(item.priority ?? 0),
            action: item.action ? String(item.action) : undefined,
        }));
        // Migrate saved tables that still contain the old trig regex (it matched
        // the tail of words such as \dotsin).
        for (const snippet of list) {
            if (snippet.trigger instanceof RegExp && snippet.trigger.source.includes("arcsin")) {
                snippet.trigger = /([^\\A-Za-z])(arcsin|sin|arccos|cos|arctan|tan|csc|sec|cot)/;
            }
        }
        return list.length ? list : DEFAULT_SNIPPETS.slice();
    }
    catch {
        return DEFAULT_SNIPPETS.slice();
    }
}
function persistSnippets(list) {
    const stored = list.map((snippet) => ({
        trigger: triggerToString(snippet.trigger),
        replacement: snippet.replacement,
        options: snippet.options ?? "",
        priority: snippet.priority ?? 0,
        action: snippet.action,
    }));
    localStorage.setItem("ls-snippets-v1", JSON.stringify(stored));
}
let snippets = sortSnippets(loadSnippets());
let enabled = localStorage.getItem("ls-enabled") !== "0";
let triggersEnabled = localStorage.getItem("ls-triggers-enabled") !== "0";
let triggerMode = localStorage.getItem("ls-trigger-mode") || "instant";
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
            ? "行间公式模式：输入后按 Enter"
            : "行内公式模式：输入后按 Enter");
        scheduleRender();
        return;
    }
    let text = expansion.text + suffix;
    let caret = expansion.caret;
    const options = expansion.snippet.options ?? "";
    // `e`: wrap the current selection where the snippet has a capture slot.
    const selectionStart = input.selectionStart ?? 0;
    const selectionEnd = input.selectionEnd ?? 0;
    if (options.includes("e") && selectionEnd > selectionStart) {
        const selected = input.value.slice(selectionStart, selectionEnd);
        text = text.replace(/\[\[0\]\]|\$0/g, selected);
        caret = selectionStart + text.length - (input.value.length - selectionEnd);
    }
    // `s`: add one space after the expansion; `n`: keep it tight.
    if (options.includes("s")) {
        text = text.slice(0, caret) + " " + text.slice(caret);
        caret++;
    }
    else if (options.includes("n") && text[caret - 1] === " ") {
        text = text.slice(0, caret - 1) + text.slice(caret);
        caret--;
    }
    replaceInput(text, caret);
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
 * 榛樿绔嬪嵆灞曞紑锛涘彧鎶婁細涓庢櫘閫氬崟璇嶅啿绐佺殑瑙﹀彂璇嶆帓闄ゅ湪澶栥€? * 淇敼鏂瑰紡锛? *   1. 鐩存帴鏀逛笅闈㈢殑鏁扮粍锛岀劧鍚庨噸鏂版瀯寤猴紱鎴? *   2. 鍦ㄩ潰鏉挎帶鍒跺彴鎵ц
 *      localStorage.setItem("ls-instant-exceptions", JSON.stringify(["par"]))
 *      鍐嶅埛鏂伴潰鏉裤€? */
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
    if (!enabled)
        return false;
    if (snippet.action)
        return true;
    const trigger = typeof snippet.trigger === "string" ? snippet.trigger : "";
    if (INSTANT_EXCEPTIONS.has(trigger))
        return false;
    if (triggerMode !== "instant")
        return false;
    // The A flag marks snippets that may expand without Tab/space.
    return (snippet.options ?? "").includes("A");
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
    const caret = input.selectionStart ?? value.length;
    adjustTabstops(prefix, removed, inserted);
    lastValue = value;
    // Typing inside the active placeholder extends it; otherwise Tab would
    // think the caret left the snippet and stop jumping.
    if (tabstops.length && inserted > 0) {
        const active = tabstops.find((stop) => stop.index === tabIndex);
        if (active && caret >= active.start) {
            active.end = Math.max(active.end, caret);
        }
    }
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
    // `w`: only expand on a word boundary.
    if ((expansion.snippet.options ?? "").includes("w") && start > 0) {
        // A preceding LaTeX command (\dots) also counts as a boundary.
        const before = /\\?[A-Za-z0-9_]+$/.exec(value.slice(0, start));
        if (before && !before[0].startsWith("\\"))
            return false;
    }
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
 * `1//2` 鈫?`\frac{1}{2}`: when `//` is typed right after a token, take that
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
    if (!enabled)
        return;
    if (triggerMode === "tab")
        return;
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
        if (expansion && !isBondTrigger(expansion.snippet)) {
            applyExpansion(expansion, value.slice(caret));
            return;
        }
    }
    if (/^[^A-Za-z0-9\s]$/.test(last)) {
        const expansion = expandAtCaret(value, caret, snippets);
        if (expansion && !isBondTrigger(expansion.snippet)) {
            const trigger = expansion.snippet.trigger;
            if (typeof trigger === "string" &&
                trigger.endsWith(last) &&
                !INSTANT_EXCEPTIONS.has(trigger)) {
                applyExpansion(expansion);
            }
        }
    }
}
input.addEventListener("keydown", (event) => {
    const key = event.key;
    const caret = input.selectionStart ?? input.value.length;
    // Select text, then press U/O/B/C/K/S to wrap it (LaTeX Suite VISUAL).
    if (!event.ctrlKey &&
        !event.altKey &&
        !event.metaKey &&
        /^[uobs]$/i.test(key) &&
        (input.selectionStart ?? 0) !== (input.selectionEnd ?? 0)) {
        const button = document.querySelector(`.wrapbar button[data-wrap="${key.toUpperCase()}"]`);
        if (button) {
            event.preventDefault();
            button.click();
            return;
        }
    }
    if (key === "Tab") {
        event.preventDefault();
        if (tabstops.length) {
            const next = nextTabstop(tabstops, tabIndex, event.shiftKey);
            if (next) {
                tabIndex = next.index;
                selectTabstop(next.tabstop);
                return;
            }
            // Snippet finished: always leave the placeholder region. Jumping to the
            // end is predictable even when nested braces make the scan ambiguous.
            tabstops = [];
            tabIndex = -1;
            {
                // Jump past the nearest closing brace of the current group (rd inside
                // int must stay inside the integral); fall back to the input end.
                const value = input.value;
                const start = input.selectionStart ?? value.length;
                let depth = 0;
                let i = start;
                for (; i < value.length; i++) {
                    if (value[i] === "{")
                        depth++;
                    else if (value[i] === "}") {
                        if (depth === 0) {
                            i++;
                            break;
                        }
                        depth--;
                    }
                }
                const target = i < value.length ? i : value.length;
                input.setSelectionRange(target, target);
            }
            scheduleRender();
            return;
        }
        if (event.shiftKey)
            return;
        if (!enabled)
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
convertBtn?.addEventListener("click", () => void convertSelection());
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
        // Empty formula: insert nothing; the host simply hides a transient pane.
        if (hostBridge) {
            hostBridge.postMessage({ type: "insert", latex: "", linear: "", display: target === "display", docx: "" }, "*");
        }
        input.value = "";
        lastValue = "";
        tabstops = [];
        scheduleRender();
        setStatus("空公式，未插入");
        return;
    }
    // VSTO host: hand the formula to the native add-in, which inserts it and
    // gives the keyboard back to the document.
    if (hostBridge) {
        try {
            const display = target === "display";
            const fragment = toWordFragment(parseLatex(latex), display);
            const base64 = bytesToBase64(equationDocx(fragment, display));
            // Inline UnicodeMath has no brace/limLow structure; use the OMML path
            // for formulas that need it (mk will still be inserted as inline math).
            const needsOmml = /\\(underbrace|overbrace|underset|overset)/.test(latex);
            const linear = needsOmml ? "" : toUnicodeMath(parseLatex(latex));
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
            ? "已插入行间公式"
            : "已插入行内公式");
        scheduleRender();
    }
    catch (error) {
        console.error(error);
        setStatus(`插入失败：${errorText(error)}`, true);
    }
}
async function convertSelection() {
    if (hostBridge) {
        hostBridge.postMessage({ type: "convert" });
        setStatus("已请求转换选中文本");
        return;
    }
    if (!enabled) {
        setStatus("插件已关闭，请在「设置」中启用");
        return;
    }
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
// ---------------------------------------------------------------- settings
const settingsEl = document.getElementById("settings");
const setEnabledEl = document.getElementById("set-enabled");
const setTriggersEl = document.getElementById("set-triggers");
const setModeEl = document.getElementById("set-trigger-mode");
const setChemEl = document.getElementById("set-chem-font");
const setMathFontEl = document.getElementById("set-math-font");
const MD_KEYS = ["enabled", "bold", "italic", "highlight", "strike"];
function readMarkdownSettings() {
    const out = {};
    for (const key of MD_KEYS) {
        const el = document.getElementById("md-" + key);
        out[key] = el ? el.checked : true;
    }
    return out;
}
function sendSettings() {
    if (!hostBridge)
        return;
    hostBridge.postMessage({ type: "settings", mathFont: localStorage.getItem("ls-math-font") || "Cambria Math", markdown: JSON.parse(localStorage.getItem("ls-markdown") || "{}"), triggersEnabled });
}
const snippetListEl = document.getElementById("snippet-list");
let settingsWorking = [];
function makeInput(value, field, placeholder) {
    const el = document.createElement("input");
    el.value = value;
    el.dataset.field = field;
    if (placeholder)
        el.placeholder = placeholder;
    return el;
}
function renderSnippetList(list) {
    snippetListEl.innerHTML = "";
    list.forEach((snippet, index) => {
        const row = document.createElement("div");
        row.className = "snippet-row";
        row.appendChild(makeInput(triggerToString(snippet.trigger), "trigger", "trigger"));
        row.appendChild(makeInput(snippet.replacement, "replacement", "replacement"));
        row.appendChild(makeInput(snippet.options ?? "", "options", "flags"));
        const priority = makeInput(String(snippet.priority ?? 0), "priority");
        priority.type = "number";
        row.appendChild(priority);
        const del = document.createElement("button");
        del.type = "button";
        del.className = "snippet-del";
        del.textContent = "×";
        del.title = "删除";
        del.addEventListener("click", () => {
            list.splice(index, 1);
            renderSnippetList(list);
        });
        row.appendChild(del);
        snippetListEl.appendChild(row);
    });
}
function collectSnippetList() {
    const result = [];
    snippetListEl.querySelectorAll(".snippet-row").forEach((row) => {
        const get = (field) => row.querySelector(`[data-field="${field}"]`)?.value ?? "";
        const trigger = get("trigger").trim();
        if (!trigger)
            return;
        result.push({
            trigger: triggerFromString(trigger),
            replacement: get("replacement"),
            options: get("options").trim(),
            priority: Number.parseInt(get("priority"), 10) || 0,
        });
    });
    return result;
}
function openSettings() {
    setEnabledEl.checked = enabled;
    setTriggersEl.checked = triggersEnabled;
    setModeEl.value = triggerMode;
    setChemEl.value = localStorage.getItem("ls-chemistry-font") || "Cambria Math";
    setMathFontEl.value = localStorage.getItem("ls-math-font") || "Cambria Math";
    const md = JSON.parse(localStorage.getItem("ls-markdown") || "{}");
    for (const key of MD_KEYS) {
        const el = document.getElementById("md-" + key);
        if (el)
            el.checked = md[key] !== false;
    }
    settingsWorking = snippets.slice();
    renderSnippetList(settingsWorking);
    settingsEl.classList.remove("hidden");
}
function closeSettings() {
    settingsEl.classList.add("hidden");
}
function applyEnabledState() {
    // 插件开关只控制简写展开，手动插入始终可用
    if (!enabled)
        setStatus("插件已关闭：简写不会展开，仍可手动插入");
}
document.getElementById("settings-open")?.addEventListener("click", openSettings);
document.getElementById("settings-close")?.addEventListener("click", closeSettings);
document.getElementById("settings-cancel")?.addEventListener("click", closeSettings);
document.getElementById("snippet-add")?.addEventListener("click", () => {
    settingsWorking = collectSnippetList();
    settingsWorking.push({ trigger: "", replacement: "", options: "mA", priority: 0 });
    renderSnippetList(settingsWorking);
});
document.getElementById("snippet-reset")?.addEventListener("click", () => {
    settingsWorking = DEFAULT_SNIPPETS.slice();
    renderSnippetList(settingsWorking);
});
document.getElementById("settings-save")?.addEventListener("click", () => {
    enabled = setEnabledEl.checked;
    triggersEnabled = setTriggersEl.checked;
    triggerMode = setModeEl.value;
    const font = setChemEl.value.trim() || "Cambria Math";
    localStorage.setItem("ls-enabled", enabled ? "1" : "0");
    localStorage.setItem("ls-triggers-enabled", triggersEnabled ? "1" : "0");
    localStorage.setItem("ls-trigger-mode", triggerMode);
    localStorage.setItem("ls-chemistry-font", font);
    setChemistryFont(font);
    setMathFont(setMathFontEl.value);
    localStorage.setItem("ls-math-font", setMathFontEl.value);
    localStorage.setItem("ls-markdown", JSON.stringify(readMarkdownSettings()));
    sendSettings();
    settingsWorking = collectSnippetList();
    snippets = sortSnippets(settingsWorking);
    persistSnippets(snippets);
    applyEnabledState();
    closeSettings();
    setStatus(`已保存：${snippets.length} 条简写`);
});
// ---------------------------------------------------------------- bootstrap
const selfTest = expandAtCaret("iiint", 5, snippets)?.text ?? "无";
const readyStatus = `${snippets.length} 条片段 · ${BUILD} · 自检 iiint→${selfTest}`;
setStatus(readyStatus);
setModeEl.value = triggerMode;
applyEnabledState();
if (new URLSearchParams(location.search).get("settings") === "1")
    openSettings();
if (hostBridge) {
    hostBridge.addEventListener("message", (event) => {
        const data = event && event.data ? event.data : null;
        if (!data)
            return;
        if (data.type === "settings") {
            openSettings();
            return;
        }
        if (data.type === "edit") {
            const text = String(data.text ?? "");
            input.value = text;
            lastValue = text;
            tabstops = [];
            tabIndex = -1;
            setMode(data.display ? "display" : "inline");
            scheduleRender();
            setStatus("已载入 Word 公式（结构会被拍平，可重写后插入）");
            input.focus();
            return;
        }
        if (data.type !== "open")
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
// U/O/B/C/K/S: wrap the current pane selection.
document.querySelectorAll(".wrapbar button[data-wrap]").forEach((button) => {
    button.addEventListener("click", () => {
        const kind = button.dataset.wrap ?? "";
        const start = input.selectionStart ?? 0;
        const end = input.selectionEnd ?? 0;
        const selected = input.value.slice(start, end);
        const templates = {
            U: `\\underbrace{ ${selected} }_{ | }`,
            O: `\\overbrace{ ${selected} }^{ | }`,
            B: `\\underset{ | }{ ${selected} }`,
            C: `\\cancel{ ${selected} }`,
            K: `\\cancelto{ | }{ ${selected} }`,
            S: `\\sqrt{ ${selected} }`,
        };
        const template = templates[kind];
        if (!template)
            return;
        const marker = template.indexOf("|");
        const text = template.replace("|", "");
        input.focus();
        input.setSelectionRange(start, end);
        const applied = document.execCommand("insertText", false, text);
        if (!applied)
            input.setRangeText(text, start, end, "end");
        const caret = start + (marker >= 0 ? marker : text.length);
        input.setSelectionRange(caret, caret);
        lastValue = input.value;
        scheduleRender();
        setStatus(kind + " wrapped");
    });
});
// "All snippets" catalog inside settings.
function escapeCatalog(text) {
    return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}
const catalogEl = document.getElementById("snippet-catalog");
const catalogBtn = document.getElementById("snippet-catalog-toggle");
catalogBtn?.addEventListener("click", () => {
    if (!catalogEl)
        return;
    if (!catalogEl.dataset.filled) {
        const rows = DEFAULT_SNIPPETS.map((snippet) => {
            const trigger = escapeCatalog(triggerToString(snippet.trigger));
            const replacement = escapeCatalog(String(snippet.replacement ?? ""));
            return `<div class="snippet-item"><code>${trigger}</code><span>${replacement}</span></div>`;
        });
        catalogEl.innerHTML = rows.join("");
        catalogEl.dataset.filled = "1";
    }
    catalogEl.classList.toggle("hidden");
});
