import { DEFAULT_SNIPPETS } from "../core/default-snippets.js";
import { expandAtCaret, nextTabstop, sortSnippets } from "../core/snippet.js";
import { parseLatex, toHtml, toWordFragment } from "../core/latex.js";
import { bytesToBase64, equationDocx } from "../core/docx.js";
const snippets = sortSnippets(DEFAULT_SNIPPETS);
const input = document.getElementById("input");
const preview = document.getElementById("preview");
const statusEl = document.getElementById("status");
const insertBtn = document.getElementById("insert");
const convertBtn = document.getElementById("convert");
const modeInline = document.getElementById("mode-inline");
const modeDisplay = document.getElementById("mode-display");
let mode = "inline";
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
function selectTabstop(tabstop) {
    input.focus();
    input.setSelectionRange(tabstop.start, tabstop.end);
}
function applyExpansion(expansion) {
    if (!expansion)
        return;
    if (expansion.action) {
        setMode(expansion.action);
        input.value = expansion.text;
        lastValue = input.value;
        tabstops = [];
        tabIndex = -1;
        input.setSelectionRange(expansion.caret, expansion.caret);
        setStatus(expansion.action === "display"
            ? "行间公式模式：输入内容后按 Enter"
            : "行内公式模式：输入内容后按 Enter");
        scheduleRender();
        return;
    }
    input.value = expansion.text;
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
    adjustTabstops(prefix, lastValue.length - prefix - suffix, value.length - prefix - suffix);
    lastValue = value;
    scheduleRender();
});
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
            tabstops = [];
            tabIndex = -1;
        }
        if (event.shiftKey)
            return;
        const expansion = expandAtCaret(input.value, caret, snippets);
        if (expansion) {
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
insertBtn.addEventListener("click", () => void insertEquation(mode));
convertBtn.addEventListener("click", () => void convertSelection());
function errorText(error) {
    if (error instanceof Error)
        return error.message;
    return String(error);
}
/** Insert an equation at the current selection, as native Word OMML. */
async function insertAtSelection(latex, display) {
    // insertFileFromBase64 is more reliable than insertOoxml for equations in
    // Word desktop, so wrap the OMML in a tiny .docx and insert that.
    const base64 = bytesToBase64(equationDocx(toWordFragment(parseLatex(latex), display)));
    try {
        await Word.run(async (context) => {
            context.document.getSelection().insertFileFromBase64(base64, "Replace");
            await context.sync();
        });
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
    if (!officeReady) {
        setStatus("请在 Word 中打开此加载项后再插入", true);
        return;
    }
    const latex = input.value.trim();
    if (!latex) {
        setStatus("先输入一个 LaTeX 公式", true);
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
        setStatus(target === "display" ? "已插入行间公式" : "已插入行内公式");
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
setStatus(`${snippets.length} 条 LaTeX Suite 片段已载入`);
if (typeof Office !== "undefined") {
    Office.onReady((info) => {
        if (info && info.host === Office.HostType.Word) {
            officeReady = true;
            setStatus(`${snippets.length} 条 LaTeX Suite 片段已载入`);
        }
        else {
            setStatus("浏览器预览模式：插入功能需在 Word 中运行");
        }
    });
}
else {
    setStatus("浏览器预览模式：插入功能需在 Word 中运行");
}
