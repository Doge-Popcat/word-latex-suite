# 设置与自定义

## 1. 正文触发词（dm / mk）

文件：`%APPDATA%\WordLatexVsto\config.json`

```json
{
  "displayTrigger": "dm",
  "inlineTrigger": "mk"
}
```

改完重启 Word 生效。触发词必须是纯 ASCII 字母。

## 2. 立即展开的例外

面板默认**所有简写立即展开**，只有下面这些会与普通单词冲突的触发词例外（需要按空格或 Tab 才展开）：

```ts
// src/taskpane/main.ts
const INSTANT_EXCEPTIONS = new Set<string>(["par", "paab"]);
```

例如 `par` 不立即展开，避免输入 `para` 时被截断。想调整有两种方式：

1. **改源码**：编辑 `src/taskpane/main.ts` 里的 `INSTANT_EXCEPTIONS`，然后：
   ```powershell
   cd D:\Answer\Programming\word-latex-suite
   npm run build
   ```
   （VSTO 面板直接从 `http://localhost:3001` 读取 `dist/`，刷新面板即可）
2. **不改源码**：在面板的开发者工具（或任意能执行 JS 的地方）执行：
   ```js
   localStorage.setItem("ls-instant-exceptions", JSON.stringify(["par", "paab", "part"]));
   ```
   然后重新打开面板。

`"ls-instant-exceptions"` 是 JSON 数组；传 `[]` 表示全部立即展开。

## 3. 简写表

- 源数据：`snippets/snippets.js`（由 Obsidian LaTeX Suite 的 `data.json` 转换而来）
- 重新生成：`node tools/convert-obsidian-snippets.mjs <data.json> snippets/snippets.js`
- 面板构建：`npm run build`
- C# 简写表（旧的原生输入框路径）：`node tools/gen-csharp-snippets.mjs`

## 4. 输入法（IME）注意

`dm` / `mk` 以及简写都是 ASCII。如果 Word 当前是中文输入法，按键会先进入拼音候选，触发词不会生效。输入公式前请切到**英文输入状态**（Shift 或 Ctrl+Space）。后续可以在打开面板时自动切换到英文输入法。

## 5. 化学式字体（pu / cee）

\pu{...} 与 \ce{...} 按正文字体排版，字体可配置：

- C# 侧（影响面板与行内插入）：%APPDATA%\WordLatexVsto\config.json

  `json
  {
    "displayTrigger": "dm",
    "inlineTrigger": "mk",
    "chemistryFont": "Cambria Math"
  }
  `

  默认 Cambria Math；改成 Times New Roman、Arial 等即可。

- 面板侧会从 Word 收到同一个字体名（打开输入框时），并记到
  localStorage["ls-chemistry-font"]；也可以在面板控制台单独设置：

  `js
  localStorage.setItem("ls-chemistry-font", "Times New Roman");
  `

\ce{H2O} / \pu{1.0e-3} 的内容按原样保留（不再触发上下标等简写），
行间公式通过 OMML 的 w:rFonts 指定字体，行内公式在插入后设置公式范围字体。

### 自动下标 / 电荷 / 单位

面板内置了 **mhchem 官方解析器**（mhchemparser 4.2.1，Apache-2.0，已 vendor 到 dist/vendor/）：

- `\ce{H2O}` → H₂O（自动下标）
- `\ce{Fe^3+}` → Fe³⁺（电荷上标）
- `\ce{CuSO4.5H2O}` → CuSO₄·5H₂O
- `\ce{A <=> B}` → 可逆箭头
- `\pu{1.0e-3}` → 1.0×10⁻³

字体仍按 chemistryFont 设置；内容按正体排版。
行间公式（docx/OMML）完全按 mhchem 结果生成；行内公式使用 UnicodeMath 近似，
极少数复杂单位可能被简化。

### 化学键简写

在面板里直接输入（和 int、sum 一样立即展开）：

| 简写 | 展开 |
| --- | --- |
| --1 | \bond{1}（单键 -） |
| --2 | \bond{2}（双键 =） |
| --3 | \bond{3}（三键 ≡） |
| --~ | \bond{~} |
| --= | \bond{~=}（≅） |
| --- | \bond{~-}（≃） |

在 \ce{...} 内部只允许这些键简写展开，其他简写（如 H2 自动下标）不会触发，
以免破坏化学式原文。

### 6. 设置页面（面板右上角「设置」）

- **启用插件**：关闭后不再展开简写、会话内插入也被禁用；
- **默认触发方式**：立即展开 / 输入空格后 / 按 Tab 后；
- **化学式字体**：写入 chemistryFont；
- **简写列表**：可编辑 	rigger、eplacement、lags、priority，支持新增、删除、恢复默认；保存后写入 localStorage。

标志在 Word 里的含义：

| 标志 | 含义 |
| --- | --- |
| A | 无需空格/Tab，输入完即展开（全局为“立即展开”时生效） |
| s | 展开后自动补一个空格 |
| 
 | 展开后不补空格（与 s 相反） |
| w | 仅在词边界展开 |
| i | 匹配时忽略大小写 |
| e | 用当前选中的文本替换片段中的 [[0]] / \ |
|  | trigger 按 /正则/flags 解析 |
| m / 	 | 数学/文本模式标记；面板本身是数学输入，	 目前保留但不启用 |

存储键：ls-enabled、ls-trigger-mode、ls-snippets-v1、ls-chemistry-font、ls-instant-exceptions。
