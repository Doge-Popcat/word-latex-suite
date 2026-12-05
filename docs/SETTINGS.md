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
