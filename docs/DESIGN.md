# 设计说明：从 Obsidian 插件到 Word 加载项

## 1. 原始插件做了什么

`obsidian-latex-suite` 的核心是一个**文本片段引擎**：

1. 监听编辑器按键（默认 `Tab`）；
2. 取光标前的文本，按 `priority` 从高到低匹配字面量或正则触发器；
3. 命中后，把触发器替换为 `replacement`，其中 `$0`、`${0:默认值}` 是占位符，`[[n]]` 是正则捕获组；
4. 光标落在第一个占位符，再次按 `Tab` 跳到下一个。

它输出的是 **LaTeX 源码**，由 Obsidian 的 MathJax 渲染。

Word 的情况不同：Word 有**原生公式对象**（OMML），理想结果是「简写 → 原生公式」，而不是「简写 → LaTeX 文本 → 再渲染」。

## 2. 三条可选路线

| 路线 | 文档内 Tab | 跨平台 | 安装成本 | 编译/调试体验 |
| --- | --- | --- | --- | --- |
| A. VBA 模板加载项（.dotm） | ✅ | ❌ 仅 Windows 桌面 | 低（放进 STARTUP） | 差：无编译诊断，错误只能靠弹窗定位 |
| B. C# COM 加载项 + 键盘钩子 | ✅ | ❌ 仅 Windows 桌面 | 高（注册 COM、宏安全） | 好：编译期检查、可单测 |
| C. TypeScript + Office.js 任务窗格 | ❌（平台无键盘事件） | ✅ Windows / Mac / Web | 低（manifest 侧加载） | 好：tsc + node:test，纯函数可测 |

本项目选 **C**。原因：

- 用户明确要求改用 JavaScript/TypeScript；
- Office.js 的 `insertOoxml` 可以直接落原生公式，跨平台、无需注册表；
- 片段引擎、LaTeX 解析、OMML 生成都是纯函数，可以在 Node 里做完整单元测试，不依赖 Word；
- 生成出的 OOXML 可以用 Word COM 打开验证（本仓库的 `tools/emit-docx.mjs` + `tools/test-omml-word.ps1`）。

代价是：**Office.js 没有文档级键盘事件**，无法在正文里拦截 `Tab`，所以输入发生在任务窗格，插入发生在文档。这是平台约束，不是实现取舍。

## 3. 数据流

```
用户输入 "int" + Tab
   │
   ├─ snippet.ts  匹配 → \int_{0}^{1} ...（带 $0 占位符范围）
   │
   ├─ latex.ts    LaTeX → AST → OMML XML
   │                 \frac{a}{b} → <m:f><m:num>a</m:num><m:den>b</m:den></m:f>
   │
   ├─ docx.ts     把 OMML 包成最小 .docx（ZIP + base64）
   │
   └─ Word.run → range.insertFileFromBase64(docx, "Replace")
```

预览走同一条解析链路，只是把 AST 渲染成 HTML/CSS（`toHtml`），因此**预览与插入结果共享语义**。

> 实测：Word 16.0.17932 会以 `GeneralException` 拒绝 `insertOoxml`（即使是 Word 自己
> `getOoxml()` 生成的包也可能被拒），但对同一个 OMML 包成的 .docx 调用
> `insertFileFromBase64` 可以稳定插入。因此正式路径改用后者。

## 4. 为什么是「LaTeX → OMML」而不是「LaTeX → Word 线性格式 + BuildUp」

Word 的 `OMath.BuildUp()` 只识别 **UnicodeMath**，不识别 LaTeX 宏：

- `\frac{a}{b}` 不会变成分式；`\alpha` 也不会变成 α（实测见开发记录）。
- 它只认 `a/b`、`√x`、`x^2`、`∑_(i=1)^N` 这类写法。

所以要么写一个「LaTeX → UnicodeMath」翻译器再交给 Word 构建，要么直接产出 OMML。后者：

- 不依赖 Word 的隐式语法，分式/根式/矩阵/定界符都能精确控制；
- 生成结果可以直接用 Word 打开验证（`tools/test-omml-word.ps1` 的 10 个样例全部被识别为原生公式）；
- 插入端只需要一个 .docx，不依赖 Word 的 BuildUp 或 OOXML 包解析。

## 5. 关键实现点

### 5.1 片段匹配

- 字面量触发器：`before.endsWith(trigger)`，`w` 选项额外检查词边界；
- 正则触发器：把源串包成 `(?:src)$` 后匹配光标前文本，捕获组写入 `[[n]]`；
- 排序：`priority` 降序，稳定排序保持文件顺序（与 Obsidian 一致）。

### 5.2 占位符

`$0` / `${0:默认值}` 在构建替换串时直接写入默认文本，同时记录 `[start, end)` 偏移；`Tab` 时按索引分组跳转，`Shift+Tab` 反向。用户输入时用「公共前缀/后缀」求差量，平移后续占位符。

### 5.3 LaTeX 解析器

手写递归下降，输出 AST（`MathNode`）。支持：

- 分组、上下标（含 `x_i^2` 合并为 `m:sSubSup`）；
- `\frac`、`\sqrt[n]`、`\text`、`\mathbf/\mathbb/\mathcal/\mathfrak`；
- 重音（`\hat/\bar/\vec/\dot/\ddot/\tilde/\underline/\overline`）；
- `\left...\right` 定界符；
- `\begin{pmatrix}` 等矩阵/`cases`，按 `&` 分列、`\\` 分行；
- n 元运算符（`\int/\sum/\prod/\oint`…），自动吸收后续表达式作为 `m:e`，遇到顶层 `+ - = < > ,` 停止；
- `\lim`、`\operatorname`、`\bra/\ket/\braket`、`\not`、间距命令与转义字符。

未知宏保留为 `\name` 文本，便于发现拼写问题而不是静默丢失。

### 5.4 OMML 输出

- 文本 run 带 `<m:rPr>` 与 Cambria Math 字体；
- `\text` 用 `<m:nor/>`；粗体/正体/双线体/花体分别用 `m:sty`、`m:scr`；
- 行间公式用 `<m:oMathPara>`，行内用裸 `<m:oMath>`；
- 外层包成 flat OPC package（`pkg:package` + `word/document.xml`），这是 `insertOoxml` 的文档化格式，也是 Word COM `InsertXML` 能接受的格式。

## 6. 验证方式

1. **单元测试**（`npm test`）：25 个用例覆盖片段匹配、占位符、LaTeX→OMML 节点、HTML 预览、异常输入。
2. **Word 端验证**（`tools/emit-docx.mjs` + `tools/test-omml-word.ps1`）：把生成的 OMML 写进一个最小 .docx，Word 打开后 `doc.OMaths.Count = 10`，导出 PDF 人工核对排版（见 `docs/images/omml-sample.png`）。
3. **浏览器端**：`npm start` 后打开窗格页面，验证模块加载、片段展开、预览渲染。

## 7. 后续：原生 Tab 版本

如果确实需要「正文里输入 `dm` 直接按 Tab」：

1. 用 C# 写 COM 加载项（`IDTExtensibility2`），注册到 `HKCU\Software\Microsoft\Office\Word\Addins`；
2. 用 `SetWindowsHookEx(WH_KEYBOARD_LL)` 或子类化 Word 主窗口，在 Word 前台时拦截 `Tab`；
3. 复用本项目 `core/` 的语义（可把 TS 编译成 JS 由 WebView2 承载，或移植到 C#）；
4. 未命中片段时回退到 Word 原生 Tab（表格跳格、列表缩进、公式占位符），这是该方案最大的兼容性风险。

在此之前，任务窗格版本是更稳、可维护、跨平台的选择。
