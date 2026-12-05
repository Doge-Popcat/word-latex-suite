# Word LaTeX Suite

把 [Obsidian LaTeX Suite](https://github.com/artisticat1/obsidian-latex-suite) 的公式输入体验带到 Microsoft Word：用 `dm`、`mk`、`//`、`sq`、`rd`、`int`、`sum`、`pmat` 这类简写快速写出 LaTeX，再一键插入为**原生 Word 公式**（OMML，可继续用 Word 公式编辑器编辑）。

```
输入：  \frac{\partial f}{\partial x} + \int_{0}^{1} x \, dx
得到：  原生 Word 公式（分式、积分、上下限都由 Word 自己排版）
```

![生成的 Word 公式示例](docs/images/omml-sample.png)

## 它解决了什么

Obsidian 里 LaTeX Suite 的核心是「触发器 + Tab → 展开成 LaTeX」。Word 没有等价的按键钩子（Office.js 无法拦截文档内键盘事件），所以本项目采用**任务窗格**形态：

- 在窗格里用完全相同的简写体系输入，`Tab` 展开、`Shift+Tab` 回退、占位符自动选中；
- 窗格里实时预览排版效果；
- 按 `Enter` 插入行内公式，`Ctrl+Enter` 插入行间公式，落到文档里的是 **Word 原生公式**，不是图片、不是纯文本；
- 也可以选中文档里已有的 LaTeX 文本，点「转换选中文本」直接替换为公式。

> 想要「在正文里直接按 Tab」的原生体验，需要 COM 加载项 + 键盘钩子（仅 Windows），见 [docs/DESIGN.md](docs/DESIGN.md) 的路线对比。本仓库先把跨平台、可安装、可测试的 TS/Office.js 版本做完整。

## 功能

- **180+ 条片段**，直接从 Obsidian LaTeX Suite 的 `data.json` 转换而来（希腊字母、运算符、积分/求和、矩阵、物理/化学、泰勒展开……）。
- 完整片段语义：字面量触发器、正则触发器、`w` 词边界、`m/t` 模式、`priority`、`[[n]]` 捕获组、`$0`/`${0:默认值}` 占位符。
- `dm` / `mk` 切换行间/行内模式。
- LaTeX → OMML 转换器：分式、根式、上下标、n 元运算（积分/求和）、定界符、重音、矩阵/`cases`、`\text`、`\mathbb`/`\mathcal`/`\mathbf`、`\lim`、`\bra`/`\ket`、`\ce`/`\pu` 等。
- 无第三方排版依赖的 HTML 预览（离线可用）。
- 纯 TypeScript 核心 + Node 测试；OMML 已用真实 Word 打开验证（见 `build/omml-test.docx` 的生成脚本）。

## 快速开始

### 1. 构建

```bash
npm install
npm run build     # tsc -> dist/ + 拷贝静态资源
npm test          # 25 个单元测试（片段引擎 + LaTeX/OMML）
npm start         # 本地静态服务器 http://localhost:3000
```

### 2. 在浏览器里预览

打开 <http://localhost:3000/src/taskpane/index.html>，输入 `//` 后按 Tab 可以看到分式展开效果（浏览器里只能预览，插入按钮需要 Word）。

### 3. 侧加载到 Word（Windows）

1. `npm start` 保持运行；
2. 把 `manifest.xml` 复制到一个共享文件夹（例如 `C:\addins`），在 Word 里 *文件 → 选项 → 信任中心 → 信任中心设置 → 受信任的加载项目录* 添加该文件夹并勾选「在菜单中显示」；
3. 重启 Word，*插入 → 我的加载项 → 共享文件夹 → Word LaTeX Suite*；
4. 或者用 `npx office-addin-debugging start manifest.xml`（需要安装 `office-addin-debugging`）。

> 开发期 manifest 使用 `http://localhost:3000`（Word 对 localhost 放行）。正式分发时应改为 HTTPS：
> 用 `npx office-addin-dev-certs install` 生成受信任证书，把 `tools/serve.mjs` 换成 HTTPS 服务，
> 并同步修改 `manifest.xml` 里的 URL。

## 使用

| 输入 | 说明 |
| --- | --- |
| `dm` + Tab | 切换到行间公式模式 |
| `mk` + Tab | 切换到行内公式模式 |
| `//` | `\frac{}{}`，光标落在分子 |
| `sq` | `\sqrt{}` |
| `rd` | 上标 `^{}` |
| `_` | 下标 `_{}` |
| `@a` … `@z` | α…ω（`@G` 等大写为 Γ…Ω） |
| `int` / `sum` / `prod` | 积分 / 求和 / 连乘 |
| `dint` / `oinf` / `infi` | 定积分 / 0→∞ / -∞→∞ |
| `pmat` / `bmat` / `cases` | 矩阵 / 方括号矩阵 / 分段函数 |
| `tayl` | 泰勒展开 |
| `hat` `vec` `bar` `dot` | 重音 |
| `lr(` `lr[` `lr{` | 自动定界符 |

`Tab` / `Shift+Tab` 在占位符之间跳转；`Ctrl+Enter` 强制行间插入；`Esc` 清空。

**边输入边替换**：像 LaTeX Suite 一样，触发词打完就会自动展开，不需要每次都按 Tab：

- 以符号结尾的触发词（`//`、`_`、`->`、`<=`、`...` 等）在输入最后一个符号时立即展开；
- 以字母结尾的触发词（`int`、`sum`、`@a`、`dm`、`sq` …）在输入空格时展开，空格会被吃掉；
- 任何时候按 `Tab` 也可以手动展开。

例如输入 `//` 直接得到 `\frac{}{}`，输入 `int ` （带空格）直接得到 `\int`，输入 `_` 直接得到 `_{}`。这些行为由片段的 `A` 选项控制（`A` = 自动），与 Obsidian 插件一致。

**分式糖**：`//` 紧跟在内容后面时，会把前面的内容抓成分母：

| 输入 | 结果 |
| --- | --- |
| `1//2` | `\frac{1}{2}`（`1` 被吃进分子） |
| `1 //2` | `1 \frac{}{}`（有空格，`1` 留在外面） |
| `{a+b}//` | `\frac{a+b}{}` |

**占位符分组**：同一个编号（如 `${0:f}` 出现 3 次）算**一个** Tab 停靠点，这与 Obsidian 插件一致。`tayl` 有 12 个占位符、4 组，所以 Tab 停 4 次，不是 12 次。

## 项目结构

```
src/core/           片段引擎、LaTeX 解析器、OMML 生成器、符号表（无 DOM 依赖）
src/taskpane/       任务窗格 UI（Office.js）
src/commands/       FunctionFile（manifest 要求）
snippets/           由 Obsidian data.json 转换出的片段
tools/              片段转换、默认片段生成、构建、静态服务、Word 验证脚本
test/               node:test 单元测试
docs/               设计、安装、片段语法
```

## 片段来源与二次开发

`npm run gen:defaults -- <data.json>` 会把 Obsidian LaTeX Suite 的配置转换为 `snippets/snippets.js`，
再执行 `npm run gen:snippets` 生成类型化的 `src/core/default-snippets.ts`。语法与 Obsidian 一致，
额外支持 `action: "display" | "inline"`（把 `dm`/`mk` 的 Markdown 定界符换成 Word 的建公式动作）。

详见 [docs/SNIPPETS.md](docs/SNIPPETS.md)。

## 已知限制

- **不能在正文里直接按 Tab 展开**：Office.js 没有文档级键盘事件。窗格输入是当前平台下的可行方案。
- 预览是自绘 HTML，个别冷门 LaTeX 结构可能与 Word 排版略有差异；以插入后的 Word 公式为准。
- `\ce{}` / `\pu{}` 化学式按普通文本处理，不做 mhchem 排版。
- 视觉选择类片段（Obsidian 的 `${VISUAL}`）暂未移植。

## License

MIT
