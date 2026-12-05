# 片段语法

片段文件位于 `snippets/snippets.js`（构建时生成 `src/core/default-snippets.ts`），语法与 Obsidian LaTeX Suite 兼容。

```js
export default [
  {trigger: "mk", replacement: "$0", options: "tA", action: "inline"},
  {trigger: "dm", replacement: "$0", options: "tA", action: "display"},
  {trigger: "@a", replacement: "\\alpha", options: "mA"},
  {trigger: "//", replacement: "\\frac{$0}{$1}$2", options: "mA"},
  {trigger: /(\d)rt/, replacement: "\\sqrt[[0]]{ $0 }$1", options: "rmA", priority: 1},
];
```

## 字段

| 字段 | 说明 |
| --- | --- |
| `trigger` | 字符串（字面量）或 `/正则/`。带 `r` 选项的字符串也按正则处理。 |
| `replacement` | LaTeX；`$0` `$1` `${0:默认值}` 是占位符，`[[0]]` 是捕获组。 |
| `options` | `m` 仅公式、`t` 仅文本、`w` 词边界、`r` 正则、`A` 自动；与 Obsidian 一致。 |
| `priority` | 数字，越大越先匹配；相同优先级保持文件顺序。 |
| `action` | Word 扩展：`"inline"` / `"display"`，展开时切换插入模式。 |
| `description` | 说明文字（可选）。 |

## 与 Obsidian 的差异

1. **`dm` / `mk`**：原插件插入 `$$...$$` 或 `$...$` 这类 Markdown 定界符；Word 里改为 `action`，切换任务窗格的插入模式。
2. **不支持函数式 replacement**：原插件允许 `replacement: (match) => ...`（如 `iden(n)` 生成单位矩阵）。转换脚本会跳过这些条目。
3. **视觉片段**（`${VISUAL}`、`mv`）未移植。
4. **字面量触发器去重**：同一触发器 + 同一 action 只保留一条（字符串优先）。

## 从 Obsidian 配置重新生成

```bash
node tools/convert-obsidian-snippets.mjs \
  "C:/Users/<you>/Documents/Obsidian Vault/.obsidian/plugins/obsidian-latex-suite/data.json" \
  snippets/snippets.js

node tools/gen-snippets.mjs
```

转换器会：

- 在 `vm` 沙箱里执行 `export default [...]` 拿到片段数组；
- 跳过函数 replacement、`${VISUAL}`、以及依赖 Markdown 行结构的正则（如 `/(\S\s*)dm/`）；
- 把含 lookbehind / 命名组的正则标记为不兼容并跳过；
- 输出带 `action` 字段的 Word 片段。

## 常用片段速查

| 触发器 | 结果 |
| --- | --- |
| `@a`…`@z` | α…ω |
| `@G` `@D` `@T` | Γ Δ Θ |
| `sr` / `cb` / `rd` | `^2` / `^3` / `^{}` |
| `_` | `_{}` |
| `//` | `\frac{}{}` |
| `sq` / `3rt` | `\sqrt{}` / `\sqrt[3]{}` |
| `sum` / `prod` / `lim` | `\sum` / `\prod` / `\lim_{n \to \infty}` |
| `int` / `dint` / `oinf` | `\int` / 定积分 / 0→∞ |
| `pmat` / `bmat` / `cases` | 矩阵环境 |
| `hat` / `vec` / `bar` / `dot` | 重音 |
| `lr(` / `lr[` / `lr{` | 自动定界符 |
| `tayl` | 泰勒展开 |
| `iso` / `he4` | 同位素 |

完整列表见 `snippets/snippets.js`（181 条）。
