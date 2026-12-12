# Word LaTeX Suite

[English](README.en.md) | 中文

把 Obsidian/LaTeX Suite 的简写体验带进 Microsoft Word：在正文里输入 `mk` / `dm` 打开公式面板，用简写快速写公式，插入的是 Word 原生公式（可继续编辑、可 Ctrl+Z），化学式、单位、矩阵、Markdown 行内格式都能用。

> 目前面向 Windows + Microsoft Word（VSTO 加载项 + WebView2 面板），中文界面。

## 功能

- **行内 / 行间公式**：正文输入 `mk`（行内）或 `dm`（行间）打开面板，回车插入到当前光标处；`Ctrl+Enter` 强制行间，`Esc` 清空。
- **161 条简写**：`//` 分式、`sq` 根号、`@a`…`@z` 希腊字母、`int`/`sum`/`oint`、`pmat` 矩阵、`tayl` 泰勒展开等；完整列表见 [docs/shortcuts.md](docs/shortcuts.md)。
- **化学式**：内置 mhchem 解析器，`\ce{H2O}` 自动下标、`\ce{Fe^3+}` 电荷、`\ce{CuSO4.5H2O}` 水合物、`\ce{A <=> B}` 箭头；`\pu{9.81 m/s^2}` 单位保持一行；键简写 `--1`/`--2`/`--3`/`--~`/`--=`/`---`（仅在 `\ce{}`/`\pu{}` 内生效）。
- **Markdown 行内格式**（正文直接输入）：`**粗体**`、`*斜体*`、`==高亮==`、`~~删除线~~`。
- **设置页**：启用/关闭插件、触发方式（立即 / 空格 / Tab）、化学字体、公式字体、Markdown 开关，以及简写的新增/删除/修改/恢复默认。
- **公式字体**：Cambria Math、Latin Modern Math、STIX Two Math、XITS Math、Times New Roman（后三种需安装随仓库分发的字体）。
- **转换选中**：把选中的 LaTeX 文本替换为公式（工具栏或面板按钮）。

## 一键安装（推荐）

下载 `WordLatexSuite-0.1.0-Setup.zip`，解压后以管理员身份运行 `Setup.exe`，程序会自动：

1. 检测 Node.js；没有则从国内镜像（npmmirror）下载并解压到 `%LOCALAPPDATA%\WordLatexSuite\node`；
2. 注册 VSTO 加载项到当前用户的 Word；
3. 安装随包分发的数学字体（需要管理员权限）；
4. 创建登录启动任务并立即在 3001 端口启动面板服务器。

完成后重启 Word，正文输入 `mk` / `dm`，或点击「LaTeX Suite」工具栏。

卸载：删除 `HKCU\Software\Microsoft\Office\Word\Addins\WordLatexVsto`，删除计划任务 `WordLatexSuiteServer`，删除 `%LOCALAPPDATA%\WordLatexSuite`。

## 安装（源码方式）

### 前置条件

- Windows + Microsoft Word（2016/2019/2021/365，VSTO 运行时需已安装）；
- [Node.js](https://nodejs.org/) 18+（用于本地静态服务器）。

### 1. 获取代码

```powershell
git clone https://github.com/Doge-Popcat/word-latex-suite.git
cd word-latex-suite
npm install
npm run build
```

### 2. 启动面板服务器

```powershell
node tools/serve.mjs 3001
```

面板地址为 `http://localhost:3001/src/taskpane/index.html`，VSTO 加载项启动时会请求该地址，所以请保持这个窗口运行（或做成开机启动）。

### 3. 安装 VSTO 加载项

构建：

```powershell
& "D:\VS community\product\MSBuild\Current\Bin\MSBuild.exe" `
  native-vsto\WordLatexVsto\WordLatexVsto.csproj /p:Configuration=Debug `
  "/p:VSToolsPath=D:\VS community\product\MSBuild\Microsoft\VisualStudio\v18.0" /p:VisualStudioVersion=18.0
```

注册（当前用户）：

```powershell
$manifest = (Resolve-Path "native-vsto\WordLatexVsto\bin\Debug\WordLatexVsto.vsto").Path
reg add "HKCU\Software\Microsoft\Office\Word\Addins\WordLatexVsto" /v Description /d "Word LaTeX Suite" /f
reg add "HKCU\Software\Microsoft\Office\Word\Addins\WordLatexVsto" /v FriendlyName /d "Word LaTeX Suite" /f
reg add "HKCU\Software\Microsoft\Office\Word\Addins\WordLatexVsto" /v LoadBehavior /t REG_DWORD /d 3 /f
reg add "HKCU\Software\Microsoft\Office\Word\Addins\WordLatexVsto" /v Manifest /d "file:///$($manifest.Replace('\','/'))|vstolocal" /f
```

重启 Word。正文输入 `mk` 或 `dm` 即可打开面板；也可以点击 Word 功能区下方的 **LaTeX Suite** 工具栏「公式输入」。

### 4. 安装可选公式字体（可选，需管理员）

```powershell
powershell -ExecutionPolicy Bypass -File tools\install-fonts.ps1
```

## 使用

| 操作 | 方式 |
| --- | --- |
| 打开面板 | 正文输入 `mk`（行内）/ `dm`（行间），或工具栏「公式输入」 |
| 插入 | 面板输入后 `Enter` |
| 换行内/行间 | 面板顶部「行内 / 行间」，或 `Ctrl+Enter` |
| 占位符跳转 | `Tab` / `Shift+Tab` |
| 清空 | `Esc` |
| 转换选中文本 | 工具栏「转换选中」或面板「转换选中文本」 |
| 设置 | 面板右上角「设置」 |

### 简写速查（部分）

| 简写 | 作用 |
| --- | --- |
| `//` | 分式 |
| `sq` | 根号 |
| `rd` / `_` | 上标 / 下标 |
| `@a` … `@z` | 希腊字母（`@G` 大写） |
| `int` / `sum` / `oint` / `iint` / `iiint` | 积分 / 求和 |
| `pmat` | 矩阵 |
| `tayl` | 泰勒展开 |
| `cee` / `pu` | 化学式 / 单位 |
| `--1` `--2` `--3` `--~` `--=` `---` | 化学键（`\ce` 内） |
| `**粗体**` `*斜体*` `==高亮==` `~~删除线~~` | 正文 Markdown |

完整 161 条见 [docs/shortcuts.md](docs/shortcuts.md)。

## 已知限制

- 中文输入法状态下 `mk` / `dm` 不会被识别（未修改 IME 行为）；
- 行内公式使用 UnicodeMath，字体固定为 Cambria Math；行间公式（OMML）才跟随「公式字体」设置；
- Markdown 的 `- ` 无序列表未启用（Word 自带自动项目符号优先）；
- 面板依赖本地 3001 端口的静态服务器。

## 开发

```powershell
npm run build          # 编译 TypeScript 并复制静态资源
npm run audit          # 简写渲染审计（build/audit-*.html）
```

目录：

- `src/core/`：简写引擎、LaTeX/mhchem 解析、OMML/docx 生成；
- `src/taskpane/`：WebView2 面板（HTML/CSS/TS）；
- `native-vsto/`：C# VSTO 加载项；
- `tools/`：本地服务器、简写转换、字体安装脚本。

## 卸载

运行安装包根目录的 **`Uninstall.exe`**（需要管理员权限）。可选：

- 一并移除随包安装的数学字体；
- 一并移除受信任的签名证书。

默认只移除加载项注册、计划任务、程序目录与配置。

### 安装/卸载涉及的注册表与系统修改

| 位置 | 写入内容 | 卸载处理 |
| --- | --- | --- |
| `HKCU\Software\Microsoft\Office\Word\Addins\WordLatexVsto` | `Manifest`（指向 `.vsto`）、`LoadBehavior=3`、`FriendlyName`、`Description` | 删除整个键 |
| `HKCU\Software\Microsoft\Office\1x.0\Word\Resiliency` | 安装时清除 `DisabledItems`，让 Word 重新尝试加载 | 不恢复 |
| `HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts` | 数学字体注册（Latin Modern / STIX / XITS） | 勾选“移除字体”时删除 |
| `Cert:\LocalMachine\TrustedPublisher`、`Cert:\LocalMachine\Root`（`CN=WordLatexVsto`） | 信任自签名 VSTO 清单证书 | 勾选“移除证书”时删除 |
| 计划任务 `WordLatexSuiteServer` | v0.1.8 之前用于启动本地服务器；现在不再需要 | 删除任务 |
| `%LOCALAPPDATA%\WordLatexSuite` | `app\`（程序与 dist）、`node\`（自动下载的 Node）、`config.json`、`install.log` | 删除目录 |
| `%APPDATA%\WordLatexVsto` | `config.json`、`addin.log` | 删除目录 |
| Visual Studio 2010 Tools for Office Runtime（MSI） | 64 位 Office 缺失时由安装程序安装 | **不卸载**（共享运行时） |

## 许可证

代码 MIT；随仓库分发的数学字体为 SIL OFL / GUST 许可（见 `assets/fonts`）。

## 当前安装行为（0.7.x）

- 安装位置：`C:\ProgramData\WordLatexSuite`（机器级，非 `%LOCALAPPDATA%`）；
- 加载项注册：`HKLM\Software\Microsoft\Office\Word\Addins\WordLatexVsto`，同时写入 64 位与 32 位视图；
- 卸载入口：Windows「设置 → 应用 → 已安装的应用」中的 **Word LaTeX Suite**，或安装目录下的 `Uninstall.exe`；
- 卸载会清理 ProgramData、HKLM/HKCU 加载项键、ARP 条目、`%APPDATA%\WordLatexVsto`、`%LOCALAPPDATA%\WordLatexVsto`（WebView2 profile）；
- 旧版（0.4/0.5，HKCU + `%LOCALAPPDATA%\WordLatexSuite`）会在下次登录时通过 RunOnce 清理；
- WebView2 Runtime 不随包分发：缺失时安装器会尝试下载官方 bootstrapper 并静默安装；失败后才询问是否继续，面板需先安装 [WebView2 Runtime](https://developer.microsoft.com/microsoft-edge/webview2/) 才能使用。
