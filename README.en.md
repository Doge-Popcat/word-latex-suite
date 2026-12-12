# Word LaTeX Suite

English | [中文](README.md)

Bring the Obsidian/LaTeX Suite writing experience to Microsoft Word. Type `mk` (inline) or `dm` (display) in the document to open the formula pane; snippets expand as you type, and the result is a native Word equation you can edit or undo with Ctrl+Z. Chemistry, units, matrices and inline Markdown are supported too.

> Windows + Microsoft Word only: a VSTO add-in hosts a WebView2 pane. UI is currently Chinese.

## Features

- **Inline / display equations** — `mk` / `dm` in the body opens the pane; `Enter` inserts at the caret, `Ctrl+Enter` forces display, `Esc` clears.
- **161 snippets** — `//` fraction, `sq` square root, `@a`…`@z` Greek letters, `int`/`sum`/`oint`, `pmat` matrices, `tayl` Taylor series, etc. Full list: [docs/shortcuts.md](docs/shortcuts.md).
- **Chemistry** — bundled mhchem parser: `\ce{H2O}` auto subscripts, `\ce{Fe^3+}` charges, `\ce{CuSO4.5H2O}` hydrates, `\ce{A <=> B}` arrows; `\pu{9.81 m/s^2}` keeps units on one line; bond shortcuts `--1`/`--2`/`--3`/`--~`/`--=`/`---` inside `\ce{}`/`\pu{}`.
- **Inline Markdown** in body text — `**bold**`, `*italic*`, `==highlight==`, `~~strike~~`.
- **Settings pane** — enable/disable the add-in, trigger mode (instant / space / Tab), chemistry font, formula font, Markdown toggles, and add/edit/delete/reset snippets.
- **Formula fonts** — Cambria Math, Latin Modern Math, STIX Two Math, XITS Math, Times New Roman (the first four are bundled; install them with the included script).
- **Convert selection** — replaces selected LaTeX text with a Word equation (toolbar or pane button).

## One-click install (recommended)

Download `WordLatexSuite-0.1.0-Setup.zip`, extract it, then run `Setup.exe` as administrator. It will:

1. detect Node.js, and if missing download it from the npmmirror China mirror into `%LOCALAPPDATA%\WordLatexSuite\node`;
2. register the VSTO add-in for the current Word user;
3. install the bundled math fonts into Windows;
4. create a logon scheduled task that starts the pane server on port 3001, and start it immediately.

Restart Word and type `mk` / `dm`, or use the **LaTeX Suite** toolbar.

Uninstall: remove `HKCU\Software\Microsoft\Office\Word\Addins\WordLatexVsto`, delete the `WordLatexSuiteServer` task and `%LOCALAPPDATA%\WordLatexSuite`.

## Build from source

Prerequisites: Windows, Microsoft Word with VSTO runtime, Node.js 18+, Visual Studio 2022+ (Office workload) for MSBuild.

```powershell
git clone https://github.com/Doge-Popcat/word-latex-suite.git
cd word-latex-suite
npm install
npm run build
node tools/serve.mjs 3001
```

Build and register the VSTO add-in:

```powershell
& "D:\VS community\product\MSBuild\Current\Bin\MSBuild.exe" `
  native-vsto\WordLatexVsto\WordLatexVsto.csproj /p:Configuration=Debug `
  "/p:VSToolsPath=D:\VS community\product\MSBuild\Microsoft\VisualStudio\v18.0" /p:VisualStudioVersion=18.0

$manifest = (Resolve-Path "native-vsto\WordLatexVsto\bin\Debug\WordLatexVsto.vsto").Path
reg add "HKCU\Software\Microsoft\Office\Word\Addins\WordLatexVsto" /v Description /d "Word LaTeX Suite" /f
reg add "HKCU\Software\Microsoft\Office\Word\Addins\WordLatexVsto" /v FriendlyName /d "Word LaTeX Suite" /f
reg add "HKCU\Software\Microsoft\Office\Word\Addins\WordLatexVsto" /v LoadBehavior /t REG_DWORD /d 3 /f
reg add "HKCU\Software\Microsoft\Office\Word\Addins\WordLatexVsto" /v Manifest /d "file:///$($manifest.Replace('\','/'))|vstolocal" /f
```

Optional math fonts (administrator):

```powershell
powershell -ExecutionPolicy Bypass -File tools\install-fonts.ps1
```

## Usage

| Action | How |
| --- | --- |
| Open pane | `mk` (inline) / `dm` (display) in the body, or toolbar "公式输入" |
| Insert | `Enter` in the pane |
| Toggle inline/display | Pane buttons, or `Ctrl+Enter` |
| Next placeholder | `Tab` / `Shift+Tab` |
| Clear | `Esc` |
| Convert selection | Toolbar "转换选中" or pane "转换选中文本" |
| Settings | Pane "设置" |

### Common snippets

| Snippet | Result |
| --- | --- |
| `//` | fraction |
| `sq` | square root |
| `rd` / `_` | superscript / subscript |
| `@a` … `@z` | Greek letters (`@G` uppercase) |
| `int` / `sum` / `oint` / `iint` / `iiint` | integrals / sums |
| `pmat` | matrix |
| `tayl` | Taylor expansion |
| `cee` / `pu` | chemistry / units |
| `--1` `--2` `--3` `--~` `--=` `---` | bonds (inside `\ce`) |
| `**bold**` `*italic*` `==highlight==` `~~strike~~` | inline Markdown |

All 161 entries: [docs/shortcuts.md](docs/shortcuts.md).

## Known limitations

- `mk` / `dm` are not detected while a Chinese IME is composing (IME behaviour is intentionally untouched);
- inline equations use UnicodeMath and always render with Cambria Math; only display equations (OMML) follow the "formula font" setting;
- Markdown `- ` bullet lists are disabled (Word's own autoformat wins);
- the pane needs a local static server on port 3001.

## Development

```powershell
npm run build   # compile TypeScript and copy static assets
npm run audit   # render every snippet to build/audit-*.html
```

Layout:

- `src/core/` — snippet engine, LaTeX/mhchem parsing, OMML/docx generation;
- `src/taskpane/` — WebView2 pane (HTML/CSS/TS);
- `native-vsto/` — C# VSTO add-in;
- `installer/` — one-click setup program;
- `tools/` — local server, snippet conversion, font installation.

## Uninstall

Run **`Uninstall.exe`** from the package root (administrator required). Optionally remove the bundled math fonts and the trusted signing certificate; by default only the add-in registration, scheduled task, program folder and config are removed.

### Registry / system changes

| Location | Written by | Removed on uninstall |
| --- | --- | --- |
| `HKCU\Software\Microsoft\Office\Word\Addins\WordLatexVsto` | `Manifest`, `LoadBehavior=3`, `FriendlyName`, `Description` | whole key |
| `HKCU\Software\Microsoft\Office\1x.0\Word\Resiliency` | clears `DisabledItems` so Word retries loading | not restored |
| `HKLM\...\CurrentVersion\Fonts` | bundled math fonts | when "remove fonts" is checked |
| `Cert:\LocalMachine\TrustedPublisher` / `Root` (`CN=WordLatexVsto`) | trusts the VSTO manifest certificate | when "remove certificate" is checked |
| Scheduled task `WordLatexSuiteServer` | old local server (not needed since v0.1.8) | deleted |
| `%LOCALAPPDATA%\WordLatexSuite` | app, downloaded Node, config, logs | deleted |
| `%APPDATA%\WordLatexVsto` | config and add-in log | deleted |
| Visual Studio 2010 Tools for Office Runtime | installed only if missing | **kept** (shared runtime) |

## License

Code is MIT. Bundled math fonts are SIL OFL / GUST licensed (see `assets/fonts`).

## Current installer behavior (0.7.x)

- Installs to `C:\ProgramData\WordLatexSuite` (machine-wide, not `%LOCALAPPDATA%`).
- Registers `HKLM\Software\Microsoft\Office\Word\Addins\WordLatexVsto` in both 64-bit and 32-bit views.
- Uninstall from Settings → Apps → **Word LaTeX Suite**, or run `Uninstall.exe` in the install directory.
- Removes ProgramData, HKLM/HKCU add-in keys, ARP entry, `%APPDATA%\WordLatexVsto`, `%LOCALAPPDATA%\WordLatexVsto` (WebView2 profile).
- Legacy 0.4/0.5 installs (HKCU + `%LOCALAPPDATA%\WordLatexSuite`) are cleaned by a RunOnce task at the next sign-in.
- WebView2 Runtime is not bundled; if missing, setup downloads the official bootstrapper and installs it silently, then asks whether to continue; the pane needs [WebView2 Runtime](https://developer.microsoft.com/microsoft-edge/webview2/).
