# 安装与调试

## 前置条件

- Node.js ≥ 20（开发、构建）
- Microsoft Word 2016+ / Microsoft 365（Windows 或 Mac）
- 首次侧加载需要能访问 `https://localhost:3000`（或改用 HTTPS，见下）

## 构建

```bash
npm install
npm run build
```

产物：

```
dist/src/taskpane/index.html   任务窗格页面
dist/src/taskpane/main.js      编译后的 UI
dist/src/taskpane/styles.css
dist/src/commands/commands.html
dist/assets/icon-*.png
```

## 本地运行

```bash
npm start
# http://localhost:3000/src/taskpane/index.html
```

浏览器里只用于看界面和预览；插入公式需要 Word 宿主。

## 侧加载到 Word（Windows，共享文件夹方式）

1. 新建目录 `C:\addins`，把 `manifest.xml` 复制进去；
2. Word → 文件 → 选项 → 信任中心 → 信任中心设置 → **受信任的加载项目录**：
   - 添加 `C:\addins`；
   - 勾选「在菜单中显示」；
3. 重启 Word；
4. 插入 → 我的加载项 → 共享文件夹 → **Word LaTeX Suite** → 添加；
5. 开始选项卡右侧会出现 **LaTeX Suite → 公式输入** 按钮。

### HTTPS 说明

Office 加载项在桌面端通常要求 `https://localhost`。如果 Word 拒绝加载：

```bash
npx office-addin-dev-certs install
```

然后用生成的证书起一个 HTTPS 静态服务器（例如 `npx http-server dist -S -p 3000`），
并把 `manifest.xml` 中三处 `http://localhost:3000` 改为 `https://localhost:3000`。

## 侧加载（Mac）

1. `npm start`；
2. 把 `manifest.xml` 放到 `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/`；
3. 重启 Word → 插入 → 我的加载项 → 找到 **Word LaTeX Suite**。

## 常见问题

**按钮点击后窗格空白**
检查 `npm start` 是否在运行，以及浏览器能否打开 `http://localhost:3000/src/taskpane/index.html`。

**插入报错 "insertOoxml failed"**
说明宿主拒绝 OOXML。先确认 Word 版本 ≥ 2016；窗格会回退到段落 fragment 再试一次。
错误文本会显示在输入框下方。

**公式插入后是空白/乱码**
把 `build/omml-test.docx` 打开对照：仓库中的样例已经过 Word 验证。若你修改了 `src/core/latex.ts`，先跑 `npm test`。

**中文/符号显示为问号**
仅在 PowerShell 控制台输出时出现；文档与页面本身是 UTF-8。

## 验证脚本

```bash
npm test                                    # 25 个单测
node tools/emit-samples.mjs                 # 生成 build/samples.json
node tools/emit-docx.mjs                    # 生成 build/omml-doc（最小 docx）
powershell -File tools/zip-docx.ps1         # 打包为 build/omml-test.docx
powershell -File tools/test-omml-word.ps1   # 用 Word 打开并统计 OMaths
```
