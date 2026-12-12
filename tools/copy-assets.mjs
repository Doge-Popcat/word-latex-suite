import fs from "node:fs";
import path from "node:path";

const root = path.resolve(import.meta.dirname, "..");
const paneSrc = path.join(root, "src", "taskpane");
const paneOut = path.join(root, "dist", "src", "taskpane");
const cmdSrc = path.join(root, "src", "commands");
const cmdOut = path.join(root, "dist", "src", "commands");
const assetsOut = path.join(root, "dist", "assets");

for (const dir of [paneOut, cmdOut, assetsOut]) fs.mkdirSync(dir, { recursive: true });

for (const file of fs.readdirSync(paneSrc)) {
  if (file.endsWith(".html") || file.endsWith(".css")) {
    fs.cpSync(path.join(paneSrc, file), path.join(paneOut, file), { recursive: true });
  }
}

if (fs.existsSync(cmdSrc)) {
  for (const file of fs.readdirSync(cmdSrc)) {
    fs.cpSync(path.join(cmdSrc, file), path.join(cmdOut, file), { recursive: true });
  }
}

// Copy the generated icons when present.
const iconDir = path.join(root, "assets");
if (fs.existsSync(iconDir)) {
  for (const file of fs.readdirSync(iconDir)) {
    if (file === "vsto" || file === "webview2") continue;
    fs.cpSync(path.join(iconDir, file), path.join(assetsOut, file), { recursive: true });
  }
}

// Inline the stylesheet: WebView2 virtual-host pages do not always apply
// external CSS, which left the pane unstyled.
const cssPath = path.join(paneOut, "styles.css");
if (fs.existsSync(cssPath)) {
  const css = fs.readFileSync(cssPath, "utf8");
  for (const file of fs.readdirSync(paneOut)) {
    if (!file.endsWith(".html")) continue;
    const htmlPath = path.join(paneOut, file);
    const html = fs.readFileSync(htmlPath, "utf8");
    const inlined = html.replace(
      /<link[^>]*href="styles\.css"[^>]*\/?>/,
      "<style>\n" + css + "\n</style>",
    );
    if (inlined !== html) fs.writeFileSync(htmlPath, inlined, "utf8");
  }
}


// Cache-bust the pane module so WebView2 always loads the new build.
const stamp = Date.now().toString(36);
for (const file of fs.readdirSync(paneOut)) {
  if (!file.endsWith(".html")) continue;
  const p = path.join(paneOut, file);
  const html = fs.readFileSync(p, "utf8").replace(/main\.js\?v=[^"]+/, "main.js?v=" + stamp);
  fs.writeFileSync(p, html, "utf8");
}
console.log("Copied static assets to dist/");

// Vendor the mhchem parser (ESM) for \ce / \pu chemistry.
const vendorOut = path.join(root, "dist", "vendor");
fs.mkdirSync(vendorOut, { recursive: true });
const mhchem = path.join(root, "node_modules", "mhchemparser", "esm", "mhchemParser.js");
if (fs.existsSync(mhchem)) fs.cpSync(mhchem, path.join(vendorOut, "mhchemParser.mjs"), { recursive: true });



