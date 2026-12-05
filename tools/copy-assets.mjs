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
    fs.copyFileSync(path.join(paneSrc, file), path.join(paneOut, file));
  }
}

if (fs.existsSync(cmdSrc)) {
  for (const file of fs.readdirSync(cmdSrc)) {
    fs.copyFileSync(path.join(cmdSrc, file), path.join(cmdOut, file));
  }
}

// Copy the generated icons when present.
const iconDir = path.join(root, "assets");
if (fs.existsSync(iconDir)) {
  for (const file of fs.readdirSync(iconDir)) {
    fs.copyFileSync(path.join(iconDir, file), path.join(assetsOut, file));
  }
}

console.log("Copied static assets to dist/");

// Vendor the mhchem parser (ESM) for \ce / \pu chemistry.
const vendorOut = path.join(root, "dist", "vendor");
fs.mkdirSync(vendorOut, { recursive: true });
const mhchem = path.join(root, "node_modules", "mhchemparser", "esm", "mhchemParser.js");
if (fs.existsSync(mhchem)) fs.copyFileSync(mhchem, path.join(vendorOut, "mhchemParser.mjs"));
