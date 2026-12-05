#!/usr/bin/env node
/**
 * Rewrite relative ES module specifiers in dist so every build gets fresh
 * module URLs. WebView2/Office cache add-in resources aggressively; without
 * this the pane can run new UI code against an old snippet engine.
 */
import fs from "node:fs";
import path from "node:path";

const root = path.resolve(import.meta.dirname, "..");
const distSrc = path.join(root, "dist", "src");
const stamp = Date.now().toString(36);

function walk(dir) {
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (entry.isDirectory()) walk(full);
    else if (entry.name.endsWith(".js")) stampFile(full);
  }
}

function stampFile(file) {
  let source = fs.readFileSync(file, "utf8");
  const before = source;
  source = source.replace(
    /(from\s+|import\s*\(\s*)(["'])(\.\.?\/[^"']+\.js)\2/g,
    (match, prefix, quote, spec) => {
      if (spec.includes("?")) return match;
      return `${prefix}${quote}${spec}?v=${stamp}${quote}`;
    },
  );
  if (source !== before) fs.writeFileSync(file, source, "utf8");
}

if (fs.existsSync(distSrc)) walk(distSrc);
console.log(`Stamped module imports with v=${stamp}`);
