#!/usr/bin/env node
/** HTTPS static server for sideloading into Word (uses office-addin-dev-certs). */
import https from "node:https";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { parseLatex, toWordFragment } from "../dist/src/core/latex.js";

const root = path.resolve(import.meta.dirname, "..", "dist");
const port = Number(process.env.PORT ?? 3000);
const certDir = path.join(os.homedir(), ".office-addin-dev-certs");

const types = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".mjs": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".png": "image/png",
  ".svg": "image/svg+xml",
  ".xml": "text/xml; charset=utf-8",
  ".map": "application/json",
};

const options = {
  key: fs.readFileSync(path.join(certDir, "localhost.key")),
  cert: fs.readFileSync(path.join(certDir, "localhost.crt")),
};

function readBody(req) {
  return new Promise((resolve, reject) => {
    let body = "";
    req.on("data", (chunk) => {
      body += chunk;
      if (body.length > 1_000_000) reject(new Error("body too large"));
    });
    req.on("end", () => resolve(body));
    req.on("error", reject);
  });
}

const server = https.createServer(options, async (req, res) => {
  const url = decodeURIComponent((req.url ?? "/").split("?")[0]);

  // Native add-in endpoint: LaTeX -> WordprocessingML (OMML) fragment.
  if (url === "/omml" && req.method === "POST") {
    try {
      const body = JSON.parse((await readBody(req)) || "{}");
      const latex = String(body.latex ?? "");
      const display = Boolean(body.display);
      const fragment = toWordFragment(parseLatex(latex), display);
      res.writeHead(200, { "content-type": "application/json; charset=utf-8", "cache-control": "no-store" });
      res.end(JSON.stringify({ ok: true, omml: fragment }));
    } catch (error) {
      res.writeHead(400, { "content-type": "application/json; charset=utf-8" });
      res.end(JSON.stringify({ ok: false, error: String(error?.message ?? error) }));
    }
    return;
  }

  let file = path.join(root, url);
  if (url === "/" || url.endsWith("/")) file = path.join(file, "index.html");

  if (!file.startsWith(root)) {
    res.writeHead(403).end("forbidden");
    return;
  }

  fs.readFile(file, (error, data) => {
    if (error) {
      res.writeHead(404, { "content-type": "text/plain; charset=utf-8" });
      res.end(`Not found: ${url}`);
      return;
    }
    res.writeHead(200, {
      "content-type": types[path.extname(file)] ?? "application/octet-stream",
      "cache-control": "no-store",
    });
    res.end(data);
  });
});

server.listen(port, () => {
  console.log(`HTTPS pane: https://localhost:${port}/src/taskpane/index.html`);
});


