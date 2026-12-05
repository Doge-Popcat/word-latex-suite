#!/usr/bin/env node
/** HTTPS static server for sideloading into Word (uses office-addin-dev-certs). */
import https from "node:https";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";

const root = path.resolve(import.meta.dirname, "..", "dist");
const port = Number(process.env.PORT ?? 3000);
const certDir = path.join(os.homedir(), ".office-addin-dev-certs");

const types = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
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

const server = https.createServer(options, (req, res) => {
  const url = decodeURIComponent((req.url ?? "/").split("?")[0]);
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

server.listen(port, "localhost", () => {
  console.log(`HTTPS pane: https://localhost:${port}/src/taskpane/index.html`);
});
