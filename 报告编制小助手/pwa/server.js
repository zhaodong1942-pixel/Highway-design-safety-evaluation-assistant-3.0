// 离线版本地服务（Node 兜底方案）。用法：node server.js
// 功能：以本目录为站点根起静态服务，自动选端口（8080 起），自动打开浏览器。
"use strict";
const http = require("http");
const fs = require("fs");
const path = require("path");
const { exec } = require("child_process");

const ROOT = __dirname;
const MIME = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".wasm": "application/wasm",
  ".whl": "application/octet-stream",
  ".ttf": "font/ttf",
  ".png": "image/png",
  ".svg": "image/svg+xml",
  ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  ".md": "text/markdown; charset=utf-8",
  ".zip": "application/zip",
};

function start(p) {
  http.createServer((req, res) => {
    let pth;
    try {
      pth = decodeURIComponent((req.url || "/").split("?")[0]);
    } catch (e) {
      pth = "/";
    }
    if (pth.endsWith("/")) pth += "index.html";
    const fp = path.join(ROOT, pth);
    if (!fp.startsWith(ROOT)) { res.writeHead(403); return res.end("403"); }
    fs.readFile(fp, (err, data) => {
      if (err) { res.writeHead(404); return res.end("404 Not Found"); }
      res.writeHead(200, { "Content-Type": MIME[path.extname(fp).toLowerCase()] || "application/octet-stream" });
      res.end(data);
    });
  }).on("error", (e) => {
    if (e.code === "EADDRINUSE") start(p + 1);
    else console.error(e);
  }).listen(p, () => {
    console.log("=".repeat(52));
    console.log("  公路项目安全性评价报告编制小助手（离线版）");
    console.log("  访问地址: http://127.0.0.1:" + p);
    console.log("  关闭本窗口即停止服务。");
    console.log("=".repeat(52));
    exec('start "" http://127.0.0.1:' + p);
  });
}

start(process.env.PORT ? Number(process.env.PORT) : 8080);
