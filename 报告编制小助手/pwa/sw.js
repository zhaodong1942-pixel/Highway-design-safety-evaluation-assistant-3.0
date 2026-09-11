/* sw.js — Service Worker：离线缓存
 *
 * 策略：
 *   - 导航请求（HTML）+ JS 走 **Network-First**：联网时取最新版（改代码立即生效），离线回退缓存。
 *   - 其他静态资源（wasm / wheel / 引擎源码 / 字体 / 模板 / css / 图标）走 **Cache-First**：
 *     首次联网拉取后进缓存，之后断网可用（这些大文件不常变）。
 *   - 跨域请求不缓存：本应用运行期零第三方 CDN 依赖。
 */
"use strict";

const CACHE = "highway-report-offline-v1";
const SHELL = [
  "./",
  "./index.html",
  "./css/style.css",
  "./js/app.js",
  "./js/pyodide_bridge.js",
  "./js/pyodide_worker.js",
  "./js/api-offline.js",
  "./manifest.json",
  "./icon.svg",
  "./icon-192.png",
  "./icon-512.png",
];

self.addEventListener("install", (e) => {
  e.waitUntil(
    caches.open(CACHE)
      .then((c) => c.addAll(SHELL))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener("activate", (e) => {
  e.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener("fetch", (e) => {
  const req = e.request;
  if (req.method !== "GET") return;
  const url = new URL(req.url);
  if (url.origin !== location.origin) return;

  // .wasm 强制修正 MIME：部分静态托管网关把 .wasm 返回为 application/octet-stream，
  // 浏览器会拒绝以 streaming 方式编译 Pyodide；这里改写响应头再返回
  // （本地 serve.py / server.js 已是正确类型，无副作用）。
  if (url.pathname.endsWith(".wasm")) {
    e.respondWith(wasmFix(req));
    return;
  }

  // 导航 + JS 走 Network-First（拿最新代码，离线回退缓存）
  if (req.mode === "navigate" || req.destination === "script") {
    e.respondWith(networkFirst(req));
    return;
  }

  // 其他静态资源（wheel / 引擎源码 / 字体 / 模板 / css / 图标）走 Cache-First
  e.respondWith(cacheFirst(req));
});

async function networkFirst(req) {
  const c = await caches.open(CACHE);
  try {
    const resp = await fetch(req);
    if (resp && resp.ok) c.put(req, resp.clone());
    return resp;
  } catch (err) {
    const hit = await c.match(req);
    if (hit) return hit;
    return new Response("offline", { status: 503, statusText: "Offline" });
  }
}

async function cacheFirst(req) {
  const c = await caches.open(CACHE);
  const hit = await c.match(req);
  if (hit) return hit;
  try {
    const resp = await fetch(req);
    if (resp && resp.ok) c.put(req, resp.clone());
    return resp;
  } catch (err) {
    return new Response("offline", { status: 503, statusText: "Offline" });
  }
}

// .wasm 响应头修正：无论来自网络还是缓存，统一改写 Content-Type 为 application/wasm
async function wasmFix(req) {
  const c = await caches.open(CACHE);
  let resp = await c.match(req);
  if (!resp) {
    try {
      resp = await fetch(req);
    } catch (err) {
      resp = null;
    }
    if (resp && resp.ok) {
      c.put(req, resp.clone()); // 缓存原始响应，下面返回时再改写 header
      const headers = new Headers(resp.headers);
      headers.set("Content-Type", "application/wasm");
      return new Response(resp.body, { status: resp.status, statusText: resp.statusText, headers });
    }
    return new Response("wasm fetch failed", { status: 502, statusText: "Bad Gateway" });
  }
  const headers = new Headers(resp.headers);
  headers.set("Content-Type", "application/wasm");
  return new Response(resp.body, { status: resp.status, statusText: resp.statusText, headers });
}
