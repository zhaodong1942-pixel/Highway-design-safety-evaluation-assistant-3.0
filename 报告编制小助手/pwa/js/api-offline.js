/* api-offline.js — 离线适配层（关键：前端 app.js 零改动）
 *
 * 桌面版前端通过 fetch 调 FastAPI 的 6 个端点；离线版没有服务器，
 * 这里拦截 /api/* 请求，转成对 Pyodide Worker（engine_bridge）的 RPC，
 * 并把返回值包装成标准 Response —— 因此 frontend/js/app.js 可原样复用，
 * 交互流程与在线版完全一致。
 *
 * 端点映射：
 *   GET  /api/health              → 引擎状态
 *   POST /api/project             → create_project
 *   POST /api/upload              → save_upload（data 分类自动解析）
 *   GET  /api/project/{pid}       → project_status
 *   POST /api/generate_chapters   → generate_chapters
 *   POST /api/assemble_docx       → assemble_docx
 *   POST /api/generate            → generate
 *   GET  /api/download/{pid}      → output_name + read_file（返回 Blob 下载）
 */
(function () {
  "use strict";

  const origFetch = window.fetch.bind(window);
  const $ = (s) => document.querySelector(s);

  // ---------- 引擎状态条 ----------
  function setEngine(state, msg, ratio) {
    const bar = $("#engineBar"), dot = $("#engineDot"), txt = $("#engineText"), fill = $("#engineFill");
    if (bar) bar.className = "engine-bar " + state;
    if (dot) dot.className = "engine-dot " + state;
    if (txt && msg) txt.textContent = msg;
    if (fill && typeof ratio === "number") fill.style.width = Math.round(ratio * 100) + "%";
    if (state === "ok") {
      const sd = $("#serverDot");
      if (sd) sd.className = "server-dot ok";
    }
  }

  function ensureEngine() {
    if (PyBridge.isReady()) return Promise.resolve();
    return PyBridge.load((msg, ratio) => setEngine("loading", msg, ratio))
      .then(() => setEngine("ok", "离线计算引擎已就绪 · 全部计算在本地完成", 1))
      .catch((e) => { setEngine("err", "引擎加载失败：" + e.message, 0); throw e; });
  }

  // ---------- 工具 ----------
  const json = (obj, status) =>
    new Response(JSON.stringify(obj), {
      status: status || 200,
      headers: { "Content-Type": "application/json; charset=utf-8" },
    });

  const fail = (msg, status) => json({ error: msg || "操作失败" }, status || 400);

  /** 生成过程的进度回显（复用页面上的进度条元素） */
  function progressCb() {
    const fill = $("#progressFill"), txt = $("#progressText");
    return (msg, ratio) => {
      if (fill && typeof ratio === "number") fill.style.width = Math.round(ratio * 100) + "%";
      if (txt && msg) txt.textContent = msg;
    };
  }

  const rpc = (name, ...args) => ensureEngine().then(() => PyBridge.call(name, ...args));

  /** engine_bridge 统一返回 {error} 表示失败 */
  function unwrap(res) {
    if (res && typeof res === "object" && res.error) return { error: String(res.error) };
    return { value: res };
  }

  // ---------- 各端点 ----------
  async function handleUpload(fd) {
    const pid = fd.get("pid");
    const category = fd.get("category") || "data";
    const files = fd.getAll("files").filter((f) => f && f.name);
    const saved = [];
    let parse = null, parseError = null;
    for (const f of files) {
      const bytes = new Uint8Array(await f.arrayBuffer());
      const res = unwrap(await rpc("save_upload", pid, category, f.name, bytes));
      if (res.error) return fail(res.error, 400);
      saved.push(...(res.value.saved || []));
      parse = res.value.parse != null ? res.value.parse : parse;
      parseError = res.value.parse_error || parseError;
    }
    return json({ saved, parse, parse_error: parseError });
  }

  async function handleApi(url, init) {
    const u = new URL(url, location.href);
    const path = u.pathname;
    const method = (init && init.method || "GET").toUpperCase();
    const fd = init && init.body instanceof FormData ? init.body : null;

    if (path === "/api/health") {
      return json({ status: PyBridge.isReady() ? "ok" : "loading",
                    service: "公路项目安全性评价报告编制小助手（离线版）" });
    }

    if (path === "/api/project" && method === "POST") {
      const res = unwrap(await rpc("create_project"));
      return res.error ? fail(res.error, 500) : json({ pid: res.value });
    }

    if (path === "/api/upload" && method === "POST") {
      if (!fd) return fail("缺少上传数据", 400);
      return handleUpload(fd);
    }

    const m = path.match(/^\/api\/project\/([^/]+)$/);
    if (m && method === "GET") {
      const res = unwrap(await rpc("project_status", decodeURIComponent(m[1])));
      return res.error ? fail(res.error, 404) : json(res.value);
    }

    if (path === "/api/generate_chapters" && method === "POST") {
      const pid = fd ? fd.get("pid") : null;
      const formJson = (fd && fd.get("form_json")) || "{}";
      const res = unwrap(await rpc("generate_chapters", pid, formJson, false, progressCb()));
      return res.error ? fail(res.error, 500) : json(res.value);
    }

    if (path === "/api/assemble_docx" && method === "POST") {
      const pid = fd ? fd.get("pid") : null;
      const res = unwrap(await rpc("assemble_docx", pid, progressCb()));
      return res.error ? fail(res.error, 500) : json(res.value);
    }

    if (path === "/api/generate" && method === "POST") {
      const pid = fd ? fd.get("pid") : null;
      const formJson = (fd && fd.get("form_json")) || "{}";
      const res = unwrap(await rpc("generate", pid, formJson, progressCb()));
      return res.error ? fail(res.error, 500) : json(res.value);
    }

    return fail("离线版不支持该接口：" + path, 404);
  }

  // ---------- fetch 拦截 ----------
  window.fetch = function (input, init) {
    const url = typeof input === "string" ? input : (input && input.url) || "";
    let path = url;
    try { path = new URL(url, location.href).pathname; } catch (e) { /* 保持原样 */ }
    if (path.indexOf("/api/") !== 0) return origFetch(input, init);
    return handleApi(url, init).catch((e) => fail(e.message || String(e), 500));
  };

  // ---------- 下载拦截（a[href=/api/download/...] 原为后端直链） ----------
  const MIME = {
    docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    md: "text/markdown;charset=utf-8",
    zip: "application/zip",
  };

  document.addEventListener("click", async (ev) => {
    const a = ev.target && ev.target.closest ? ev.target.closest('a[href*="/api/download/"]') : null;
    if (!a) return;
    ev.preventDefault();
    try {
      setEngine("loading", "正在准备下载…", 0.5);
      const u = new URL(a.getAttribute("href"), location.href);
      const pid = decodeURIComponent(u.pathname.split("/").pop());
      const kind = u.searchParams.get("kind") || "docx";
      const chapter = u.searchParams.get("chapter") || "";
      const meta = unwrap(await rpc("output_name", pid, kind, chapter));
      if (meta.error) throw new Error(meta.error);
      const bytes = await rpc("read_file", pid, kind, chapter);
      if (!(bytes instanceof Uint8Array)) throw new Error("读取文件失败");
      const name = meta.value.name;
      const ext = name.split(".").pop().toLowerCase();
      const blob = new Blob([bytes], { type: MIME[ext] || "application/octet-stream" });
      const href = URL.createObjectURL(blob);
      const tmp = document.createElement("a");
      tmp.href = href;
      tmp.download = name;
      document.body.appendChild(tmp);
      tmp.click();
      setTimeout(() => { URL.revokeObjectURL(href); tmp.remove(); }, 4000);
      setEngine("ok", "离线计算引擎已就绪 · 全部计算在本地完成", 1);
    } catch (e) {
      setEngine("err", "下载失败：" + (e.message || e), 0);
      alert("下载失败：" + (e.message || e));
    }
  }, true);

  // 页面打开即预热引擎（首次约 30~60 秒，含 WASM 与依赖加载）
  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", () => {
      setEngine("loading", "正在加载离线计算引擎…", 0.02);
      ensureEngine();
    });
  } else {
    setEngine("loading", "正在加载离线计算引擎…", 0.02);
    ensureEngine();
  }

  window.__offline = { setEngine, ensureEngine };
})();
