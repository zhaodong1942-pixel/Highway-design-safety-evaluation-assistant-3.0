/* api-offline.js — 离线版接口适配层
 * 桌面端前端通过 fetch 调 FastAPI；离线版把这些 /api/* 请求交给 Pyodide Worker。
 * 返回统一包装为标准 Response，app.js 可尽量复用桌面端逻辑。
 *
 * 支持：project/upload/delete/template_preset/versions/check/chapter/save_chapter/
 *       generate_chapters/generate_chapter/assemble_docx/ai_text/figures/downloads
 */
(function () {
  "use strict";

  const origFetch = window.fetch.bind(window);
  const $ = (s) => document.querySelector(s);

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

  const json = (obj, status) =>
    new Response(JSON.stringify(obj), {
      status: status || 200,
      headers: { "Content-Type": "application/json; charset=utf-8" },
    });
  const fail = (msg, status) => json({ error: msg || "操作失败" }, status || 400);

  function progressCb() {
    const fill = $("#progressFill"), txt = $("#progressText");
    return (msg, ratio) => {
      if (fill && typeof ratio === "number") fill.style.width = Math.round(ratio * 100) + "%";
      if (txt && msg) txt.textContent = msg;
    };
  }

  const rpc = (name, ...args) => ensureEngine().then(() => PyBridge.call(name, ...args));
  function unwrap(res) {
    if (res && typeof res === "object" && res.error) return { error: String(res.error) };
    return { value: res };
  }
  function fdValue(fd, key, fallback) {
    if (!fd) return fallback;
    const v = fd.get(key);
    return v == null ? fallback : v;
  }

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
    const pid = fdValue(fd, "pid", null);

    if (path === "/api/health") {
      return json({ status: PyBridge.isReady() ? "ok" : "loading",
                    service: "公路项目安全性评价报告编制小助手（离线版）" });
    }
    if (path === "/api/project" && method === "POST") {
      const res = unwrap(await rpc("create_project"));
      return res.error ? fail(res.error, 500) : json({ pid: res.value });
    }
    if (path === "/api/projects" && method === "GET") {
      const res = unwrap(await rpc("list_projects"));
      return res.error ? fail(res.error, 500) : json({ projects: res.value });
    }
    if (path === "/api/upload" && method === "POST") {
      if (!fd) return fail("缺少上传数据", 400);
      return handleUpload(fd);
    }
    if (path === "/api/delete_upload" && method === "POST") {
      const filename = fdValue(fd, "filename", "");
      const res = unwrap(await rpc("delete_upload", pid, filename));
      return res.error ? fail(res.error, 400) : json(res.value);
    }
    if (path === "/api/template_preset" && method === "POST") {
      const res = unwrap(await rpc("set_template_preset", pid, fdValue(fd, "preset", "auto")));
      return res.error ? fail(res.error, 400) : json(res.value);
    }
    let m = path.match(/^\/api\/project\/([^/]+)\/versions$/);
    if (m && method === "GET") {
      const res = unwrap(await rpc("project_versions", decodeURIComponent(m[1])));
      return res.error ? fail(res.error, 404) : json(res.value);
    }
    m = path.match(/^\/api\/project\/([^/]+)$/);
    if (m && method === "GET") {
      const res = unwrap(await rpc("project_status", decodeURIComponent(m[1])));
      return res.error ? fail(res.error, 404) : json(res.value);
    }
    if (path === "/api/generate_chapters" && method === "POST") {
      const formJson = fdValue(fd, "form_json", "{}");
      const force = String(fdValue(fd, "force", "false")) === "true";
      const res = unwrap(await rpc("generate_chapters", pid, formJson, force, progressCb()));
      return res.error ? fail(res.error, 500) : json(res.value);
    }
    if (path === "/api/assessment_preflight" && method === "POST") {
      const res = unwrap(await rpc("assessment_preflight", pid, fdValue(fd, "form_json", "{}")));
      return res.error ? fail(res.error, 400) : json(res.value);
    }
    if (path === "/api/generate_chapter" && method === "POST") {
      const res = unwrap(await rpc("generate_chapter", pid, fdValue(fd, "no", 0), fdValue(fd, "form_json", "{}")));
      return res.error ? fail(res.error, 500) : json(res.value);
    }
    if (path === "/api/save_chapter" && method === "POST") {
      const res = unwrap(await rpc("save_chapter", pid, fdValue(fd, "no", 0), fdValue(fd, "content", ""), fdValue(fd, "expected_hash", "")));
      if (res.error) return fail(res.error, res.value && res.value.conflict ? 409 : 400);
      return json(res.value);
    }
    m = path.match(/^\/api\/chapter\/([^/]+)$/);
    if (m && method === "GET") {
      const res = unwrap(await rpc("read_chapter", decodeURIComponent(m[1]), u.searchParams.get("no") || 0));
      return res.error ? fail(res.error, 400) : json(res.value);
    }
    if (path === "/api/ai_text" && method === "POST") {
      const mode = fdValue(fd, "mode", "rewrite"), text = fdValue(fd, "text", "");
      // 优先走静态服务同源代理（密钥不进浏览器、不受 CORS 限制）；
      // 纯静态部署无 /__ai/chat（返回 404/405/501）时回退 Worker 内置 ai_text
      try {
        const r = await origFetch("/__ai/chat", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ mode, text }),
        });
        if (r.ok || r.status === 400) return r;
      } catch (e) { /* 回退 Worker */ }
      const res = unwrap(await rpc("ai_text", mode, text));
      return res.error ? fail(res.error, 400) : json(res.value);
    }
    if (path === "/api/check" && method === "POST") {
      const res = unwrap(await rpc("check_project", pid, fdValue(fd, "kinds", "consistency,preflight,caption")));
      return res.error ? fail(res.error, 400) : json(res.value);
    }
    if (path === "/api/assemble_docx" && method === "POST") {
      const res = unwrap(await rpc("assemble_docx", pid, progressCb()));
      return res.error ? fail(res.error, 500) : json(res.value);
    }
    if (path === "/api/generate" && method === "POST") {
      const res = unwrap(await rpc("generate", pid, fdValue(fd, "form_json", "{}"), progressCb()));
      return res.error ? fail(res.error, 500) : json(res.value);
    }
    if (path.startsWith("/api/download/") && method === "GET") {
      const targetPid = decodeURIComponent(path.split("/").pop());
      const kind = u.searchParams.get("kind") || "docx";
      const chapter = u.searchParams.get("chapter") || "";
      const meta = unwrap(await rpc("output_name", targetPid, kind, chapter));
      if (meta.error) return fail(meta.error, 404);
      const bytes = await rpc("read_file", targetPid, kind, chapter);
      if (bytes && bytes.error) return fail(bytes.error, 404);
      return new Response(bytes, { status: 200, headers: { "Content-Type": mimeFor(meta.value.name) } });
    }
    m = path.match(/^\/api\/version\/([^/]+)\/([^/]+)$/);
    if (m && method === "GET") {
      const kind = u.searchParams.get("kind") || "docx";
      const res = await rpc("read_version_file", decodeURIComponent(m[1]), decodeURIComponent(m[2]), kind);
      if (res && res.error) return fail(res.error, 404);
      return new Response(res.bytes, { status: 200, headers: { "Content-Type": mimeFor(res.name) } });
    }
    m = path.match(/^\/api\/figure\/([^/]+)\/([^/]+)$/);
    if (m && method === "GET") {
      const res = await rpc("read_figure", decodeURIComponent(m[1]), decodeURIComponent(m[2]));
      if (res && res.error) return fail(res.error, 404);
      return new Response(res.bytes, { status: 200, headers: { "Content-Type": "image/png" } });
    }
    return fail("离线版不支持该接口：" + path, 404);
  }

  window.fetch = function (input, init) {
    const url = typeof input === "string" ? input : (input && input.url) || "";
    let path = url;
    try { path = new URL(url, location.href).pathname; } catch (e) { /* 保持原样 */ }
    if (path.indexOf("/api/") !== 0) return origFetch(input, init);
    return handleApi(url, init).catch((e) => fail(e.message || String(e), 500));
  };

  function mimeFor(name) {
    const ext = String(name || "").split(".").pop().toLowerCase();
    return ({
      docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      md: "text/markdown;charset=utf-8",
      zip: "application/zip",
      png: "image/png",
    })[ext] || "application/octet-stream";
  }

  function downloadBlob(bytes, name) {
    const blob = new Blob([bytes], { type: mimeFor(name) });
    const href = URL.createObjectURL(blob);
    const tmp = document.createElement("a");
    tmp.href = href;
    tmp.download = name;
    document.body.appendChild(tmp);
    tmp.click();
    setTimeout(() => { URL.revokeObjectURL(href); tmp.remove(); }, 4000);
  }

  document.addEventListener("click", async (ev) => {
    const a = ev.target && ev.target.closest ? ev.target.closest('a[href*="/api/download/"], a[href*="/api/version/"]') : null;
    if (!a) return;
    ev.preventDefault();
    try {
      setEngine("loading", "正在准备下载…", 0.5);
      const u = new URL(a.getAttribute("href"), location.href);
      const path = u.pathname;
      let name, bytes;
      if (path.indexOf("/api/version/") === 0) {
        const m = path.match(/^\/api\/version\/([^/]+)\/([^/]+)$/);
        const res = await rpc("read_version_file", decodeURIComponent(m[1]), decodeURIComponent(m[2]), u.searchParams.get("kind") || "docx");
        if (res && res.error) throw new Error(res.error);
        name = res.name; bytes = res.bytes;
      } else {
        const pid = decodeURIComponent(path.split("/").pop());
        const kind = u.searchParams.get("kind") || "docx";
        const chapter = u.searchParams.get("chapter") || "";
        const meta = unwrap(await rpc("output_name", pid, kind, chapter));
        if (meta.error) throw new Error(meta.error);
        bytes = await rpc("read_file", pid, kind, chapter);
        if (bytes && bytes.error) throw new Error(bytes.error);
        name = meta.value.name;
      }
      downloadBlob(bytes, name);
      setEngine("ok", "离线计算引擎已就绪 · 全部计算在本地完成", 1);
    } catch (e) {
      setEngine("err", "下载失败：" + (e.message || e), 0);
      alert("下载失败：" + (e.message || e));
    }
  }, true);

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", () => {
      setEngine("loading", "正在加载离线计算引擎…", 0.02);
      ensureEngine();
    });
  } else {
    setEngine("loading", "正在加载离线计算引擎…", 0.02);
    ensureEngine();
  }

  const figureCache = new Map();
  async function figureBlobUrl(url) {
    if (figureCache.has(url)) return figureCache.get(url);
    const u = new URL(url, location.href);
    const m = u.pathname.match(/^\/api\/figure\/([^/]+)\/([^/]+)$/);
    if (!m) return null;
    const res = await rpc("read_figure", decodeURIComponent(m[1]), decodeURIComponent(m[2]));
    if (!res || res.error || !res.bytes) return null;
    const blobUrl = URL.createObjectURL(new Blob([res.bytes], { type: "image/png" }));
    figureCache.set(url, blobUrl);
    return blobUrl;
  }

  window.__offline = { setEngine, ensureEngine, figureBlobUrl };
})();
