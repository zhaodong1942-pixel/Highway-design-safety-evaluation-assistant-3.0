/* 公路项目安全性评价报告编制小助手 - 前端逻辑 */
/* 2026-12-01 UI 对齐商耘AI 编辑页（两态）：
   setup=生成前表单流 / workspace=文档工作台（U2 目录树 + U3 纸面预览/编辑）。
   后端 API 与业务口径零变更：两阶段生成、轮询、单章重生成、章节读写、
   未保存保护、表格行数确认、技能失败上报全部保留。 */
(function () {
  "use strict";

  let pid = null;
  let busy = false;
  // 技能失败章上报（P0-2）：从 /api/project/{pid} 或生成响应中刷新，
  // 用于目录树失败章红色高亮与原因展示
  let skillsFailed = [];
  let skillsFailedMsgs = {};

  // ===== 两态视图与工作台状态（2026-12-01 UI 对齐） =====
  // view: setup=生成前表单流 / outline=大纲预览页（2026-12-02 新增中间态） / workspace=文档工作台
  let view = "setup";
  let wsAvailable = false;      // 是否已有分章成果（决定顶栏「文档工作台」入口）
  let wsChapters = [];          // 最近一次项目状态应用时的章节数组
  const contentCache = {};      // no -> 章节 md 内容（目录树节列表/纸面预览复用）
  const sectionCache = {};      // no -> [{id,text}] 节标题列表（H2/H3，首个标题为章题不计）
  const reviewLocationCache = {}; // no -> {source, placeholders:[{line,count,path}]}
  let reviewLocationLoadKey = "";
  let reviewLocationLoadPromise = null
  const collapsedSet = new Set(); // 目录树中手动收起的章号（默认全部展开，对齐参考页）
  let paperNo = 0;              // 纸面当前打开的章号
  let projectStatus = null;     // 最近的服务端快照，表单变化时仅重算展示
  let paperEditMode = false;    // 纸面是否处于编辑态

  const $ = (sel) => document.querySelector(sel);
  const $$ = (sel) => document.querySelectorAll(sel);

  // 线性 SVG 图标（2026-12-24：替换 ✎ / 👁 / ✍ 等 emoji，统一界面图标风格）
  const SVG_EDIT = '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M17 3a2.828 2.828 0 1 1 4 4L7.5 20.5 2 22l1.5-5.5L17 3z"/></svg>';
  const SVG_EYE = '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/><circle cx="12" cy="12" r="3"/></svg>';
  const SVG_SPARK = '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 3l1.8 4.7L18.5 9.5l-4.7 1.8L12 16l-1.8-4.7L5.5 9.5l4.7-1.8L12 3z"/><path d="M19 15l.9 2.1L22 18l-2.1.9L19 21l-.9-2.1L16 18l2.1-.9L19 15z"/></svg>';

  const ALL_CATS = ["doc", "table", "template", "skill"];
  const API_CAT = {
    doc: "data", table: "data",
    template: "template", skill: "skill",
  };

  // ============ 初始化 ============
  // 会话续用：地址栏 ?pid= 指定 → 最近有分章成果的会话 → 新建；
  // 最终 pid 固定到地址栏（history.replaceState），刷新/分享均回到同一会话。
  async function init() {
    checkHealth();
    setInterval(checkHealth, 5000);
    try {
      pid = new URLSearchParams(location.search).get("pid");
      let st = pid ? await fetchProject(pid) : null;
      if (!st) pid = null;
      // 2026-12-02 定版：首页=信息填写页，不再自动捡历史有成果的会话；
      // 历史会话经带 ?pid= 的链接恢复，落在首页，工作台由顶栏按钮手动进入
      if (!pid) {
        pid = (await (await fetch("/api/project", { method: "POST" })).json()).pid;
      }
      history.replaceState(null, "", "?pid=" + encodeURIComponent(pid));
      if (st) restoreSession(st);
      refreshGenButtons();
    } catch (e) {
      markDot("err");
    }
  }

  async function fetchProject(id) {
    const r = await fetch("/api/project/" + encodeURIComponent(id));
    return r.ok ? r.json() : null;
  }

  // 表单字段 id → meta.form 键（回填历史会话表单用；与 collectForm 对应）
  const FORM_FIELD_MAP = {
    f_project_name: "project_name", f_consultant: "consultant", f_project_no: "project_no",
    f_design_speed: "design_speed", f_road_class: "road_class", f_route_length: "route_length",
    f_start_stake: "start_stake", f_end_stake: "end_stake", f_eval_stage: "eval_stage",
    f_traffic_volume: "traffic_volume", f_work_time: "work_time", f_report_date: "report_date",
  };

  // 载入历史会话：回填表单、上传汇总（2026-12-02 定版：首页=信息填写页，
  // 有分章成果也不再自动进工作台，由顶栏「文档工作台」按钮手动进入）
  function restoreSession(st) {
    const form = st.form || {};
    Object.keys(FORM_FIELD_MAP).forEach((id) => {
      const el = $("#" + id);
      const v = form[FORM_FIELD_MAP[id]];
      if (el && v) el.value = v;
    });
    refreshUploadSummary();
    const cnt = applyProjectStatus(st);
    if (!cnt) {
      // 无成果但上次有中断/失败记录：把服务端 progress 原因亮出来
      if (st.status === "error" && st.progress) {
        $("#errorArea").classList.remove("hidden");
        $("#errorArea").textContent = "❌ " + st.progress;
      }
    }
  }

  // ===== 视图切换（U1）：setup 表单流 / outline 大纲预览 / workspace 文档工作台 =====
  function setView(v) {
    view = v;
    $("#setupView").classList.toggle("hidden", v !== "setup");
    $("#outlineView").classList.toggle("hidden", v !== "outline");
    $("#workspace").classList.toggle("hidden", v !== "workspace");
    $("#docBar").classList.toggle("hidden", v !== "workspace");
    $("#btnEnterWs").classList.toggle("hidden", v === "workspace" || !wsAvailable);
    // 切回生成前态时收起移动端目录抽屉
    if (v === "setup") $("#tocPanel").classList.remove("open");
  }

  // 进入文档工作台：刷新章节状态 → 切视图 → 标题条/字数 → 默认打开第 1 章
  async function enterWorkspace() {
    const st = await refreshChapterListFromProject();
    if (!st) return;
    setView("workspace");
    setResultLinks(st);
    updateDocName(st);
    refreshWordCount();
    if (!paperNo && wsChapters.length) openChapterPaper(wsChapters[0].no);
  }

  function updateDocName(st) {
    const name = (st.form || {}).project_name
      || ($("#f_project_name") ? $("#f_project_name").value.trim() : "")
      || "未命名项目";
    $("#docName").textContent = name;
  }

  // 总字数：全文 md 去空白字符数。全文 MD 在合并（assemble_docx）后才存在，
  // 分章就绪但未合并时跳过请求（避免 404），提示「合并后统计」。
  async function refreshWordCount() {
    try {
      const st = await fetchProject(pid);
      const docx = st && (st.status === "done") && (st.docx || (st.output || {}).docx);
      if (!docx) {
        $("#docWords").textContent = "合并后统计";
        return;
      }
      const r = await fetch("/api/download/" + encodeURIComponent(pid) + "?kind=full_md");
      if (!r.ok) throw new Error("HTTP " + r.status);
      const t = await r.text();
      $("#docWords").textContent = t.replace(/\s/g, "").length.toLocaleString("zh-CN");
    } catch (e) {
      $("#docWords").textContent = "—";
    }
  }

  // 结果下载入口 → 工作台标题条按钮（替代原 resultArea 链接；
  // 2026-12-02：「下载全文 MD」入口已移除，仅保留 Word 报告下载；
  // 2026-12-04 与「汇总 Word 报告」合并：未产出 DOCX 时本入口无任何功能，原指路文案
  // 「完整 DOCX 请点…」是零功能占位、与汇总按钮同屏重复 → 直接隐藏，产出后才显示）
  function setResultLinks(st) {
    const dlDocx = $("#dlDocxBar");
    const docx = st.docx || (st.output || {}).docx;
    const done = st.status === "done" && !!docx;
    dlDocx.classList.toggle("hidden", !done);
    if (done) dlDocx.href = "/api/download/" + encodeURIComponent(pid) + "?kind=docx";
  }

  async function checkHealth() {
    const dot = $("#serverDot");
    try {
      const r = await fetch("/api/health");
      markDot(r.ok ? "ok" : "err");
    } catch (e) {
      markDot("err");
    }
  }

  function markDot(state) {
    const d = $("#serverDot");
    if (!d) return;
    d.className = "server-dot" + (state ? " " + state : "");
  }

  // ============ 上传（2026-12-01 对齐商耘AI #/report：整卡点击+拖拽+进度+成败反馈） ============
  // 单文件大小上限对齐参考站（300MB）；上传接口与 category 字段不变
  const MAX_UPLOAD_BYTES = 300 * 1024 * 1024;

  function bindUploads() {
    $$(".upload-card").forEach((card) => {
      const cat = card.dataset.cat;
      const input = card.querySelector(".file-input");
      if (!input) return;
      // 整卡点击唤起文件选择（上传中不响应）
      card.addEventListener("click", () => {
        if (card.classList.contains("uploading")) return;
        input.click();
      });
      // 拖拽上传
      ["dragenter", "dragover"].forEach((ev) =>
        card.addEventListener(ev, (e) => {
          e.preventDefault();
          card.classList.add("dragover");
        }));
      ["dragleave", "drop"].forEach((ev) =>
        card.addEventListener(ev, (e) => {
          e.preventDefault();
          card.classList.remove("dragover");
        }));
      card.addEventListener("drop", (e) => {
        const files = e.dataTransfer && e.dataTransfer.files;
        if (files && files.length && !card.classList.contains("uploading")) {
          upload(cat, files, card);
        }
      });
      input.addEventListener("change", () => {
        if (input.files.length) upload(cat, input.files, card);
        input.value = ""; // 允许再次选择同一文件（重试场景）
      });
    });
  }

  // 卡片内状态机：idle / uploading(带百分比进度) / done / error(带重新上传)
  function setUploadState(card, mode, opts = {}) {
    const stateEl = card.querySelector(".upload-state");
    const prog = card.querySelector(".upload-progress");
    if (!stateEl || !prog) return;
    const fill = prog.querySelector(".up-fill");
    const pct = prog.querySelector(".up-pct");
    card.classList.toggle("uploading", mode === "uploading");
    if (mode === "uploading") {
      prog.classList.remove("hidden");
      stateEl.className = "upload-state";
      stateEl.textContent = "";
      fill.style.width = (opts.pct || 0) + "%";
      pct.textContent = "上传中... " + Math.round(opts.pct || 0) + "%";
      return;
    }
    prog.classList.add("hidden");
    if (mode === "done") {
      stateEl.className = "upload-state done";
      stateEl.textContent = "✓ 已上传 " + opts.count + " 份";
    } else if (mode === "error") {
      stateEl.className = "upload-state error";
      stateEl.textContent = "";
      stateEl.appendChild(document.createTextNode(opts.message));
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "retry-btn";
      btn.textContent = "重新上传";
      btn.addEventListener("click", (e) => {
        e.stopPropagation();
        card.querySelector(".file-input").click();
      });
      stateEl.appendChild(btn);
    } else {
      stateEl.className = "upload-state";
      stateEl.textContent = "尚未选择文件";
    }
  }

  async function upload(cat, files, card) {
    if (!pid) return;
    for (const f of files) {
      if (f.size > MAX_UPLOAD_BYTES) {
        setUploadState(card, "error", { message: "上传失败：「" + f.name + "」超过 300MB 大小限制" });
        return;
      }
    }
    setUploadState(card, "uploading", { pct: 0 });
    const fd = new FormData();
    fd.append("pid", pid);
    fd.append("category", API_CAT[cat] || "data");
    for (const f of files) fd.append("files", f);
    // 使用 fetch 以便离线版 api-offline.js 可以统一拦截；桌面版仍走同一 POST /api/upload。
    try {
      const r = await fetch("/api/upload", { method: "POST", body: fd });
      const j = await r.json().catch(() => ({}));
      if (!r.ok) {
        setUploadState(card, "error", { message: "上传失败：" + (j.error || "HTTP " + r.status) });
        return;
      }
      if (j.parse_error) alert("⚠ 文件已保存，但数据解析失败：\n" + (j.parse_error.split("\n")[0] || "格式不支持")
        + "\n\n请检查文件格式，或转换为 .docx / .xlsx 后重新上传。");
      setUploadState(card, "done", { count: files.length });
      refreshUploadSummary();
    } catch (e) {
      setUploadState(card, "error", { message: "上传失败：网络错误，请检查服务是否运行" });
    }
  }

  function renderTemplateSource(st) {
    const source = st.template_source || { mode: "none", name: "未找到可用模板" };
    const label = source.mode === "uploaded" ? "当前使用本项目上传模板" : (source.mode === "builtin" ? "当前使用内置通用模板" : "没有 DOCX 模板，将使用内置文档构建");
    $("#templateSource").textContent = label + " · " + source.name;
  }

  async function saveTemplatePreset() {
    const fd = new FormData(); fd.append("pid", pid); fd.append("preset", $("#templatePreset").value);
    try {
      const r = await fetch("/api/template_preset", { method: "POST", body: fd });
      const j = await r.json(); if (!r.ok) throw new Error(j.error || "保存失败");
      renderTemplateSource({ template_source: j.template_source });
    } catch (e) { alert("模板预设保存失败：" + e.message); }
  }

  function renderVersions(versions) {
    const ul = $("#versionList"); ul.innerHTML = "";
    (versions || []).slice().reverse().forEach((v) => {
      const li = document.createElement("li");
      const versionMeta = [v.upload_version != null ? "资料v" + v.upload_version : "", v.chapters_version != null ? "章节v" + v.chapters_version : "", v.template_mode || "", v.review_summary ? "体检错误 " + ((v.review_summary.counts || {}).error || 0) : ""].filter(Boolean).join(" · ");
      li.appendChild(document.createTextNode(new Date((v.created || 0) * 1000).toLocaleString("zh-CN") + " · " + (v.label || "报告版本") + (versionMeta ? " · " + versionMeta : "")));
      [["docx", "Word"], ["full_md", "全文 MD"], ["zip", "分章 ZIP"]].forEach(([kind, label]) => {
        if (!v.files || !v.files[kind]) return;
        const a = document.createElement("a"); a.href = "/api/version/" + encodeURIComponent(pid) + "/" + encodeURIComponent(v.id) + "?kind=" + kind; a.textContent = label; li.appendChild(a);
      });
      ul.appendChild(li);
    });
  }
  function renderFigurePanel(figures) {
    const f = figures || {};
    $("#figurePanel").textContent = f.caption_count
      ? "图注 " + f.caption_count + " 处 · 自动生成图片 " + (f.generated_count || 0) + " 张 · 待补图/核对 " + (f.missing_count || 0) + " 处。当前自动生成仅涵盖 V85 运行速度图。"
      : "生成分章后统计图注和 V85 图片；项目设计图需人工提供并复核。";
    const grid = $("#figureGrid"); grid.innerHTML = "";
    (f.generated || []).forEach((item) => {
      const card = document.createElement("div"); card.className = "figure-card";
      const img = document.createElement("img"); img.alt = item.title; img.loading = "lazy";
      const url = "/api/figure/" + encodeURIComponent(pid) + "/" + encodeURIComponent(item.file);
      // 离线版通过 api-offline 获取 Blob；桌面版直接使用服务端图片地址。
      if (window.__offline && typeof window.__offline.figureBlobUrl === "function") {
        window.__offline.figureBlobUrl(url).then((u) => { if (u) img.src = u; }).catch(() => { img.src = url; });
      } else {
        img.src = url;
      }
      const caption = document.createElement("p"); caption.textContent = "第 " + item.no + " 章 · " + item.title;
      card.append(img, caption); grid.appendChild(card);
    });
  }

  async function openHistory() {
    $("#historyOverlay").classList.remove("hidden"); const list = $("#historyList"); list.innerHTML = "";
    $("#historyStatus").textContent = "正在读取本机项目…";
    try {
      const r = await fetch("/api/projects"); if (!r.ok) throw new Error("HTTP " + r.status);
      const projects = (await r.json()).projects || [];
      $("#historyStatus").textContent = projects.length ? "本机项目与成果版本" : "尚无历史项目";
      projects.forEach((project) => {
        const li = document.createElement("li"); li.className = "history-project";
        const title = document.createElement("b"); title.textContent = project.project_name || "未命名项目";
        const review = project.review_summary && project.review_summary.counts ? " · 体检错误 " + (project.review_summary.counts.error || 0) : "";
        const meta = document.createElement("span"); meta.className = "history-meta"; meta.textContent = new Date((project.updated_at || project.created || 0) * 1000).toLocaleString("zh-CN") + " · " + (project.current_stage || project.status || "") + " · " + (project.last_action || "") + review + " · " + (project.version_count || 0) + " 个版本";
        const open = document.createElement("button"); open.type = "button"; open.className = "btn-secondary"; open.textContent = "打开项目"; open.addEventListener("click", () => { location.href = "?pid=" + encodeURIComponent(project.pid); });
        const head = document.createElement("div"); head.className = "history-project-head"; head.append(title, meta, open); li.appendChild(head);
        const versions = document.createElement("ul"); versions.className = "history-versions";
        fetch("/api/project/" + encodeURIComponent(project.pid) + "/versions").then((x) => x.json()).then((data) => (data.versions || []).slice().reverse().forEach((v) => {
          const row = document.createElement("li"); const vm = [v.upload_version != null ? "资料v" + v.upload_version : "", v.chapters_version != null ? "章节v" + v.chapters_version : "", v.template_mode || ""].filter(Boolean).join(" · "); row.appendChild(document.createTextNode(new Date((v.created || 0) * 1000).toLocaleString("zh-CN") + " · " + (v.label || "报告成果") + (vm ? " · " + vm : "")));
          [["docx", "Word"], ["full_md", "全文 MD"], ["zip", "分章 ZIP"]].forEach(([kind, label]) => { if (!v.files || !v.files[kind]) return; const a = document.createElement("a"); a.href = "/api/version/" + encodeURIComponent(project.pid) + "/" + encodeURIComponent(v.id) + "?kind=" + kind; a.textContent = label; row.appendChild(a); });
          versions.appendChild(row);
        })).catch(() => {});
        li.appendChild(versions); list.appendChild(li);
      });
    } catch (e) { $("#historyStatus").textContent = "读取项目历史失败：" + e.message; }
  }
  function closeHistory() { $("#historyOverlay").classList.add("hidden"); }

  async function refreshUploadSummary() {
    if (!pid) return;
    try {
      const r = await fetch("/api/project/" + pid);
      const j = await r.json();
      const files = j.files || {};
      updateChecks(j);
      renderTemplateSource(j);
      const names = Object.keys(files);
      // 每个上传分类显示状态
      ALL_CATS.forEach((cat) => {
        const state = $(`.upload-state[data-state="${cat}"]`);
        if (!state) return;
        const catFiles = names.filter((n) => files[n].category === API_CAT[cat]);
        if (catFiles.length === 0) {
          state.classList.remove("done");
          state.textContent = "尚未选择文件";
        } else {
          state.classList.add("done");
          state.textContent = "已上传 " + catFiles.length + " 份";
        }
      });
      // 总览
      const sum = $("#uploadSummary");
      if (names.length === 0) {
        sum.classList.add("hidden");
      } else {
        sum.classList.remove("hidden");
        $("#uploadCount").textContent = names.length;
        const ul = $("#fileNames");
        ul.innerHTML = "";
        names.forEach((n) => {
          const li = document.createElement("li");
          li.title = n;
          const name = document.createElement("span");
          name.className = "fname";
          name.textContent = n;
          const del = document.createElement("button");
          del.type = "button";
          del.className = "file-del";
          del.textContent = "✕";
          del.title = "删除该文件";
          // 逐文件绑定各自的文件名与按钮，点击只作用于本文件
          del.addEventListener("click", () => deleteUploadFile(n, del));
          li.appendChild(name);
          li.appendChild(del);
          ul.appendChild(li);
        });
      }
      // 上传/删除文件后同步刷新生成按钮可用性（事件驱动，不做轮询）
      refreshGenButtons();
    } catch (e) { /* 忽略 */ }
  }

  // 删除误传/不再需要的已上传文件：确认后调后端；
  // 请求期间按钮置灰显示加载态，失败时恢复按钮并明确提示（原文件未被删除）；
  // 成功后整体刷新汇总（列表/各分类卡计数/生成按钮可用性均由服务端状态重算）
  async function deleteUploadFile(filename, btn) {
    if (btn.disabled) return;
    if (!confirm("确定删除文件「" + filename + "」吗？\n删除后如仍需要，请重新上传。")) return;
    btn.disabled = true;
    btn.textContent = "⏳";
    const fd = new FormData();
    fd.append("pid", pid);
    fd.append("filename", filename);
    try {
      const r = await fetch("/api/delete_upload", { method: "POST", body: fd });
      const j = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(j.error || "HTTP " + r.status);
      await refreshUploadSummary();
    } catch (e) {
      alert("删除失败：" + e.message + "\n\n文件「" + filename + "」未被删除。");
      btn.disabled = false;
      btn.textContent = "✕";
    }
  }

  // ============ 表单 ============
  function collectForm() {
    const m = (id) => { const el = $("#" + id); return el ? el.value.trim() : ""; };
    return {
      project_name: m("f_project_name"),
      consultant: m("f_consultant"),
      project_no: m("f_project_no"),
      design_speed: m("f_design_speed"),
      road_class: m("f_road_class"),
      route_length: m("f_route_length"),
      start_stake: m("f_start_stake"),
      end_stake: m("f_end_stake"),
      design_stage: m("f_eval_stage"),
      eval_stage: m("f_eval_stage"),
      traffic_volume: m("f_traffic_volume"),
      work_time: m("f_work_time"),
      report_date: m("f_report_date"),
    };
  }

  function bindExtras() {
    ["input", "change"].forEach((event) => {
      $("#setupView").addEventListener(event, () => renderPrecheck());
    });
    $("#btnToggleExtra").addEventListener("click", () => {
      $("#extraFields").classList.toggle("hidden");
      $("#btnToggleExtra").textContent =
        $("#extraFields").classList.contains("hidden")
          ? "更多信息（可选）" : "收起更多信息";
    });
    $("#btnToggleMore").addEventListener("click", () => {
      $("#moreFiles").classList.toggle("hidden");
      $("#btnToggleMore").textContent =
        $("#moreFiles").classList.contains("hidden")
          ? "更多资料（可选）" : "收起更多资料";
    });
    $("#btnConfirmInfo").addEventListener("click", () => {
      const f = collectForm();
      if (!f.project_name) {
        alert("请先填写项目名称");
        $("#f_project_name").focus();
        return;
      }
      alert("已确认项目信息：\n  项目：" + f.project_name
        + (f.consultant ? "\n  咨询单位：" + f.consultant : "")
        + (f.design_speed ? "\n  设计速度：" + f.design_speed + " km/h" : "")
        + (f.road_class ? "\n  公路等级：" + f.road_class : ""));
    });
    // 下一步：生成大纲（2026-12-02 新增）→ 进入大纲预览页，而非直接分章编辑
    $("#btnToOutline").addEventListener("click", openOutline);
    // 新建会话（会话续用后必须有出口）：创建空白会话并带 ?pid= 重新进入
    $("#btnNewSession").addEventListener("click", async () => {
      if (busy) return;
      try {
        const r = await fetch("/api/project", { method: "POST" });
        location.href = "?pid=" + (await r.json()).pid;
      } catch (e) {
        alert("新建会话失败：" + e.message);
      }
    });
    $("#templatePreset").addEventListener("change", saveTemplatePreset);
    $("#btnHistory").addEventListener("click", openHistory);
    $("#btnHistoryClose").addEventListener("click", closeHistory);
    $("#historyOverlay").addEventListener("click", (e) => { if (e.target.id === "historyOverlay") closeHistory(); });
  }
  // ============ 大纲预览页（2026-12-02 新增：分章生成前的中间态，纯前端） ============
  // 展示报告 12 章框架：已有分章成果时展示真实章/节标题树，否则按引擎固定
  // 章标题（与 backend/engine/chapters.py CHAPTERS 一致）显示「待生成」。
  // 「开始生成章节」复用既有 generateChapters 流程，完成后照常进入工作台。
  const DEFAULT_OUTLINE = [
    { no: 1, title: "概述" },
    { no: 2, title: "建设项目概况" },
    { no: 3, title: "总体评价" },
    { no: 4, title: "运行速度协调性评价" },
    { no: 5, title: "路线" },
    { no: 6, title: "路侧" },
    { no: 7, title: "桥梁" },
    { no: 8, title: "隧道" },
    { no: 9, title: "平面交叉" },
    { no: 10, title: "交通工程及沿线设施" },
    { no: 11, title: "评价结论与建议" },
    { no: 12, title: "附件：运行速度计算表" },
  ];

  async function openOutline() {
    if (busy) return;
    await refreshChapterListFromProject();
    renderOutline();
    setView("outline");
  }

  async function openChapterFromCheck(no, target) {
    if (busy) return;
    const st = await refreshChapterListFromProject();
    if (!st || !wsChapters.some((c) => Number(c.no) === Number(no))) return;
    setView("workspace");
    setResultLinks(st);
    updateDocName(st);
    refreshWordCount();
    await openChapterPaper(Number(no));
    const panel = $("#reviewPanel");
    if (panel) panel.open = true;
    if (target && target.line != null) {
      const selector = '[data-l0="' + Number(target.line) + '"], [data-l1="' + Number(target.line) + '"]';
      const el = $("#paperPreview").querySelector(selector);
      if (el) {
        el.scrollIntoView({ behavior: "smooth", block: "center" });
        el.classList.remove("issue-flash"); void el.offsetWidth; el.classList.add("issue-flash");
        return;
      }
    }
    const paperTitle = $("#paperTitle");
    const top = paperTitle.getBoundingClientRect().top + window.scrollY - 150;
    window.scrollTo({ top: top > 0 ? top : 0, behavior: "smooth" });
  }
  function extractReviewLocations(no, md) {
    const headings = [];
    let seenChapterTitle = false, top = 0, sub = 0;
    const locations = [];
    String(md).replace(/\r\n?/g, "\n").split("\n").forEach((line, index) => {
      const heading = line.trim().match(/^(#{1,6})\s+(.+)$/);
      if (heading) {
        const level = heading[1].length;
        if (!seenChapterTitle) { seenChapterTitle = true; return; }
        if (level <= 4) {
          if (level <= 3) { top++; sub = 0; }
          else sub++;
          const number = level <= 3 ? no + "." + top : no + "." + top + "." + sub;
          let text = heading[2].trim();
          if (!alreadyNumbered(text)) text = number + " " + text;
          while (headings.length && headings[headings.length - 1].level >= level) headings.pop();
          headings.push({ level, text });
        } else {
          while (headings.length && headings[headings.length - 1].level >= level) headings.pop();
          headings.push({ level, text: heading[2].trim() });
        }
      }
      const count = (line.match(/？/g) || []).length;
      if (count) locations.push({ line: index, count, path: headings.map((h) => h.text) });
    });
    return locations;
  }
  function ensureReviewLocations(nos) {
    const pending = nos.filter((no) => !reviewLocationCache[no]);
    if (!pending.length) return Promise.resolve();
    const key = pid + ":" + pending.join(",");
    if (reviewLocationLoadPromise && reviewLocationLoadKey === key) return reviewLocationLoadPromise;
    reviewLocationLoadKey = key;
    reviewLocationLoadPromise = Promise.all(pending.map(async (no) => {
      try {
        const md = await getChapterContent(no);
        reviewLocationCache[no] = { source: md, placeholders: extractReviewLocations(no, md) };
      } catch (e) { reviewLocationCache[no] = { source: null, placeholders: [] }; }
    })).then(() => { renderReview(); }).finally(() => {
      if (reviewLocationLoadKey === key) { reviewLocationLoadKey = ""; reviewLocationLoadPromise = null; }
    });
    return reviewLocationLoadPromise;
  }

  function renderOutline() {
    const ul = $("#outlineTree");
    ul.innerHTML = "";
    const readyMap = Object.fromEntries(wsChapters.map((c) => [c.no, c]));
    const ready = projectStatus && projectStatus.chapters_ready || {};
    const risks = [];
    let readyCount = 0, sectionCount = 0;
    DEFAULT_OUTLINE.forEach((def) => {
      const real = readyMap[def.no];
      const entry = ready[String(def.no)] || {};
      const failed = (projectStatus && projectStatus.skills_failed || []).map(Number).includes(def.no);
      const missing = entry.review_missing || {};
      const v85Issue = (def.no === 4 || def.no === 12) && (entry.review_v85 || {}).ok === false;
      const riskCount = (failed ? 1 : 0) + (missing.placeholders ? 1 : 0) + (v85Issue ? 1 : 0);
      if (real) readyCount++;
      const li = document.createElement("li");
      li.className = "outline-ch" + (riskCount ? " risk" : "");
      const row = document.createElement(real ? "button" : "div");
      row.className = "outline-row" + (real ? " outline-open" : "");
      if (real) {
        row.type = "button";
        row.title = "打开第 " + def.no + " 章正文和待核查清单";
        row.addEventListener("click", () => openChapterFromCheck(def.no));
      }
      const noEl = document.createElement("span"); noEl.className = "outline-no"; noEl.textContent = def.no;
      const title = document.createElement("span"); title.className = "outline-title";
      title.textContent = "第" + def.no + "章 " + (real ? real.title || def.title : def.title);
      const badge = document.createElement("span");
      badge.className = "outline-badge " + (real ? (projectStatus.chapters_stale ? "pending" : "ready") : "pending");
      badge.textContent = !real ? "待生成" : (projectStatus.chapters_stale ? "资料已更新" : (real.edited ? "已编辑" : "已生成"));
      row.append(noEl, title, badge);
      li.appendChild(row);
      const sub = document.createElement("ul"); sub.className = "outline-sub";
      li.appendChild(sub);
      if (riskCount) risks.push({ no: def.no, text: "第 " + def.no + " 章：" + [failed && "技能回退", missing.placeholders && ("问号占位 " + missing.placeholders + " 处"), v85Issue && "V85 未完成"].filter(Boolean).join("、") });
      ul.appendChild(li);
      if (real) ensureSections(def.no).then((secs) => {
        sectionCount += secs.length;
        $("#outlineSummary").textContent = readyCount + "/12 章已生成 · " + sectionCount + " 节标题 · 固定 12 章结构";
        sub.innerHTML = secs.map((s) => "<li>" + esc(s.text) + "</li>").join("");
      }).catch(() => {});
    });
    $("#outlineSummary").textContent = readyCount + "/12 章已生成 · 0 节标题 · 固定 12 章结构";
    const riskList = $("#outlineRiskList");
    riskList.innerHTML = "";
    risks.forEach((risk) => {
      const li = document.createElement("li");
      const button = document.createElement("button");
      button.type = "button";
      button.className = "outline-risk-link";
      button.textContent = "⚠ " + risk.text;
      button.title = "打开第 " + risk.no + " 章正文和待核查清单";
      button.addEventListener("click", () => openChapterFromCheck(risk.no));
      li.appendChild(button);
      riskList.appendChild(li);
    });
    $("#outlineSub").textContent = risks.length
      ? "点击已生成章节或风险提示，可打开正文和待核查清单。"
      : (readyCount ? "点击已生成章节可打开正文并查看待核查清单。" : "确认 12 章固定大纲与资料状态后开始生成；实际核查结果会在生成完成后显示。");
  }

  // ============ 生成（两阶段：分章 Markdown → 完整报告） ============
  function bindGen() {
    // 2026-12-02：卡片③两个生成大按钮已删除，分章生成经大纲页 btnStartGen 触发
    $("#btnAssemble").addEventListener("click", async () => { if (await preflightGate()) assembleDocx(); });
    bindChecks()
    // 大纲预览页：返回表单 / 开始生成章节（复用既有分章生成流程）
    $("#btnOutlineBack").addEventListener("click", () => setView("setup"));
    $("#btnStartGen").addEventListener("click", () => generateChapters(false));
    $("#btnForceGen").addEventListener("click", () => generateChapters(true));
    $("#btnBackSetup").addEventListener("click", () => {
      if (isEditorDirty() &&
          !confirm("当前章节有未保存的修改，离开工作台后将丢失。确定离开？")) return;
      setView("setup");
    });
    $("#btnEnterWs").addEventListener("click", () => enterWorkspace());
    // U6：移动端目录抽屉开关
    $("#btnTocDrawer").addEventListener("click", () =>
      $("#tocPanel").classList.toggle("open"));
    // U3：纸面 ✎ 整章编辑
    $("#btnToggleEdit").addEventListener("click", togglePaperEdit);
    // 纸面节级交互（2026-12-02 调整）：✍ 徽标 = 本节唯一生成入口；
    // 点击节正文 = 手动内联编辑（输入绝不触发生成）
    $("#paperPreview").addEventListener("click", (e) => {
      const genBtn = e.target.closest("[data-sec-regen]");
      if (genBtn) {
        if (busy || !paperNo) return;
        e.preventDefault();
        regenerateSection(paperNo, genBtn.dataset.secRegen);
        return;
      }
      const body = e.target.closest(".sec-body[data-sec-idx]");
      if (body && !busy && paperNo) {
        // 内联编辑器自身（文本框/取消/保存按钮）的点击不回灌容器监听：
        // 否则「取消」重渲染后事件仍沿脱离链命中旧 sec-body，编辑器被立即重开（2026-12-04 修复）
        if (e.target.closest(".sec-edit-actions") || e.target.id === "secEditTa") return;
        // 拖选出文字（选区未收起）→ 交给「选择正文」浮层，不触发内联编辑；
        // 单击（无选区）仍进入本节编辑，原有行为不变（2026-12-03）
        const s = window.getSelection();
        if (s && !s.isCollapsed && String(s).trim()) return;
        const idx = Number(body.dataset.secIdx);
        if (idx >= 0) editSection(paperNo, idx);
      }
    });
  }

  function setGenBusy(flag) {
    // 大纲页「开始生成章节」同步置灰（2026-12-02 新增）
    const startBtn = $("#btnStartGen");
    if (startBtn) {
      startBtn.disabled = flag;
      startBtn.title = flag ? "任务执行中，请稍候…" : "";
    }
    $("#btnForceGen").disabled = flag;
    // 工作台标题条的「汇总 Word 报告」同步置灰；恢复后由 refreshGenButtons() 重设业务提示
    const ab = $("#btnAssemble");
    if (ab) ab.disabled = flag;
  }

  // ---- 阶段1：生成分章 Markdown ----
  // P0-1 任务化：后端后台线程执行，请求立即返回 started；
  // 前端每 1s 轮询 GET /api/project/{pid}，用 progress_ratio 驱动进度条、
  // progress 驱动文案；status 变为 chapters_ready / error 时停止并进入工作台。
  let mdPollTimer = null;
  // 轮询健壮性：对连续失败计数，达阈值即停止并提示服务连接中断。
  const MD_POLL_MAX_FAILS = 10;
  let mdPollFails = 0;

  async function generateChapters(force = false) {
    if (busy) return;
    if (force && !confirm("将重新生成全部 12 章并更新核查记录，已保存的人工编辑会被覆盖。确定继续？")) return;
    const form = collectForm();
    if (!form.project_name) {
      alert("请先填写项目名称");
      $("#f_project_name").focus();
      return;
    }
    const checkForm = new FormData();
    checkForm.append("pid", pid);
    checkForm.append("form_json", JSON.stringify(form));
    try {
      const response = await fetch("/api/assessment_preflight", { method: "POST", body: checkForm });
      const check = await response.json();
      if (!response.ok) throw new Error(check.error || "生成前检查失败");
      const warnings = (check.issues || []).filter((issue) => issue.level === "warning");
      if (warnings.length && !confirm("生成前发现以下需核实项：\n" + warnings.map((issue) =>
        issue.message + "（第" + issue.chapters.join("、") + "章）").join("\n") + "\n仍继续生成？")) return;
    } catch (e) {
      alert(e.message || "生成前检查失败，请重试");
      return;
    }
    busy = true;
    setGenBusy(true);
    $("#progressArea").classList.remove("hidden");
    $("#errorArea").classList.add("hidden");
    setProgress(4, "正在提交分章生成任务…");

    const fd = new FormData();
    fd.append("pid", pid);
    fd.append("form_json", JSON.stringify(form));
    fd.append("force", force ? "true" : "false");
    try {
      const r = await fetch("/api/generate_chapters", { method: "POST", body: fd });
      const j = await r.json();
      if (!r.ok) throw new Error(j.error || "分章生成任务提交失败");
      if (j.status === "already_ready") {
        // 缓存命中：后端同步返回，直接展示（旧语义保留）
        showMdResult(null, "分章已就绪（缓存命中）");
        await refreshChapterListFromProject();
        mdTaskDone();
        await enterWorkspace();
      } else {
        // 任务已在后台启动：开始真实进度轮询
        setProgress(6, "任务已提交，等待后台生成…");
        startMdPolling();
      }
    } catch (e) {
      setProgress(0, "");
      $("#errorArea").classList.remove("hidden");
      $("#errorArea").textContent = "❌ " + e.message;
      mdTaskDone();
    }
  }

  function startMdPolling() {
    stopMdPolling();
    mdPollFails = 0;
    mdPollTimer = setInterval(pollMdProgress, 1000);
  }

  function stopMdPolling() {
    if (mdPollTimer) {
      clearInterval(mdPollTimer);
      mdPollTimer = null;
    }
  }

  async function pollMdProgress() {
    try {
      const r = await fetch("/api/project/" + encodeURIComponent(pid));
      if (!r.ok) throw new Error("HTTP " + r.status);
      const j = await r.json();
      if (!mdPollTimer) return;
      mdPollFails = 0;
      // 用后端真实进度驱动进度条与文案
      const ratio = Math.round((j.progress_ratio || 0) * 100);
      if (j.progress) setProgress(ratio, j.progress);
      if (j.status === "chapters_ready") {
        stopMdPolling();
        // 终态：刷新章节状态并切入文档工作台
        showMdResult(null, j.progress || "12 章分章生成完成");
        Object.keys(contentCache).forEach((k) => delete contentCache[k]);
        Object.keys(sectionCache).forEach((k) => delete sectionCache[k]);
        sectionsLoadStarted = false;
        await refreshChapterListFromProject();
        mdTaskDone();
        await enterWorkspace();
      } else if (j.status === "error") {
        stopMdPolling();
        setProgress(0, "");
        $("#errorArea").classList.remove("hidden");
        $("#errorArea").textContent = "❌ 分章生成失败：" + (j.progress || "未知原因");
        mdTaskDone();
      }
    } catch (e) {
      if (++mdPollFails >= MD_POLL_MAX_FAILS) {
        stopMdPolling();
        setProgress(0, "");
        $("#errorArea").classList.remove("hidden");
        $("#errorArea").textContent = "❌ 服务连接中断（连续 " + MD_POLL_MAX_FAILS + " 次无响应），请检查服务是否运行后刷新页面";
        mdTaskDone();
      }
    }
  }

  // 分章任务收尾：停轮询、恢复按钮、刷新生成按钮可用性
  function mdTaskDone() {
    stopMdPolling();
    busy = false;
    setGenBusy(false);
    refreshGenButtons();
  }

  // 从项目状态刷新章节状态（P0-2）：同步技能失败章上报、目录树与 chapters_ready
  async function refreshChapterListFromProject() {
    try {
      const j = await fetchProject(pid);
      if (!j) return null;
      applyProjectStatus(j);
      return j;
    } catch (e) { return null; }
  }

  // 把项目状态应用到目录树（技能失败高亮 + 徽标 + 完成度），返回就绪章数
  function applyProjectStatus(st) {
    updateChecks(st);
    skillsFailed = st.skills_failed || [];
    skillsFailedMsgs = st.skills_failed_msgs || {};
    const preset = $("#templatePreset");
    if (preset) preset.value = st.template_preset || "auto";
    renderTemplateSource(st);
    renderFigurePanel(st.figures || {});
    renderVersions(st.output_versions || []);
    const ready = st.chapters_ready || {};
    wsChapters = Object.keys(ready).filter((k) => ready[k] && ready[k].ok).sort((a, b) => a - b).map((k) => ({
      no: Number(k),
      title: (ready[k] || {}).title || "",
      file: String((ready[k] || {}).path || "").split(/[\\/]/).pop(),
      edited: !!(ready[k] || {}).edited,
      skill: !!(ready[k] || {}).skill,
      reliability: (ready[k] || {}).review_reliability,
    }));
    const cnt = Object.values(ready).filter((v) => v && v.ok).length;
    wsAvailable = cnt > 0;
    // 后台分章任务进行中即恢复进度与轮询（2026-12-04 由 restoreSession 上移至此）：
    // P0-1 任务化后轮询是页面级一次性链路，刷新/响应丢失/切页等任一中断都会让视图
    // 永久停在旧快照（表现为"一直停在待生成"）。收口到状态应用点：载入、打开大纲、
    // 进入工作台等任何取到项目状态的路径，只要 status=generating 就恢复进度条与 1s
    // 轮询，完成/失败由 pollMdProgress 统一收尾（mdTaskDone 解除 busy 并进工作台）。
    if (st.status === "generating") {
      busy = true;
      setGenBusy(true);
      $("#progressArea").classList.remove("hidden");
      setProgress(Math.round((st.progress_ratio || 0) * 100),
                  st.progress || "后台生成任务进行中…");
      startMdPolling();
    }
    renderTocTree();
    $("#btnEnterWs").classList.toggle("hidden", view === "workspace" || !wsAvailable);
    return cnt;
  }

  // 单章重生成（P0-2，内置引擎口径）：调用 POST /api/generate_chapter
  // btn：触发按钮/链接（树节点 ↻ 或纸面「重新生成」），用于忙碌态展示
  async function regenerateChapter(no, btn) {
    if (busy) return;
    if (!confirmDiscardSecEdit()) return;
    busy = true;
    setGenBusy(true);
    const oldText = btn ? btn.textContent : "";
    if (btn) btn.textContent = "⏳";
    $$(".toc-btn").forEach((b) => { b.style.pointerEvents = "none"; b.style.opacity = ".5"; });
    const fd = new FormData();
    fd.append("pid", pid);
    fd.append("no", no);
    fd.append("form_json", JSON.stringify(collectForm()));
    try {
      const r = await fetch("/api/generate_chapter", { method: "POST", body: fd });
      const j = await r.json();
      if (!r.ok) throw new Error(j.error || "重新生成失败");
      // 成功：失效本章缓存 → 重取节列表 → 刷新目录树（其余章缓存不动）
      delete contentCache[no];
      delete sectionCache[no];
      await ensureSections(no); // 重取本章节列表（目录树重绘时使用）
      await refreshChapterListFromProject();
      // 若重生成的是纸面当前章：重新载入（dirty 时有切换确认，避免旧内容覆盖新成果）
      if (Number(paperNo) === Number(no)) await openChapterPaper(no);
    } catch (e) {
      alert("第" + no + "章重新生成失败：" + e.message);
    } finally {
      busy = false;
      setGenBusy(false);
      $$(".toc-btn").forEach((b) => { b.style.pointerEvents = ""; b.style.opacity = ""; });
      if (btn) btn.textContent = oldText;
      refreshGenButtons();
    }
  }

  // ============ 节内联编辑（2026-12-02 调整：默认手动输入） ============
  // 点击节正文 → 就地展开该节的 md 编辑框；输入绝不触发生成，显式「保存本节」
  // 写回（按节拼接替换整章 md 后走 save_chapter）。✍ 徽标是唯一的生成触发点。
  let secEditNo = 0;
  let secEditIdx = -1;
  let secEditOriginal = "";

  function secEditorDirty() {
    return secEditIdx >= 0 && $("#secEditTa")
      && $("#secEditTa").value !== secEditOriginal;
  }

  // 有未保存节编辑时的通用确认；确认后关闭编辑器
  function confirmDiscardSecEdit() {
    if (secEditIdx < 0) return true;
    if (secEditorDirty() &&
        !confirm("当前节有未保存的修改，继续将丢失。确定继续？")) {
      return false;
    }
    secEditIdx = -1;
    return true;
  }

  function closeSecEditor() {
    const no = secEditNo;
    secEditIdx = -1;
    if (no && contentCache[no] !== undefined) renderPreview(no, contentCache[no]);
  }

  function editSection(no, idx) {
    if (secEditNo === no && secEditIdx === idx) return; // 已在该节编辑中
    const switching = secEditIdx >= 0;
    if (!confirmDiscardSecEdit()) return;
    // 切换节时先整体重渲染：清掉旧 textarea（否则双编辑框残留），并恢复旧父节编辑时隐藏的子孙块
    if (switching) closeSecEditor();
    const content = contentCache[no];
    if (content === undefined) return;
    const split = splitHeadings(content);
    const h = split.heads[idx];
    if (!h) return;
    // 可编辑正文 = 本节自身范围（标题行不进编辑框，保护章/节结构）：
    // 二级节只含概括性导语，其下三级子节内容归属子节自身独立编辑，
    // 不再整块拉入父节编辑框（商耘模式，消除同一内容在两级重复，2026-12-04）
    const ownEnd = sectionOwnEnd(split.lines, split.heads, idx);
    const bodyMd = split.lines.slice(h.i + 1, ownEnd).join("\n");
    const bodyEl = document.querySelector('.sec-body[data-sec-idx="' + idx + '"]');
    if (!bodyEl) return;
    hideSelBar();
    secEditNo = no;
    secEditIdx = idx;
    secEditOriginal = bodyMd;
    bodyEl.innerHTML =
      '<textarea id="secEditTa" class="sec-edit-ta" spellcheck="false"></textarea>'
      + '<div class="sec-edit-actions">'
      + '<button type="button" class="btn-secondary" id="secEditCancel">取消</button>'
      + '<button type="button" class="btn-primary" id="secEditSave">保存本节</button>'
      + "</div>";
    $("#secEditTa").value = bodyMd;
    $("#secEditCancel").addEventListener("click", () => {
      if (secEditorDirty() &&
          !confirm("本节有未保存的修改，取消将丢失。确定取消？")) return;
      closeSecEditor();
    });
    $("#secEditSave").addEventListener("click", saveSecEdit);
    // 子孙节不再拉入本编辑框，其渲染块保持原位可见、可独立点击编辑（2026-12-04）
    $("#secEditTa").focus();
  }

  async function saveSecEdit() {
    const no = secEditNo, idx = secEditIdx;
    if (!no || idx < 0) return;
    let body = $("#secEditTa").value;
    const content = contentCache[no];
    const split = splitHeadings(content);
    const h = split.heads[idx];
    if (!h) return;
    // 防重复护栏：手动粘贴常把标题行（含编号/###）带入正文首行，保存后会渲染成
    // 重复标题与多余目录节点。命中条件=该行归一化标题与本节或本章任一节标题相同
    // （只撞标题不算——「1.1 概述」下含「1.1.1 概述」小节属正常结构）（2026-12-04）
    const normTitle = (s) => s.replace(/^(?:\d+(?:\.\d+)*|[（(][一二三四五六七八九十百]+[)）])[.、．]?\s*/, "").trim();
    const bls = body.split("\n");
    const fi = bls.findIndex((l) => l.trim());
    const fm = fi >= 0 ? bls[fi].trim().match(/^#{1,6}\s+(.+)$/) : null;
    if (fm) {
      const t = normTitle(fm[1]);
      if (t && (normTitle(h.text) === t ||
                split.heads.some((x) => x !== h && normTitle(x.text) === t))) {
        if (!confirm("正文首行与本章已有节标题重复，去掉该行再保存？")) return;
        bls.splice(fi, 1);
        body = bls.join("\n");
      }
    }
    // 回切范围与 editSection 载入范围一致：只替换本节自身正文，子孙节原文原样保留
    const ownEnd = sectionOwnEnd(split.lines, split.heads, idx);
    const newLines = split.lines.slice(0, h.i + 1)
      .concat(body.replace(/\r\n?/g, "\n").split("\n"))
      .concat(split.lines.slice(ownEnd));
    const newMd = newLines.join("\n");
    // 轻校验：表格行数变化提示（与 V85/汇总表联动的既有口径）
    const before = countTableRows(content);
    const after = countTableRows(newMd);
    if (before !== after &&
        !confirm("检测到表格行数变化（" + before + " 行 → " + after + " 行）。\n"
          + "表格行常与 V85 计算及汇总表联动，改动可能造成前后不一致。\n"
          + "建议先在「附图与成果版本」下载分章 ZIP 备份，再保存。\n确定保存？")) {
      return;
    }
    try {
      await saveChapterRaw(no, newMd);
    } catch (e) {
      alert("保存失败：" + e.message);
      return;
    }
    contentCache[no] = newMd;
    editorOriginal = newMd;
    secEditIdx = -1;
    renderPreview(no, newMd);
    updateEditorDirty();
    await refreshChapterListFromProject();
    refreshWordCount();
  }

  // 展示分章结果（缓存命中与轮询终态共用；UI 对齐后由调用方切入工作台）
  function showMdResult(chapters, text) {
    setProgress(100, text || "12 章分章生成完成");
  }

  // ============ 按节重生成（2026-12-02 对齐商耘AI「每个小节可单独生成」） ============
  // 引擎按整章产出，无天然单节生成 → 等效实现（后端零改动）：
  // 调既有整章重生成 API → 前端把新内容中的目标节拼接替换回当前 md（其余节
  // 保留当前内容，含人工编辑）→ 走既有 save_chapter 落盘。
  // 拼接前比对新旧标题骨架（层级+去编号文本），不一致则还原原内容，防误覆盖。
  function splitHeadings(md) {
    const heads = [];
    let first = true;
    const ls = String(md).replace(/\r\n?/g, "\n").split("\n");
    ls.forEach((line, i) => {
      const m = line.trim().match(/^(#{1,4})\s+(.*)$/);
      if (!m) return;
      if (first) { first = false; return; } // 章标题不计
      heads.push({ idx: heads.length, i: i, level: m[1].length, text: m[2].trim() });
    });
    return { lines: ls, heads: heads };
  }

  function sectionBlock(lines, heads, k) {
    // 第 k 个标题所在节的行范围 [start, end)：到下一个层级不高于它的标题或文末
    const h = heads[k];
    let end = lines.length;
    for (let q = k + 1; q < heads.length; q++) {
      if (heads[q].level <= h.level) { end = heads[q].i; break; }
    }
    return { start: h.i, end: end };
  }

  function sectionOwnEnd(lines, heads, k) {
    // 本节「自身正文」结束行 [标题行+1, ownEnd)：块内第一个更深层级标题（即子节
    // 标题行）即截断；无子节时等于 sectionBlock().end。节内联编辑/保存均用此范围，
    // 保证父节编辑框不混入子节内容（2026-12-04 对齐商耘模式）
    const blk = sectionBlock(lines, heads, k);
    return (k + 1 < heads.length && heads[k + 1].i < blk.end) ? heads[k + 1].i : blk.end;
  }

  function spliceSection(oldMd, freshMd, secId) {
    const m = secId.match(/^sec-\d+-(\d+)$/);
    if (!m) return null;
    const k = Number(m[1]);
    const o = splitHeadings(oldMd);
    const f = splitHeadings(freshMd);
    const target = o.heads[k];
    if (!target) return null;
    // 对位键 = 层级 + 去编号标题文本；按出现序次匹配（同章同名节取第 N 个）
    // 不要求全章骨架一致：旧会话与现行引擎存在条件节的差异（如「工作时间」），
    // 除目标节外全部保留旧内容，故其余节增减不影响拼接安全性。
    const key = (h) => h.level + "|" + h.text.replace(/^\d+(?:\.\d+)*\.?\s*/, "").trim();
    let occ = -1, seen = 0;
    for (const h of o.heads) {
      if (key(h) === key(target)) {
        if (h.idx === target.idx) { occ = seen; break; }
        seen++;
      }
    }
    if (occ < 0) return null;
    let fi = -1, seen2 = 0;
    for (const h of f.heads) {
      if (key(h) === key(target)) {
        if (seen2 === occ) { fi = h.idx; break; }
        seen2++;
      }
    }
    if (fi < 0) return null;
    const ob = sectionBlock(o.lines, o.heads, k);
    const fb = sectionBlock(f.lines, f.heads, fi);
    return o.lines.slice(0, ob.start)
      .concat(f.lines.slice(fb.start, fb.end))
      .concat(o.lines.slice(ob.end))
      .join("\n");
  }

  async function saveChapterRaw(no, content, expectedHash = "") {
    const fd = new FormData(); fd.append("pid", pid); fd.append("no", no); fd.append("content", content);
    if (expectedHash) fd.append("expected_hash", expectedHash);
    const r = await fetch("/api/save_chapter", { method: "POST", body: fd });
    const j = await r.json();
    if (!r.ok) { const err = new Error(j.error || "保存失败"); err.status = r.status; throw err; }
    return j;
  }

  async function regenerateSection(no, secId) {
    if (busy) return;
    if (!confirmDiscardSecEdit()) return;
    if (paperEditMode && !confirm("当前处于编辑态，按节重生成将基于已保存内容进行并退出编辑。继续？")) {
      return;
    }
    if (!confirm("将按内置引擎重新生成本节，本章其他节保留当前内容。继续？")) return;
    busy = true;
    setGenBusy(true);
    paperEditMode = false;
    $("#paperEditWrap").classList.add("hidden");
    $("#paperPreview").classList.remove("hidden");
    $("#btnToggleEdit").innerHTML = SVG_EDIT;
    $("#btnToggleEdit").title = "编辑本章内容";
    $("#btnToggleEdit").classList.remove("active");
    $("#progressArea").classList.remove("hidden");
    $("#errorArea").classList.add("hidden");
    setProgress(8, "正在按内置引擎重新生成本节（整章计算中）…");
    try {
      const oldMd = await getChapterContent(no);
      const fd = new FormData();
      fd.append("pid", pid);
      fd.append("no", no);
      fd.append("form_json", JSON.stringify(collectForm()));
      const r = await fetch("/api/generate_chapter", { method: "POST", body: fd });
      const j = await r.json();
      if (!r.ok) throw new Error(j.error || "重新生成失败");
      setProgress(70, "生成完成，正在按节替换…");
      delete contentCache[no];
      delete sectionCache[no];
      const freshMd = await getChapterContent(no);
      const spliced = spliceSection(oldMd, freshMd, secId);
      if (spliced === null) {
        // 结构不一致：立即还原原内容，避免覆盖其他节的当前状态
        await saveChapterRaw(no, oldMd);
        contentCache[no] = oldMd;
        await ensureSections(no);
        renderPreview(no, oldMd);
        setProgress(0, "");
        alert("重新生成的章节结构与当前不一致，已保留本章原内容。可改用整章「重新生成」。");
      } else {
        await saveChapterRaw(no, spliced);
        contentCache[no] = spliced;
        editorOriginal = spliced;
        await ensureSections(no);
        renderPreview(no, spliced);
        setProgress(100, "本节已重新生成（其余节内容未变动）");
      }
      await refreshChapterListFromProject();
      refreshWordCount();
    } catch (e) {
      setProgress(0, "");
      $("#errorArea").classList.remove("hidden");
      $("#errorArea").textContent = "❌ 本节重生成失败：" + e.message;
    } finally {
      busy = false;
      setGenBusy(false);
      refreshGenButtons();
    }
  }

  // ---- 阶段2：合并分章 → 完整报告（DOCX + 全文 MD + ZIP） ----
  async function assembleDocx() {
    if (busy) return;
    busy = true;
    setGenBusy(true);
    const abBtn = $("#btnAssemble");
    const abOld = abBtn.textContent;
    abBtn.textContent = "⏳ 合并生成中…";
    $("#progressArea").classList.remove("hidden");
    $("#errorArea").classList.add("hidden");
    setProgress(10, "正在合并分章并生成 DOCX…");

    const fd = new FormData();
    fd.append("pid", pid);
    try {
      const r = await fetch("/api/assemble_docx", { method: "POST", body: fd });
      const j = await r.json();
      if (!r.ok) throw new Error(j.error || "完整报告生成失败");
      setProgress(100, "完整报告已生成");
      await renderResult(j);
    } catch (e) {
      setProgress(0, "");
      $("#errorArea").classList.remove("hidden");
      $("#errorArea").textContent = "❌ " + e.message;
    } finally {
      busy = false;
      setGenBusy(false);
      abBtn.textContent = abOld;
      refreshGenButtons();
    }
  }

  // ---- 根据分章状态刷新生成按钮可用性（边界处理） ----
  async function refreshGenButtons() {
    if (!pid) return;
    try {
      const r = await fetch("/api/project/" + pid);
      const j = await r.json();
      updateChecks(j);
      const files = j.files || {};
      const hasData = Object.values(files).some((f) => f.category === "data");
      const ready = j.chapters_ready || {};
      const cnt = Object.values(ready).filter((v) => v && v.ok).length;
      const stale = !!j.chapters_stale;
      // 同步技能失败上报（P0-2）
      skillsFailed = j.skills_failed || [];
      skillsFailedMsgs = j.skills_failed_msgs || {};
      // 大纲页「开始生成章节」：未上传基础资料时禁用（2026-12-02 新增）
      const startBtn = $("#btnStartGen");
      if (startBtn) {
        startBtn.disabled = !hasData || busy;
        startBtn.title = hasData ? "按以上大纲生成分章 Markdown" : "请先上传基础资料";
      }
      const forceBtn = $("#btnForceGen");
      forceBtn.classList.toggle("hidden", cnt === 0);
      forceBtn.disabled = !hasData || busy;
      // 工作台标题条「汇总 Word 报告」：需 12 章分章就绪且缓存未失效
      const dxDisabled = busy || !hasData || stale || cnt < 12;
      const ab = $("#btnAssemble");
      if (ab) {
        ab.disabled = dxDisabled;
        ab.title = dxDisabled
          ? (!hasData ? "请先上传基础资料"
             : (stale ? "基础资料已更新，请先重新生成分章"
                : "分章尚未全部生成（" + cnt + "/12）"))
          : "合并 12 章分章并生成完整 DOCX 报告";
      }
    } catch (e) { /* 忽略 */ }
    // 注意：此处不得调用自身——按钮状态为纯事件驱动刷新。
  }

  function setProgress(pct, text) {
    $("#progressFill").style.width = pct + "%";
    $("#progressText").textContent = text || "";
  }

  // ============ U2 目录树 ============
  // 章节内容缓存 + 节标题列表（目录树展开/纸面预览复用，避免重复请求）
  async function getChapterContent(no) {
    if (contentCache[no] !== undefined) return contentCache[no];
    const r = await fetch("/api/chapter/" + encodeURIComponent(pid) + "?no=" + no);
    const j = await r.json();
    if (!r.ok) throw new Error(j.error || "读取章节失败");
    contentCache[no] = j.content || "";
    return contentCache[no];
  }

  // 展示层编号：md 章内标题本身无编号（md 是导出真相源，不可改），
  // 目录与预览按位置计算「章号.节序(.小节序)」；已带编号（阿拉伯数字或
  // 中文序号「（一）」）的标题不重复加前缀。
  function alreadyNumbered(text) {
    return /^(\d+(\.\d+)*\b|（[一二三四五六七八九十]+）|[一二三四五六七八九十]+、)/.test(text.trim());
  }

  // 节列表（2026-12-01 目录增强：章→节(###)→小节(####) 两级嵌套，默认展开）。
  // 锚点规则与 renderMd 完全一致：第一个标题行视为章标题不计；
  // 其余 H2~H4 依次编号 sec-{no}-{i}；H4 挂在最近一个节（H3）下作小节。
  // num/disp 为展示用编号与带编号标题（仅前端展示，不写回 md）。
  function parseSections(no, content) {
    const secs = [];
    let firstHeading = true;
    let idx = 0, top = 0, sub = 0;
    String(content).replace(/\r\n?/g, "\n").split("\n").forEach((line) => {
      const m = line.trim().match(/^(#{1,4})\s+(.*)$/);
      if (!m) return;
      const text = m[2].trim();
      if (firstHeading) { firstHeading = false; return; } // 章标题本身
      const item = { id: "sec-" + no + "-" + idx, text: text, children: [] };
      idx++;
      if (m[1].length >= 4 && secs.length) {
        sub++;
        item.num = secs[top - 1] ? secs[top - 1].num + "." + sub : no + "." + sub;
        item.disp = alreadyNumbered(text) ? text : item.num + " " + text;
        secs[top - 1].children.push(item);
      } else {
        top++; sub = 0;
        item.num = no + "." + top;
        item.disp = alreadyNumbered(text) ? text : item.num + " " + text;
        secs.push(item);
      }
    });
    return secs;
  }

  async function ensureSections(no) {
    if (sectionCache[no]) return sectionCache[no];
    const content = await getChapterContent(no);
    sectionCache[no] = parseSections(no, content);
    return sectionCache[no];
  }

  // 工作台首次渲染后预取全部 12 章的节列表（本地服务，开销可接受），
  // 完成后重绘一次目录树，使二级/三级标题默认展开可见（对齐参考页）
  let sectionsLoadStarted = false;
  function loadAllSections() {
    if (sectionsLoadStarted || !wsChapters.length) return;
    sectionsLoadStarted = true;
    Promise.all(wsChapters.map((c) => ensureSections(c.no).catch(() => {})))
      .then(() => renderTocTree());
  }

  function renderTocTree() {
    const ul = $("#tocTree");
    ul.innerHTML = "";
    const enc = encodeURIComponent(pid);
    const pct = Math.round((wsChapters.length / 12) * 100);
    $("#tocPct").textContent = pct + "%";
    $("#tocFill").style.width = pct + "%";
    wsChapters.forEach((c) => {
      const failed = (skillsFailed || []).map(Number).includes(Number(c.no));
      const failMsg = failed ? (skillsFailedMsgs || {})[String(c.no)] || "技能执行失败" : "";
      const li = document.createElement("li");
      li.className = "toc-ch" + (failed ? " fail" : "")
        + (Number(paperNo) === Number(c.no) ? " sel" : "");
      // 章节状态徽标：已人工编辑 / 内置引擎生成（技能章不标，为默认口径）
      let badges = "";
      if (c.reliability) badges += '<span class="ch-badge" title="'
        + esc((c.reliability.reasons || []).join("；") || "需专业复核") + '">'
        + esc(c.reliability.status) + '</span>';
      if (c.edited) badges += '<span class="ch-badge edited" title="该章已人工编辑，导出按编辑后内容">已编辑</span>';
      if (c.skill === false && c.no >= 5 && c.no <= 11) {
        badges += '<span class="ch-badge builtin" title="本章由内置引擎生成（未使用分章技能）">内置</span>';
      }
      const secs = sectionCache[c.no];
      const open = !collapsedSet.has(c.no);
      const subHtml = open && secs && secs.length
        ? secs.map((s) =>
            '<li data-act="sec" data-anchor="' + s.id + '" title="跳转到本节">' + esc(s.text) + "</li>" +
            s.children.map((ch) =>
              '<li class="sub2" data-act="sec" data-anchor="' + ch.id
              + '" title="跳转到本小节">' + esc(ch.text) + "</li>").join("")
          ).join("")
        : "";
      li.innerHTML =
        '<div class="toc-row" title="点击查看本章">' +
        '<span class="toc-arrow" data-act="toggle">' + (open ? "▾" : "▸") + "</span>" +
        '<span class="toc-title">第' + c.no + "章 " + esc(c.title) + "</span>" + badges +
        '<span class="toc-ops">' +
        '<button type="button" class="toc-btn" data-act="regen" ' +
        'title="按内置引擎重新生成本章（分章技能单章调用为后续版本，暂不接入）">↻</button>' +
        '<a class="toc-btn" href="/api/download/' + enc + '?kind=chapter&chapter=' +
        encodeURIComponent(c.file) + '" title="下载本章 MD">⤓</a></span></div>' +
        (c.no === 4 ? '<a class="trace-download" href="/api/download/' + enc + '?kind=v85_trace">下载 V85 计算记录</a>' : "") +
        (failed ? '<p class="toc-fail-reason">⚠ ' + esc(failMsg) + "</p>" : "") +
        '<ul class="toc-sub' + (open && secs && secs.length ? " open" : "") + '">' + subHtml + "</ul>";
      // 行点击：箭头=收起/展开，↻=重生成，其余=打开本章
      const traceLink = li.querySelector(".trace-download");
      if (traceLink) traceLink.addEventListener("click", (e) => e.stopPropagation());
      li.querySelector(".toc-row").addEventListener("click", (e) => {
        const act = e.target.closest("[data-act]");
        const actName = act ? act.dataset.act : "open";
        if (actName === "regen") {
          e.stopPropagation();
          regenerateChapter(c.no, act);
          return;
        }
        if (actName === "toggle") {
          e.stopPropagation();
          if (collapsedSet.has(c.no)) collapsedSet.delete(c.no);
          else collapsedSet.add(c.no);
          renderTocTree();
          return;
        }
        openChapterPaper(c.no);
      });
      // 节/小节条目 → 打开本章并跳转锚点（预览态锚点定位，不做节级编辑）
      li.querySelectorAll('.toc-sub li[data-act="sec"]').forEach((el) => {
        el.addEventListener("click", () => openChapterPaper(c.no, el.dataset.anchor));
      });
      ul.appendChild(li);
    });
    // 首次渲染后预取全部章的节列表，完成后重绘（二级标题默认展开可见）
    loadAllSections();
  }

  // 汇总导出后复用项目诊断，避免重复插入状态提示。
  async function renderResult(j) {
    setResultLinks(j);
    await refreshChapterListFromProject();
    refreshWordCount();
  }

  function updateChecks(st) {
    projectStatus = st;
    renderPrecheck();
    renderReview();
  }

  function renderPrecheck() {
    if (!projectStatus) return;
    const st = projectStatus;
    const form = collectForm();
    const parsed = st.parse_failed ? {} : (st.parse || {});
    const dataFiles = Object.keys(st.files || {}).filter((n) => st.files[n].category === "data");
    const rows = [];
    const row = (label, detail, warn = false) => rows.push('<li' + (warn ? ' class="check-warn"' : '')
      + '><b>' + esc(label) + '</b>：' + esc(detail) + '</li>');
    const value = (key) => form[key] || parsed[key];
    const source = (key) => form[key] ? "表单" : "解析";
    row("基础资料", dataFiles.length ? "已上传 " + dataFiles.length + " 份" : "尚未上传，上传后可生成章节", !dataFiles.length);
    if (st.parse_failed) row("解析异常", "文件已保存，但本次解析失败，请检查文件格式并重新上传", true);
    else if (dataFiles.length && !st.parse) row("解析摘要", "当前会话尚无识别记录，可重新上传资料刷新", true);
    const unsupported = dataFiles.filter((n) => !/\.(docx|xlsx)$/i.test(n));
    if (unsupported.length) row("格式待处理", unsupported.join("、") + "；自动提取目前支持 docx / xlsx，请转换或人工补充", true);
    [
      ["project_name", "项目名称", "缺失，请填写项目名称"],
      ["design_speed", "设计速度", "未填写且未识别，生成时可能采用默认值，请核实"],
      ["road_class", "公路等级", "未填写且未识别，请补充核实"],
    ].forEach(([key, label, hint]) => row(label, value(key) ? String(value(key)) + "（" + source(key) + "）" : hint, !value(key)));
    const extent = ["route_length", "end_stake"].filter((key) => value(key));
    row("路线范围", extent.length ? extent.map((key) => (key === "route_length" ? "全长 " : "终点 ") + value(key) + "（" + source(key) + "）").join("；")
      : "未识别全长或终点桩号，V85 无法确定计算范围，请补充", !extent.length);
    const hasPlan = Array.isArray(parsed.plan_sheets) && parsed.plan_sheets.length > 0;
    const hasGrade = Array.isArray(parsed.grade_sheets) && parsed.grade_sheets.length > 0;
    row("V85 输入", (hasPlan ? "已识别直线曲线转角表" : "未识别直线曲线转角表") + "；"
      + (hasGrade ? "已识别纵坡竖曲线表" : "未识别纵坡竖曲线表")
      + ((!hasPlan || !hasGrade) ? "。影响第 4、12 章，请上传对应 xlsx 并核对文件名" : "。实际计算结论将在生成后显示"), !hasPlan || !hasGrade);
    row("构造物与交叉", [["bridges", "桥梁"], ["tunnels", "隧道"], ["junctions", "平交"]]
      .map(([key, label]) => label + (Number(parsed[key]) > 0 ? "已识别 " + parsed[key] + " 条" : "未识别出明细"))
      .join("；") + "。请按项目实际情况确认，未识别不代表项目没有该设施");
    const ready = Object.values(st.chapters_ready || {}).some((c) => c.ok);
    if (ready && st.chapters_stale) row("章节已过期", "上传资料发生变化，请重新生成分章后汇总报告", true);
    if (ready && Object.keys(form).some((key) => String(form[key] || "") !== String((st.form || {})[key] || ""))) {
      row("表单已调整", "当前表单与上次生成记录不同；现有章节仍对应上次生成的信息", true);
    }
    const html = '<p class="check-hint">按当前资料识别情况提示缺项；各专业资料仍需结合项目范围确认。</p><ul class="check-list">' + rows.join("") + '</ul>'
      + '<button type="button" class="btn-secondary applicability-btn">查看规范适用性</button><pre class="applicability-result hidden"></pre>';
    ["#setupCheck", "#outlineCheck"].forEach((id) => {
      const box = $(id);
      box.innerHTML = html;
      box.querySelector(".applicability-btn").addEventListener("click", async () => {
        const output = box.querySelector(".applicability-result");
        output.classList.remove("hidden");
        output.textContent = "正在检查…";
        const fd = new FormData();
        fd.append("pid", pid);
        fd.append("form_json", JSON.stringify(collectForm()));
        try {
          const response = await fetch("/api/assessment_preflight", { method: "POST", body: fd });
          const result = await response.json();
          if (!response.ok) throw new Error(result.error || "检查失败");
          const rules = result.applicability.rules;
          output.textContent = Object.values(rules).map((rule) => rule.reference + " · "
            + (rule.applicable === true ? "条件匹配，仍需计算与复核" : rule.applicable === false ? "需核定适用性" : "需人工核定")
            + "\n" + rule.scope
            + (rule.reasons.length ? "\n" + rule.reasons.join("；") : "")).join("\n\n");
        } catch (e) { output.textContent = e.message || "检查失败"; }
      });
    });
  }

  function renderReview() {
    const st = projectStatus;
    const list = $("#reviewList");
    list.innerHTML = "";
    const ready = st.chapters_ready || {};
    const nos = Object.keys(ready).filter((key) => ready[key].ok).map(Number).sort((a, b) => a - b);
    const items = [];
    const add = (title, detail, chapters, locations = []) => items.push({ title, detail, chapters, locations });
    const failed = (st.skills_failed || []).map(Number);
    let diagnosed = 0;
    if (st.status !== "generating") nos.forEach((no) => {
      const c = ready[String(no)];
      if (failed.includes(no)) add("第 " + no + " 章 · 内置生成待复核",
        (st.skills_failed_msgs || {})[String(no)] || "分章技能未完成，已使用内置引擎生成，请复核内容完整性", [no]);
      const missing = c.review_missing;
      if (missing) {
        diagnosed++;
        if (missing.placeholders || (missing.notes || []).length || missing.has_list) {
          const located = reviewLocationCache[no];
          const locations = located && located.source === contentCache[no] ? located.placeholders : [];
          const detail = [(missing.notes || []).join("；"), missing.placeholders ? "含 " + missing.placeholders + " 个问号标记，请对照原文核实" : "",
            missing.has_list ? "章内含待补清单" : ""].filter(Boolean).join("；");
          add("第 " + no + " 章 · 资料待补核实", detail, [no], locations);
        }
      }
      if (no === 4 || no === 12) {
        const v85 = c.review_v85 || { ok: st.v85_ok, error: st.v85_error };
        if (v85.ok === false) add("第 " + no + " 章 · V85 未完成", v85.error || "请核对转角表、纵坡表及路线范围后重新生成", [no]);
        else if (v85.ok == null) add("第 " + no + " 章 · 缺少 V85 诊断记录", "当前会话未保存计算状态，请核查本章或重新生成", [no]);
      }
    });
    ensureReviewLocations(nos.filter((no) => {
      const missing = ready[String(no)] && ready[String(no)].review_missing;
      return missing && missing.placeholders && !reviewLocationCache[no];
    }));
    items.forEach((item) => {
      const li = document.createElement("li");
      const title = document.createElement("b");
      title.textContent = item.title;
      const detail = document.createElement("p");
      detail.textContent = item.detail;
      li.append(title, detail);
      item.locations.forEach((location) => {
        const path = location.path.length ? location.path.join(" › ") : "章首正文";
        const label = document.createElement("span");
        label.className = "review-location-path";
        label.textContent = path + " · " + location.count + " 个问号标记";
        li.appendChild(label);
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "check-link";
        btn.textContent = "定位正文";
        btn.title = "打开第 " + item.chapters[0] + " 章并定位到这处待核实内容";
        btn.addEventListener("click", () => openChapterFromCheck(item.chapters[0], location));
        li.appendChild(btn);
      });
      if (!item.locations.length) item.chapters.forEach((no) => {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "check-link";
        btn.textContent = "查看第 " + no + " 章";
        btn.title = "打开第 " + no + " 章正文并展开待核查清单";
        btn.addEventListener("click", () => openChapterFromCheck(no));
        li.appendChild(btn);
      });
      list.appendChild(li);
    });
    $("#reviewCount").textContent = items.length + " 项";
    $("#reviewStatus").textContent = st.status === "generating" ? "正在生成，完成后更新核查清单。"
      : (st.chapters_stale && nos.length ? "资料已更新：以下为上次章节的核查记录，重新生成后刷新。" : "")
        + "已生成 " + nos.length + "/12 章，待补项诊断覆盖 " + diagnosed + "/" + nos.length + " 章。"
        + (diagnosed < nos.length ? "旧会话或部分章节缺少诊断记录，可重新生成补齐。" : "")
        + (!items.length && nos.length ? "当前已记录检查未发现待核查项。" : "")
        + "清单用于辅助审核，V85 计算完成也需复核专业结论。";
  }
  let editorNo = 0;
  let editorTitle = "";
  let editorOriginal = "";   // 上次载入/保存的内容（脏检查与表格行数基线）
  let editorBaseMeta = "";   // 状态栏的基础文案（来源 · 是否已编辑）

  function isEditorDirty() {
    return !!editorNo && paperEditMode
      && $("#editorContent").value !== editorOriginal;
  }

  // 状态栏 + 保存按钮 + 标题条保存状态随「是否有未保存修改」联动
  function updateEditorDirty() {
    const dirty = isEditorDirty();
    const meta = $("#editorMeta");
    meta.classList.toggle("dirty", dirty);
    meta.textContent = dirty ? "● 有未保存的修改" : editorBaseMeta;
    $("#btnEditorSave").disabled = !dirty;
    const ss = $("#docSaveState");
    if (ss) {
      ss.classList.toggle("dirty", dirty);
      ss.textContent = dirty ? "● 未保存更改" : "已保存";
    }
  }

  function togglePaperEdit() {
    if (paperEditMode) exitPaperEdit();
    else enterPaperEdit();
  }

  function enterPaperEdit() {
    if (!editorNo) return;
    hideSelBar();
    paperEditMode = true;
    $("#paperPreview").classList.add("hidden");
    $("#paperEditWrap").classList.remove("hidden");
    $("#editorContent").value = editorOriginal;
    $("#btnToggleEdit").innerHTML = SVG_EYE;
    $("#btnToggleEdit").title = "返回预览";
    $("#btnToggleEdit").classList.add("active");
    updateEditorDirty();
    $("#editorContent").focus();
  }

  function exitPaperEdit() {
    if (isEditorDirty() &&
        !confirm("当前章节有未保存的修改，取消后将丢失。确定取消？")) return;
    setPaperModePreview();
    updateEditorDirty();
  }

  function setPaperModePreview() {
    paperEditMode = false;
    $("#paperEditWrap").classList.add("hidden");
    $("#paperPreview").classList.remove("hidden");
    $("#editorContent").value = editorOriginal;
    $("#btnToggleEdit").innerHTML = SVG_EDIT;
    $("#btnToggleEdit").title = "编辑本章内容";
    $("#btnToggleEdit").classList.remove("active");
  }

  // 打开章节（预览态）：anchor 可选，节级锚点跳转（目录树子条目）
  async function openChapterPaper(no, anchor) {
    // 切换章节前若有未保存修改（整章编辑器或节内联编辑）→ 确认（避免静默丢失）
    if (isEditorDirty() &&
        !confirm("第" + editorNo + "章有未保存的修改，切换到第" + no + "章后将丢失。确定切换？")) {
      return;
    }
    if (!confirmDiscardSecEdit()) return;
    try {
      const content = await getChapterContent(no);
      await ensureSections(no);
      const meta = wsChapters.find((c) => Number(c.no) === Number(no)) || {};
      paperNo = no;
      editorNo = no;
      editorTitle = meta.title || "";
      editorOriginal = content;
      $("#paperTitle").textContent = "第" + no + "章 " + editorTitle;
      editorBaseMeta =
        (meta.skill ? "🧩 技能生成" : "内置引擎") + (meta.edited ? " · 已人工编辑" : " · 未编辑");
      renderPreview(no, content);
      setPaperModePreview();
      updateEditorDirty();
      renderTocTree(); // 刷新选中高亮
      // 移动端抽屉：选中后自动收起
      $("#tocPanel").classList.remove("open");
      if (anchor) {
        const el = document.getElementById(anchor);
        if (el) { el.scrollIntoView({ behavior: "smooth", block: "start" }); return; }
      }
      // 将当前章节标题滚到视口内；工作台上方包含较长核查清单，不能以工作台容器为定位点。
      const paperTop = $("#paperTitle").getBoundingClientRect().top + window.scrollY - 150;
      window.scrollTo({ top: paperTop > 0 ? paperTop : 0, behavior: "smooth" });
    } catch (e) {
      alert("打开章节失败：" + e.message);
    }
  }

  // ---- 轻量 Markdown 渲染（预览态；标题层级/段落/表格/列表/粗体/斜体/下划线/分隔线） ----
  function renderPreview(no, md) {
    hideSelBar(); // 重渲染会使旧选区/坐标失效
    $("#paperPreview").innerHTML = renderMd(no, md);
  }

  function renderMd(no, md) {
    // 行内标记渲染（2026-12-03 扩展斜体/下划线，供「选择正文」B/I/U 写回后回显；
    // 顺序：粗体先吃 **…**，剩余单星号才配成 *斜体*；<u> 已被 esc 转义为实体，再还原）
    const escInline = (s) => esc(s)
      .replace(/\*\*([^*]+)\*\*/g, "<b>$1</b>")
      .replace(/\*([^*\n]+)\*/g, "<i>$1</i>")
      .replace(/&lt;u&gt;([\s\S]*?)&lt;\/u&gt;/g, "<u>$1</u>");
    const lines = String(md).replace(/\r\n?/g, "\n").split("\n");
    let out = "";             // 最终 HTML
    let bodyBuf = "";         // 当前节的正文缓冲
    let curSec = -1;          // 当前节序号（-1 = 章标题前/无节）
    let para = [];            // 段落行缓冲：[{t, line}]（line=md 行号，供选择正文回映射）
    let list = null;          // "ul" | "ol" | null
    let rows = [];            // 表格行缓冲：{t, line}
    let firstHeading = true;  // 第一个标题行 = 章标题（深色，无锚点）
    let secIdx = 0;           // 节序号（锚点 id 与 ensureSections 一致）
    let secTop = 0, secSub = 0; // 展示编号计数：节序 / 当前节下小节序

    // 预扫描（按节生成/内联编辑）：与 secIdx 同规则登记各节标题（非首个、H1~H4），
    // 记录其正文是否为空（到下一个任意级标题前无内容行），空节显示占位+快速编写
    const secEmpty = {};
    {
      let seenFirst = false, curLine = -1, hasBody = false;
      for (let i = 0; i < lines.length; i++) {
        const t = lines[i].trim();
        const hm = t.match(/^(#{1,6})\s+/);
        if (hm) {
          if (!seenFirst) { seenFirst = true; curLine = -1; hasBody = false; continue; }
          if (hm[1].length <= 4) {
            if (curLine >= 0) secEmpty[curLine] = !hasBody;
            curLine = i;
            hasBody = false;
          } else if (curLine >= 0) {
            secEmpty[curLine] = !hasBody;
            curLine = -1;
          }
        } else if (t && curLine >= 0) {
          hasBody = true;
        }
      }
      if (curLine >= 0) secEmpty[curLine] = !hasBody;
    }

    // 节块收口：正文缓冲包进可点击编辑的 sec-body 容器
    const closeSec = () => {
      if (curSec >= 0) {
        out += '<div class="sec-body" data-sec-idx="' + curSec + '">' + bodyBuf + "</div>";
      } else {
        out += bodyBuf;
      }
      bodyBuf = "";
    };

    // data-l0/data-l1/data-c 记录块对应的 md 行号与表格列号：
    // 「选择正文」浮层据此把选区回映射到 Markdown 源文（2026-12-03）
    const flushPara = () => {
      if (para.length) {
        bodyBuf += '<p data-l0="' + para[0].line + '" data-l1="'
          + para[para.length - 1].line + '">'
          + escInline(para.map((x) => x.t).join(" ")) + "</p>";
        para = [];
      }
    };
    const flushList = () => {
      if (list) { bodyBuf += "</" + list + ">"; list = null; }
    };
    const flushTable = () => {
      if (!rows.length) return;
      let t = "<table>";
      let headDone = false;
      rows.forEach((r) => {
        if (/^[|\s:\-]+$/.test(r.t)) return; // 分隔行
        const cells = r.t.replace(/^\|/, "").replace(/\|$/, "")
          .split("|").map((s) => s.trim());
        t += "<tr>" + cells.map((c, ci) => {
          const tag = headDone ? "td" : "th";
          return "<" + tag + ' data-l0="' + r.line + '" data-c="' + ci + '">'
            + escInline(c) + "</" + tag + ">";
        }).join("") + "</tr>";
        headDone = true;
      });
      bodyBuf += t + "</table>";
      rows = [];
    };

    for (let li = 0; li < lines.length; li++) {
      const raw = lines[li];
      const t = raw.trim();
      if (t.startsWith("|")) { flushPara(); flushList(); rows.push({ t, line: li }); continue; }
      flushTable();
      if (!t) { flushPara(); flushList(); continue; }
      let m;
      if ((m = t.match(/^(#{1,6})\s+(.*)$/))) {
        flushPara(); flushList();
        const lvl = m[1].length;
        if (firstHeading) {
          // 章标题行不重复渲染（纸面顶部已有 H1 章名）
          firstHeading = false;
        } else if (lvl <= 4) {
          closeSec(); // 收口上一节
          // 锚点编号规则与 parseSections 一致：其余 H2~H4 依次编号
          const idVal = "sec-" + no + "-" + secIdx;
          curSec = secIdx;
          secIdx++;
          // 展示编号与 parseSections 同规则：节=章号.节序，小节=章号.节序.小节序
          let disp = m[2].trim();
          if (lvl <= 3) { secTop++; secSub = 0; }
          else { secSub++; }
          const num = lvl <= 3 ? no + "." + secTop : no + "." + secTop + "." + secSub;
          if (!alreadyNumbered(disp)) disp = num + " " + disp;
          // 标题旁 ✍ = 本节唯一生成入口（对齐商耘AI 徽标按钮）
          const ops = '<span class="h-ops"><button type="button" class="sec-gen"'
            + ' data-sec-regen="' + idVal + '"'
            + ' title="调用内置引擎生成本节内容（其他节不变）">' + SVG_SPARK + '</button></span>';
          if (lvl <= 2) out += "<h2" + ' id="' + idVal + '" class="sec">' + escInline(disp) + ops + "</h2>";
          else out += "<h" + lvl + ' id="' + idVal + '">' + escInline(disp) + ops + "</h" + lvl + ">";
          // 空节：占位 + 快速编写按钮（对齐参考页）
          if (secEmpty[li]) {
            bodyBuf += '<div class="sec-empty"><span class="sec-empty-hint">请输入或智能填写...</span>'
              + '<button type="button" class="sec-fill" data-sec-regen="' + idVal + '"'
              + ' title="调用内置引擎生成本节内容">' + SVG_SPARK + ' 快速编写本节内容</button></div>';
          }
        } else {
          bodyBuf += "<h" + lvl + ">" + escInline(m[2].trim()) + "</h" + lvl + ">";
        }
        continue;
      }
      if (/^(-{3,}|\*{3,})$/.test(t)) { flushPara(); flushList(); bodyBuf += "<hr>"; continue; }
      if ((m = t.match(/^[-*]\s+(.*)$/))) {
        flushPara();
        if (list !== "ul") { flushList(); bodyBuf += "<ul>"; list = "ul"; }
        bodyBuf += '<li data-l0="' + li + '">' + escInline(m[1]) + "</li>";
        continue;
      }
      if ((m = t.match(/^\d+\.\s+(.*)$/))) {
        flushPara();
        if (list !== "ol") { flushList(); bodyBuf += "<ol>"; list = "ol"; }
        bodyBuf += '<li data-l0="' + li + '">' + escInline(m[1]) + "</li>";
        continue;
      }
      flushList();
      para.push({ t, line: li });
    }
    flushPara(); flushList(); flushTable();
    closeSec();
    if (!out.trim()) {
      out = '<p class="empty-hint">本章暂无内容。点击右上角编辑按钮修改整章，或在目录树用 ↻ 重新生成本章。</p>';
    }
    return out;
  }

  // ---- markdown 表格行数（含表头行；| - : 空格组成的分隔行不计） ----
  function countTableRows(md) {
    let n = 0;
    String(md).split("\n").forEach((line) => {
      const t = line.trim();
      if (t.startsWith("|") && !/^[|\s:\-]+$/.test(t)) n++;
    });
    return n;
  }

  function _escapeRe(s) {
    return String(s).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  }

  // 章标题行存在性校验（P0-3 轻校验1）。
  // 实测标题行格式不统一：技能章为「## 6 路侧」，内置章为「## 概述」，
  // 故兼容三种形态：H2 行以章号开头 / 含「第N章」/ 含章标题。
  function hasChapterHeading(content, no, title) {
    const pat = "^##\\s+(" + no + "\\s|第\\s*" + no + "\\s*章" +
      (title ? "|" + _escapeRe(title) : "") + ")";
    return new RegExp(pat, "m").test(content);
  }

  async function saveChapter() {
    if (!editorNo) return;
    const content = $("#editorContent").value;
    // 轻校验1：章标题行缺失 → 拦截（导出与模板填空依赖该标题定位章节）
    if (!hasChapterHeading(content, editorNo, editorTitle)) {
      alert("保存被拦截：未找到本章标题行（应为「## " + editorNo + " " + editorTitle
        + "」「## 第" + editorNo + "章」或「## " + editorTitle + "」形态的 H2 行）。\n"
        + "请恢复标题行后再保存。");
      return;
    }
    // 轻校验2：表格行数变化 → confirm 确认
    const before = countTableRows(editorOriginal);
    const after = countTableRows(content);
    if (before !== after &&
        !confirm("检测到表格行数变化（" + before + " 行 → " + after + " 行）。\n"
          + "表格行常与 V85 计算及汇总表联动，改动可能造成前后不一致。\n"
          + "建议先在「附图与成果版本」下载分章 ZIP 备份，再保存。\n确定保存？")) {
      return;
    }
    const fd = new FormData();
    fd.append("pid", pid);
    fd.append("no", editorNo);
    fd.append("content", content);
    try {
      const r = await fetch("/api/save_chapter", { method: "POST", body: fd });
      const j = await r.json();
      if (!r.ok) throw new Error(j.error || "保存失败");
      editorOriginal = content;
      editorBaseMeta = "✓ 已保存 " + new Date().toLocaleTimeString();
      // 同步缓存并重取节列表（目录树子条目跟随新内容）
      contentCache[editorNo] = content;
      delete reviewLocationCache[editorNo];
      delete sectionCache[editorNo];
      await ensureSections(editorNo);
      renderPreview(editorNo, content);
      setPaperModePreview();
      updateEditorDirty();
      await refreshChapterListFromProject();
      refreshWordCount();
    } catch (e) {
      alert("保存失败：" + e.message);
    }
  }

  // ============ 选择正文悬浮操作条（2026-12-03 新增，对齐商鞍AI「选择正文」） ============
  // 预览态纸面正文或编辑态 textarea 中选中文字 → 选区上方浮出操作条。
  // B/I/U 真实写回 Markdown（粗 **、斜 *…*、下划线 <u>…</u>；对已格式化选区再点 = 取消）。
  // 预览态：写回后走既有 save_chapter 立即保存（与节编辑保存同口径，不影响原保存流程）；
  // textarea 态：只改编辑框内容并派发 input 走原脏检查，保存仍用原「保存本章/保存本节」。
  // 重写/扩写/缩写/转表格/转流程图为 AI 动作占位（后端无接口，HTML 里禁用）。
  const SEL_FMT = {
    b: { open: "**", close: "**" },
    i: { open: "*", close: "*" },
    u: { open: "<u>", close: "</u>" },
  };
  let selTarget = null; // {kind:"pv", no, block} | {kind:"ta", ta}

  function hideSelBar() {
    selTarget = null;
    const bar = $("#selBar");
    if (bar) bar.classList.add("hidden");
  }

  // 定位于选区 rect 上方居中；上方放不下翻到下方；左右夹到视口内（移动端不溢出）
  function placeSelBar(rect) {
    const bar = $("#selBar");
    bar.classList.remove("hidden");
    const bw = bar.offsetWidth;
    const bh = bar.offsetHeight;
    const vw = document.documentElement.clientWidth;
    const vh = window.innerHeight;
    let left = rect.left + rect.width / 2 - bw / 2;
    left = Math.max(8, Math.min(left, Math.max(8, vw - bw - 8)));
    let top = rect.top - bh - 8;
    if (top < 8) top = rect.bottom + 8; // 上方放不下 → 翻到选区下方
    // 最终夹取：无论 rect 多异常（0×0、滚动后越界），浮层始终完整留在视口内
    top = Math.max(8, Math.min(top, Math.max(8, vh - bh - 8)));
    bar.style.left = left + "px";
    bar.style.top = top + "px";
  }

  // 选区端点所在正文块（p/li/td/th 且在 .sec-body 内）；标题/占位/操作按钮 → null
  function selBlock(node) {
    const el = node && node.nodeType === 3 ? node.parentNode : node;
    if (!el || !el.closest) return null;
    if (el.closest(".sec-empty") || el.closest(".h-ops")) return null;
    const blk = el.closest("p,li,td,th");
    if (!blk || !blk.closest("#paperPreview") || !blk.closest(".sec-body")) return null;
    return blk;
  }

  function updateSelBarFromPreview() {
    if (view !== "workspace" || paperEditMode || secEditIdx >= 0 || busy) { hideSelBar(); return; }
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0 || sel.isCollapsed || !String(sel).trim()) { hideSelBar(); return; }
    const range = sel.getRangeAt(0);
    const b0 = selBlock(range.startContainer);
    const b1 = selBlock(range.endContainer);
    if (!b0 || b0 !== b1) { hideSelBar(); return; } // 跨块/标题/空正文提示 → 无有效选择
    selTarget = { kind: "pv", no: paperNo, block: b0 };
    placeSelBar(range.getBoundingClientRect());
  }

  function updateSelBarFromTa(ta) {
    if (busy || !ta || document.activeElement !== ta) { hideSelBar(); return; }
    const s = ta.selectionStart;
    const e = ta.selectionEnd;
    if (!(e > s) || !ta.value.slice(s, e).trim()) { hideSelBar(); return; }
    selTarget = { kind: "ta", ta };
    placeSelBar(taCaretRect(ta, s, e));
  }

  // 镜像层求 textarea 内选区起点的视口矩形（浮层定位用）
  const TA_MIRROR_STYLE = ["fontFamily", "fontSize", "fontWeight", "fontStyle", "lineHeight",
    "letterSpacing", "wordSpacing", "textIndent", "paddingTop", "paddingRight",
    "paddingBottom", "paddingLeft", "boxSizing", "whiteSpace", "wordWrap", "textAlign"];
  function taCaretRect(ta, start, end) {
    let m = document.getElementById("taMirror");
    if (!m) {
      m = document.createElement("div");
      m.id = "taMirror";
      m.style.cssText = "position:absolute;visibility:hidden;top:0;left:-9999px;overflow:hidden";
      document.body.appendChild(m);
    }
    const cs = getComputedStyle(ta);
    m.style.width = ta.clientWidth + "px";
    TA_MIRROR_STYLE.forEach((k) => { m.style[k] = cs[k]; });
    m.textContent = ta.value.slice(0, start);
    const sp = document.createElement("span");
    sp.textContent = ta.value.slice(start, end) || "\u200b";
    m.appendChild(sp);
    const tr = ta.getBoundingClientRect();
    const padL = parseFloat(cs.paddingLeft) || 0;
    const padT = parseFloat(cs.paddingTop) || 0;
    const lh = parseFloat(cs.lineHeight) || parseFloat(cs.fontSize) || 16;
    const x = Math.max(tr.left, tr.left + padL + sp.offsetLeft - ta.scrollLeft);
    const y = tr.top + padT + sp.offsetTop - ta.scrollTop;
    return { left: x, top: y, width: Math.min(sp.offsetWidth || 40, tr.width), bottom: y + lh };
  }

  // ---- B/I/U：Markdown 源文映射与包裹 ----

  // 单行 md → 可见纯文本 + 每个纯文本字符的源文偏移（剥离 **粗**/*斜*/<u>下</u> 标记；
  // 递归扫描区间，支持标记嵌套（如 *斜体内含<u>下划线</u>*），与 escInline 渲染行为一致）
  function pvPlainMap(s) {
    const plain = [];
    const map = [];
    const scan = (from, to) => {
      let i = from;
      while (i < to) {
        const rest = s.slice(i, to);
        let m;
        if ((m = rest.match(/^\*\*([^*]+)\*\*/))) { scan(i + 2, i + 2 + m[1].length); i += m[0].length; }
        else if ((m = rest.match(/^\*([^*\n]+)\*/))) { scan(i + 1, i + 1 + m[1].length); i += m[0].length; }
        else if ((m = rest.match(/^<u>([\s\S]*?)<\/u>/))) { scan(i + 3, i + 3 + m[1].length); i += m[0].length; }
        else { plain.push(s[i]); map.push(i); i += 1; }
      }
    };
    scan(0, s.length);
    return { plain: plain.join(""), map: map };
  }

  // 包裹前统一剥离选区内全部行内标记（粗/斜/下划线），避免叠成 **…*… 等嵌套坏标记
  function stripFmt(s) {
    let t = s;
    Object.keys(SEL_FMT).forEach((k) => {
      t = t.split(SEL_FMT[k].open).join("").split(SEL_FMT[k].close).join("");
    });
    return t;
  }

  // 对行数组 lines 上的若干 [a,b) 片段施加/取消格式（原地修改）。
  // 全部片段外侧已带同种标记 → 取消包裹（重复选择再点 = 切换）；否则先去内部同类标记再包裹。
  function applyFmtToSegments(lines, segs, kind) {
    const f = SEL_FMT[kind];
    segs = segs.map((sg) => {
      const line = lines[sg.k];
      let a = sg.a;
      let b = sg.b;
      while (a < b && /\s/.test(line[a])) a += 1;
      while (b > a && /\s/.test(line[b - 1])) b -= 1;
      return { k: sg.k, a: a, b: b };
    }).filter((sg) => sg.a < sg.b);
    if (!segs.length) return false;
    const wrapped = (sg) => {
      const line = lines[sg.k];
      if (sg.a - f.open.length < 0) return false;
      if (!line.startsWith(f.open, sg.a - f.open.length) || !line.startsWith(f.close, sg.b)) return false;
      // 单斜体标记不得紧贴 **（防把粗体边界误判成斜体）
      if (kind === "i" && (line[sg.a - 2] === "*" || line[sg.b + 1] === "*")) return false;
      return true;
    };
    const allWrapped = segs.every(wrapped);
    segs.sort((x, y) => y.k - x.k || y.a - x.a); // 行倒序+行内倒序，改前段不漂移后段偏移
    segs.forEach((sg) => {
      const line = lines[sg.k];
      if (allWrapped) {
        lines[sg.k] = line.slice(0, sg.a - f.open.length) + line.slice(sg.a, sg.b)
          + line.slice(sg.b + f.close.length);
      } else {
        lines[sg.k] = line.slice(0, sg.a) + f.open + stripFmt(line.slice(sg.a, sg.b))
          + f.close + line.slice(sg.b);
      }
    });
    return true;
  }

  // 段落/列表项：块内选区 → 行片段（多行段按渲染时的「行拼接 + 空格」做映射）
  function paraSegs(lines, block, text) {
    const l0 = Number(block.dataset.l0);
    const l1 = block.dataset.l1 === undefined ? l0 : Number(block.dataset.l1);
    if (!Number.isFinite(l0) || !Number.isFinite(l1)) return null;
    const map = []; // 拼接纯文本每个字符 → {k, pos}（行间空格为 null）
    let plain = "";
    for (let k = l0; k <= l1; k++) {
      const pm = pvPlainMap(lines[k] || "");
      if (k > l0) { plain += " "; map.push(null); }
      plain += pm.plain;
      pm.map.forEach((p) => map.push({ k: k, pos: p }));
    }
    const t = text.trim();
    const idx = t ? plain.indexOf(t) : -1;
    if (idx < 0) return null;
    const segs = [];
    for (let i = idx; i < idx + t.length; i += 1) {
      const e = map[i];
      if (!e) continue; // 行间拼接空格
      const last = segs[segs.length - 1];
      if (last && last.k === e.k && last.b === e.pos) last.b = e.pos + 1;
      else segs.push({ k: e.k, a: e.pos, b: e.pos + 1 });
    }
    return segs;
  }

  function pvFmtPara(lines, block, text, kind) {
    const segs = paraSegs(lines, block, text);
    if (!segs) return null;
    const copy = lines.slice();
    return applyFmtToSegments(copy, segs, kind) ? copy.join("\n") : null;
  }

  // 表格单元格：选区映射到该行第 c 列的片段内（返回 {k, line(trim 行), segs}）
  function cellSegs(lines, cell, text) {
    const k = Number(cell.dataset.l0);
    const c = Number(cell.dataset.c);
    if (!Number.isFinite(k) || !Number.isFinite(c)) return null;
    const line = (lines[k] || "").trim();
    const bodyStart = line.indexOf("|") + 1;
    const bodyEnd = line.lastIndexOf("|");
    if (!line.startsWith("|") || bodyEnd <= bodyStart) return null;
    const rawCells = line.slice(bodyStart, bodyEnd).split("|");
    if (c >= rawCells.length) return null;
    let off = bodyStart;
    for (let ci = 0; ci < c; ci += 1) off += rawCells[ci].length + 1;
    const cellSeg = rawCells[c];
    const pm = pvPlainMap(cellSeg);
    const t = text.trim();
    const idx = t ? pm.plain.indexOf(t) : -1;
    if (idx < 0) return null;
    return { k: k, line: line,
      segs: [{ k: k, a: off + pm.map[idx], b: off + pm.map[idx + t.length - 1] + 1 }] };
  }

  function pvFmtCell(lines, cell, text, kind) {
    const m = cellSegs(lines, cell, text);
    if (!m) return null;
    const copy = lines.slice();
    copy[m.k] = m.line; // 与渲染器一致按 trim 形态定坐标
    return applyFmtToSegments(copy, m.segs, kind) ? copy.join("\n") : null;
  }

  // 用新文本替换若干片段（AI 重写/扩写/缩写写回用，原地改 lines）：
  // 倒序处理防偏移漂移；正序最后一段（倒序第一个）承载全文，其余片段清空
  function replaceSegs(lines, segs, newText) {
    const sorted = segs.slice().sort((x, y) => y.k - x.k || y.a - x.a);
    sorted.forEach((sg, i) => {
      const line = lines[sg.k];
      lines[sg.k] = line.slice(0, sg.a) + (i === 0 ? newText : "") + line.slice(sg.b);
    });
    return true;
  }

  // 预览态：整段替换 P 块对应的 md 源行（转表格/转流程图结果可能多行，直接 splice；
  // 上下相邻行非空时补空行，保证表格/新段落不被上一块吞并）
  function pvBlockMd(lines, block, newLines) {
    try {
      if (!block || block.tagName !== "P") return null;
      const l0 = Number(block.dataset.l0);
      const l1 = block.dataset.l1 === undefined ? l0 : Number(block.dataset.l1);
      if (!Number.isFinite(l0) || !Number.isFinite(l1) || l0 < 0 || l1 < l0 || l1 >= lines.length) return null;
      if (!lines[l0].trim()) return null;
      const clean = newLines.map((s) => String(s).replace(/\r/g, "").trim()).filter(Boolean);
      if (!clean.length) return null;
      const prevBlank = l0 === 0 || !lines[l0 - 1].trim();
      const nextBlank = l1 === lines.length - 1 || !lines[l1 + 1].trim();
      const out = lines.slice();
      out.splice(l0, l1 - l0 + 1,
        ...(prevBlank ? [] : [""]), ...clean, ...(nextBlank ? [] : [""]));
      return out.join("\n");
    } catch (e) { return null; }
  }

  // 预览态：把块内选区文本在 md 源文中替换为 newText（AI 结果纯文本，换行压平防破坏行结构）
  function pvReplaceText(lines, block, selText, newText) {
    const safe = String(newText).replace(/\r\n?/g, "\n").replace(/\n+/g, " ").trim();
    if (!safe || /[|`]/.test(safe)) return null; // 含表格/代码符号时禁替换，防破坏行结构
    try {
      const copy = lines.slice();
      let segs;
      if (block.tagName === "TD" || block.tagName === "TH") {
        const m = cellSegs(lines, block, selText);
        if (!m) return null;
        copy[m.k] = m.line;
        segs = m.segs;
      } else {
        segs = paraSegs(lines, block, selText);
        if (!segs) return null;
      }
      replaceSegs(copy, segs, safe);
      return copy.join("\n");
    } catch (e) { return null; }
  }

  async function applyPvFmt(no, block, kind) {
    const sel = window.getSelection();
    const text = String(sel || "");
    hideSelBar();
    if (sel) sel.removeAllRanges();
    if (!text.trim() || !no || contentCache[no] === undefined) return;
    const lines = String(contentCache[no]).replace(/\r\n?/g, "\n").split("\n");
    const oldMd = lines.join("\n");
    let newMd = null;
    try {
      newMd = (block.tagName === "TD" || block.tagName === "TH")
        ? pvFmtCell(lines, block, text, kind)
        : pvFmtPara(lines, block, text, kind);
    } catch (e) { newMd = null; }
    if (!newMd || newMd === oldMd) return; // 映射失败/无有效改动 → 静默跳过
    await commitPvMd(no, newMd);
  }

  // 预览态写回统一出口：保存 + 编辑器/缓存/目录/字数同步（B/I/U 与 AI 替换共用）
  async function commitPvMd(no, newMd, expectedHash = "") {
    try {
      await saveChapterRaw(no, newMd, expectedHash);
    } catch (e) {
      alert(e.status === 409 ? "保存被取消：章节已在其他操作中发生变化，请重新打开本章并重新生成 AI 建议。" : "保存失败：" + e.message);
      return false;
    }
    contentCache[no] = newMd;
    delete reviewLocationCache[no];
    editorOriginal = newMd;
    $("#editorContent").value = newMd;
    delete sectionCache[no];
    renderPreview(no, newMd);
    updateEditorDirty();
    ensureSections(no).then(() => renderTocTree()).catch(() => {});
    refreshChapterListFromProject();
    refreshWordCount();
    return true;

  }
  // textarea 态：包裹当前选区（setRangeText 保留原生撤销栈），派发 input 走原脏检查
  function applyTaFmt(ta, kind) {
    const f = SEL_FMT[kind];
    const v = ta.value;
    let a = ta.selectionStart;
    let b = ta.selectionEnd;
    while (a < b && /\s/.test(v[a])) a += 1;
    while (b > a && /\s/.test(v[b - 1])) b -= 1;
    if (a >= b) { hideSelBar(); return; }
    let already = a - f.open.length >= 0
      && v.startsWith(f.open, a - f.open.length) && v.startsWith(f.close, b);
    if (already && kind === "i" && (v[a - 2] === "*" || v[b + 1] === "*")) already = false;
    if (already) {
      // 标记在选区外侧 → 连同外侧标记一起替换为纯文本
      ta.setRangeText(v.slice(a, b), a - f.open.length, b + f.close.length, "select");
    } else {
      const inner = v.slice(a, b);
      const sel = inner.length > f.open.length + f.close.length
        && inner.startsWith(f.open) && inner.endsWith(f.close)
        ? inner.slice(f.open.length, inner.length - f.close.length) // 选区含标记本身 → 先剥内部
        : stripFmt(inner);
      ta.setRangeText(f.open + sel + f.close, a, b, "select");
    }
    ta.dispatchEvent(new Event("input", { bubbles: true }));
    updateSelBarFromTa(ta);
  }

  function applySelFmt(kind) {
    if (busy || !selTarget) return;
    if (selTarget.kind === "ta") applyTaFmt(selTarget.ta, kind);
    else applyPvFmt(selTarget.no, selTarget.block, kind);
  }

  // ---- AI 重写/扩写/缩写（2026-12-03）：/api/ai_text 生成 → 预览确认 → 写回 ----
  async function mdHash(text) {
    const data = new TextEncoder().encode(String(text));
    if (window.crypto && crypto.subtle) {
      const buf = await crypto.subtle.digest("SHA-256", data);
      return Array.from(new Uint8Array(buf)).map((b) => b.toString(16).padStart(2, "0")).join("");
    }
    let h = 2166136261; for (let i = 0; i < data.length; i++) h = Math.imul(h ^ data[i], 16777619); return (h >>> 0).toString(16);
  }
  function professionalFacts(text) {
    const s = String(text || "");
    return {
      stakes: (s.match(/K\s*\d{1,3}\s*[+＋]\s*\d{1,4}(?:\.\d{1,3})?/gi) || []).map((x) => x.replace(/\s/g, "")).sort(),
      numbers: (s.match(/[-−]?\d+(?:\.\d+)?\s*(?:km\/h|m|km|%|车道|级)/gi) || []).map((x) => x.replace(/\s/g, "")).sort(),
      specs: (s.match(/JTG\s*[A-Z]?\s*[A-Z]?\d+\s*[-－—]?\s*\d{4}/gi) || []).map((x) => x.replace(/\s/g, "")).sort(),
    };
  }
  function factDiff(before, after) {
    const labels = [["桩号", "stakes"], ["数字/单位", "numbers"], ["规范编号", "specs"]];
    return labels.map(([label, key]) => {
      const a = JSON.stringify(before[key] || []), b = JSON.stringify(after[key] || []);
      return a === b ? "" : label + "发生变化";
    }).filter(Boolean);
  }

  const AI_LABEL = { rewrite: "重写", expand: "扩写", condense: "缩写", table: "转表格", flow: "转流程图" };
  let aiPending = null; // {target, text, mode}（hideSelBar 前快照目标）
  let aiReq = false;

  async function aiAction(mode, btn) {
    if (aiReq || !selTarget) return;
    const t = selTarget;
    const whole = (mode === "table" || mode === "flow"); // 整块替换模式（生成表格/箭头链）
    if (whole && t.kind === "pv" && (!t.block || t.block.tagName !== "P")) {
      alert("转表格/转流程图按整段替换，请在预览中选中正文段落（不支持表格单元格、标题、列表项）");
      hideSelBar();
      return;
    }
    let text = "";
    if (t.kind === "ta") text = t.ta.value.slice(t.ta.selectionStart, t.ta.selectionEnd);
    else if (whole) text = t.block ? String(t.block.textContent || "") : ""; // 整块模式取全段文字送 AI
    else text = String(window.getSelection() || "");
    if (!text.trim()) { hideSelBar(); return; }
    aiReq = true;
    const old = btn.textContent;
    btn.disabled = true;
    btn.textContent = "⏳";
    hideSelBar();
    const baseMd = t.kind === "pv" ? String(contentCache[t.no] || "") : String(t.ta.value || "");
    const baseHash = await mdHash(baseMd);
    aiPending = { target: t, text: text, mode: mode, baseMd: baseMd, baseHash: baseHash, baseFacts: professionalFacts(text) };
    try {
      const fd = new FormData();
      fd.append("mode", mode);
      fd.append("text", text);
      const r = await fetch("/api/ai_text", { method: "POST", body: fd });
      const j = await r.json().catch(() => ({}));
      if (!r.ok || j.error) {
        alert((AI_LABEL[mode] || "AI") + "失败：" + (j.error || ("HTTP " + r.status)));
        aiPending = null;
        return;
      }
      openAiBox(mode, text, j.text || "");
    } catch (e) {
      alert("AI 请求失败：" + e.message);
      aiPending = null;
    } finally {
      aiReq = false;
      btn.disabled = false;
      btn.textContent = old;
    }
  }

  function openAiBox(mode, orig, result) {
    $("#aiTitle").textContent = "AI " + (AI_LABEL[mode] || "") + "结果";
    $("#aiOrig").textContent = orig;
    const risk = factDiff(professionalFacts(orig), professionalFacts(result));
    $("#aiRisk").textContent = risk.length ? "⚠ " + risk.join("、") + "。请人工核对后再替换。" : "✓ 桩号、数字/单位和规范编号未检测到变化。仍需人工复核。";
    $("#aiRisk").classList.remove("hidden");
    $("#aiResult").value = result;
    $("#aiMask").classList.remove("hidden");
    $("#aiResult").focus();
  }
  function closeAiBox() {
    $("#aiMask").classList.add("hidden");
    aiPending = null;
  }

  async function aiApplyClick() {
    const p = aiPending;
    if (!p) { closeAiBox(); return; }
    const newText = $("#aiResult").value.trim();
    if (!newText) { alert("结果为空，不能应用"); return; }
    const currentText = p.target.kind === "ta" ? String(p.target.ta.value || "") : String(contentCache[p.target.no] || "");
    const currentHash = await mdHash(currentText);
    if (currentHash !== p.baseHash) {
      closeAiBox(); alert("原文已变化，已取消应用 AI 结果。请重新选择正文并生成建议。"); return;
    }
    const resultFacts = professionalFacts(newText), factChanges = factDiff(p.baseFacts, resultFacts);
    if (factChanges.length && !confirm("检测到 " + factChanges.join("、") + "。\n请确认这些专业事实变化有依据后再继续替换。")) return;
    closeAiBox();
    if (p.target.kind === "ta") {
      const ta = p.target.ta; ta.focus(); ta.setRangeText(newText, ta.selectionStart, ta.selectionEnd, "end"); ta.dispatchEvent(new Event("input", { bubbles: true })); return;
    }
    const no = p.target.no, block = p.target.block;
    if (!no || contentCache[no] === undefined) return;
    const lines = String(contentCache[no]).replace(/\r\n?/g, "\n").split("\n"), oldMd = lines.join("\n");
    const whole = (p.mode === "table" || p.mode === "flow");
    const newMd = whole ? pvBlockMd(lines, block, String(newText).split("\n")) : pvReplaceText(lines, block, p.text, newText);
    if (!newMd || newMd === oldMd) { alert(whole ? "无法定位该段落的源文，已放弃替换" : "无法把该选区映射回源文，已放弃替换"); return; }
    await commitPvMd(no, newMd, p.baseHash);
  }

  function bindSelBar() {
    const bar = $("#selBar");
    // 点浮层不抢占焦点/选区（否则预览选区被收起、textarea 光标丢失）
    bar.addEventListener("mousedown", (e) => e.preventDefault());
    bar.querySelectorAll("button[data-fmt]").forEach((btn) =>
      btn.addEventListener("click", () => applySelFmt(btn.dataset.fmt)));
    // AI 重写/扩写/缩写：请求 → 预览模态 → 替换/弃用
    bar.querySelectorAll("button[data-ai]").forEach((btn) =>
      btn.addEventListener("click", () => aiAction(btn.dataset.ai, btn)));
    $("#aiApply").addEventListener("click", aiApplyClick);
    $("#aiDiscard").addEventListener("click", closeAiBox);
    $("#aiCloseX").addEventListener("click", closeAiBox);
    $("#aiMask").addEventListener("mousedown", (e) => {
      if (e.target.id === "aiMask") closeAiBox();
    });
    $("#aiMask").addEventListener("keydown", (e) => {
      if ((e.ctrlKey || e.metaKey) && e.key === "Enter") aiApplyClick(); // Ctrl+Enter 快捷替换
    });
    // 预览态：文档级 selectionchange（textarea 态由自身事件管理，此处跳过避免互相打架）
    document.addEventListener("selectionchange", () => {
      const ae = document.activeElement;
      if (ae && (ae.tagName === "TEXTAREA" || ae.tagName === "INPUT")) return;
      updateSelBarFromPreview();
    });
    // 鼠标/键盘完成选择后统一刷新（部分浏览器拖拽期间不发 selectionchange）
    const onPick = (e) => {
      const el = e.target;
      if (!el || !el.closest) return;
      if (el.id === "editorContent" || el.id === "secEditTa") {
        setTimeout(() => updateSelBarFromTa(el), 0);
      } else if (el.closest("#paperPreview")) {
        setTimeout(updateSelBarFromPreview, 0);
      }
    };
    document.addEventListener("mouseup", onPick);
    document.addEventListener("keyup", onPick);
    // 滚动/缩放重定位（浮层 fixed，选区移走即隐藏或跟随）
    let raf = 0;
    const reposition = () => {
      if (!selTarget) return;
      cancelAnimationFrame(raf);
      raf = requestAnimationFrame(() => {
        if (selTarget && selTarget.kind === "pv") updateSelBarFromPreview();
        else if (selTarget) updateSelBarFromTa(selTarget.ta);
      });
    };
    window.addEventListener("scroll", reposition, true);
    window.addEventListener("resize", reposition);
    // Esc：取消选择并收起
    document.addEventListener("keydown", (e) => {
      if (e.key !== "Escape") return;
      const mask = $("#aiMask");
      if (mask && !mask.classList.contains("hidden")) { closeAiBox(); return; }
      const s = window.getSelection();
      if (s) s.removeAllRanges();
      // textarea 内：Escape 不清原生选区，随后的 keyup 会经 onPick 重新弹出浮层 → 一并折叠
      const ae = document.activeElement;
      if (ae && (ae.tagName === "TEXTAREA" || ae.tagName === "INPUT") && ae.selectionStart != null) {
        const pos = ae.selectionEnd;
        ae.setSelectionRange(pos, pos);
      }
      hideSelBar();
    });
    // 编辑器失焦（焦点没去浮层）→ 收起
    document.addEventListener("focusout", (e) => {
      if (e.target.id !== "editorContent" && e.target.id !== "secEditTa") return;
      const rt = e.relatedTarget;
      if (rt && rt.closest && rt.closest("#selBar")) return;
      hideSelBar();
    });
  }

  // ============ 项目体检（阶段1） ============
  const CHECK_TABS = { consistency: "一致性", preflight: "导出体检", caption: "题注编号" };
  let checkData = null;
  let checkTab = "consistency";
  let checkRunning = false;

  function checkIgnoreKey() { return "ap_check_ignore:" + (pid || ""); }
  function getIgnoredChecks() { try { return new Set(JSON.parse(localStorage.getItem(checkIgnoreKey()) || "[]")); } catch (e) { return new Set(); } }
  function saveIgnoredChecks(set) { try { localStorage.setItem(checkIgnoreKey(), JSON.stringify(Array.from(set))); } catch (e) {} }
  function checkCounts() {
    const counts = { consistency: { error: 0, warning: 0, info: 0 }, preflight: { error: 0, warning: 0, info: 0 }, caption: { error: 0, warning: 0, info: 0 } };
    (checkData && checkData.issues || []).forEach((x) => { if (counts[x.kind] && counts[x.kind][x.severity] !== undefined) counts[x.kind][x.severity]++; }); return counts;
  }
  function checkTotalErrors() { const ignored = getIgnoredChecks(); return (checkData && checkData.issues || []).filter((x) => x.severity === "error" && !ignored.has(x.fingerprint)).length; }
  function renderCheckCounts() {
    const counts = checkCounts(); $$("[data-check-tab]").forEach((btn) => { const c = counts[btn.dataset.checkTab] || {}; const total = (c.error || 0) + (c.warning || 0) + (c.info || 0); btn.querySelector("span").textContent = total ? "(" + total + ")" : ""; });
    const badge = $("#checkBadge"), errors = checkTotalErrors(); badge.textContent = errors ? errors : ""; badge.classList.toggle("hidden", !errors);
  }
  function renderCheckList() {
    const list = $("#checkList"), ignored = getIgnoredChecks();
    const issues = (checkData && checkData.issues || []).filter((x) => x.kind === checkTab && !ignored.has(x.fingerprint)); list.innerHTML = "";
    if (!issues.length) list.innerHTML = '<div class="check-empty">✓ 未发现当前类别的未忽略问题</div>';
    issues.forEach((issue) => {
      const card = document.createElement("article"); card.className = "check-issue " + issue.severity;
      const meta = document.createElement("div"); meta.className = "check-issue-meta"; meta.textContent = issue.chapter_no ? "第 " + issue.chapter_no + " 章" + (issue.line ? " · 第 " + issue.line + " 行" : "") + " · " + issue.rule : "项目级 · " + issue.rule;
      const msg = document.createElement("div"); msg.className = "check-issue-msg"; msg.textContent = issue.message; card.append(meta, msg);
      if (issue.snippet) { const sn = document.createElement("div"); sn.className = "check-issue-snippet"; sn.textContent = issue.snippet; card.appendChild(sn); }
      const actions = document.createElement("div"); actions.className = "check-issue-actions";
      if (issue.action === "locate" && issue.chapter_no) { const locate = document.createElement("button"); locate.type = "button"; locate.textContent = "定位"; locate.addEventListener("click", () => jumpToCheckIssue(issue)); actions.appendChild(locate); }
      const ignore = document.createElement("button"); ignore.type = "button"; ignore.textContent = "忽略"; ignore.addEventListener("click", () => { const set = getIgnoredChecks(); set.add(issue.fingerprint); saveIgnoredChecks(set); renderCheckList(); renderCheckCounts(); }); actions.appendChild(ignore); card.appendChild(actions); list.appendChild(card);
    });
    const cap = $("#captionActions"), edits = (checkData && checkData.caption_edits || []); cap.classList.toggle("hidden", checkTab !== "caption" || !edits.length);
    $("#checkHead").textContent = checkData && checkData.summary && checkData.summary.stale ? "检查基于已保存章节；基础资料已更新，部分结果已标记为过期。" : "检查基于已保存的章节内容。修改章节后请重新运行。";
  }
  function renderCheckPanel() { renderCheckCounts(); renderCheckList(); }
  async function runChecks(kinds = "all") {
    if (checkRunning) return false; checkRunning = true; $("#btnCheckRun").disabled = true;
    try { const fd = new FormData(); fd.append("pid", pid); fd.append("kinds", kinds); const r = await fetch("/api/check", { method: "POST", body: fd }); const j = await r.json(); if (!r.ok) throw new Error(j.error || "项目体检失败"); checkData = j; renderCheckPanel(); return true; }
    catch (e) { $("#checkList").innerHTML = '<div class="check-empty" style="color:#a23a23">体检失败：' + esc(e.message) + "</div>"; return false; }
    finally { checkRunning = false; $("#btnCheckRun").disabled = false; }
  }
  async function openCheckPanel() { if (!pid || view !== "workspace") return; if (isEditorDirty() && !confirm("当前章节有未保存修改，项目体检将基于已保存内容。继续？")) return; $("#checkPanel").classList.remove("hidden"); await runChecks("all"); }
  function closeCheckPanel() { $("#checkPanel").classList.add("hidden"); }
  async function jumpToCheckIssue(issue) {
    if (!issue.chapter_no) return; await openChapterPaper(issue.chapter_no); if (!issue.line) return;
    const targetLine = Math.max(0, Number(issue.line) - 1), el = $("#paperPreview").querySelector('[data-l0="' + targetLine + '"]') || $("#paperPreview").querySelector('[data-l1="' + targetLine + '"]');
    if (!el) { alert("已打开第 " + issue.chapter_no + " 章，但该行可能已被修改，无法精确定位。"); return; } el.scrollIntoView({ behavior: "smooth", block: "center" }); el.classList.remove("issue-flash"); void el.offsetWidth; el.classList.add("issue-flash");
  }
  async function applyCaptionEdits() {
    const edits = (checkData && checkData.caption_edits || []); if (!edits.length) return; const groups = new Map(); edits.forEach((e) => { if (!groups.has(e.chapter_no)) groups.set(e.chapter_no, []); groups.get(e.chapter_no).push(e); });
    const preview = edits.slice(0, 5).map((e) => "第" + e.chapter_no + "章：" + e.old + " → " + e.new).join("\n"); if (!confirm("将对 " + edits.length + " 处表类题注/引用进行重排，图类不会改名。\n\n" + preview + (edits.length > 5 ? "\n……" : "") + "\n\n确认应用？")) return;
    let skipped = 0, applied = 0;
    try {
      for (const [no, group] of groups) { delete contentCache[no]; delete sectionCache[no]; const md = await getChapterContent(no); const lines = md.replace(/\r\n?/g, "\n").split("\n"); const byLine = new Map(); group.forEach((e) => { if (!byLine.has(e.line)) byLine.set(e.line, []); byLine.get(e.line).push(e); });
        byLine.forEach((list, lineNo) => { const line = lines[lineNo - 1]; list.forEach((e) => { if (line !== e.source) skipped++; }); });
        byLine.forEach((list, lineNo) => { if (!list.length || !list.every((e) => lines[lineNo - 1] === e.source)) return; const maps = new Map(list.map((e) => [e.old, e.new])); const keys = Array.from(maps.keys()).sort((a, b) => b.length - a.length); lines[lineNo - 1] = lines[lineNo - 1].replace(new RegExp(keys.map(_escapeRe).join("|"), "g"), (m) => maps.get(m) || m); applied += list.length; });
        const next = lines.join("\n"); await saveChapterRaw(no, next); contentCache[no] = next; await ensureSections(no);
      }
      await refreshChapterListFromProject(); refreshWordCount(); await runChecks("all"); alert("题注重排完成：应用 " + applied + " 处" + (skipped ? "，因原文变化跳过 " + skipped + " 处" : "") + "。");
    } catch (e) { alert("题注重排失败：" + e.message); }
  }
  async function preflightGate() {
    if (isEditorDirty() && !confirm("当前章节有未保存修改，导出将使用已保存内容。继续？")) return false;
    try { const fd = new FormData(); fd.append("pid", pid); fd.append("kinds", "preflight"); const r = await fetch("/api/check", { method: "POST", body: fd }); const j = await r.json(); if (!r.ok) throw new Error(j.error || "导出前体检失败"); checkData = j; checkTab = "preflight"; $$("[data-check-tab]").forEach((x) => x.classList.toggle("on", x.dataset.checkTab === checkTab)); renderCheckPanel(); const errors = (j.issues || []).filter((x) => x.severity === "error").length, warnings = (j.issues || []).filter((x) => x.severity === "warning").length; if (errors && !confirm("导出前体检发现 " + errors + " 项错误，仍要继续汇总吗？\n请先打开“项目体检”查看明细。")) return false; if (!errors && warnings && !confirm("导出前体检发现 " + warnings + " 项提醒，仍要继续汇总吗？")) return false; return true; }
    catch (e) { alert("导出前体检失败，已停止汇总：" + e.message); return false; }
  }
  function bindChecks() {
    $("#btnCheckOpen").addEventListener("click", openCheckPanel); $("#btnCheckClose").addEventListener("click", closeCheckPanel); $("#btnCheckRun").addEventListener("click", () => runChecks("all")); $("#btnCheckReset").addEventListener("click", () => { saveIgnoredChecks(new Set()); renderCheckPanel(); }); $("#btnCaptionApply").addEventListener("click", applyCaptionEdits);
    $("#checkTabs").addEventListener("click", (e) => { const btn = e.target.closest("[data-check-tab]"); if (!btn) return; checkTab = btn.dataset.checkTab; $$("[data-check-tab]").forEach((x) => x.classList.toggle("on", x === btn)); renderCheckList(); });
  }

  // ============ 工具 ============
  function esc(s) {
    return String(s).replace(/[&<>"']/g, (c) => ({
      "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;",
    }[c]));
  }

  // ============ 个性化设置（2026-12-02 新增：排版偏好 + 图表主题色，纯前端预览生效） ============
  // 偏好存 localStorage；经 CSS 变量（--pv-*）作用于纸面预览。
  // 注：引擎正文为固定模板格式，排版项改变的是预览呈现；Word 导出仍按后端模板。
  const PREF_KEY = "anping_prefs";
  const PREF_LAYOUTS = [
    { id: "regular", name: "常规公文", desc: "标准字号与行距", fontSize: "14.5px", lineHeight: "1.9",
      demo: ["90%", "75%", "85%"] },
    { id: "compact", name: "紧凑图文", desc: "小字号密排，一屏多内容", fontSize: "13.5px", lineHeight: "1.6",
      demo: ["100%", "95%", "90%"] },
    { id: "loose", name: "宽松阅读", desc: "大字号宽行距，审阅舒适", fontSize: "15.5px", lineHeight: "2.2",
      demo: ["85%", "65%", "75%"] },
  ];
  const PREF_THEMES = [
    { id: "random", name: "随机", thBg: "#e8efff", thColor: "#1d53e6", border: "#c9d8f5", swatch: ["#2f6bff", "#7aa2ff", "#e8efff"] },
    { id: "vitality", name: "活力", thBg: "#fdece4", thColor: "#c25826", border: "#f3cdb9", swatch: ["#e8533f", "#f5a08a", "#fdece4"] },
    { id: "tech", name: "科技", thBg: "#e2f6f3", thColor: "#0b7f72", border: "#bfe5df", swatch: ["#0e9f8f", "#5cc5b8", "#e2f6f3"] },
    { id: "plain", name: "素色", thBg: "#eef0f3", thColor: "#3f4652", border: "#d5dae1", swatch: ["#595f6b", "#9aa1ac", "#eef0f3"] },
    { id: "business", name: "商务", thBg: "#e6edf8", thColor: "#1f4e8c", border: "#c3d4ec", swatch: ["#1f4e8c", "#6d97c8", "#e6edf8"] },
    { id: "industry", name: "工业", thBg: "#f3ecdd", thColor: "#7a5c28", border: "#e2d5b8", swatch: ["#8a6d3b", "#c0a877", "#f3ecdd"] },
  ];
  let prefs = { layout: "regular", theme: "random" };

  function loadPrefs() {
    try {
      const saved = JSON.parse(localStorage.getItem(PREF_KEY) || "{}");
      if (PREF_LAYOUTS.some((l) => l.id === saved.layout)) prefs.layout = saved.layout;
      if (PREF_THEMES.some((t) => t.id === saved.theme)) prefs.theme = saved.theme;
    } catch (e) { /* 坏数据按默认 */ }
  }

  function applyPrefs() {
    const layout = PREF_LAYOUTS.find((l) => l.id === prefs.layout) || PREF_LAYOUTS[0];
    const theme = PREF_THEMES.find((t) => t.id === prefs.theme) || PREF_THEMES[0];
    const root = document.documentElement.style;
    root.setProperty("--pv-font-size", layout.fontSize);
    root.setProperty("--pv-line-height", layout.lineHeight);
    root.setProperty("--pv-th-bg", theme.thBg);
    root.setProperty("--pv-th-color", theme.thColor);
    root.setProperty("--pv-tbl-border", theme.border);
  }

  function savePrefs() {
    try { localStorage.setItem(PREF_KEY, JSON.stringify(prefs)); } catch (e) { /* 忽略 */ }
    applyPrefs();
  }

  function renderPrefPanel() {
    const layouts = $("#prefLayouts");
    layouts.innerHTML = PREF_LAYOUTS.map((l) =>
      '<button type="button" class="pref-layout-card' + (l.id === prefs.layout ? " sel" : "") + '" data-id="' + l.id + '">'
      + '<span class="pref-check">✓</span>'
      + '<span class="pref-layout-demo">' + l.demo.map((w) => '<span class="dm-line" style="width:' + w + '"></span>').join("") + "</span>"
      + '<span class="pl-name">' + l.name + "</span>"
      + '<span class="pl-desc">' + l.desc + "</span></button>"
    ).join("");
    layouts.querySelectorAll(".pref-layout-card").forEach((btn) => {
      btn.addEventListener("click", () => {
        prefs.layout = btn.dataset.id;
        savePrefs();
        renderPrefPanel();
      });
    });
    const themes = $("#prefThemes");
    themes.innerHTML = PREF_THEMES.map((t) =>
      '<button type="button" class="pref-theme-card' + (t.id === prefs.theme ? " sel" : "") + '" data-id="' + t.id + '">'
      + '<span class="pref-check">✓</span>'
      + '<span class="pref-swatch">' + t.swatch.map((c) => '<i style="background:' + c + '"></i>').join("") + "</span>"
      + '<span class="pt-name">' + t.name + "</span></button>"
    ).join("");
    themes.querySelectorAll(".pref-theme-card").forEach((btn) => {
      btn.addEventListener("click", () => {
        prefs.theme = btn.dataset.id;
        savePrefs();
        renderPrefPanel();
      });
    });
  }

  function bindPrefs() {
    loadPrefs();
    applyPrefs();
    $("#btnPrefOpen").addEventListener("click", () => {
      renderPrefPanel();
      $("#prefOverlay").classList.remove("hidden");
    });
    $("#btnPrefClose").addEventListener("click", () => $("#prefOverlay").classList.add("hidden"));
    // 点遮罩空白处关闭
    $("#prefOverlay").addEventListener("click", (e) => {
      if (e.target === $("#prefOverlay")) $("#prefOverlay").classList.add("hidden");
    });
  }

  // ============ 启动 ============
  document.addEventListener("DOMContentLoaded", () => {
    bindUploads();
    bindExtras();
    bindGen();
    bindEditorGuards();
    bindPrefs();
    bindSelBar();
    init();
  });

  // 未保存离开保护（保存/取消按钮的绑定在 bindGen 中与工作台入口一起绑定）
  function bindEditorGuards() {
    $("#btnEditorSave").addEventListener("click", saveChapter);
    $("#editorContent").addEventListener("input", updateEditorDirty);
    $("#btnEditorCancel").addEventListener("click", exitPaperEdit);
    // 离开保护：整章编辑器或节内联编辑有未保存修改时，刷新/关闭页面弹浏览器原生确认
    window.addEventListener("beforeunload", (e) => {
      if (!isEditorDirty() && !secEditorDirty()) return;
      e.preventDefault();
      e.returnValue = "";
    });
  }
})();
