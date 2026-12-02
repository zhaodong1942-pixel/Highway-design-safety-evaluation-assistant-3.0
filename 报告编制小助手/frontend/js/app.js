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
  const collapsedSet = new Set(); // 目录树中手动收起的章号（默认全部展开，对齐参考页）
  let paperNo = 0;              // 纸面当前打开的章号
  let paperEditMode = false;    // 纸面是否处于编辑态

  const $ = (sel) => document.querySelector(sel);
  const $$ = (sel) => document.querySelectorAll(sel);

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
      if (!pid) {
        const list = (await (await fetch("/api/projects")).json()).projects || [];
        const hit = list.find((p) => p.status === "chapters_ready" || p.status === "done");
        if (hit) {
          pid = hit.pid;
          st = await fetchProject(pid);
        }
      }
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

  // 载入历史会话：回填表单、上传汇总；有分章成果则直接进入文档工作台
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
      return;
    }
    enterWorkspace();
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

  // 结果下载入口 → 工作台标题条按钮（替代原 resultArea 链接）
  function setResultLinks(st) {
    const enc = encodeURIComponent(pid);
    const dlDocx = $("#dlDocxBar"), dlFull = $("#dlFullMdBar");
    const docx = st.docx || (st.output || {}).docx;
    if (st.status === "done" && docx) {
      dlDocx.href = "/api/download/" + enc + "?kind=docx";
      dlDocx.textContent = "下载 Word 报告";
      dlFull.href = "/api/download/" + enc + "?kind=full_md";
      dlFull.textContent = "下载全文 MD";
    } else {
      dlDocx.href = "#";
      dlDocx.textContent = "完整 DOCX 请点「汇总 Word 报告」";
      dlFull.href = "#";
      dlFull.textContent = "全文 MD 合并后可下载";
    }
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

  function upload(cat, files, card) {
    if (!pid) return;
    // 上传前单文件大小校验，超限直接拦截并给出明确文案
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
    // XHR 以获得真实上传进度（fetch 不暴露上传进度）
    const xhr = new XMLHttpRequest();
    xhr.open("POST", "/api/upload");
    xhr.upload.addEventListener("progress", (e) => {
      if (e.lengthComputable) setUploadState(card, "uploading", { pct: (e.loaded / e.total) * 100 });
    });
    xhr.addEventListener("load", () => {
      let j = {};
      try { j = JSON.parse(xhr.responseText); } catch (e) { /* 非 JSON 响应按失败处理 */ }
      if (xhr.status < 200 || xhr.status >= 300) {
        setUploadState(card, "error", { message: "上传失败：" + (j.error || "HTTP " + xhr.status) });
        return;
      }
      if (j.parse_error) {
        alert("⚠ 文件已保存，但数据解析失败：\n" + (j.parse_error.split("\n")[0] || "格式不支持")
          + "\n\n提示：系统仅支持 .docx / .xlsx 新版格式，.doc / .xls 请先用 Word / Excel 另存为转换后再上传。");
      }
      setUploadState(card, "done", { count: files.length });
      refreshUploadSummary();
    });
    xhr.addEventListener("error", () => {
      setUploadState(card, "error", { message: "上传失败：网络错误，请检查服务是否运行" });
    });
    xhr.send(fd);
  }

  async function refreshUploadSummary() {
    if (!pid) return;
    try {
      const r = await fetch("/api/project/" + pid);
      const j = await r.json();
      const files = j.files || {};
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
          li.textContent = n;
          li.title = n;
          ul.appendChild(li);
        });
      }
      // 上传/删除文件后同步刷新生成按钮可用性（事件驱动，不做轮询）
      refreshGenButtons();
    } catch (e) { /* 忽略 */ }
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

  function renderOutline() {
    const ul = $("#outlineTree");
    ul.innerHTML = "";
    const readyMap = {};
    wsChapters.forEach((c) => { readyMap[c.no] = c; });
    DEFAULT_OUTLINE.forEach((def) => {
      const real = readyMap[def.no];
      const li = document.createElement("li");
      li.className = "outline-ch";
      li.innerHTML =
        '<div class="outline-row">'
        + '<span class="outline-no">' + def.no + "</span>"
        + '<span class="outline-title">第' + def.no + "章 " + esc(real ? real.title || def.title : def.title) + "</span>"
        + '<span class="outline-badge ' + (real ? "ready" : "pending") + '">'
        + (real ? "已生成" : "待生成") + "</span></div>"
        + '<ul class="outline-sub"></ul>';
      ul.appendChild(li);
      // 已生成章异步补节标题（复用目录树缓存，本地请求开销可接受）
      if (real) {
        ensureSections(def.no).then((secs) => {
          const sub = li.querySelector(".outline-sub");
          if (!sub) return;
          sub.innerHTML = (secs || []).map((s) => "<li>" + esc(s.text) + "</li>").join("");
        }).catch(() => { /* 节列表读取失败时仅显示章级标题 */ });
      }
    });
  }

  // ============ 生成（两阶段：分章 Markdown → 完整报告） ============
  function bindGen() {
    // 2026-12-02：卡片③两个生成大按钮已删除，分章生成经大纲页 btnStartGen 触发
    $("#btnAssemble").addEventListener("click", assembleDocx);
    // 大纲预览页：返回表单 / 开始生成章节（复用既有分章生成流程）
    $("#btnOutlineBack").addEventListener("click", () => setView("setup"));
    $("#btnStartGen").addEventListener("click", generateChapters);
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

  async function generateChapters() {
    if (busy) return;
    const form = collectForm();
    if (!form.project_name) {
      alert("请先填写项目名称");
      $("#f_project_name").focus();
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
      mdPollFails = 0; // 单次失败忽略、下一轮重试；成功即清零
      // 用后端真实进度驱动进度条与文案
      const ratio = Math.round((j.progress_ratio || 0) * 100);
      if (j.progress) setProgress(ratio, j.progress);
      if (j.status === "chapters_ready") {
        // 终态：刷新章节状态并切入文档工作台
        showMdResult(null, j.progress || "12 章分章生成完成");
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
      // 连续失败达阈值：停止轮询并给出明确提示（服务被停/网络中断）
      if (++mdPollFails >= MD_POLL_MAX_FAILS) {
        stopMdPolling();
        setProgress(0, "");
        $("#errorArea").classList.remove("hidden");
        $("#errorArea").textContent = "❌ 服务连接中断（连续 " + MD_POLL_MAX_FAILS
          + " 次无响应），请检查服务是否运行后刷新页面";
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
    skillsFailed = st.skills_failed || [];
    skillsFailedMsgs = st.skills_failed_msgs || {};
    const ready = st.chapters_ready || {};
    wsChapters = Object.keys(ready).sort((a, b) => a - b).map((k) => ({
      no: Number(k),
      title: (ready[k] || {}).title || "",
      file: String((ready[k] || {}).path || "").split(/[\\/]/).pop(),
      edited: !!(ready[k] || {}).edited,
      skill: !!(ready[k] || {}).skill,
    }));
    const cnt = Object.values(ready).filter((v) => v && v.ok).length;
    wsAvailable = cnt > 0;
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
    if (!confirmDiscardSecEdit()) return;
    const content = contentCache[no];
    if (content === undefined) return;
    const split = splitHeadings(content);
    const h = split.heads[idx];
    if (!h) return;
    const blk = sectionBlock(split.lines, split.heads, idx);
    // 可编辑正文 = 节标题行之后到节末尾（标题行不进编辑框，保护章/节结构）
    const bodyMd = split.lines.slice(h.i + 1, blk.end).join("\n");
    const bodyEl = document.querySelector('.sec-body[data-sec-idx="' + idx + '"]');
    if (!bodyEl) return;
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
    $("#secEditTa").focus();
  }

  async function saveSecEdit() {
    const no = secEditNo, idx = secEditIdx;
    if (!no || idx < 0) return;
    const body = $("#secEditTa").value;
    const content = contentCache[no];
    const split = splitHeadings(content);
    const h = split.heads[idx];
    if (!h) return;
    const blk = sectionBlock(split.lines, split.heads, idx);
    const newLines = split.lines.slice(0, h.i + 1)
      .concat(body.replace(/\r\n?/g, "\n").split("\n"))
      .concat(split.lines.slice(blk.end));
    const newMd = newLines.join("\n");
    // 轻校验：表格行数变化提示（与 V85/汇总表联动的既有口径）
    const before = countTableRows(content);
    const after = countTableRows(newMd);
    if (before !== after &&
        !confirm("检测到表格行数变化（" + before + " 行 → " + after + " 行）。\n"
          + "表格行常与 V85 计算及汇总表联动，改动可能造成前后不一致。\n确定保存？")) {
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

  // 绕过前端轻校验弹窗的直写保存（按节重生成是明确的整节替换意图）
  async function saveChapterRaw(no, content) {
    const fd = new FormData();
    fd.append("pid", pid);
    fd.append("no", no);
    fd.append("content", content);
    const r = await fetch("/api/save_chapter", { method: "POST", body: fd });
    const j = await r.json();
    if (!r.ok) throw new Error(j.error || "保存失败");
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
    $("#btnToggleEdit").textContent = "✎";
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
        (failed ? '<p class="toc-fail-reason">⚠ ' + esc(failMsg) + "</p>" : "") +
        '<ul class="toc-sub' + (open && secs && secs.length ? " open" : "") + '">' + subHtml + "</ul>";
      // 行点击：箭头=收起/展开，↻=重生成，其余=打开本章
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

  // ---- 完整报告合成后的状态提示（v85 / 技能调用情况，显示于纸面上方） ----
  async function renderResult(j) {
    setResultLinks(j);
    await refreshChapterListFromProject();

    const note = $("#v85Note");
    if (j.v85_ok === true) {
      note.className = "v85-note ok";
      note.textContent = "✔ 运行速度 V85 计算成功：第 4 章协调性评价与第 12 章附表已按 JTG B05—2015 附录 B.4 自动生成。";
    } else if (j.v85_ok === false) {
      note.className = "v85-note warn";
      note.textContent = "⚠ 运行速度计算未完成：" + (j.v85_error || "未知原因")
        + "。第 4 章/第 12 章已留占位，请补充上传转角表与纵坡竖曲线表（xlsx）后重新生成。";
    } else {
      note.className = "v85-note";
      note.textContent = "";
    }
    // 技能调用状态
    const skillBox = document.createElement("div");
    if (j.skills_used && j.skills_used.length) {
      skillBox.className = "v85-note ok";
      skillBox.textContent = "🧩 已调用分章技能：第 " + j.skills_used.join("、") + " 章（路线/路侧/桥梁/隧道/平面交叉/交通工程设施）。";
    } else {
      skillBox.className = "v85-note warn";
      skillBox.textContent = "🧩 未调用分章技能，相关章节由内置模型生成。";
    }
    note.parentNode.insertBefore(skillBox, note.nextSibling);
    if (j.skills_failed && j.skills_failed.length) {
      const warn = document.createElement("div");
      warn.className = "v85-note warn";
      let msg = "⚠ 以下章节技能执行失败（已回退内置生成）：第 " + j.skills_failed.join("、") + " 章。";
      if (j.skills_failed_msgs && Object.keys(j.skills_failed_msgs).length) {
        msg += "\n\n失败原因：";
        for (const [n, e] of Object.entries(j.skills_failed_msgs)) {
          msg += "\n• 第 " + n + " 章：" + e;
        }
      }
      warn.style.whiteSpace = "pre-line";
      warn.textContent = msg;
      note.parentNode.insertBefore(warn, note.nextSibling);
    }
    refreshWordCount();
  }

  // ============ U3 纸面文档：预览 ↔ 编辑双态 ============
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
    paperEditMode = true;
    $("#paperPreview").classList.add("hidden");
    $("#paperEditWrap").classList.remove("hidden");
    $("#editorContent").value = editorOriginal;
    $("#btnToggleEdit").textContent = "👁";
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
    $("#btnToggleEdit").textContent = "✎";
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
      // 滚动定位需扣除 sticky 顶栏+标题条高度，避免纸面标题被遮挡
      const top = $("#workspace").getBoundingClientRect().top + window.scrollY - 116;
      window.scrollTo({ top: top > 0 ? top : 0, behavior: "smooth" });
    } catch (e) {
      alert("打开章节失败：" + e.message);
    }
  }

  // ---- 轻量 Markdown 渲染（预览态；标题层级/段落/表格/列表/粗体/分隔线） ----
  function renderPreview(no, md) {
    $("#paperPreview").innerHTML = renderMd(no, md);
  }

  function renderMd(no, md) {
    const escInline = (s) => esc(s).replace(/\*\*([^*]+)\*\*/g, "<b>$1</b>");
    const lines = String(md).replace(/\r\n?/g, "\n").split("\n");
    let out = "";             // 最终 HTML
    let bodyBuf = "";         // 当前节的正文缓冲
    let curSec = -1;          // 当前节序号（-1 = 章标题前/无节）
    let para = [];
    let list = null;          // "ul" | "ol" | null
    let rows = [];            // 表格行缓冲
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

    const flushPara = () => {
      if (para.length) {
        bodyBuf += "<p>" + escInline(para.join(" ")) + "</p>";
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
        if (/^[|\s:\-]+$/.test(r)) return; // 分隔行
        const cells = r.replace(/^\|/, "").replace(/\|$/, "")
          .split("|").map((s) => escInline(s.trim()));
        t += "<tr>" + cells.map((c) =>
          (headDone ? "<td>" : "<th>") + c + (headDone ? "</td>" : "</th>")).join("") + "</tr>";
        headDone = true;
      });
      bodyBuf += t + "</table>";
      rows = [];
    };

    for (let li = 0; li < lines.length; li++) {
      const raw = lines[li];
      const t = raw.trim();
      if (t.startsWith("|")) { flushPara(); flushList(); rows.push(t); continue; }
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
            + ' title="调用内置引擎生成本节内容（其他节不变）">✍</button></span>';
          if (lvl <= 2) out += "<h2" + ' id="' + idVal + '" class="sec">' + escInline(disp) + ops + "</h2>";
          else out += "<h" + lvl + ' id="' + idVal + '">' + escInline(disp) + ops + "</h" + lvl + ">";
          // 空节：占位 + 快速编写按钮（对齐参考页）
          if (secEmpty[li]) {
            bodyBuf += '<div class="sec-empty"><span class="sec-empty-hint">请输入或智能填写...</span>'
              + '<button type="button" class="sec-fill" data-sec-regen="' + idVal + '"'
              + ' title="调用内置引擎生成本节内容">✍ 快速编写本节内容</button></div>';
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
        bodyBuf += "<li>" + escInline(m[1]) + "</li>";
        continue;
      }
      if ((m = t.match(/^\d+\.\s+(.*)$/))) {
        flushPara();
        if (list !== "ol") { flushList(); bodyBuf += "<ol>"; list = "ol"; }
        bodyBuf += "<li>" + escInline(m[1]) + "</li>";
        continue;
      }
      flushList();
      para.push(t);
    }
    flushPara(); flushList(); flushTable();
    closeSec();
    if (!out.trim()) {
      out = '<p class="empty-hint">本章暂无内容。点击 ✎ 编辑整章，或在目录树用 ↻ 重新生成本章。</p>';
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
          + "表格行常与 V85 计算及汇总表联动，改动可能造成前后不一致。\n确定保存？")) {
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
