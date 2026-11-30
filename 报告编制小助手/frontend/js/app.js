/* 公路项目安全性评价报告编制小助手 - 前端逻辑 */
(function () {
  "use strict";

  let pid = null;
  let busy = false;
  // 技能失败章上报（P0-2）：从 /api/project/{pid} 或生成响应中刷新，
  // 用于章节列表失败章红色高亮与原因展示
  let skillsFailed = [];
  let skillsFailedMsgs = {};

  const $ = (sel) => document.querySelector(sel);
  const $$ = (sel) => document.querySelectorAll(sel);

  const ALL_CATS = ["doc", "table", "template", "skill"];
  const API_CAT = {
    doc: "data", table: "data",
    template: "template", skill: "skill",
  };

  // ============ 初始化 ============
  // 会话续用：此前每次页面加载都 POST /api/project 新建空白会话，历史成果永远看不到。
  // 现改为三级回退：地址栏 ?pid= 指定 → 最近一个有分章成果的会话 → 新建；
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

  // 载入历史会话：回填表单、上传汇总；有分章成果则直接展示章节列表与下载入口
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
    $("#resultArea").classList.remove("hidden");
    setResultLinks(st);
  }

  // 结果区按状态说话：标题 + 下载链接。已合成完整报告 → 真实下载；否则提示去生成
  function setResultLinks(st) {
    const enc = encodeURIComponent(pid);
    const dlDocx = $("#dlDocx"), dlFull = $("#dlFullMd");
    const docx = st.docx || (st.output || {}).docx;
    if (st.status === "done" && docx) {
      $("#resultTitle").textContent = "✅ 完整报告已生成";
      dlDocx.href = "/api/download/" + enc + "?kind=docx";
      dlDocx.textContent = "📘 下载 Word 报告（.docx）";
      dlFull.href = "/api/download/" + enc + "?kind=full_md";
      dlFull.textContent = "📝 下载全文 Markdown";
    } else {
      $("#resultTitle").textContent = "✅ 分章已就绪，可在下方章节列表在线审核编辑";
      dlDocx.href = "#";
      dlDocx.textContent = "📘 完整 DOCX 请点「一键生成安全性评价报告」";
      dlFull.href = "#";
      dlFull.textContent = "📝 全文 Markdown 合并后提供下载";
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

  // ============ 上传 ============
  function bindUploads() {
    $$(".upload-card").forEach((card) => {
      const cat = card.dataset.cat;
      const input = card.querySelector(".file-input");
      const btn = card.querySelector(".btn-upload");
      if (!input || !btn) return;
      btn.addEventListener("click", () => input.click());
      input.addEventListener("change", () => {
        if (input.files.length) upload(cat, input.files, card);
      });
    });
  }

  async function upload(cat, files, card) {
    if (!pid) return;
    card.classList.add("uploading");
    const fd = new FormData();
    fd.append("pid", pid);
    fd.append("category", API_CAT[cat] || "data");
    for (const f of files) fd.append("files", f);
    try {
      const r = await fetch("/api/upload", { method: "POST", body: fd });
      if (!r.ok) {
        const j = await r.json().catch(() => ({}));
        throw new Error(j.error || "上传失败");
      }
      const j = await r.json().catch(() => ({}));
      if (j.parse_error) {
        alert("⚠ 文件已保存，但数据解析失败：\n" + (j.parse_error.split("\n")[0] || "格式不支持")
          + "\n\n提示：系统仅支持 .docx / .xlsx 新版格式，.doc / .xls 请先用 Word / Excel 另存为转换后再上传。");
      }
      refreshUploadSummary();
    } catch (e) {
      alert("上传失败：" + e.message);
    } finally {
      card.classList.remove("uploading");
    }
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
      // 上传/删除文件后同步刷新生成按钮可用性（此前靠 refreshGenButtons 的
      // 无限递归轮询"顺带"完成，轮询已移除，须显式调用）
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

  // ============ 生成（两阶段：分章 Markdown → 完整报告） ============
  function bindGen() {
    $("#btnGenMd").addEventListener("click", generateChapters);
    $("#btnGenDocx").addEventListener("click", assembleDocx);
  }

  function setGenBusy(flag) {
    const mdBtn = $("#btnGenMd");
    const dxBtn = $("#btnGenDocx");
    mdBtn.disabled = flag;
    dxBtn.disabled = flag;
    mdBtn.classList.toggle("generating", flag);
    dxBtn.classList.toggle("generating", flag);
    // 置灰期间给出悬停说明；恢复后由 refreshGenButtons() 重设各自的业务提示
    const tip = flag ? "任务执行中，请稍候…" : "";
    mdBtn.title = tip;
    dxBtn.title = tip;
  }

  // ---- 阶段1：生成分章 Markdown ----
  // P0-1 任务化：后端改为后台线程执行，请求立即返回 started；
  // 前端此后每 1s 轮询 GET /api/project/{pid}，用 progress_ratio 驱动进度条、
  // progress 驱动文案；status 变为 chapters_ready / error 时停止并刷新章节列表。
  let mdPollTimer = null;
  let mdBtnOldLabel = "";
  // 轮询健壮性：此前轮询失败被静默忽略，服务在生成途中被停/网络中断时界面会
  // 永远停在「⏳ 生成中…」。现对连续失败计数，达阈值即停止并提示服务连接中断。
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
    const mdBtn = $("#btnGenMd");
    mdBtnOldLabel = mdBtn.querySelector(".btn-label").textContent;
    mdBtn.querySelector(".btn-label").textContent = "⏳ 生成中…";
    $("#progressArea").classList.remove("hidden");
    $("#errorArea").classList.add("hidden");
    $("#resultArea").classList.add("hidden");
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
        // 终态：刷新章节列表（含技能失败高亮）并停止轮询
        showMdResult(null, j.progress || "12 章分章生成完成");
        await refreshChapterListFromProject();
        mdTaskDone();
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
    const mdBtn = $("#btnGenMd");
    if (mdBtnOldLabel) mdBtn.querySelector(".btn-label").textContent = mdBtnOldLabel;
    refreshGenButtons();
  }

  // 从项目状态刷新章节列表（P0-2）：同步技能失败章上报与 chapters_ready
  async function refreshChapterListFromProject() {
    try {
      const j = await fetchProject(pid);
      if (!j) return null;
      applyProjectStatus(j);
      return j;
    } catch (e) { return null; }
  }

  // 把项目状态应用到章节列表（技能失败高亮 + chapters_ready），返回就绪章数
  function applyProjectStatus(st) {
    skillsFailed = st.skills_failed || [];
    skillsFailedMsgs = st.skills_failed_msgs || {};
    const ready = st.chapters_ready || {};
    const chapters = Object.keys(ready).sort((a, b) => a - b).map((k) => ({
      no: Number(k),
      title: (ready[k] || {}).title || "",
      file: String((ready[k] || {}).path || "").split(/[\\/]/).pop(),
      edited: !!(ready[k] || {}).edited,
      skill: !!(ready[k] || {}).skill,
    }));
    renderChapterList(chapters);
    return Object.values(ready).filter((v) => v && v.ok).length;
  }

  // 单章重生成（P0-2，内置引擎口径）：调用 POST /api/generate_chapter
  async function regenerateChapter(no) {
    if (busy) return;
    busy = true;
    setGenBusy(true);
    const btn = document.querySelector('.regen-chapter[data-no="' + no + '"]');
    const oldText = btn ? btn.textContent : "";
    if (btn) btn.textContent = "⏳ 重生成中…";
    $$(".regen-chapter").forEach((b) => { b.disabled = true; });
    const fd = new FormData();
    fd.append("pid", pid);
    fd.append("no", no);
    fd.append("form_json", JSON.stringify(collectForm()));
    try {
      const r = await fetch("/api/generate_chapter", { method: "POST", body: fd });
      const j = await r.json();
      if (!r.ok) throw new Error(j.error || "重新生成失败");
      // 成功：刷新章节列表（其余章缓存不动；失败高亮/原因同步更新）
      await refreshChapterListFromProject();
      // 若重生成的是编辑器当前打开的章：重新载入编辑器，避免旧内容覆盖新成果
      if (editorNo === no) await openChapterEditor(no);
    } catch (e) {
      alert("第" + no + "章重新生成失败：" + e.message);
    } finally {
      busy = false;
      setGenBusy(false);
      $$(".regen-chapter").forEach((b) => { b.disabled = false; });
      if (btn) btn.textContent = oldText;
      refreshGenButtons();
    }
  }

  // 展示分章结果（缓存命中与轮询终态共用）
  function showMdResult(chapters, text) {
    setProgress(100, text || "12 章分章生成完成");
    if (chapters) renderChapterList(chapters);
    // 阶段1：DOCX/全文需再点「一键生成」合并，标题与链接按「分章就绪」状态展示
    setResultLinks({ status: "chapters_ready" });
    $("#resultArea").classList.remove("hidden");
    $("#resultArea").scrollIntoView({ behavior: "smooth", block: "nearest" });
  }

  // ---- 阶段2：合并分章 → 完整报告（DOCX + 全文 MD + ZIP） ----
  async function assembleDocx() {
    if (busy) return;
    busy = true;
    setGenBusy(true);
    const dxBtn = $("#btnGenDocx");
    const oldLabel = dxBtn.querySelector(".btn-label").textContent;
    dxBtn.querySelector(".btn-label").textContent = "⏳ 合并生成中…";
    $("#progressArea").classList.remove("hidden");
    $("#errorArea").classList.add("hidden");
    $("#resultArea").classList.add("hidden");
    setProgress(10, "正在合并分章并生成 DOCX…");

    const fd = new FormData();
    fd.append("pid", pid);
    try {
      const r = await fetch("/api/assemble_docx", { method: "POST", body: fd });
      const j = await r.json();
      if (!r.ok) throw new Error(j.error || "完整报告生成失败");
      setProgress(100, "完整报告已生成");
      await renderResult(j);
      $("#resultArea").scrollIntoView({ behavior: "smooth", block: "nearest" });
    } catch (e) {
      setProgress(0, "");
      $("#errorArea").classList.remove("hidden");
      $("#errorArea").textContent = "❌ " + e.message;
    } finally {
      busy = false;
      setGenBusy(false);
      dxBtn.querySelector(".btn-label").textContent = oldLabel;
      refreshGenButtons();
    }
  }

  // ---- 根据分章状态刷新两个按钮的可用性（边界处理） ----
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
      const mdBtn = $("#btnGenMd");
      const dxBtn = $("#btnGenDocx");
      // 阶段1：未上传基础资料时禁用
      mdBtn.disabled = !hasData || busy;
      mdBtn.title = hasData ? "生成/重新生成 12 章分章 Markdown" : "请先上传基础资料";
      // 阶段2：需 12 章分章就绪且缓存未失效
      const dxDisabled = busy || !hasData || stale || cnt < 12;
      dxBtn.disabled = dxDisabled;
      dxBtn.title = dxDisabled
        ? (!hasData ? "请先上传基础资料"
           : (stale ? "基础资料已更新，请先重新生成分章"
              : "分章尚未全部生成（" + cnt + "/12），请先点击「分章 Markdown」"))
        : "点击合并生成完整 DOCX 报告";
      // 分章状态徽章
      const badge = $("#chapterBadge");
      if (badge) badge.textContent = cnt + "/12" + (stale ? " ⚠ 资料已更新" : "");
    } catch (e) { /* 忽略 */ }
    // 注意（2026-09-09 修）：此处**不得**再调用自身——曾有无条件递归导致页面打开后
    // 无限轮询 /api/project/{pid}（每轮一次 HTTP + 服务端读盘）。按钮状态改为纯
    // 事件驱动刷新：init / 上传完成（refreshUploadSummary）/ 两个生成动作的
    // try 与 finally 中各调一次。
  }

  function setProgress(pct, text) {
    $("#progressFill").style.width = pct + "%";
    $("#progressText").textContent = text || "";
  }

  function renderChapterList(chapters) {
    const ul = $("#chapterList");
    ul.innerHTML = "";
    const enc = encodeURIComponent(pid);
    (chapters || []).forEach((c) => {
      const li = document.createElement("li");
      // P0-2：技能失败章红色高亮并展示原因（skills_failed 有值时）
      const failed = (skillsFailed || []).map(Number).includes(Number(c.no));
      if (failed) li.classList.add("ch-fail");
      const failMsg = failed ? (skillsFailedMsgs || {})[String(c.no)] || "技能执行失败" : "";
      // 章节状态徽标：已人工编辑 / 内置引擎生成（技能章不标，为默认口径）
      let badges = "";
      if (c.edited) badges += '<span class="ch-badge edited" title="该章已人工编辑，导出按编辑后内容">已编辑</span>';
      if (c.skill === false && c.no >= 5 && c.no <= 11) {
        badges += '<span class="ch-badge builtin" title="本章由内置引擎生成（未使用分章技能）">内置</span>';
      }
      li.innerHTML =
        '<div class="ch-line">' +
        '<span class="ch-name">' +
        '<button type="button" class="ch-edit-link" data-no="' + c.no +
        '" title="点击在线编辑本章（保存后导出即生效）">✎ 第' + c.no + "章 " + esc(c.title) + "</button>" +
        badges + "</span>" +
        '<span class="ch-ops">' +
        '<button type="button" class="regen-chapter" data-no="' + c.no +
        '" title="按内置引擎重新生成本章（分章技能单章调用为后续版本，暂不接入）">重新生成</button>' +
        '<a class="dl-chapter" href="/api/download/' + enc + '?kind=chapter&chapter=' +
        encodeURIComponent(c.file) + '">下载</a></span></div>' +
        (failed ? '<p class="fail-reason">⚠ ' + esc(failMsg) + "</p>" : "");
      li.querySelector(".regen-chapter").addEventListener("click", () => regenerateChapter(c.no));
      // P0-3：点击章名进入在线编辑
      li.querySelector(".ch-edit-link").addEventListener("click", () => openChapterEditor(c.no));
      ul.appendChild(li);
    });
  }

  async function renderResult(j) {
    $("#resultArea").classList.remove("hidden");
    setResultLinks(j);
    // 章节列表改从项目状态取（带 edited/skill 徽标；口径以服务端缓存为准）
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
    $("#resultArea").scrollIntoView({ behavior: "smooth", block: "nearest" });
  }

  // ============ 章节在线编辑（P0-3） ============
  let editorNo = 0;
  let editorTitle = "";
  let editorOriginal = "";   // 上次载入/保存的内容（脏检查与表格行数基线）
  let editorBaseMeta = "";   // 编辑器状态栏的基础文案（来源 · 是否已编辑）

  function bindEditor() {
    $("#btnEditorSave").addEventListener("click", saveChapter);
    $("#editorContent").addEventListener("input", updateEditorDirty);
    $("#btnEditorCancel").addEventListener("click", closeEditor);
    // 离开保护：编辑器有未保存修改时，刷新/关闭页面弹浏览器原生确认
    window.addEventListener("beforeunload", (e) => {
      if (!isEditorDirty()) return;
      e.preventDefault();
      e.returnValue = "";
    });
  }

  // 编辑器是否打开且有未保存修改
  function isEditorDirty() {
    return !!editorNo && !$("#chapterEditor").classList.contains("hidden")
      && $("#editorContent").value !== editorOriginal;
  }

  // 状态栏 + 保存按钮随「是否有未保存修改」联动
  function updateEditorDirty() {
    const dirty = isEditorDirty();
    const meta = $("#editorMeta");
    meta.classList.toggle("dirty", dirty);
    meta.textContent = dirty ? "● 有未保存的修改" : editorBaseMeta;
    $("#btnEditorSave").disabled = !dirty;
  }

  function closeEditor() {
    if (isEditorDirty() && !confirm("当前章节有未保存的修改，关闭后将丢失。确定关闭？")) return;
    $("#chapterEditor").classList.add("hidden");
  }

  async function openChapterEditor(no) {
    // 切换章节前若有未保存修改 → 确认（避免静默丢失）
    if (isEditorDirty() &&
        !confirm("第" + editorNo + "章有未保存的修改，切换到第" + no + "章后将丢失。确定切换？")) {
      return;
    }
    try {
      const r = await fetch("/api/chapter/" + encodeURIComponent(pid) + "?no=" + no);
      const j = await r.json();
      if (!r.ok) throw new Error(j.error || "读取章节失败");
      editorNo = no;
      editorTitle = j.title || "";
      editorOriginal = j.content;
      $("#editorTitle").textContent = "第" + no + "章 " + editorTitle;
      editorBaseMeta =
        (j.skill ? "🧩 技能生成" : "内置引擎") + (j.edited ? " · 已人工编辑" : " · 未编辑");
      $("#editorContent").value = j.content;
      updateEditorDirty();
      $("#chapterEditor").classList.remove("hidden");
      $("#chapterEditor").scrollIntoView({ behavior: "smooth", block: "nearest" });
    } catch (e) {
      alert("打开章节编辑失败：" + e.message);
    }
  }

  // markdown 表格行数（含表头行；| - : 空格组成的分隔行不计）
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
      updateEditorDirty();
      await refreshChapterListFromProject();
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

  // ============ 启动 ============
  document.addEventListener("DOMContentLoaded", () => {
    bindUploads();
    bindExtras();
    bindGen();
    bindEditor();
    init();
  });
})();