# -*- coding: utf-8 -*-
"""公路项目安全性评价报告编制小助手 - 后端服务（FastAPI）

启动：python main.py  （默认 http://127.0.0.1:8015）
"""
import json
import os
import re
import sys
import threading
import time
import traceback
import zipfile

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)

from fastapi import FastAPI, File, Form, Path, UploadFile
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
import uvicorn

from config import FRONTEND_DIR, HOST, PORT
import storage
import ai_edit
import checker
from engine import data_model, chapters, assessment_review
from engine.calcs import run_v85
from generator import md_gen, docx_gen

app = FastAPI(title="公路项目安全性评价报告编制小助手")

# 前端 HTML/JS/CSS 强制不缓存：避免字段新增/调整后浏览器仍读旧版（2026-08-19 栋哥反馈公路等级字段不显示）
_NO_CACHE = {"Cache-Control": "no-cache, no-store, must-revalidate", "Pragma": "no-cache", "Expires": "0"}


# pid 白名单（2026-09-09 收尾）：pid 直接参与路径拼接
# （storage.project_root = DATA_DIR/pid），显式限制为「数字/字母/下划线/短横线」，
# 杜绝 "../" 之类的路径穿越。此前仅依赖各接口 get_meta() 的未注册校验（隐式），
# 现加一层入口约束（显式防御）；storage.new_project() 生成的 pid 天然符合该格式。
_PID_PATTERN = r"^[A-Za-z0-9_-]{1,64}$"


class NoCacheStaticFiles(StaticFiles):
    """StaticFiles 子类：每次响应都带 no-cache 头，避免前端缓存阻碍迭代"""

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)

    async def get_response(self, path, scope):
        resp = await super().get_response(path, scope)
        for k, v in _NO_CACHE.items():
            resp.headers[k] = v
        return resp


# 静态前端
app.mount("/static", NoCacheStaticFiles(directory=FRONTEND_DIR), name="static")


@app.get("/")
def index():
    return FileResponse(os.path.join(FRONTEND_DIR, "index.html"), headers=_NO_CACHE)


@app.get("/api/health")
def health():
    return {"status": "ok", "service": "公路项目安全性评价报告编制小助手"}


# ---------------- 后端工具函数 ----------------

def _resolve_template_path(pid):
    """解析实际生成用的模板路径。

    逻辑（用户上传优先）：用户上传了模板则用上传模板；仅当「无上传模板」时，
    才回退到系统内置 DEFAULT_TEMPLATE（02通用模板 源文件）。
    系统内置默认模板由 config.DEFAULT_TEMPLATE 指向 02通用模板 下的最新通用模版，
    确保其本身始终为最新版即可（无需上传即可享受最新内置模板）。
    """
    meta = storage.get_meta(pid) or {}
    preset = meta.get("template_preset", "auto")
    if preset == "builtin":
        up_tpl = {}
    else:
        up_tpl = storage.list_uploads(pid, "template")
    if up_tpl:
        path = list(up_tpl.values())[0]["path"]
    else:
        from config import DEFAULT_TEMPLATE
        path = DEFAULT_TEMPLATE if os.path.exists(DEFAULT_TEMPLATE) else None
    print("[模板解析] 实际选用模板(上传优先): %s" % (path or "无"))
    return path


def _template_source(pid):
    meta = storage.get_meta(pid) or {}
    preset = meta.get("template_preset", "auto")
    uploaded = storage.list_uploads(pid, "template")
    if preset != "builtin" and uploaded:
        return {"mode": "uploaded", "name": os.path.basename(next(iter(uploaded.values()))["path"])}
    from config import DEFAULT_TEMPLATE
    if os.path.isfile(DEFAULT_TEMPLATE):
        return {"mode": "builtin", "name": os.path.basename(DEFAULT_TEMPLATE)}
    return {"mode": "none", "name": "未找到可用模板，汇总时将使用内置文档构建"}


@app.post("/api/template_preset")
def set_template_preset(pid: str = Form(..., pattern=_PID_PATTERN), preset: str = Form(...)):
    if preset not in ("auto", "builtin"):
        return JSONResponse({"error": "模板预设仅支持 auto 或 builtin"}, status_code=400)
    if not storage.get_meta(pid):
        return JSONResponse({"error": "项目会话不存在"}, status_code=404)
    storage.touch_project(pid, stage="setup", action="修改模板预设", event_type="template", summary="模板预设已切换为 " + preset, template_preset=preset)
    return {"status": "ok", "template_preset": preset, "template_source": _template_source(pid)}


@app.get("/api/project/{pid}/versions")
def project_versions(pid: str = Path(..., pattern=_PID_PATTERN)):
    if not storage.get_meta(pid):
        return JSONResponse({"error": "项目会话不存在"}, status_code=404)
    return {"versions": storage.list_versions(pid)}


@app.get("/api/version/{pid}/{version_id}")
def download_version(pid: str = Path(..., pattern=_PID_PATTERN),
                     version_id: str = Path(..., pattern=r"^v[0-9]{14}_[a-f0-9]{6}$"),
                     kind: str = "docx"):
    if kind not in ("docx", "full_md", "zip"):
        return JSONResponse({"error": "版本文件类型无效"}, status_code=400)
    meta = storage.get_meta(pid)
    if not meta:
        return JSONResponse({"error": "项目会话不存在"}, status_code=404)
    version = next((v for v in meta.get("output_versions", []) or [] if v.get("id") == version_id), None)
    path = (version or {}).get("files", {}).get(kind)
    if not path or not os.path.isfile(path):
        return JSONResponse({"error": "历史成果文件不存在"}, status_code=404)
    return FileResponse(path, filename=os.path.basename(path))


@app.get("/api/figure/{pid}/{filename}")
def download_figure(pid: str = Path(..., pattern=_PID_PATTERN), filename: str = Path(...)):
    if not re.fullmatch(r"[\w.\-]{1,180}\.png", filename, re.I):
        return JSONResponse({"error": "图片名称无效"}, status_code=400)
    path = os.path.join(storage.project_root(pid), "md", filename)
    if not os.path.isfile(path):
        return JSONResponse({"error": "附图不存在，请先生成分章"}, status_code=404)
    return FileResponse(path, media_type="image/png", filename=filename)


# ---------------- 项目会话 ----------------
@app.post("/api/project")
def create_project():
    pid = storage.new_project()
    return {"pid": pid}


@app.get("/api/project/{pid}")
def project_status(pid: str = Path(..., pattern=_PID_PATTERN)):
    meta = storage.get_meta(pid)
    if not meta:
        return JSONResponse({"error": "项目会话不存在"}, status_code=404)
    ready = meta.get("chapters_ready", {})
    upver = meta.get("upload_version", 0)
    stale = meta.get("chapters_version", -1) != upver
    return {
        "pid": pid,
        "status": meta.get("status"),
        "project_name": meta.get("project_name", ""),
        "current_stage": meta.get("current_stage", "setup"),
        "last_action": meta.get("last_action", ""),
        "updated_at": meta.get("updated_at", meta.get("created")),
        "last_review_at": meta.get("last_review_at"),
        "review_summary": meta.get("review_summary"),
        "events": (meta.get("events") or [])[-20:],
        "template_preset": meta.get("template_preset", "auto"),
        "template_source": _template_source(pid),
        "figures": storage.figure_review(ready),
        "output_versions": storage.list_versions(pid),
        "files": meta.get("files", {}),
        "parse": meta.get("parse"),
        "parse_failed": meta.get("parse_failed", False),
        "v85_ok": meta.get("v85_ok"),
        "v85_error": meta.get("v85_error"),
        "output": meta.get("output"),
        "chapters_ready": ready,
        "chapters_stale": stale,
        "upload_version": upver,
        "progress": meta.get("progress", ""),
        "progress_ratio": meta.get("progress_ratio", 0),
        "form": meta.get("form") or {},
        "skills_failed": meta.get("skills_failed", (meta.get("output") or {}).get("skills_failed", [])),
        "skills_failed_msgs": meta.get("skills_failed_msgs", {}),
    }


@app.get("/api/projects")
def list_projects():
    return {"projects": storage.list_projects()}


@app.post("/api/assessment_preflight")
def assessment_preflight(pid: str = Form(..., pattern=_PID_PATTERN), form_json: str = Form("{}")):
    if not storage.get_meta(pid):
        return JSONResponse({"error": "项目会话不存在"}, status_code=404)
    try:
        form = json.loads(form_json)
        if not isinstance(form, dict):
            raise ValueError()
    except ValueError:
        return JSONResponse({"error": "表单数据格式错误"}, status_code=400)
    files = {k: v["path"] for k, v in storage.list_uploads(pid, "data").items()}
    return assessment_review.preflight(data_model.extract_project_data(files), form)
@app.post("/api/check")
def api_check(pid: str = Form(..., pattern=_PID_PATTERN), kinds: str = Form("consistency,preflight,caption")):
    """项目体检：只读取 meta 与已保存章节，不调用解析、计算或生成。"""
    meta = storage.get_meta(pid)
    if not meta:
        return JSONResponse({"error": "项目会话不存在"}, status_code=404)
    if meta.get("status") == "generating" or pid in _GENERATING_PIDS:
        return JSONResponse({"error": "章节正在生成，请稍后再运行项目体检"}, status_code=409)
    requested = {item.strip() for item in (kinds or "").split(",") if item.strip()}
    if requested == {"all"}:
        requested = set(checker.KINDS)
    invalid = requested - checker.KINDS
    if invalid:
        return JSONResponse({"error": "检查类型无效：" + "、".join(sorted(invalid))}, status_code=400)
    if not requested:
        return JSONResponse({"error": "至少指定一种检查类型"}, status_code=400)
    result = checker.check_project(meta, requested)
    storage.record_review(pid, result)
    return result



# ---------------- 文件上传 ----------------
@app.post("/api/upload")
async def upload_files(pid: str = Form(..., pattern=_PID_PATTERN), category: str = Form(...),
                       files: list[UploadFile] = File(...)):
    meta = storage.get_meta(pid)
    if not meta:
        return JSONResponse({"error": "项目会话不存在"}, status_code=404)
    saved = []
    for f in files:
        if not f.filename:
            continue
        content = await f.read()
        path = storage.save_upload(pid, category, f.filename, content)
        saved.append({"filename": f.filename, "category": category, "path": path, "size": len(content)})
    # 数据文件上传后自动做一次参数解析（不阻塞，仅当存在数据文件时）
    parse_result = None
    parse_error = None
    if category == "data":
        try:
            parse_result = _run_parse(pid)
        except Exception:
            parse_error = traceback.format_exc(limit=3)
            storage.set_meta(pid, parse=None, parse_failed=True)
    if saved:
        storage.touch_project(pid, stage="setup", action="上传基础资料", event_type="upload",
                              summary="上传 %d 个文件" % len(saved),
                              upload_version=(storage.get_meta(pid) or {}).get("upload_version", 0),
                              files=[x["filename"] for x in saved])
    return {"saved": saved, "parse": parse_result, "parse_error": parse_error}


def _run_parse(pid):
    """解析上传的基础数据 → project_data 摘要"""
    uploads = storage.list_uploads(pid, "data")
    files = {k: v["path"] for k, v in uploads.items()}
    data = data_model.extract_project_data(files)
    # 摘要（去掉内部结构）
    summary = {k: v for k, v in data.items() if not k.startswith("_")}
    for key in ("bridges", "tunnels", "junctions"):
        if key in summary:
            summary[key] = len(summary[key])
    storage.set_meta(pid, parse=summary, parse_failed=False)
    return summary


# ---------------- 删除已上传文件（误传/不再需要） ----------------
@app.post("/api/delete_upload")
def delete_upload(pid: str = Form(..., pattern=_PID_PATTERN), filename: str = Form(...)):
    """删除单个已上传文件：storage.delete_upload 同步移除磁盘文件与 meta 记录，
    upload_version++ 使分章缓存失效（与上传同机制，生成按钮态由前端事件驱动刷新）。
    data 类文件删除后重新解析基础数据（与上传流程对称）。
    删除失败（文件被占用等）时 meta 未写回，原文件保持不变，返回明确错误。"""
    try:
        entry, err = storage.delete_upload(pid, filename)
    except OSError:
        return JSONResponse({"error": "文件无法删除（可能被其他程序打开占用），「%s」已保留" % filename},
                            status_code=500)
    if err:
        return JSONResponse({"error": err}, status_code=404)
    parse_result = None
    parse_error = None
    if entry.get("category") == "data":
        try:
            parse_result = _run_parse(pid)
        except Exception:
            parse_error = traceback.format_exc(limit=3)
            storage.set_meta(pid, parse=None, parse_failed=True)
            traceback.print_exc()
    storage.touch_project(pid, stage="setup", action="删除上传文件", event_type="delete_upload",
                          summary="删除上传文件：" + filename,
                          upload_version=(storage.get_meta(pid) or {}).get("upload_version", 0),
                          filename=filename)
    return {"deleted": filename, "category": entry.get("category"),
            "parse": parse_result, "parse_error": parse_error}


def _prepare_context(pid, form):
    """两阶段共用的前置步骤：解析表单、提取基础数据、V85 计算。

    返回 (files, data, v85_result, root, md_dir, out_dir, skill_dir)
    """
    root = storage.project_root(pid)
    md_dir = os.path.join(root, "md")
    out_dir = os.path.join(root, "output")
    skill_dir = os.path.join(root, "skills_work")
    os.makedirs(md_dir, exist_ok=True)
    os.makedirs(out_dir, exist_ok=True)
    uploads = storage.list_uploads(pid, "data")
    files = {k: v["path"] for k, v in uploads.items()}
    data = data_model.extract_project_data(files)
    # 表单字段合并（表单优先）
    for k, v in form.items():
        if v not in (None, "") and str(v).strip():
            data[k] = str(v).strip()
    # 运行速度 V85 计算
    v85_result = {"ok": False, "error": None}
    plan_sheets = data.get("plan_sheets") or []
    grade_sheets = data.get("grade_sheets") or []
    if plan_sheets and grade_sheets:
        ds = float(data.get("design_speed") or 40)
        end_stake = _parse_end_stake(data.get("end_stake"))
        if end_stake is None:
            end_stake = _route_length_m(data.get("route_length"))
        if end_stake:
            v85_result = run_v85(plan_sheets, grade_sheets, ds, end_stake)
        else:
            v85_result["error"] = "无法确定路线终点桩号/全长（请在表单中填写路线全长或终点桩号）"
    else:
        v85_result["error"] = "未上传直线曲线转角表或纵坡竖曲线表（xlsx）"
    data["_v85"] = v85_result
    assessment_review.save_v85_trace(root, v85_result, files, form, data)
    return files, data, v85_result, root, md_dir, out_dir, skill_dir

def _v85_review(result):
    return {"ok": result.get("ok"), "error": result.get("error")}



# ---------------- 生成并发保护 ----------------
# 按 pid 的互斥锁：同一项目的生成任务串行执行，避免并行写 md/ 与 output/ 导致产物损坏。
# 服务为单进程 uvicorn（无 --workers），进程内锁即足够；锁对象常驻内存，不做清理
# （pid 数量有限，且每个 Lock 仅几十字节）。
_GEN_LOCKS = {}
_GEN_LOCKS_GUARD = threading.Lock()


def _gen_lock(pid):
    """取（必要时创建）该 pid 的生成互斥锁。"""
    with _GEN_LOCKS_GUARD:
        lk = _GEN_LOCKS.get(pid)
        if lk is None:
            lk = threading.Lock()
            _GEN_LOCKS[pid] = lk
        return lk


# ---------------- 一键生成 ----------------
@app.post("/api/generate")
def generate(pid: str = Form(..., pattern=_PID_PATTERN), form_json: str = Form("{}")):
    meta = storage.get_meta(pid)
    if not meta:
        return JSONResponse({"error": "项目会话不存在"}, status_code=404)
    try:
        form = json.loads(form_json)
    except json.JSONDecodeError:
        return JSONResponse({"error": "表单数据格式错误"}, status_code=400)
    # 空表单不覆盖已存表单（2026-09-02 修）：脚本/curl 只传 pid 调用时 form_json 取默认
    # "{}"，若不拦，下面 set_meta(..., form={}) 会把用户在网页端填的表单**静默清空**，
    # 输出文件名与封面字段随即回退到解析出的 project_name
    # （本项目即 G000PTXZZZZ公路改扩建工程，用户填的是「贵州某国道改扩建项目」）。
    if not form:
        form = meta.get("form") or {}

    root = storage.project_root(pid)
    md_dir = os.path.join(root, "md")
    out_dir = os.path.join(root, "output")
    os.makedirs(md_dir, exist_ok=True)
    os.makedirs(out_dir, exist_ok=True)
    storage.set_meta(pid, status="generating")

    def progress(msg, ratio=0.5):
        storage.set_meta(pid, progress=msg, progress_ratio=ratio)

    # 并发保护（2026-09-09 收尾）：同一 pid 的两个生成请求会同时写 md/ 与 output/，
    # 相互覆盖导致产物损坏且**无任何报错**（实测基准项目 1,657,671 B → 1,650,918 B）。
    # 网页端双击"一键生成"必然触发，故按 pid 互斥：后来的请求直接返回 409。
    lock = _gen_lock(pid)
    if not lock.acquire(blocking=False):
        return JSONResponse({"error": "该项目正在生成中，请等待当前任务完成后再试"},
                            status_code=409)
    try:
        upload_version = (storage.get_meta(pid) or {}).get("upload_version", 0)
        # 1+2. 解析表单、提取基础数据、V85 计算（两阶段共用）
        progress("解析基础资料…", 0.15)
        files, data, v85_result, root, md_dir, out_dir, skill_dir = _prepare_context(pid, form)
        progress("运行速度 V85 计算…", 0.35)

        # 3. 逐章生成 md（第5~10章优先调用分章技能脚本）
        progress("逐章生成 md（调用分章技能）…", 0.6)
        ch_results = chapters.generate_all(
            data.get("project_name", ""), data, form, v85_result, md_dir,
            progress, files=files, skill_work_dir=skill_dir)
        skill_used = [c["no"] for c in ch_results if c.get("skill")]
        # 2026-08-20 修复：第11章（结论技能）失败也上报前端——
        # 此前仅报 5~10 章，第11章技能失败被静默回退内置生成器（gen_ch11 硬编码
        # ？占位汇总表），导致"安全性评价问题和建议汇总"表无数据且无任何提示。
        skill_failed = [c["no"] for c in ch_results
                        if c["no"] in (5, 6, 7, 8, 9, 10, 11) and not c.get("skill") and not c.get("review_replaced")]
        # 失败原因明细（栋哥 2026-08-20：前端展示具体错误，便于排查"为什么失败"）
        skill_failed_msgs = {
            c["no"]: c.get("error") or "技能执行失败"
            for c in ch_results
            if c["no"] in (5, 6, 7, 8, 9, 10, 11) and not c.get("skill") and not c.get("review_replaced")
        }
        # 第1~3章一致性校验结果（generate_all 已自动执行，未配置 golden 时为 None）
        consistency = next((c.get("consistency") for c in ch_results
                            if c.get("consistency")), None)

        # 4. 汇总全文 md
        progress("汇总全文…", 0.85)
        project_name = form.get("project_name") or data.get("project_name") or "公路项目"
        full_md = os.path.join(out_dir, "%s_安全性评价报告_全文.md" % project_name)
        md_gen.build_full_md(project_name, ch_results, full_md,
                             report_date=form.get("report_date", ""),
                             stage=form.get("eval_stage", ""))

        # 5. 生成 docx：模板基底优先（用户上传模板 > 默认模板），失败回退从零构建
        progress("生成 Word 文档（模板基底）…", 0.95)
        docx_path = os.path.join(out_dir, "%s_安全性评价报告.docx" % project_name)
        md_files = [os.path.join(md_dir, c["file"]) for c in ch_results]
        tpl = _resolve_template_path(pid)
        used_template = False
        if tpl and all(os.path.exists(f) for f in md_files):
            # 填空法优先（template_fill_docx：保留模板骨架，仅填充红色标记位置，
            # 格式 100% 对齐模板）；异常回退重建法 template_to_docx，再失败回退从零构建。
            try:
                docx_gen.template_fill_docx(
                    md_files, docx_path, tpl,
                    project_name=form.get("project_name") or data.get("project_name") or "",
                    consultant=form.get("consultant") or "",
                    report_date=form.get("report_date") or "",
                    design_stage=form.get("design_stage") or "",
                    project_no=form.get("project_no") or "",
                    design_speed=form.get("design_speed") or data.get("design_speed") or "40",
                    road_class=form.get("road_class") or "")
                used_template = True
                print("模板填空法合成成功")
            except Exception as e:
                print("模板填空法失败，回退重建法: %s" % e)
                try:
                    docx_gen.template_to_docx(
                        md_files, docx_path, tpl,
                        project_name=form.get("project_name") or data.get("project_name") or "",
                        consultant=form.get("consultant") or "",
                        report_date=form.get("report_date") or "",
                        design_stage=form.get("design_stage") or "",
                        project_no=form.get("project_no") or "")
                    used_template = True
                except Exception as e2:
                    print("重建法也失败，回退从零构建: %s" % e2)
        if not used_template:
            with open(full_md, encoding="utf-8") as f:
                full_text = f.read()
            docx_gen.markdown_to_docx(full_text, docx_path, project_title=project_name)

        # 缓存分章状态（供两阶段"完整报告"按钮复用，避免重复计算）
        storage.set_chapters_ready(pid, ch_results, upload_version, v85=_v85_review(v85_result))
        storage.set_meta(pid, status="done", project_name=project_name, form=form,
                         v85_ok=v85_result.get("ok"), v85_error=v85_result.get("error"),
                         skills_failed=skill_failed, skills_failed_msgs=skill_failed_msgs,
                         output={"docx": docx_path, "full_md": full_md,
                                 "chapters": [c["file"] for c in ch_results],
                                 "skills_used": skill_used,
                                 "skills_failed": skill_failed,
                                 "consistency": consistency,
                                 "template_mode": "template" if used_template else "from_scratch"})
        output_version = storage.snapshot_output(pid, storage.get_meta(pid).get("output"), project_name)
        return {
            "status": "done",
            "docx": docx_path,
            "full_md": full_md,
            "chapters": [{"no": c["no"], "title": c["title"], "file": c["file"]} for c in ch_results],
            "v85_ok": v85_result.get("ok"),
            "v85_error": v85_result.get("error"),
            "skills_used": skill_used,
            "skills_failed": skill_failed,
            "skills_failed_msgs": skill_failed_msgs,
            "consistency": consistency,
            "template_mode": "template" if used_template else "from_scratch",
            "output_version": output_version,
        }
    except Exception:
        traceback.print_exc()
        storage.set_meta(pid, status="error")
        return JSONResponse({"error": "生成失败：%s" % traceback.format_exc(limit=3)}, status_code=500)
    finally:
        lock.release()
# （重复提交返回 409 busy）。
_GENERATING_PIDS = set()
_GENERATING_PIDS_GUARD = threading.Lock()


@app.post("/api/generate_chapters")
def generate_chapters(pid: str = Form(..., pattern=_PID_PATTERN), form_json: str = Form("{}"),
                            force: bool = Form(False)):
    """阶段1：仅生成 12 章分章 md + MDSS 校验，不合并、不生成 DOCX。

    P0-1 任务化：请求立即返回 {"status":"started"}，实际生成在后台线程执行，
    进度通过 GET /api/project/{pid} 的 progress/progress_ratio 轮询获取。
    缓存命中（12 章均已生成且基础资料未变、未强制）→ 仍同步返回 already_ready，不重算。
    同一 pid 已有后台任务 → 409 busy。
    """
    meta = storage.get_meta(pid)
    if not meta:
        return JSONResponse({"error": "项目会话不存在"}, status_code=404)
    try:
        form = json.loads(form_json)
    except json.JSONDecodeError:
        return JSONResponse({"error": "表单数据格式错误"}, status_code=400)
    # 空表单不覆盖已存表单（2026-09-02 修，同 /api/generate）：curl 只传 pid 时
    # form_json 默认 "{}"，会把用户填的表单静默清空、文件名回退到解析 project_name。
    if not form:
        form = meta.get("form") or {}
    if not storage.list_uploads(pid, "data"):
        return JSONResponse({"error": "未上传基础资料，无法生成分章"}, status_code=400)

    # 缓存命中检查（同步快速返回，不启动后台任务）
    ready, stale, upver = storage.get_chapters_ready(pid)
    if not force and not stale and ready and all(v.get("ok") for v in ready.values()):
        return {"status": "already_ready",
                "chapters": [{"no": int(k), "title": ready[k].get("title", ""),
                              "file": os.path.basename(ready[k]["path"])}
                             for k in sorted(ready, key=int)]}

    # 防重复提交：登记与检查原子完成，避免并发请求双双通过
    with _GENERATING_PIDS_GUARD:
        if pid in _GENERATING_PIDS:
            return JSONResponse({"status": "busy",
                                 "error": "该项目正在生成分章，请等待当前任务完成"},
                                status_code=409)
        _GENERATING_PIDS.add(pid)

    # 后台线程执行生成主体；请求立即返回（旧同步语义不再阻塞等待完成）
    threading.Thread(target=_generate_chapters_task, args=(pid, form),
                     name="gen-chapters-%s" % pid, daemon=True).start()
    return {"status": "started", "progress": "任务已提交", "progress_ratio": 0}


def _generate_chapters_task(pid, form):
    """分章生成后台线程主体（P0-1 任务化，逻辑与原同步实现一致）。

    - 沿用按 pid 的互斥锁，避免与一键生成/完整报告并发写 md/ 导致产物损坏
    - 成败均把终态落盘（chapters_ready / error），前端靠轮询感知
    - 结束时从 _GENERATING_PIDS 撤销登记并释放锁
    """
    lock = _gen_lock(pid)
    try:
        if not lock.acquire(blocking=False):
            # 与一键生成/完整报告撞车：置 error 终态，避免前端轮询永不停止
            storage.set_meta(pid, status="error",
                             progress="已有其他生成任务在进行，本次分章生成未启动")
            return

        def progress(msg, ratio=0.5):
            storage.set_meta(pid, progress=msg, progress_ratio=ratio)

        try:
            storage.set_meta(pid, status="generating")
            upload_version = (storage.get_meta(pid) or {}).get("upload_version", 0)
            progress("解析基础资料…", 0.15)
            files, data, v85_result, root, md_dir, out_dir, skill_dir = _prepare_context(pid, form)
            progress("逐章生成 md（调用分章技能）…", 0.6)
            ch_results = chapters.generate_all(
                data.get("project_name", ""), data, form, v85_result, md_dir,
                progress, files=files, skill_work_dir=skill_dir)
            storage.set_chapters_ready(pid, ch_results, upload_version, v85=_v85_review(v85_result))
            # 顶层技能上报（P0-2）：供 /api/project/{pid} 轮询时给失败章红色高亮
            # 并展示原因；口径同 /api/generate（仅 5~11 章）
            skill_failed = [c["no"] for c in ch_results
                            if c["no"] in (5, 6, 7, 8, 9, 10, 11) and not c.get("skill") and not c.get("review_replaced")]
            skill_failed_msgs = {
                c["no"]: c.get("error") or "技能执行失败"
                for c in ch_results
                if c["no"] in (5, 6, 7, 8, 9, 10, 11) and not c.get("skill") and not c.get("review_replaced")
            }
            project_name = form.get("project_name") or data.get("project_name") or "公路项目"
            storage.set_meta(pid, status="chapters_ready", project_name=project_name, form=form,
                             v85_ok=v85_result.get("ok"), v85_error=v85_result.get("error"),
                             progress="分章生成完成", progress_ratio=1.0,
                             skills_failed=skill_failed, skills_failed_msgs=skill_failed_msgs)
        except Exception:
            traceback.print_exc()
            storage.set_meta(pid, status="error", progress="分章生成失败")
    finally:
        lock.release()
        with _GENERATING_PIDS_GUARD:
            _GENERATING_PIDS.discard(pid)


def _recover_interrupted_generations():
    """启动恢复（P0-1）：服务被强杀/崩溃重启后，后台线程已不存在，但会话 meta
    可能永远停留在 status=generating，前端轮询将永久等待（强杀后卡死）。
    启动时扫描全部会话，把 generating 改为 error，progress 标注「上次生成中断」。"""
    data_dir = storage.DATA_DIR
    if not os.path.isdir(data_dir):
        return
    for name in os.listdir(data_dir):
        meta = storage.get_meta(name)
        if meta and meta.get("status") == "generating":
            storage.set_meta(name, status="error",
                             progress="上次生成中断（服务重启），请重新生成",
                             progress_ratio=0)
            print("[启动恢复] 会话 %s 上次生成中断，已标记为 error" % name)


# ---------------- 单章重生成（P0-2 2026-11-30） ----------------
@app.post("/api/generate_chapter")
def generate_chapter(pid: str = Form(..., pattern=_PID_PATTERN), no: int = Form(...),
                     form_json: str = Form("{}")):
    """单章重生成（P1：技能优先，失败回退内置）：复用 _prepare_context 取上下文
    （表单优先合并逻辑与整本生成完全一致），调用 skills_runner.run_one 或 GEN_MAP[no]
    重新生成该章 md 并写回 md/ 目录，仅更新 chapters_ready 中该章条目
    （其余章缓存与 chapters_version 均不动）。
    """
    meta = storage.get_meta(pid)
    if not meta:
        return JSONResponse({"error": "项目会话不存在"}, status_code=404)
    if no < 1 or no > 12:
        return JSONResponse({"error": "章号超出范围（仅支持 1~12 章）"}, status_code=400)
    try:
        form = json.loads(form_json)
    except json.JSONDecodeError:
        return JSONResponse({"error": "表单数据格式错误"}, status_code=400)
    if not form:
        form = meta.get("form") or {}
    ready, stale, upver = storage.get_chapters_ready(pid)
    if not ready.get(str(no), {}).get("ok"):
        return JSONResponse({"error": "第%d章尚未生成分章，请先点击「分章 Markdown」" % no},
                            status_code=400)

    # 并发保护：同 /api/generate，避免与整本/分章生成并行写 md/
    lock = _gen_lock(pid)
    if not lock.acquire(blocking=False):
        return JSONResponse({"error": "该项目正在生成中，请等待当前任务完成后再试"},
                            status_code=409)
    try:
        # 上下文与整本生成完全一致（表单优先合并 + V85）
        files, data, v85_result, root, md_dir, out_dir, skill_dir = _prepare_context(pid, form)
        # P1：单章调用分章技能（口径同 generate_all），失败自动回退内置生成器
        sr = None
        if no in (1, 2, 3, 5, 6, 7, 8, 9, 10, 11):
            try:
                from engine import skills_runner
                builtin_mds = None
                if no in (1, 2, 3):
                    builtin_mds = {n: chapters.GEN_MAP[n](data, form) for n in (1, 2, 3)}
                chapter_mds = None
                if no == 11:
                    chapter_mds = {}
                    for n in (5, 6, 7, 8, 9, 10):
                        c = next((x for x in chapters.CHAPTERS if x["no"] == n), None)
                        if c:
                            p = os.path.join(md_dir, c["file"])
                            if os.path.isfile(p):
                                with open(p, encoding="utf-8") as f:
                                    chapter_mds[n] = f.read()
                sr = skills_runner.run_one(no, data, form, v85_result, files, skill_dir,
                                           builtin_mds=builtin_mds, chapter_mds=chapter_mds)
            except Exception as e:
                sr = {"ok": False, "md": "", "error": "技能调度异常: %s" % e}
        used_skill = bool(sr and sr.get("ok") and sr.get("md"))
        ch = next(c for c in chapters.CHAPTERS if c["no"] == no)
        gen = chapters.GEN_MAP[no]
        from engine import reliability
        placeholder, replaced = reliability.apply_to_chapter(no, "", data, form, v85_result)
        # 分支写法与 generate_all 一致：12 章多 out_md_dir，4/6/11 章带 v85_result
        if replaced:
            md = placeholder
        elif used_skill:
            md = sr["md"]
        elif no == 12:
            md = gen(data, form, v85_result, md_dir)
        elif no in (4, 6, 11):
            md = gen(data, form, v85_result)
        else:
            md = gen(data, form)
        if not replaced:
            md, _ = reliability.apply_to_chapter(no, md, data, form, v85_result)
        if replaced:
            used_skill = False
        path = os.path.join(md_dir, ch["file"])
        with open(path, "w", encoding="utf-8") as f:
            f.write(chapters.number_headings(no, md))
        # 第1~3章共享合并校验；单章重新生成后，原校验不能继续代表当前正文。
        storage.invalidate_consistency(ready, no)
        ready[str(no)] = {
            "ok": True, "path": path, "size": os.path.getsize(path),
            "title": ch["title"], "skill": used_skill,
            "gen_at": time.strftime("%Y-%m-%d %H:%M:%S"),
            "review_missing": storage.review_missing(md),
            "review_consistency": {"status": "outdated"},
        }
        if no >= 3:
            ready[str(no)]["review_reliability"] = reliability.assess(data, form, v85_result)["chapters"][no]
        if no in (4, 12):
            ready[str(no)]["review_v85"] = _v85_review(v85_result)
        updates = {"chapters_ready": ready}
        # 仅 5~11 章同步技能失败状态，和章节缓存一并更新（成功则清除旧失败记录）
        if no in (5, 6, 7, 8, 9, 10, 11):
            failed = set(meta.get("skills_failed")
                         or (meta.get("output") or {}).get("skills_failed") or [])
            msgs = dict(meta.get("skills_failed_msgs") or {})
            if used_skill or replaced:
                failed.discard(no)
                msgs.pop(str(no), None)
            else:
                failed.add(no)
                msgs[str(no)] = (sr or {}).get("error") or "内置引擎重新生成（分章技能执行失败）"
            updates.update(skills_failed=sorted(failed), skills_failed_msgs=msgs)
        storage.set_meta(pid, **updates)
        storage.touch_project(pid, stage="review", action="重生成第%d章" % no, event_type="regenerate_chapter",
                              summary="第%d章已重新生成" % no, chapter_no=no)
        return {"status": "ok", "no": no, "file": ch["file"],
                "title": ch["title"], "skill": used_skill, "v85_ok": v85_result.get("ok")}
    except Exception:
        traceback.print_exc()
        return JSONResponse({"error": "第%d章重新生成失败：%s" % (no, traceback.format_exc(limit=3))},
                            status_code=500)
    finally:
        lock.release()


# ---------------- 章节在线编辑（P0-3 2026-11-30） ----------------
@app.get("/api/chapter/{pid}")
def read_chapter(pid: str = Path(..., pattern=_PID_PATTERN), no: int = 0):
    """读取单章 md 内容供在线编辑（章节文件是唯一真相源，直接读盘）。"""
    meta = storage.get_meta(pid)
    if not meta:
        return JSONResponse({"error": "项目会话不存在"}, status_code=404)
    if no < 1 or no > 12:
        return JSONResponse({"error": "章号超出范围（仅支持 1~12 章）"}, status_code=400)
    ready, stale, _ = storage.get_chapters_ready(pid)
    entry = ready.get(str(no))
    if not entry or not entry.get("ok"):
        return JSONResponse({"error": "第%d章尚未生成分章，无法编辑" % no}, status_code=400)
    path = entry["path"]
    if not os.path.exists(path):
        return JSONResponse({"error": "章节文件不存在"}, status_code=404)
    with open(path, encoding="utf-8") as f:
        content = f.read()
    return {"no": no, "title": entry.get("title", ""), "content": content,
            "edited": bool(entry.get("edited")), "skill": bool(entry.get("skill"))}


@app.post("/api/save_chapter")
def save_chapter(pid: str = Form(..., pattern=_PID_PATTERN), no: int = Form(...),
                 content: str = Form(...), expected_hash: str = Form("")):
    """保存单章编辑内容：写回 md 文件（utf-8），chapters_ready[no].edited=True。

    导出联动：assemble_docx 本就直接读 md 文件，写回即生效，无需额外处理。
    边界红线：不得修改 upload_version（编辑不触发 stale，缓存机制保持），
    故仅更新 chapters_ready 该章条目，chapters_version 同样不动。
    """
    meta = storage.get_meta(pid)
    if not meta:
        return JSONResponse({"error": "项目会话不存在"}, status_code=404)
    if no < 1 or no > 12:
        return JSONResponse({"error": "章号超出范围（仅支持 1~12 章）"}, status_code=400)
    ready, stale, _ = storage.get_chapters_ready(pid)
    entry = ready.get(str(no))
    if not entry or not entry.get("ok"):
        return JSONResponse({"error": "第%d章尚未生成分章，无法保存" % no}, status_code=400)
    path = entry["path"]
    if not os.path.exists(path):
        return JSONResponse({"error": "章节文件不存在"}, status_code=404)
    with open(path, encoding="utf-8") as f:
        current_content = f.read().replace("\r\n", "\n").replace("\r", "\n")
    if expected_hash:
        import hashlib
        current_hash = hashlib.sha256(current_content.encode("utf-8")).hexdigest()
        if current_hash != expected_hash:
            return JSONResponse({"error": "章节内容已被其他操作修改，请重新读取正文后再应用 AI 结果", "conflict": True}, status_code=409)
    content = content.replace("\r\n", "\n").replace("\r", "\n")
    with open(path, "w", encoding="utf-8") as f:
        f.write(content)
    entry["edited"] = True
    entry["review_missing"] = storage.review_missing(content)
    storage.invalidate_consistency(ready, no)
    storage.set_meta(pid, chapters_ready=ready)
    storage.touch_project(pid, stage="review", action="保存第%d章" % no, event_type="edit_chapter",
                          summary="第%d章已保存人工编辑" % no, chapter_no=no)
    return {"status": "ok", "no": no, "file": os.path.basename(path)}


# ---------------- 「选择正文」AI 重写/扩写/缩写（2026-12-03） ----------------
@app.post("/api/ai_text")
def api_ai_text(mode: str = Form(...), text: str = Form(...)):
    """对选中正文做 AI 处理（rewrite/expand/condense），只返回结果文本不落盘。

    写回由前端预览确认后走既有 save_chapter，与本接口解耦。
    模型配置见 backend/ai_edit.py（.env：AI_BASE_URL/AI_API_KEY/AI_MODEL）。
    """
    ok, msg = ai_edit.ai_text(mode, text)
    if not ok:
        return JSONResponse({"error": msg}, status_code=400)
    return {"status": "ok", "text": msg}


# ---------------- 两阶段生成：完整报告（阶段2：合并 + DOCX） ----------------
@app.post("/api/assemble_docx")
def assemble_docx(pid: str = Form(..., pattern=_PID_PATTERN)):
    """阶段2：读取已生成的分章 md → 合并全文 MD → DOCX（模板基底）→ ZIP。

    边界：分章未全部生成 → 400；基础资料已更新（版本失效）→ 409。
    不重新计算 V85 / 不重跑技能，仅文件 I/O + 模板合成（避免重复计算）。
    """
    meta = storage.get_meta(pid)
    if not meta:
        return JSONResponse({"error": "项目会话不存在"}, status_code=404)

    ready, stale, _ = storage.get_chapters_ready(pid)
    if stale and ready:
        return JSONResponse({"error": "基础资料已更新，请先重新生成分章"}, status_code=409)
    missing = [no for no in range(1, 13) if not ready.get(str(no), {}).get("ok")]
    if missing:
        return JSONResponse(
            {"error": "分章尚未生成：%s（请先点击“分章 Markdown”按钮）"
             % "、".join("第%d章" % n for n in missing)}, status_code=400)

    root = storage.project_root(pid)
    out_dir = os.path.join(root, "output")
    os.makedirs(out_dir, exist_ok=True)
    form = meta.get("form") or {}
    project_name = meta.get("project_name") or form.get("project_name") or "公路项目"
    md_files = [ready[str(no)]["path"] for no in range(1, 13)]

    # 并发保护：同 /api/generate，避免并行写 output/ 导致 docx/zip 损坏
    lock = _gen_lock(pid)
    if not lock.acquire(blocking=False):
        return JSONResponse({"error": "该项目正在生成中，请等待当前任务完成后再试"},
                            status_code=409)
    try:
        # 1. 从分章 md 重建章节列表（严格按第1~12章顺序）
        ch_results = []
        for no in range(1, 13):
            r = ready[str(no)]
            with open(r["path"], encoding="utf-8") as f:
                ch_results.append({"no": no, "title": r.get("title", ""),
                                   "md": f.read(), "file": os.path.basename(r["path"])})
        # 2. 汇总全文 md
        full_md = os.path.join(out_dir, "%s_安全性评价报告_全文.md" % project_name)
        md_gen.build_full_md(project_name, ch_results, full_md,
                             report_date=form.get("report_date", ""),
                             stage=form.get("eval_stage", ""))
        # 3. DOCX：模板基底优先（用户上传模板 > 默认模板），失败回退从零构建
        docx_path = os.path.join(out_dir, "%s_安全性评价报告.docx" % project_name)
        tpl = _resolve_template_path(pid)
        used_template = False
        if tpl and all(os.path.exists(f) for f in md_files):
            try:
                docx_gen.template_fill_docx(
                    md_files, docx_path, tpl,
                    project_name=project_name,
                    consultant=form.get("consultant") or "",
                    report_date=form.get("report_date") or "",
                    design_stage=form.get("design_stage") or "",
                    project_no=form.get("project_no") or "",
                    design_speed=form.get("design_speed") or "40",
                    road_class=form.get("road_class") or "")
                used_template = True
                print("assemble_docx: 模板填空法合成成功")
            except Exception as e:
                print("模板填空法失败，回退重建法: %s" % e)
                try:
                    docx_gen.template_to_docx(
                        md_files, docx_path, tpl,
                        project_name=project_name,
                        consultant=form.get("consultant") or "",
                        report_date=form.get("report_date") or "",
                        design_stage=form.get("design_stage") or "",
                        project_no=form.get("project_no") or "")
                    used_template = True
                except Exception as e2:
                    print("重建法也失败，回退从零构建: %s" % e2)
        if not used_template:
            with open(full_md, encoding="utf-8") as f:
                md_text = f.read()
            docx_gen.markdown_to_docx(md_text, docx_path, project_title=project_name)
        # 4. 分章 ZIP
        zip_path = os.path.join(out_dir, "%s_分章压缩包.zip" % project_name)
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
            for p in md_files:
                zf.write(p, os.path.basename(p))
        storage.set_meta(pid, status="done",
                         output={"docx": docx_path, "full_md": full_md, "zip": zip_path,
                                 "chapters": [os.path.basename(p) for p in md_files],
                                 "template_mode": "template" if used_template else "from_scratch"},
                         progress="完整报告已生成", progress_ratio=1.0)
        output_version = storage.snapshot_output(pid, storage.get_meta(pid).get("output"), project_name)
        storage.touch_project(pid, stage="export", action="汇总 Word 报告", event_type="assemble",
                              summary="已汇总 Word、全文 Markdown 和分章 ZIP",
                              upload_version=(storage.get_meta(pid) or {}).get("upload_version", 0),
                              chapters_version=(storage.get_meta(pid) or {}).get("chapters_version", -1),
                              version_id=(output_version or {}).get("id") if output_version else None)
        ch_list = [{"no": no, "title": ready[str(no)].get("title", ""),
                    "file": os.path.basename(ready[str(no)]["path"])} for no in range(1, 13)]
        skills_used = [no for no in range(1, 13) if ready[str(no)].get("skill")]
        skills_failed = [no for no in (5, 6, 7, 8, 9, 10) if not ready[str(no)].get("skill")]
        return {"status": "done", "docx": docx_path, "full_md": full_md, "zip": zip_path,
                "chapters": ch_list,
                "v85_ok": meta.get("v85_ok"), "v85_error": meta.get("v85_error"),
                "skills_used": skills_used, "skills_failed": skills_failed,
                "template_mode": "template" if used_template else "from_scratch",
                "output_version": output_version}
    except Exception:
        traceback.print_exc()
        storage.set_meta(pid, status="error", progress="完整报告生成失败")
        return JSONResponse({"error": "完整报告生成失败：%s" % traceback.format_exc(limit=3)},
                            status_code=500)
    finally:
        lock.release()


def _parse_end_stake(s):
    """'K27+227.319' → 27227.319；纯数字 → 直接返回"""
    if not s:
        return None
    s = str(s).strip()
    if s.lower().startswith("k"):
        s = s[1:]
        if "+" in s:
            a, b = s.split("+")
            try:
                return int(a) * 1000 + float(b)
            except ValueError:
                return None
    try:
        return float(s)
    except ValueError:
        return None


def _route_length_m(s):
    """'27.270' km → 27270 m"""
    if not s:
        return None
    try:
        return float(s) * 1000
    except (TypeError, ValueError):
        return None


# ---------------- 下载 ----------------
@app.get("/api/download/{pid}")
def download(pid: str = Path(..., pattern=_PID_PATTERN), kind: str = "docx", chapter: str = ""):
    if kind == "v85_trace":
        path = os.path.join(storage.project_root(pid), "v85_trace.json")
        if not storage.get_meta(pid) or not os.path.isfile(path):
            return JSONResponse({"error": "请先生成章节"}, status_code=404)
        return FileResponse(path, filename="v85_trace.json", media_type="application/json")
    meta = storage.get_meta(pid)
    if not meta:
        return JSONResponse({"error": "项目会话不存在"}, status_code=404)
    out = meta.get("output", {})
    if kind == "docx":
        if meta.get("status") != "done":
            return JSONResponse({"error": "完整报告尚未生成"}, status_code=404)
        path = out.get("docx")
    elif kind == "full_md":
        if meta.get("status") != "done":
            return JSONResponse({"error": "完整报告尚未生成"}, status_code=404)
        path = out.get("full_md")
    elif kind == "chapter":
        md_dir = os.path.join(storage.project_root(pid), "md")
        path = os.path.join(md_dir, os.path.basename(chapter))
        if not os.path.exists(path):
            return JSONResponse({"error": "章节文件不存在"}, status_code=404)
    else:
        return JSONResponse({"error": "未知下载类型"}, status_code=400)
    if not path or not os.path.exists(path):
        return JSONResponse({"error": "文件不存在"}, status_code=404)
    return FileResponse(path, filename=os.path.basename(path))


if __name__ == "__main__":
    # 启动恢复（P0-1）：把上次强杀/崩溃遗留的 generating 会话标记为 error
    _recover_interrupted_generations()
    print("=" * 60)
    print("  公路项目安全性评价报告编制小助手")
    print("  服务地址: http://%s:%d" % (HOST, PORT))
    print("  按 Ctrl+C 停止服务")
    print("=" * 60)
    uvicorn.run(app, host=HOST, port=PORT, log_level="info")
