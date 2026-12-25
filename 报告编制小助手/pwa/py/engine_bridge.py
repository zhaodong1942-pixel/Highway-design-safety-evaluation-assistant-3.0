# -*- coding: utf-8 -*-
"""PWA 引擎桥接层（Pyodide / 浏览器 WASM）

把桌面版 FastAPI 的业务逻辑放进浏览器内，对外由 Worker RPC 调用。
这里保留离线适配：伪 subprocess、虚拟 FS 路径、中文字体；
其余（模板、版本、体检、章节读写）直接复用 `pwa/py/backend` 的代码。

对应桌面端接口（细节见 js/api-offline.js）：
  /api/project                     -> create_project / project_status
  /api/project/{pid}/versions      -> project_versions
  /api/template_preset             -> set_template_preset
  /api/projects                    -> list_projects
  /api/upload, /api/delete_upload  -> save_upload / delete_upload
  /api/generate_chapters           -> generate_chapters
  /api/generate_chapter            -> generate_chapter
  /api/chapter/{pid}               -> read_chapter
  /api/save_chapter                -> save_chapter
  /api/ai_text                     -> ai_text
  /api/check                       -> check_project
  /api/assemble_docx               -> assemble_docx
  /api/version/... /api/figure/... /api/download/... -> download_*
"""
import io
import json
import os
import subprocess
import sys
import time
import zipfile

# ============================================================
# 1. 伪 subprocess（WASM 无子进程）
# ============================================================
_SEQ = [0]


class _FakeCompleted:
    def __init__(self, returncode, stdout, stderr):
        self.returncode = returncode
        self.stdout = stdout
        self.stderr = stderr


def _fake_run(cmd, capture_output=True, text=True, encoding="utf-8",
              errors="replace", timeout=None, cwd=None, **kw):
    """进程内加载脚本并调用 main()，模拟 subprocess.run。"""
    script = str(cmd[1]) if len(cmd) > 1 else None
    args = [str(a) for a in (cmd[2:] if len(cmd) > 2 else [])]
    if not script or not os.path.exists(script):
        return _FakeCompleted(2, "", "脚本不存在: %s" % script)
    import importlib.util
    old_argv, old_cwd = sys.argv, os.getcwd()
    old_stdout, old_stderr = sys.stdout, sys.stderr
    sys.argv = [script] + args
    if cwd:
        os.chdir(cwd)
    buf_out, buf_err = io.StringIO(), io.StringIO()
    sys.stdout, sys.stderr = buf_out, buf_err
    rc = 0
    try:
        spec = importlib.util.spec_from_file_location("_skill_%d" % _SEQ[0], script)
        _SEQ[0] += 1
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        if hasattr(mod, "main"):
            mod.main()
    except SystemExit as e:
        rc = int(getattr(e, "code", 0) or 0)
    except Exception:
        import traceback as _tb
        buf_err.write(_tb.format_exc())
        rc = 1
    finally:
        sys.stdout, sys.stderr = old_stdout, old_stderr
        sys.argv = old_argv
        os.chdir(old_cwd)
    return _FakeCompleted(rc, buf_out.getvalue(), buf_err.getvalue())


subprocess.run = _fake_run
sys.modules["subprocess"].run = _fake_run

# ============================================================
# 2. 路径重定向
# ============================================================
_CODE_ROOT = "/pyodide_code" if os.path.isdir("/pyodide_code") else os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, _CODE_ROOT)
sys.path.insert(0, os.path.join(_CODE_ROOT, "backend"))
os.chdir(_CODE_ROOT)

import config as _config  # noqa: E402

_config.BASE_DIR = _CODE_ROOT
_config.DATA_DIR = os.path.join(_CODE_ROOT, "data")
os.makedirs(_config.DATA_DIR, exist_ok=True)
_TPL_NAME = "公路施工图设计安全性评价--通用模版.docx"
_tpl_path = os.path.join(_CODE_ROOT, "templates", _TPL_NAME)
if os.path.exists(_tpl_path):
    _config.DEFAULT_TEMPLATE = _tpl_path
_config.GOLDEN_CH1_3 = ""
_config.GOLDEN_CHAPTERS = {}

from backend import config as _bconfig  # noqa: E402
_bconfig.BASE_DIR = _config.BASE_DIR
_bconfig.DATA_DIR = _config.DATA_DIR
_bconfig.DEFAULT_TEMPLATE = _config.DEFAULT_TEMPLATE
_bconfig.GOLDEN_CH1_3 = ""
_bconfig.GOLDEN_CHAPTERS = {}

from backend import storage, checker, ai_edit  # noqa: E402
from backend.engine import chapters, data_model, calcs  # noqa: E402
from backend.generator import docx_gen, md_gen  # noqa: E402

_TPL_FALLBACK = _tpl_path if os.path.exists(_tpl_path) else None


# ============================================================
# 3. 中文字体（第12章运行速度分布图）
# ============================================================
def _patch_chart_font():
    font = os.path.join(_CODE_ROOT, "fonts", "SimHei.ttf")
    if not os.path.exists(font):
        return False
    try:
        import matplotlib
        matplotlib.use("Agg")
        from matplotlib import font_manager
        import matplotlib.pyplot as plt
        font_manager.fontManager.addfont(font)
        plt.rcParams["font.sans-serif"] = [font_manager.FontProperties(fname=font).get_name()]
        plt.rcParams["axes.unicode_minus"] = False
        return True
    except Exception:
        return False


_HAS_CHART_FONT = _patch_chart_font()


# ============================================================
# 4. 内部辅助（对齐桌面版 main.py）
# ============================================================
def _progress_fn(progress_cb):
    def progress(msg, ratio=0.5):
        if progress_cb:
            try:
                progress_cb(msg, ratio)
            except Exception:
                pass
    return progress


def _parse_end_stake(s):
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
    if not s:
        return None
    try:
        return float(str(s).strip().rstrip("kmk")) * 1000
    except (TypeError, ValueError):
        return None


def _prepare_context(pid, form):
    root = storage.project_root(pid)
    md_dir = os.path.join(root, "md")
    out_dir = os.path.join(root, "output")
    skill_dir = os.path.join(root, "skills_work")
    os.makedirs(md_dir, exist_ok=True)
    os.makedirs(out_dir, exist_ok=True)
    os.makedirs(skill_dir, exist_ok=True)
    uploads = storage.list_uploads(pid, "data")
    files = {k: v["path"] for k, v in uploads.items()}
    data = data_model.extract_project_data(files)
    for k, v in form.items():
        if v not in (None, "") and str(v).strip():
            data[k] = str(v).strip()
    v85_result = {"ok": False, "error": None}
    plan_sheets = data.get("plan_sheets") or []
    grade_sheets = data.get("grade_sheets") or []
    if plan_sheets and grade_sheets:
        ds = float(data.get("design_speed") or 40)
        end_stake = _parse_end_stake(data.get("end_stake"))
        if end_stake is None:
            end_stake = _route_length_m(data.get("route_length"))
        if end_stake:
            v85_result = calcs.run_v85(plan_sheets, grade_sheets, ds, end_stake)
        else:
            v85_result["error"] = "无法确定路线终点桩号/全长（请在表单中填写路线全长或终点桩号）"
    else:
        v85_result["error"] = "未上传直线曲线转角表或纵坡竖曲线表（xlsx）"
    data["_v85"] = v85_result
    from engine import assessment_review
    assessment_review.save_v85_trace(root, v85_result, files, form, data)
    return files, data, v85_result, root, md_dir, out_dir, skill_dir


def assessment_preflight(pid, form_json="{}"):
    if not storage.get_meta(pid):
        return {"error": "项目会话不存在"}
    try:
        form = json.loads(form_json)
        if not isinstance(form, dict):
            raise ValueError()
    except ValueError:
        return {"error": "表单数据格式错误"}
    from engine import assessment_review
    files = {k: v["path"] for k, v in storage.list_uploads(pid, "data").items()}
    return assessment_review.preflight(data_model.extract_project_data(files), form)


def _v85_review(result):
    return {"ok": result.get("ok"), "error": result.get("error")}


def _resolve_template_path(pid):
    meta = storage.get_meta(pid) or {}
    preset = meta.get("template_preset", "auto")
    if preset != "builtin":
        up = storage.list_uploads(pid, "template")
        if up:
            return list(up.values())[0]["path"]
    return _TPL_FALLBACK


def _template_source(pid):
    meta = storage.get_meta(pid) or {}
    preset = meta.get("template_preset", "auto")
    uploaded = storage.list_uploads(pid, "template")
    if preset != "builtin" and uploaded:
        return {"mode": "uploaded", "name": os.path.basename(next(iter(uploaded.values()))["path"])}
    if _TPL_FALLBACK and os.path.isfile(_TPL_FALLBACK):
        return {"mode": "builtin", "name": os.path.basename(_TPL_FALLBACK)}
    return {"mode": "none", "name": "未找到可用模板，汇总时将使用内置文档构建"}


def _build_docx(pid, form, data, md_files, out_dir, project_name, progress=None):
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
                design_speed=form.get("design_speed") or data.get("design_speed") or "40",
                road_class=form.get("road_class") or "")
            used_template = True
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
        if progress:
            progress("生成 Word（从零构建）…", 0.95)
        full_md = os.path.join(out_dir, "%s_安全性评价报告_全文.md" % project_name)
        md_text = ""
        if os.path.exists(full_md):
            with open(full_md, encoding="utf-8") as f:
                md_text = f.read()
        docx_gen.markdown_to_docx(md_text, docx_path, project_title=project_name)
    return docx_path, used_template


# ============================================================
# 5. 会话与上传（对齐桌面版）
# ============================================================
def ping():
    return {"pong": True, "ts": time.time(), "chart_font": _HAS_CHART_FONT}


def create_project():
    return storage.new_project()


def project_status(pid):
    meta = storage.get_meta(pid)
    if not meta:
        return {"error": "项目会话不存在"}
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


def list_projects():
    return storage.list_projects()


def project_versions(pid):
    if not storage.get_meta(pid):
        return {"error": "项目会话不存在"}
    return {"versions": storage.list_versions(pid)}


def set_template_preset(pid, preset):
    if preset not in ("auto", "builtin"):
        return {"error": "模板预设仅支持 auto 或 builtin"}
    if not storage.get_meta(pid):
        return {"error": "项目会话不存在"}
    storage.touch_project(pid, stage="setup", action="修改模板预设", event_type="template",
                          summary="模板预设已切换为 " + preset, template_preset=preset)
    return {"status": "ok", "template_preset": preset, "template_source": _template_source(pid)}


def save_upload(pid, category, filename, data):
    if not storage.get_meta(pid):
        return {"error": "项目会话不存在"}
    content = bytes(data)
    path = storage.save_upload(pid, category, filename, content)
    saved = [{"filename": filename, "category": category, "path": path, "size": len(content)}]
    parse_result, parse_error = None, None
    if category == "data":
        try:
            parse_result = extract_data(pid)
        except Exception:
            import traceback as _tb
            parse_error = _tb.format_exc(limit=3)
            storage.set_meta(pid, parse=None, parse_failed=True)
    storage.touch_project(pid, stage="setup", action="上传基础资料", event_type="upload",
                          summary="上传 %d 个文件" % len(saved),
                          upload_version=(storage.get_meta(pid) or {}).get("upload_version", 0),
                          files=[x["filename"] for x in saved])
    return {"saved": saved, "parse": parse_result, "parse_error": parse_error}


def delete_upload(pid, filename):
    entry, err = storage.delete_upload(pid, filename)
    if err:
        return {"error": err}
    parse_result, parse_error = None, None
    if entry.get("category") == "data":
        try:
            parse_result = extract_data(pid)
        except Exception:
            import traceback as _tb
            parse_error = _tb.format_exc(limit=3)
            storage.set_meta(pid, parse=None, parse_failed=True)
    storage.touch_project(pid, stage="setup", action="删除上传文件", event_type="delete_upload",
                          summary="删除上传文件：" + filename,
                          upload_version=(storage.get_meta(pid) or {}).get("upload_version", 0),
                          filename=filename)
    return {"deleted": filename, "category": entry.get("category"),
            "parse": parse_result, "parse_error": parse_error}


def extract_data(pid):
    uploads = storage.list_uploads(pid, "data")
    files = {k: v["path"] for k, v in uploads.items()}
    data = data_model.extract_project_data(files)
    summary = {k: v for k, v in data.items() if not k.startswith("_")}
    for key in ("bridges", "tunnels", "junctions"):
        if key in summary:
            summary[key] = len(summary[key])
    storage.set_meta(pid, parse=summary, parse_failed=False)
    return summary


# ============================================================
# 6. 阶段1：分章 Markdown + 章节读写
# ============================================================
def generate_chapters(pid, form_json="{}", force=False, progress_cb=None):
    meta = storage.get_meta(pid)
    if not meta:
        return {"error": "项目会话不存在"}
    try:
        form = json.loads(form_json) if isinstance(form_json, str) else dict(form_json)
    except Exception:
        return {"error": "表单数据格式错误"}
    if not form:
        form = meta.get("form") or {}
    if not storage.list_uploads(pid, "data"):
        return {"error": "未上传基础资料，无法生成分章"}
    progress = _progress_fn(progress_cb)
    ready, stale, upver = storage.get_chapters_ready(pid)
    if not force and not stale and ready and all(v.get("ok") for v in ready.values()):
        return {"status": "already_ready",
                "chapters": [{"no": int(k), "title": ready[k].get("title", ""),
                              "file": os.path.basename(ready[k].get("path") or "")}
                             for k in sorted(ready, key=int)]}
    try:
        storage.set_meta(pid, status="generating")
        progress("解析基础资料…", 0.15)
        files, data, v85_result, root, md_dir, out_dir, skill_dir = _prepare_context(pid, form)
        progress("逐章生成 md（调用分章技能）…", 0.6)
        ch_results = chapters.generate_all(
            data.get("project_name", ""), data, form, v85_result, md_dir,
            progress, files=files, skill_work_dir=skill_dir)
        ready = storage.set_chapters_ready(pid, ch_results, upver, v85=_v85_review(v85_result))
        skill_failed = [c["no"] for c in ch_results if c["no"] in (5, 6, 7, 8, 9, 10, 11) and not c.get("skill") and not c.get("review_replaced")]
        skill_failed_msgs = {c["no"]: c.get("error") or "技能执行失败"
                             for c in ch_results
                               if c["no"] in (5, 6, 7, 8, 9, 10, 11) and not c.get("skill") and not c.get("review_replaced")}
        project_name = form.get("project_name") or data.get("project_name") or "公路项目"
        storage.set_meta(pid, status="chapters_ready", project_name=project_name, form=form,
                         v85_ok=v85_result.get("ok"), v85_error=v85_result.get("error"),
                         progress="分章生成完成", progress_ratio=1.0,
                         skills_failed=skill_failed, skills_failed_msgs=skill_failed_msgs)
        storage.touch_project(pid, stage="review", action="生成12章", event_type="generate_chapters",
                              summary="已完成 12 章分章生成", upload_version=upver)
        return {"status": "chapters_ready",
                "chapters": [{"no": int(k), "title": ready[k].get("title", ""),
                              "file": os.path.basename(ready[k].get("path") or "")}
                             for k in sorted(ready, key=int)],
                "v85_ok": v85_result.get("ok"), "v85_error": v85_result.get("error")}
    except Exception:
        import traceback as _tb
        storage.set_meta(pid, status="error", progress="分章生成失败")
        return {"error": "分章生成失败：%s" % _tb.format_exc(limit=4)}


def generate_chapter(pid, no, form_json="{}"):
    meta = storage.get_meta(pid)
    if not meta:
        return {"error": "项目会话不存在"}
    try:
        no = int(no)
    except Exception:
        return {"error": "章号超出范围（仅支持 1~12 章）"}
    if no < 1 or no > 12:
        return {"error": "章号超出范围（仅支持 1~12 章）"}
    try:
        form = json.loads(form_json) if isinstance(form_json, str) else dict(form_json)
    except Exception:
        return {"error": "表单数据格式错误"}
    if not form:
        form = meta.get("form") or {}
    ready, stale, upver = storage.get_chapters_ready(pid)
    if not ready.get(str(no), {}).get("ok"):
        return {"error": "第%d章尚未生成分章，请先点击「分章 Markdown」" % no}
    try:
        files, data, v85_result, root, md_dir, out_dir, skill_dir = _prepare_context(pid, form)
        # P1：单章调用分章技能（口径同 generate_chapters），失败自动回退内置生成器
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
        storage.invalidate_consistency(ready, no)
        ready[str(no)] = {"ok": True, "path": path, "size": os.path.getsize(path),
                          "title": ch["title"], "skill": used_skill,
                          "gen_at": time.strftime("%Y-%m-%d %H:%M:%S"),
                          "review_missing": storage.review_missing(md),
                          "review_consistency": {"status": "outdated"}}
        if no >= 3:
            ready[str(no)]["review_reliability"] = reliability.assess(data, form, v85_result)["chapters"][no]
        if no in (4, 12):
            ready[str(no)]["review_v85"] = _v85_review(v85_result)
        updates = {"chapters_ready": ready}
        if no in (5, 6, 7, 8, 9, 10, 11):
            failed = set(meta.get("skills_failed") or [])
            msgs = dict(meta.get("skills_failed_msgs") or {})
            if used_skill or replaced:
                failed.discard(no)
                msgs.pop(str(no), None)
            else:
                failed.add(no)
                msgs[str(no)] = (sr or {}).get("error") or "内置引擎重新生成（分章技能执行失败）"
            updates.update(skills_failed=sorted(failed), skills_failed_msgs=msgs)
        storage.set_meta(pid, **updates)
        storage.touch_project(pid, stage="review", action="重生成第%d章" % no,
                              event_type="regenerate_chapter", summary="第%d章已重新生成" % no, chapter_no=no)
        return {"status": "ok", "no": no, "file": ch["file"], "title": ch["title"],
                "skill": used_skill, "v85_ok": v85_result.get("ok")}
    except Exception:
        import traceback as _tb
        return {"error": "第%d章重新生成失败：%s" % (no, _tb.format_exc(limit=3))}


def read_chapter(pid, no=0):
    meta = storage.get_meta(pid)
    if not meta:
        return {"error": "项目会话不存在"}
    try:
        no = int(no)
    except Exception:
        return {"error": "章号超出范围（仅支持 1~12 章）"}
    if no < 1 or no > 12:
        return {"error": "章号超出范围（仅支持 1~12 章）"}
    ready, _stale, _ = storage.get_chapters_ready(pid)
    entry = ready.get(str(no))
    if not entry or not entry.get("ok"):
        return {"error": "第%d章尚未生成分章，无法编辑" % no}
    path = entry.get("path")
    if not os.path.exists(path):
        return {"error": "章节文件不存在"}
    with open(path, encoding="utf-8") as f:
        content = f.read()
    return {"no": no, "title": entry.get("title", ""), "content": content,
            "edited": bool(entry.get("edited")), "skill": bool(entry.get("skill"))}


def save_chapter(pid, no, content, expected_hash=""):
    meta = storage.get_meta(pid)
    if not meta:
        return {"error": "项目会话不存在"}
    try:
        no = int(no)
    except Exception:
        return {"error": "章号超出范围（仅支持 1~12 章）"}
    if no < 1 or no > 12:
        return {"error": "章号超出范围（仅支持 1~12 章）"}
    ready, _stale, _ = storage.get_chapters_ready(pid)
    entry = ready.get(str(no))
    if not entry or not entry.get("ok"):
        return {"error": "第%d章尚未生成分章，无法保存" % no}
    path = entry.get("path")
    if not os.path.exists(path):
        return {"error": "章节文件不存在"}
    with open(path, encoding="utf-8") as f:
        current = f.read().replace("\r\n", "\n").replace("\r", "\n")
    if expected_hash:
        import hashlib
        if hashlib.sha256(current.encode("utf-8")).hexdigest() != expected_hash:
            return {"error": "章节内容已被其他操作修改，请重新读取正文后再应用 AI 结果", "conflict": True}
    content = str(content).replace("\r\n", "\n").replace("\r", "\n")
    with open(path, "w", encoding="utf-8") as f:
        f.write(content)
    entry["edited"] = True
    entry["review_missing"] = storage.review_missing(content)
    storage.invalidate_consistency(ready, no)
    storage.set_meta(pid, chapters_ready=ready)
    storage.touch_project(pid, stage="review", action="保存第%d章" % no,
                          event_type="edit_chapter", summary="第%d章已保存人工编辑" % no, chapter_no=no)
    return {"status": "ok", "no": no, "file": os.path.basename(path)}


def ai_text(mode, text):
    # 离线版默认没有密钥，.env 也不会注入；若部署方显式配置了系统环境变量则可工作。
    ok, msg = ai_edit.ai_text(mode, str(text))
    if not ok:
        return {"error": msg}
    return {"status": "ok", "text": msg}


def check_project(pid, kinds="consistency,preflight,caption"):
    meta = storage.get_meta(pid)
    if not meta:
        return {"error": "项目会话不存在"}
    if meta.get("status") == "generating":
        return {"error": "章节正在生成，请稍后再运行项目体检"}
    requested = {item.strip() for item in (kinds or "").split(",") if item.strip()}
    if requested == {"all"}:
        requested = set(checker.KINDS)
    invalid = requested - checker.KINDS
    if invalid:
        return {"error": "检查类型无效：" + "、".join(sorted(invalid))}
    if not requested:
        return {"error": "至少指定一种检查类型"}
    result = checker.check_project(meta, requested)
    storage.record_review(pid, result)
    return result


# ============================================================
# 7. 阶段2：合并全文 + DOCX + ZIP + 版本快照
# ============================================================
def assemble_docx(pid, progress_cb=None):
    meta = storage.get_meta(pid)
    if not meta:
        return {"error": "项目会话不存在"}
    ready, stale, _ = storage.get_chapters_ready(pid)
    if stale and ready:
        return {"error": "基础资料已更新，请先重新生成分章"}
    missing = [no for no in range(1, 13) if not ready.get(str(no), {}).get("ok")]
    if missing:
        return {"error": "分章尚未生成：%s（请先点击“分章 Markdown”按钮）"
                         % "、".join("第%d章" % n for n in missing)}
    progress = _progress_fn(progress_cb)
    try:
        root = storage.project_root(pid)
        out_dir = os.path.join(root, "output")
        os.makedirs(out_dir, exist_ok=True)
        form = meta.get("form") or {}
        project_name = meta.get("project_name") or form.get("project_name") or "公路项目"
        md_files = [ready[str(no)]["path"] for no in range(1, 13)]
        progress("汇总全文…", 0.4)
        ch_results = []
        for no in range(1, 13):
            r = ready[str(no)]
            with open(r["path"], encoding="utf-8") as f:
                ch_results.append({"no": no, "title": r.get("title", ""),
                                   "md": f.read(), "file": os.path.basename(r["path"])})
        full_md = os.path.join(out_dir, "%s_安全性评价报告_全文.md" % project_name)
        md_gen.build_full_md(project_name, ch_results, full_md,
                             report_date=form.get("report_date", ""),
                             stage=form.get("eval_stage", ""))
        progress("生成 Word 文档（模板基底）…", 0.7)
        docx_path, used_template = _build_docx(
            pid, form, meta.get("parse") or {}, md_files, out_dir, project_name, progress)
        progress("打包分章压缩包…", 0.9)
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
        return {"status": "done",
                "docx": os.path.basename(docx_path), "full_md": os.path.basename(full_md),
                "zip": os.path.basename(zip_path),
                "chapters": ch_list,
                "v85_ok": meta.get("v85_ok"), "v85_error": meta.get("v85_error"),
                "skills_used": skills_used, "skills_failed": skills_failed,
                "template_mode": "template" if used_template else "from_scratch",
                "output_version": output_version}
    except Exception:
        import traceback as _tb
        storage.set_meta(pid, status="error", progress="完整报告生成失败")
        return {"error": "完整报告生成失败：%s" % _tb.format_exc(limit=4)}


def generate(pid, form_json="{}", progress_cb=None):
    r = generate_chapters(pid, form_json, force=True, progress_cb=progress_cb)
    if r.get("error"):
        return r
    return assemble_docx(pid, progress_cb=progress_cb)


# ============================================================
# 8. 下载与资产
# ============================================================
def _output_path(pid, kind="docx", chapter=""):
    meta = storage.get_meta(pid)
    if not meta:
        return None, "项目会话不存在"
    out = meta.get("output") or {}
    if kind == "v85_trace":
        path = os.path.join(storage.project_root(pid), "v85_trace.json")
    elif kind == "docx":
        path = out.get("docx")
        if meta.get("status") != "done":
            return None, "完整报告尚未生成"
    elif kind == "full_md":
        path = out.get("full_md")
        if meta.get("status") != "done":
            return None, "完整报告尚未生成"
    elif kind == "zip":
        path = out.get("zip")
        if meta.get("status") != "done":
            return None, "完整报告尚未生成"
    elif kind == "chapter":
        path = os.path.join(storage.project_root(pid), "md", os.path.basename(chapter))
    else:
        return None, "未知下载类型"
    if not path or not os.path.exists(path):
        return None, "文件不存在"
    return path, None


def output_name(pid, kind="docx", chapter=""):
    path, err = _output_path(pid, kind, chapter)
    if err:
        return {"error": err}
    return {"name": os.path.basename(path), "size": os.path.getsize(path)}


def read_file(pid, kind="docx", chapter=""):
    path, err = _output_path(pid, kind, chapter)
    if err:
        return {"error": err}
    with open(path, "rb") as f:
        return f.read()


def read_version_file(pid, version_id, kind="docx"):
    if kind not in ("docx", "full_md", "zip"):
        return {"error": "版本文件类型无效"}
    meta = storage.get_meta(pid)
    if not meta:
        return {"error": "项目会话不存在"}
    version = next((v for v in meta.get("output_versions", []) or [] if v.get("id") == version_id), None)
    path = (version or {}).get("files", {}).get(kind)
    if not path or not os.path.isfile(path):
        return {"error": "历史成果文件不存在"}
    with open(path, "rb") as f:
        return {"name": os.path.basename(path), "bytes": f.read()}


def read_figure(pid, filename):
    import re
    if not re.fullmatch(r"[\w.\-]{1,180}\.png", str(filename), re.I):
        return {"error": "图片名称无效"}
    path = os.path.join(storage.project_root(pid), "md", os.path.basename(filename))
    if not os.path.isfile(path):
        return {"error": "附图不存在，请先生成分章"}
    with open(path, "rb") as f:
        return {"name": filename, "bytes": f.read()}


def list_outputs(pid):
    root = storage.project_root(pid)
    result = {"md": [], "output": []}
    for sub in ("md", "output"):
        d = os.path.join(root, sub)
        if os.path.isdir(d):
            result[sub] = sorted(os.listdir(d))
    return result


if __name__ == "__main__":
    print(ping())
