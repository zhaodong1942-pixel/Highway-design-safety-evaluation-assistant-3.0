# -*- coding: utf-8 -*-
"""PWA 引擎桥接层（Pyodide / 浏览器 WASM）

让 `backend/` 源码**零改动**运行在浏览器内：把桌面版 FastAPI 的路由逻辑
搬到本文件，由 Web Worker 通过 RPC 调用。

三项适配（其余全部复用 backend 原代码）：
  1. 伪 subprocess —— skills_runner / consistency_check 用 `subprocess.run` 拉起
     分章技能脚本；WASM 无子进程，这里替换为「动态加载 + 注入 sys.argv + 调 main()
     + 捕获 stdout」，模拟 CompletedProcess（.returncode/.stdout/.stderr），上层零改动。
  2. 路径重定向 —— Pyodide 虚拟 FS 目录约定：
        /pyodide_code/backend     ← backend/ 原样复制
        /pyodide_code/data        ← 会话数据（对应桌面版 data/）
        /pyodide_code/templates   ← 内置通用模板（可选，缺失自动回退从零构建）
        /pyodide_code/fonts       ← 中文字体（第12章运行速度分布图）
     桌面版 config.DEFAULT_TEMPLATE / GOLDEN_* 指向仓库外目录，此处统一改指虚拟 FS。
  3. 中文字体 —— chapters._plot_v85_dist 硬编码 Windows 字体路径（WASM 下不存在），
     改为预先注册内置 SimHei 并设置 rcParams；绘图函数内的失败尝试不会覆盖它。

与桌面版 main.py 的对应关系：
    create_project/project_status/save_upload/extract_data → /api/project、/api/upload
    generate_chapters                                      → /api/generate_chapters
    assemble_docx                                          → /api/assemble_docx
    generate                                               → /api/generate（一键，脚本用）
    read_file/output_name                                  → /api/download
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
    """模拟 subprocess.run：进程内加载技能脚本并调用其 main()。"""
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

import config as _config  # noqa: E402  （backend/config.py，经 sys.path 直达）

_config.BASE_DIR = _CODE_ROOT
_config.DATA_DIR = os.path.join(_CODE_ROOT, "data")
os.makedirs(_config.DATA_DIR, exist_ok=True)
# 仓库外的默认模板 / golden 样例在离线端不存在：模板改指内置副本，golden 置空则自动跳过校验
_TPL_NAME = "公路施工图设计安全性评价--通用模版.docx"
_tpl_path = os.path.join(_CODE_ROOT, "templates", _TPL_NAME)
if os.path.exists(_tpl_path):
    _config.DEFAULT_TEMPLATE = _tpl_path
_config.GOLDEN_CH1_3 = ""
_config.GOLDEN_CHAPTERS = {}

from backend import config as _bconfig  # noqa: E402  （同一源文件，兜底同步）
_bconfig.BASE_DIR = _config.BASE_DIR
_bconfig.DATA_DIR = _config.DATA_DIR
_bconfig.DEFAULT_TEMPLATE = _config.DEFAULT_TEMPLATE
_bconfig.GOLDEN_CH1_3 = ""
_bconfig.GOLDEN_CHAPTERS = {}

from backend import storage  # noqa: E402
from backend.engine import chapters, data_model, calcs  # noqa: E402
from backend.generator import docx_gen, md_gen  # noqa: E402

_TPL_FALLBACK = _tpl_path if os.path.exists(_tpl_path) else None


# ============================================================
# 3. 中文字体（第12章运行速度分布图）
# ============================================================
def _patch_chart_font():
    """预注册内置 SimHei：chapters 内的 Windows 字体路径查找失败后，
    不会覆盖这里设置的 rcParams，图表中文正常显示。"""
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
    """'K27+227.319' → 27227.319"""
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
        return float(str(s).strip().rstrip("kmk")) * 1000
    except (TypeError, ValueError):
        return None


def _resolve_template(pid):
    """上传模板优先；未上传用内置通用模板；均无则 None（回退从零构建）。"""
    up = storage.list_uploads(pid, "template")
    if up:
        return list(up.values())[0]["path"]
    return _TPL_FALLBACK


def _prepare_context(pid, form):
    """解析基础资料 + V85 计算（对齐桌面版 main.py:_prepare_context）"""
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
    # 表单字段合并（表单优先）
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
    return files, data, v85_result, root, md_dir, out_dir, skill_dir


def _build_docx(pid, form, data, md_files, out_dir, project_name, progress=None):
    """模板基底优先（填空法 → 重建法），失败回退从零构建。返回 (docx_path, used_template)"""
    docx_path = os.path.join(out_dir, "%s_安全性评价报告.docx" % project_name)
    tpl = _resolve_template(pid)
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
# 5. 会话与上传
# ============================================================
def ping():
    return {"pong": True, "ts": time.time(), "chart_font": _HAS_CHART_FONT}


def create_project():
    return storage.new_project()


def project_status(pid):
    meta = storage.get_meta(pid)
    if not meta:
        return {"error": "项目会话不存在"}
    ready, stale, upver = storage.get_chapters_ready(pid)
    return {
        "pid": pid,
        "status": meta.get("status"),
        "project_name": meta.get("project_name", ""),
        "files": storage.list_uploads(pid),
        "parse": meta.get("parse"),
        "output": meta.get("output"),
        "chapters_ready": ready,
        "chapters_stale": stale,
        "upload_version": upver,
        "progress": meta.get("progress", ""),
        "progress_ratio": meta.get("progress_ratio", 0),
    }


def save_upload(pid, category, filename, data):
    """保存上传文件；category 为 data 时自动解析一次（对齐桌面版 /api/upload）"""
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
    return {"saved": saved, "parse": parse_result, "parse_error": parse_error}


def extract_data(pid):
    uploads = storage.list_uploads(pid, "data")
    files = {k: v["path"] for k, v in uploads.items()}
    data = data_model.extract_project_data(files)
    summary = {k: v for k, v in data.items() if not k.startswith("_")}
    for key in ("bridges", "tunnels", "junctions"):
        if key in summary:
            summary[key] = len(summary[key])
    storage.set_meta(pid, parse=summary)
    return summary


# ============================================================
# 6. 阶段1：分章 Markdown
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
    try:
        ready, stale, _ = storage.get_chapters_ready(pid)
        if not force and not stale and ready and all(v.get("ok") for v in ready.values()):
            return {"status": "already_ready",
                    "chapters": [{"no": int(k), "title": ready[k].get("title", ""),
                                  "file": os.path.basename(ready[k].get("path") or "")}
                                 for k in sorted(ready, key=int)]}

        storage.set_meta(pid, status="generating")
        progress("解析基础资料…", 0.15)
        files, data, v85_result, root, md_dir, out_dir, skill_dir = _prepare_context(pid, form)
        progress("逐章生成 md（调用分章技能）…", 0.6)
        ch_results = chapters.generate_all(
            data.get("project_name", ""), data, form, v85_result, md_dir,
            progress, files=files, skill_work_dir=skill_dir)
        ready = storage.set_chapters_ready(pid, ch_results)
        project_name = form.get("project_name") or data.get("project_name") or "公路项目"
        storage.set_meta(pid, status="chapters_ready", project_name=project_name, form=form,
                         v85_ok=v85_result.get("ok"), v85_error=v85_result.get("error"),
                         progress="分章生成完成", progress_ratio=1.0)
        return {"status": "chapters_ready",
                "chapters": [{"no": int(k), "title": ready[k].get("title", ""),
                              "file": os.path.basename(ready[k].get("path") or "")}
                             for k in sorted(ready, key=int)],
                "v85_ok": v85_result.get("ok"),
                "v85_error": v85_result.get("error")}
    except Exception:
        import traceback as _tb
        storage.set_meta(pid, status="error", progress="分章生成失败")
        return {"error": "分章生成失败：%s" % _tb.format_exc(limit=4)}


# ============================================================
# 7. 阶段2：合并全文 + DOCX + ZIP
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
        ch_list = [{"no": no, "title": ready[str(no)].get("title", ""),
                    "file": os.path.basename(ready[str(no)]["path"])} for no in range(1, 13)]
        skills_used = [no for no in range(1, 13) if ready[str(no)].get("skill")]
        skills_failed = [no for no in (5, 6, 7, 8, 9, 10) if not ready[str(no)].get("skill")]
        return {"status": "done",
                "docx": os.path.basename(docx_path),
                "full_md": os.path.basename(full_md),
                "zip": os.path.basename(zip_path),
                "chapters": ch_list,
                "v85_ok": meta.get("v85_ok"), "v85_error": meta.get("v85_error"),
                "skills_used": skills_used, "skills_failed": skills_failed,
                "template_mode": "template" if used_template else "from_scratch"}
    except Exception:
        import traceback as _tb
        storage.set_meta(pid, status="error", progress="完整报告生成失败")
        return {"error": "完整报告生成失败：%s" % _tb.format_exc(limit=4)}


# ============================================================
# 8. 一键生成（分章 + 合并，供脚本/CLI 复用）
# ============================================================
def generate(pid, form_json="{}", progress_cb=None):
    r = generate_chapters(pid, form_json, force=True, progress_cb=progress_cb)
    if r.get("error"):
        return r
    return assemble_docx(pid, progress_cb=progress_cb)


# ============================================================
# 9. 下载
# ============================================================
def output_name(pid, kind="docx", chapter=""):
    meta = storage.get_meta(pid)
    if not meta:
        return {"error": "项目会话不存在"}
    out = meta.get("output") or {}
    if kind == "docx":
        path = out.get("docx")
    elif kind == "full_md":
        path = out.get("full_md")
    elif kind == "chapter":
        path = os.path.join(storage.project_root(pid), "md", os.path.basename(chapter))
    else:
        return {"error": "未知下载类型"}
    if not path or not os.path.exists(path):
        return {"error": "文件不存在"}
    return {"name": os.path.basename(path), "size": os.path.getsize(path)}


def read_file(pid, kind="docx", chapter=""):
    meta = storage.get_meta(pid)
    if not meta:
        return {"error": "项目会话不存在"}
    out = meta.get("output") or {}
    if kind == "docx":
        path = out.get("docx")
    elif kind == "full_md":
        path = out.get("full_md")
    elif kind == "chapter":
        path = os.path.join(storage.project_root(pid), "md", os.path.basename(chapter))
    else:
        return {"error": "未知下载类型"}
    if not path or not os.path.exists(path):
        return {"error": "文件不存在"}
    with open(path, "rb") as f:
        return f.read()


def list_outputs(pid):
    """调试用：列出会话目录下的产物"""
    root = storage.project_root(pid)
    result = {"md": [], "output": []}
    for sub in ("md", "output"):
        d = os.path.join(root, sub)
        if os.path.isdir(d):
            result[sub] = sorted(os.listdir(d))
    return result


if __name__ == "__main__":
    print(ping())
