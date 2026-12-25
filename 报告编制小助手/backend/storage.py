# -*- coding: utf-8 -*-
"""会话存储：每个项目一个目录，管理上传文件、解析结果、生成输出"""
import os
import hashlib
import json
import shutil
import threading
import uuid
import re
import time

from config import DATA_DIR, UPLOAD_SUBDIRS

# meta.json 读写锁（P0-1 2026-11-30）：分章生成改为后台线程后，生成线程与前端
# 轮询/上传请求会并发读写 meta.json。此前无锁：json.dump 半写期间被并发读取会
# 拿到半截 JSON（get_meta 返回 None → 误报「项目会话不存在」），并发写还会相互
# 覆盖丢字段。单进程内一把全局 RLock 足够（用 RLock 是因 set_meta/save_upload/
# set_chapters_ready 内部会递归调用 get_meta/_save_meta，需可重入）。
_META_LOCK = threading.RLock()


def new_project():
    """创建新项目会话目录，返回 project_id"""
    pid = time.strftime("%Y%m%d%H%M%S") + "_" + uuid.uuid4().hex[:6]
    root = os.path.join(DATA_DIR, pid)
    for sub in UPLOAD_SUBDIRS.values():
        os.makedirs(os.path.join(root, "uploads", sub), exist_ok=True)
    os.makedirs(os.path.join(root, "output"), exist_ok=True)
    os.makedirs(os.path.join(root, "md"), exist_ok=True)
    now = time.time()
    _save_meta(root, {"pid": pid, "created": now, "updated_at": now, "files": {}, "status": "created", "current_stage": "setup", "last_action": "新建项目", "events": []})
    return pid


def project_root(pid):
    return os.path.join(DATA_DIR, pid)


def meta_path(pid):
    return os.path.join(project_root(pid), "meta.json")


def _save_meta(root, meta):
    with _META_LOCK:
        with open(os.path.join(root, "meta.json"), "w", encoding="utf-8") as f:
            json.dump(meta, f, ensure_ascii=False, indent=2)

def _repair_files_meta(root, meta):
    """兼容修复异常会话：meta.files 应为字典，若被旧事件列表覆盖则从磁盘重建。"""
    if isinstance(meta.get("files"), dict):
        return meta
    files = {}
    uploads_root = os.path.join(root, "uploads")
    category_by_dir = {v: k for k, v in UPLOAD_SUBDIRS.items()}
    if os.path.isdir(uploads_root):
        for sub, category in category_by_dir.items():
            folder = os.path.join(uploads_root, sub)
            if not os.path.isdir(folder):
                continue
            for name in os.listdir(folder):
                path = os.path.join(folder, name)
                if os.path.isfile(path):
                    files[name] = {"category": category, "path": path,
                                   "size": os.path.getsize(path),
                                   "time": time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(os.path.getmtime(path)))}
    meta["files"] = files
    _save_meta(root, meta)
    return meta


def get_meta(pid):
    mp = meta_path(pid)
    if not os.path.exists(mp):
        return None
    try:
        with _META_LOCK:
            with open(mp, encoding="utf-8") as f:
                return _repair_files_meta(project_root(pid), json.load(f))
    except (json.JSONDecodeError, UnicodeDecodeError, ValueError):
        # 生成过程中 meta.json 可能被瞬时清空/半写，读不到就按无元数据处理，避免 500
        return None


def set_meta(pid, **kw):
    with _META_LOCK:
        meta = get_meta(pid) or {"pid": pid}
        meta.update(kw)
        _save_meta(project_root(pid), meta)

def touch_project(pid, stage=None, action=None, event_type=None, summary="", **details):
    """更新项目追溯摘要；旧会话调用时自动补齐兼容字段。"""
    with _META_LOCK:
        meta = get_meta(pid) or {"pid": pid, "created": time.time(), "files": {}}
        now = time.time()
        meta["updated_at"] = now
        if stage:
            meta["current_stage"] = stage
        if action:
            meta["last_action"] = action
        if event_type or summary:
            event = {"type": event_type or "update", "at": now, "summary": summary or action or "项目更新"}
            event.update({k: v for k, v in details.items() if k not in ("review_summary", "last_review_at") and v is not None})
            events = list(meta.get("events") or [])
            events.append(event)
            meta["events"] = events[-100:]
        for key, value in details.items():
            if key in ("review_summary", "last_review_at", "template_preset") and value is not None:
                meta[key] = value
        _save_meta(project_root(pid), meta)
        return meta


def record_review(pid, result):
    """保存最近一次体检摘要，正文扫描仍由 checker 负责只读完成。"""
    summary = (result or {}).get("summary") or {}
    counts = summary.get("counts") or {}
    review = {"at": time.time(), "counts": {k: int(counts.get(k, 0)) for k in ("error", "warning", "info")},
              "issue_count": len((result or {}).get("issues") or []), "stale": bool(summary.get("stale"))}
    return touch_project(pid, stage="review", action="项目体检", event_type="review",
                         summary="完成项目体检（错误 %d、提醒 %d、信息 %d）" %
                         (review["counts"]["error"], review["counts"]["warning"], review["counts"]["info"]),
                         review_summary=review, last_review_at=review["at"])


def save_upload(pid, category, filename, content: bytes):
    """保存上传文件，返回保存路径（上传即触发 upload_version++，使分章缓存失效）"""
    sub = UPLOAD_SUBDIRS.get(category, "data")
    safe = os.path.basename(filename)
    dest = os.path.join(project_root(pid), "uploads", sub, safe)
    with open(dest, "wb") as f:
        f.write(content)
    with _META_LOCK:
        meta = get_meta(pid)
        meta.setdefault("files", {})[safe] = {
            "category": category,
            "path": dest,
            "size": len(content),
            "time": time.strftime("%Y-%m-%d %H:%M:%S"),
        }
        meta["upload_version"] = meta.get("upload_version", 0) + 1
        _save_meta(project_root(pid), meta)
    return dest


def delete_upload(pid, filename):
    """删除单个上传文件：磁盘与 meta.files 同步移除，upload_version++（使分章缓存失效，与 save_upload 同机制）。

    filename 必须与 meta.files 的键完全一致（键即保存时的 basename，按键精确查找，天然防路径穿越/误删他文件）。
    返回 (entry, error)：先删磁盘文件再写 meta，磁盘删除失败时抛 OSError 由调用方处理（meta 保持原样）。"""
    with _META_LOCK:
        meta = get_meta(pid)
        if not meta:
            return None, "项目会话不存在"
        files = meta.get("files", {})
        entry = files.get(filename)
        if not entry:
            return None, "文件不存在（可能已被删除，请刷新页面）"
        path = entry.get("path")
        if path and os.path.exists(path):
            os.remove(path)
        files.pop(filename)
        meta["upload_version"] = meta.get("upload_version", 0) + 1
        _save_meta(project_root(pid), meta)
        return entry, None


def upload_dir(pid, category):
    sub = UPLOAD_SUBDIRS.get(category, "data")
    return os.path.join(project_root(pid), "uploads", sub)


def list_uploads(pid, category=None):
    meta = get_meta(pid) or {}
    files = meta.get("files", {})
    if category:
        return {k: v for k, v in files.items() if v.get("category") == category}
    return files


def clear_project(pid):
    """删除整个项目会话（含所有上传与输出）"""
    root = project_root(pid)
    if os.path.isdir(root):
        shutil.rmtree(root, ignore_errors=True)


def list_projects():
    """列出所有项目会话（摘要）"""
    if not os.path.isdir(DATA_DIR):
        return []
    out = []
    for name in os.listdir(DATA_DIR):
        root = os.path.join(DATA_DIR, name)
        if not os.path.isdir(root):
            continue
        mp = os.path.join(root, "meta.json")
        if not os.path.exists(mp):
            continue
        with _META_LOCK:
            with open(mp, encoding="utf-8") as f:
                meta = json.load(f)
        out.append({
            "pid": name,
            "created": meta.get("created"),
            "updated_at": meta.get("updated_at", meta.get("created")),
            "status": meta.get("status"),
            "current_stage": meta.get("current_stage", "setup"),
            "last_action": meta.get("last_action", ""),
            "project_name": meta.get("project_name", ""),
            "files": list(meta.get("files", {}).keys()),
            "version_count": len(meta.get("output_versions", []) or []),
            "latest_output": bool(meta.get("output")),
            "review_summary": meta.get("review_summary"),
        })
    out.sort(key=lambda x: x.get("updated_at", x.get("created", 0)), reverse=True)
    return out


def list_versions(pid):
    """返回成果版本摘要；旧会话没有版本目录时返回空列表。"""
    meta = get_meta(pid) or {}
    out = []
    for item in meta.get("output_versions", []) or []:
        files = {}
        for kind, path in (item.get("files") or {}).items():
            if path and os.path.exists(path):
                files[kind] = os.path.basename(path)
        out.append({"id": item.get("id", ""), "created": item.get("created"),
                    "label": item.get("label", ""),
                    "template_mode": item.get("template_mode", ""),
                    "upload_version": item.get("upload_version"),
                    "chapters_version": item.get("chapters_version"),
                    "review_summary": item.get("review_summary"),
                    "manifest": item.get("manifest"),
                    "files": files})
    return out


def _file_sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def snapshot_output(pid, output, label=""):
    """保存成果只读副本，并固化资料/章节/体检摘要 manifest。"""
    root = project_root(pid)
    version_id = "v" + time.strftime("%Y%m%d%H%M%S") + "_" + uuid.uuid4().hex[:6]
    version_dir = os.path.join(root, "output", "versions", version_id)
    os.makedirs(version_dir, exist_ok=True)
    files = {}
    for kind in ("docx", "full_md", "zip"):
        src = (output or {}).get(kind)
        if not src or not os.path.isfile(src):
            continue
        dest = os.path.join(version_dir, os.path.basename(src))
        shutil.copy2(src, dest)
        files[kind] = dest
    if not files:
        shutil.rmtree(version_dir, ignore_errors=True)
        return None
    meta = get_meta(pid) or {}
    manifest = {"version_id": version_id, "created": time.time(),
                "upload_version": meta.get("upload_version", 0),
                "chapters_version": meta.get("chapters_version", -1),
                "template_mode": (output or {}).get("template_mode", ""),
                "review_summary": meta.get("review_summary"),
                "chapters": [{"no": int(k), "file": v.get("file") or os.path.basename(v.get("path", "")),
                              "edited": bool(v.get("edited")), "sha256": _file_sha256(v["path"]) if v.get("path") and os.path.isfile(v["path"]) else None}
                             for k, v in sorted((meta.get("chapters_ready") or {}).items(), key=lambda pair: int(pair[0])) if v.get("ok")]}
    manifest_path = os.path.join(version_dir, "manifest.json")
    with open(manifest_path, "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=2)
    item = {"id": version_id, "created": manifest["created"], "label": label,
            "template_mode": manifest["template_mode"], "upload_version": manifest["upload_version"],
            "chapters_version": manifest["chapters_version"], "review_summary": manifest["review_summary"],
            "manifest": os.path.basename(manifest_path), "files": files}
    with _META_LOCK:
        meta = get_meta(pid) or {}
        versions = meta.get("output_versions", []) or []
        versions.append(item)
        meta["output_versions"] = versions[-20:]
        _save_meta(root, meta)
    return {"id": version_id, "created": item["created"], "label": label,
            "template_mode": item["template_mode"], "upload_version": item["upload_version"],
            "chapters_version": item["chapters_version"], "review_summary": item["review_summary"],
            "manifest": item["manifest"], "files": {k: os.path.basename(v) for k, v in files.items()}}


def figure_review(ready):
    """统计章节中可替换的附图和仍为占位说明的附图。"""
    image_re = re.compile(r"!\[([^\]]*)\]\(([^)]+)\)")
    caption_re = re.compile(r"\*\*([^*]*随文附图[^*]*)\*\*")
    generated, missing, captions = [], [], []
    for key, entry in (ready or {}).items():
        if not entry or not entry.get("ok") or not entry.get("path"):
            continue
        try:
            text = open(entry["path"], encoding="utf-8").read()
        except (OSError, UnicodeError):
            continue
        refs = list(image_re.finditer(text))
        ref_titles = {m.group(1).strip() for m in refs}
        for m in refs:
            rel = m.group(2).strip()
            path = rel if os.path.isabs(rel) else os.path.join(os.path.dirname(entry["path"]), rel)
            record = {"no": int(key), "title": m.group(1).strip(), "file": os.path.basename(path)}
            if os.path.isfile(path):
                generated.append(record)
            else:
                missing.append(record)
        for m in caption_re.finditer(text):
            title = m.group(1).strip()
            captions.append({"no": int(key), "title": title})
            if title not in ref_titles and not any(x["title"] == title for x in missing):
                missing.append({"no": int(key), "title": title, "file": ""})
    return {"caption_count": len(captions), "generated_count": len(generated),
            "missing_count": len(missing), "generated": generated, "missing": missing[:30]}


# ============================================================
# 两阶段生成：分章缓存（chapters_ready）与版本失效机制
# ============================================================
def get_chapters_ready(pid):
    """返回 (ready, stale, upload_version)：
    ready: {no: {ok, path, size, title, skill, gen_at}} 分章状态
    stale: 基础资料在上次分章生成后是否又有更新（True 表示分章缓存已失效）
    upload_version: 当前上传版本号
    """
    meta = get_meta(pid) or {}
    ready = meta.get("chapters_ready", {})
    upload_version = meta.get("upload_version", 0)
    chapters_version = meta.get("chapters_version", -1)
    stale = chapters_version != upload_version
    return ready, stale, upload_version


def review_missing(md):
    """汇总章节中已标注的待补参数和占位符，供工作台核查。"""
    notes = []
    for line in md.splitlines():
        match = re.search(r"(?:本节含待补充参数|待补(?:数据)?清单)[：:]\s*(.+)", line)
        if match:
            note = match[1].split("（请根据", 1)[0].split("（缺失字段", 1)[0].strip()
            if note and note not in notes:
                notes.append(note)
        if len(notes) == 3:
            break
    return {
        "placeholders": md.count("？"),
        "notes": [note[:240] for note in notes],
        "has_list": bool(re.search(r"^\s*(?:#{1,6}\s+|\*\*).*?待补(?:数据)?清单", md, re.M)),
    }


def review_consistency(result):
    """保存校验结论和少量差异摘要，避免在项目轮询时读报告。"""
    if not result or result.get("ok") is None:
        return None
    if result["ok"]:
        return {"status": "passed"}
    details = []
    if result.get("report"):
        try:
            with open(result["report"], encoding="utf-8") as f:
                for line in f:
                    if line.startswith("| 高 |"):
                        details.append(line.strip().strip("|").split("|", 2)[-1].strip()[:240])
                    if len(details) == 3:
                        break
        except (OSError, UnicodeError):
            pass
    return {"status": "failed", "detail": "；".join(details) or (result.get("error") or "")[:400]}


def invalidate_consistency(ready, no):
    """第 1–3 章合并校验，其中一章变更会让整组校验过期。"""
    for n in (1, 2, 3) if no <= 3 else (no,):
        entry = ready.get(str(n))
        if entry and entry.get("review_consistency"):
            entry["review_consistency"] = {"status": "outdated"}


def set_chapters_ready(pid, results, upload_version=None, v85=None):
    """写分章状态和核查摘要，并记录生成时的上传版本。"""
    with _META_LOCK:
        meta = get_meta(pid) or {}
        if upload_version is None:
            upload_version = meta.get("upload_version", 0)
        ready = {}
        for r in results:
            no = str(r.get("no"))
            p = r.get("path")
            ready[no] = {
                "ok": bool(r.get("md") and p and os.path.exists(p)),
                "path": p,
                "size": os.path.getsize(p) if p and os.path.exists(p) else 0,
                "title": r.get("title", ""),
                "skill": bool(r.get("skill")),
                "gen_at": time.strftime("%Y-%m-%d %H:%M:%S"),
                "review_missing": review_missing(r.get("md") or ""),
                "review_consistency": review_consistency(r.get("consistency")),
            }
            if r.get("review_reliability"):
                ready[no]["review_reliability"] = r["review_reliability"]
            if v85 is not None and no in ("4", "12"):
                ready[no]["review_v85"] = v85
        meta["chapters_ready"] = ready
        meta["chapters_version"] = upload_version
        _save_meta(project_root(pid), meta)
        return ready
