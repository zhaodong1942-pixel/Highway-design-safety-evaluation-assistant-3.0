# -*- coding: utf-8 -*-
"""会话存储：每个项目一个目录，管理上传文件、解析结果、生成输出"""
import os
import json
import shutil
import threading
import uuid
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
    _save_meta(root, {"pid": pid, "created": time.time(), "files": {}, "status": "created"})
    return pid


def project_root(pid):
    return os.path.join(DATA_DIR, pid)


def meta_path(pid):
    return os.path.join(project_root(pid), "meta.json")


def _save_meta(root, meta):
    with _META_LOCK:
        with open(os.path.join(root, "meta.json"), "w", encoding="utf-8") as f:
            json.dump(meta, f, ensure_ascii=False, indent=2)


def get_meta(pid):
    mp = meta_path(pid)
    if not os.path.exists(mp):
        return None
    try:
        with _META_LOCK:
            with open(mp, encoding="utf-8") as f:
                return json.load(f)
    except (json.JSONDecodeError, UnicodeDecodeError, ValueError):
        # 生成过程中 meta.json 可能被瞬时清空/半写，读不到就按无元数据处理，避免 500
        return None


def set_meta(pid, **kw):
    with _META_LOCK:
        meta = get_meta(pid) or {"pid": pid}
        meta.update(kw)
        _save_meta(project_root(pid), meta)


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
            "status": meta.get("status"),
            "project_name": meta.get("project_name", ""),
            "files": list(meta.get("files", {}).keys()),
        })
    out.sort(key=lambda x: x.get("created", 0), reverse=True)
    return out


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


def set_chapters_ready(pid, results, upload_version=None):
    """写分章状态缓存（results: [{no, title, md, path, skill}]），并记录生成时的上传版本"""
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
            }
        meta["chapters_ready"] = ready
        meta["chapters_version"] = upload_version
        _save_meta(project_root(pid), meta)
        return ready
