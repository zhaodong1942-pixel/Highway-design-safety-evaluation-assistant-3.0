# -*- coding: utf-8 -*-
"""离线 PWA 构建脚本（开发用）

用途：上游 `backend/`（或 `frontend/js/app.js`）更新后，一条命令把改动同步进 `pwa/`，
并重新生成 Worker 注入清单 `pwa/engine_files.json`。

    python tools/build_pwa.py                 # 同步 backend + 重新生成清单
    python tools/build_pwa.py --sync-frontend # 额外同步 frontend/js/app.js（PWA 该文件与上游保持一致）

不改动的文件（需人工维护，脚本只提示差异）：
    pwa/index.html    —— 相对上游：资源路径、PWA 头、引擎状态条、脚本引入
    pwa/css/style.css —— 追加了 .engine-bar 相关样式
说明：pwa/py/engine_bridge.py 是离线适配层，不参与自动同步。
"""
import argparse
import filecmp
import json
import os
import shutil
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
APP = os.path.dirname(HERE)              # 报告编制小助手/
PWA = os.path.join(APP, "pwa")
BACKEND_SRC = os.path.join(APP, "backend")
BACKEND_DST = os.path.join(PWA, "py", "backend")
SKIP_DIRS = {"__pycache__", "data", ".pytest_cache"}


def sync_backend():
    """backend/ → pwa/py/backend/（原样复制，排除运行数据与缓存）"""
    if os.path.isdir(BACKEND_DST):
        shutil.rmtree(BACKEND_DST)
    shutil.copytree(
        BACKEND_SRC, BACKEND_DST,
        ignore=shutil.ignore_patterns(*SKIP_DIRS, ".env"))  # .env 含密钥，禁止进 pwa（会被离线 zip 打包）
    return sum(len(fs) for _, _, fs in os.walk(BACKEND_DST))


def sync_frontend_js():
    src = os.path.join(APP, "frontend", "js", "app.js")
    dst = os.path.join(PWA, "js", "app.js")
    shutil.copyfile(src, dst)
    return dst


def build_engine_files():
    """扫描 pwa/py 下的引擎源码（.py / .md），生成 Worker 注入清单。

    排除 assets（fonts/、templates/）与运行数据（data/）：前者由 Worker 单独注入。
    """
    files = []
    for root, dirs, names in os.walk(os.path.join(PWA, "py")):
        dirs[:] = [d for d in dirs if d not in SKIP_DIRS | {"fonts", "templates"}]
        for n in names:
            if not n.endswith((".py", ".md")):
                continue
            full = os.path.join(root, n)
            rel = os.path.relpath(full, PWA).replace("\\", "/")
            files.append(rel)
    files.sort()
    out = os.path.join(PWA, "engine_files.json")
    with open(out, "w", encoding="utf-8") as f:
        json.dump(files, f, ensure_ascii=False, indent=1)
    return files


def report_manual_files():
    """提示需要人工确认的前端文件差异"""
    msgs = []
    for rel in ("index.html", os.path.join("css", "style.css")):
        up = os.path.join(APP, "frontend", rel)
        pwa = os.path.join(PWA, rel)
        if os.path.exists(up) and os.path.exists(pwa) and not filecmp.cmp(up, pwa, shallow=False):
            msgs.append("  · %s 与上游不同（PWA 定制：资源路径 / PWA 头 / 引擎状态条），"
                        "上游若有改动需人工合并" % rel)
    return msgs


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--sync-frontend", action="store_true",
                    help="同步 frontend/js/app.js（PWA 与上游保持一致）")
    args = ap.parse_args()

    n = sync_backend()
    print("[1/2] backend/ → pwa/py/backend/  (%d 个文件)" % n)
    if args.sync_frontend:
        print("      frontend/js/app.js → %s" % sync_frontend_js())

    files = build_engine_files()
    print("[2/2] 生成 engine_files.json（%d 个引擎文件）" % len(files))

    msgs = report_manual_files()
    if msgs:
        print("需人工确认：")
        for m in msgs:
            print(m)
    return 0


if __name__ == "__main__":
    sys.exit(main())
