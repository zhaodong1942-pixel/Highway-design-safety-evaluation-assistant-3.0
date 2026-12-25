# -*- coding: utf-8 -*-
"""离线引擎烟雾测试（原生 Python 直接跑 pwa/py/engine_bridge.py）

用途：不打开浏览器即可验证「离线桥接层 + backend 引擎」全链路是否可用，
用于 PWA 改造后的回归检查，以及上游 backend 更新后的快速验证。

覆盖链路：
    ping → create_project → save_upload(多文件) → project_status
         → generate_chapters（12 章 + 分章技能） → assemble_docx（模板基底合成）
         → output_name/read_file（下载）

用法：
    python tools/smoke_pwa.py --data-dir <含脱敏样本的 uploads 目录>
                             [--template <通用模板.docx>] [--keep]

    --data-dir 目录下的文件按名称自动分类：含"通用模板"→template，其余→data。
"""
import argparse
import os
import shutil
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
APP = os.path.dirname(HERE)
PWA_PY = os.path.join(APP, "pwa", "py")
sys.path.insert(0, PWA_PY)

import engine_bridge as eb  # noqa: E402


def classify(name):
    low = name.lower()
    if "模板" in name or "template" in low:
        return "template"
    if "规范" in name or low.endswith(".pdf"):
        return "spec"
    return "data"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--data-dir", required=True, help="样本文件目录（uploads/data 或任意目录）")
    ap.add_argument("--template", default="", help="通用模板 docx（可省略，自动用内置模板）")
    ap.add_argument("--keep", action="store_true", help="保留生成的会话目录（默认清理）")
    args = ap.parse_args()

    t0 = time.time()
    print("[1] ping        :", eb.ping())

    pid = eb.create_project()
    print("[2] create_project:", pid)

    files = []
    for n in sorted(os.listdir(args.data_dir)):
        p = os.path.join(args.data_dir, n)
        if os.path.isfile(p):
            files.append((n, p))
    if args.template and os.path.isfile(args.template):
        files.append((os.path.basename(args.template), args.template))
    if not files:
        print("!! 样本目录为空：%s" % args.data_dir)
        return 2

    for name, path in files:
        with open(path, "rb") as f:
            content = f.read()
        cat = classify(name)
        r = eb.save_upload(pid, cat, name, content)
        if r.get("error"):
            print("!! 上传失败 %s: %s" % (name, r["error"]))
            return 3
        state = "解析OK" if r.get("parse") else ("解析失败" if r.get("parse_error") else "-")
        print("[3] upload %-46s → %-8s %s" % (name[:46], cat, state))

    st = eb.project_status(pid)
    print("[4] project_status: status=%s files=%d stale=%s"
          % (st.get("status"), len(st.get("files") or {}), st.get("chapters_stale")))

    form = {"project_name": "G000PTXZZZZ公路改扩建工程", "consultant": "测试咨询单位",
            "design_speed": "40", "road_class": "二级公路", "eval_stage": "施工图设计阶段",
            "report_date": "2026年9月11日", "route_length": "27.270",
            "end_stake": "K27+227.319"}

    def progress(msg, ratio=0.5):
        print("      · %-42s %3d%%" % (msg[:42], int(ratio * 100)))

    print("[5] generate_chapters ...")
    r = eb.generate_chapters(pid, form_json=form, progress_cb=progress)
    if r.get("error"):
        print("!! 分章生成失败:\n%s" % r["error"])
        return 4
    print("    → %s，共 %d 章，v85_ok=%s" % (r.get("status"), len(r.get("chapters") or []),
                                             r.get("v85_ok")))

    print("[6] assemble_docx ...")
    r2 = eb.assemble_docx(pid, progress_cb=progress)
    if r2.get("error"):
        print("!! 合并失败:\n%s" % r2["error"])
        return 5
    print("    → status=%s template_mode=%s" % (r2.get("status"), r2.get("template_mode")))
    print("    → 技能命中: %s / 未命中: %s" % (r2.get("skills_used"), r2.get("skills_failed")))

    out = eb.list_outputs(pid)
    print("[7] 产物: md=%d 个, output=%s" % (len(out.get("md") or []), out.get("output")))
    for kind in ("docx", "full_md"):
        meta = eb.output_name(pid, kind)
        if meta.get("error"):
            print("!! %s 不可下载: %s" % (kind, meta["error"]))
            return 6
        data = eb.read_file(pid, kind)
        print("    · %-28s %8.1f KB" % (meta["name"], len(data) / 1024.0))

    print("[8] 用时 %.1f 秒" % (time.time() - t0))
    if not args.keep:
        eb.storage.clear_project(pid)
        print("    已清理会话 %s" % pid)
    print("SMOKE_OK")
    return 0


if __name__ == "__main__":
    sys.exit(main())
