#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""gen_report.py - 命令行一键生成公路安评报告（两阶段）。

依赖：仅 Python 标准库（无需 pip 安装任何包）。
前提：先双击「启动报告编制小助手.bat」把服务跑起来（默认 http://127.0.0.1:8016）。

用法示例：
  python gen_report.py --project-name "G356公路改扩建" \
      --design-speed 40 --end-stake K27+227.319 \
      --data 总说明.docx 直线曲线转角表.xlsx 纵坡竖曲线表.xlsx \
      --template 通用模版.docx --open
"""
import argparse
import json
import mimetypes
import os
import sys
import urllib.error
import urllib.parse
import urllib.request
import uuid
import webbrowser

BASE = "http://127.0.0.1:8016"


def _encode_multipart(fields, files):
    """构造 multipart/form-data。files: [(name, filename, path), ...]"""
    boundary = uuid.uuid4().hex.encode()
    parts = []
    for name, value in fields:
        parts.append(b"--" + boundary)
        parts.append(('Content-Disposition: form-data; name="%s"\r\n\r\n' % name).encode())
        parts.append(value.encode("utf-8") if isinstance(value, str) else value)
        parts.append(b"\r\n")
    for name, filename, path in files:
        with open(path, "rb") as f:
            data = f.read()
        ctype = mimetypes.guess_type(filename)[0] or "application/octet-stream"
        parts.append(b"--" + boundary)
        parts.append(('Content-Disposition: form-data; name="%s"; filename="%s"\r\n'
                      % (name, filename)).encode())
        parts.append(("Content-Type: %s\r\n\r\n" % ctype).encode())
        parts.append(data)
        parts.append(b"\r\n")
    parts.append(b"--" + boundary + b"--\r\n")
    return b"".join(parts), {"Content-Type": "multipart/form-data; boundary=%s" % boundary.decode()}


def _post(url, fields=None, files=None):
    if files:
        body, headers = _encode_multipart(fields or [], files)
    else:
        body = urllib.parse.urlencode(fields or {}).encode()
        headers = {"Content-Type": "application/x-www-form-urlencoded"}
    req = urllib.request.Request(url, data=body, headers=headers, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=600) as r:
            return json.loads(r.read().decode("utf-8")), r.status
    except urllib.error.HTTPError as e:
        detail = e.read().decode("utf-8", "ignore")
        try:
            detail = json.loads(detail).get("error", detail)
        except Exception:
            pass
        print("✗ HTTP %s: %s" % (e.code, detail))
        sys.exit(1)
    except urllib.error.URLError as e:
        print("✗ 无法连接服务 %s：%s" % (url, e.reason))
        print("  请先双击「启动报告编制小助手.bat」启动服务，再运行本脚本。")
        sys.exit(1)


def _get(url):
    try:
        with urllib.request.urlopen(url, timeout=60) as r:
            return r.read()
    except urllib.error.HTTPError as e:
        print("✗ 下载失败 HTTP %s：%s" % (e.code, e.reason))
        sys.exit(1)


def _wait_chapters(base, pid, timeout=600):
    """P0-1 起 /api/generate_chapters 为后台任务，需轮询至 chapters_ready。"""
    import time
    deadline = time.time() + timeout
    while time.time() < deadline:
        st = json.loads(_get(base + "/api/project/" + urllib.parse.quote(pid, safe="")).decode())
        status = st.get("status")
        if status == "chapters_ready":
            return st
        if status == "error":
            print("✗ 分章生成失败：%s" % (st.get("progress") or "请查看服务端日志"))
            sys.exit(1)
        time.sleep(1)
    print("✗ 分章生成超时（%ss）" % timeout)
    sys.exit(1)


def main():
    p = argparse.ArgumentParser(description="命令行一键生成公路安评报告（两阶段）")
    p.add_argument("--base", default=BASE, help="服务地址，默认 %s" % BASE)
    p.add_argument("--project-name", required=True, help="项目名称（必填，写封面/定文件名）")
    p.add_argument("--design-speed", default="", help="设计速度 km/h（影响 V85）")
    p.add_argument("--road-class", default="", help="公路等级（写封面/部分判定口径）")
    p.add_argument("--end-stake", default="", help="终点桩号 如 K27+227.319（与 --route-length 二选一）")
    p.add_argument("--route-length", default="", help="路线全长 km 如 27.270（V85 必需）")
    p.add_argument("--eval-stage", default="施工图设计阶段", help="评价阶段")
    p.add_argument("--consultant", default="", help="咨询单位（写封面）")
    p.add_argument("--project-no", default="", help="项目号（封面）")
    p.add_argument("--report-date", default="", help="报告日期")
    p.add_argument("--data", nargs="+", default=[], help="data 资料：设计说明/转角表/纵坡表/明细表")
    p.add_argument("--template", default="", help="通用模板 docx（可选，含红色标记位效果最佳）")
    p.add_argument("--out-dir", default=".", help="成果下载目录，默认当前目录")
    p.add_argument("--open", action="store_true", help="生成后打开 Word 报告")
    args = p.parse_args()

    base = args.base.rstrip("/")

    # 0. 健康检查
    try:
        h = json.loads(_get(base + "/api/health").decode())
        assert h.get("status") == "ok"
    except Exception:
        print("✗ 服务未启动或异常，请先双击「启动报告编制小助手.bat」")
        sys.exit(1)
    print("✓ 服务正常")

    # 1. 建会话
    info, _ = _post(base + "/api/project")
    pid = info.get("pid")
    print("✓ 会话 pid =", pid)

    # 2. 上传资料
    data_files = [(os.path.basename(f), f) for f in args.data if os.path.exists(f)]
    if not data_files:
        print("✗ 至少需要一个 --data 资料（设计说明等）")
        sys.exit(1)
    _post(base + "/api/upload", fields=[("pid", pid), ("category", "data")],
          files=[("files[]", n, path) for n, path in data_files])
    print("✓ 上传 data 资料 %d 个" % len(data_files))
    if args.template and os.path.exists(args.template):
        _post(base + "/api/upload", fields=[("pid", pid), ("category", "template")],
              files=[("files[]", os.path.basename(args.template), args.template)])
        print("✓ 上传模板")

    # 3. 阶段1：分章 MD
    form = {"project_name": args.project_name, "design_speed": args.design_speed,
            "road_class": args.road_class,
            "eval_stage": args.eval_stage, "design_stage": args.eval_stage,
            "consultant": args.consultant, "project_no": args.project_no,
            "report_date": args.report_date, "end_stake": args.end_stake,
            "route_length": args.route_length}
    form = {k: v for k, v in form.items() if v != ""}
    print("→ 阶段1：生成 12 章分章 md …")
    r1, _ = _post(base + "/api/generate_chapters",
                  fields=[("pid", pid), ("form_json", json.dumps(form))])
    if r1.get("status") == "started":
        r1 = _wait_chapters(base, pid)
        print("✓ 阶段1 完成，共 %d 章" % len(r1.get("chapters_ready", {})))
    else:
        print("✓ 阶段1 完成（缓存命中），共 %d 章" % len(r1.get("chapters", [])))

    # 4. 阶段2：合并 DOCX + 全文 MD
    print("→ 阶段2：合并 DOCX + 全文 MD …")
    r2, _ = _post(base + "/api/assemble_docx", fields=[("pid", pid)])
    docx = r2.get("docx")
    full_md = r2.get("full_md")
    print("  V85 成功=%s  合成模式=%s" % (r2.get("v85_ok"), r2.get("template_mode")))

    # 5. 下载成果
    os.makedirs(args.out_dir, exist_ok=True)
    if docx:
        out = os.path.join(args.out_dir, os.path.basename(docx))
        open(out, "wb").write(_get(base + "/api/download/%s?kind=docx" % pid))
        print("✓ 报告：", out)
    if full_md:
        out = os.path.join(args.out_dir, os.path.basename(full_md))
        open(out, "wb").write(_get(base + "/api/download/%s?kind=full_md" % pid))
        print("✓ 全文：", out)

    # 6. 打开
    if args.open and docx:
        try:
            webbrowser.open(os.path.join(args.out_dir, os.path.basename(docx)))
        except Exception:
            pass


if __name__ == "__main__":
    main()
