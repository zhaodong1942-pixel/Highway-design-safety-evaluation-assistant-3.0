# -*- coding: utf-8 -*-
"""打包「公路安评助手_离线版」zip（pwa/ 全量 + 使用说明.txt）。

用法：
    python tools/pack_offline_zip.py                              # 输出到工作区外层的「离线版发布/」，版本=今天
    python tools/pack_offline_zip.py --out D:\\tmp\\x.zip          # 指定输出路径
    python tools/pack_offline_zip.py --version v20260912          # 指定版本串
    python tools/pack_offline_zip.py --list                       # 只列将要打包的文件，不写 zip

结构约定（与 8 月首版一致，同事解压即可用）：
    <zip 根>/
        使用说明.txt
        pwa/...           ← 站点根，双击 pwa/启动离线版.bat 即可离线运行

排除：__pycache__/、*.pyc、.DS_Store、*.log。
说明文案来自 tools/离线版-使用说明.txt，支持占位符 {{VERSION}}/{{DATE}}/{{ENTRIES}}/{{SIZE_MB}}。
"""
import argparse
import datetime
import hashlib
import os
import sys
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
PROJ = os.path.dirname(HERE)                       # 报告编制小助手/
SRC = os.path.join(PROJ, "pwa")
DEFAULT_NOTE = os.path.join(HERE, "离线版-使用说明.txt")
# 默认输出：仓库外的「离线版发布」目录（不进 git，避免 40MB 二进制入库）
DEFAULT_OUTDIR = os.path.join(
    os.path.dirname(os.path.dirname(PROJ)), "离线版发布"
)  # .../公路项目安全性评价报告编制小助手2.0/离线版发布

EXCLUDE_DIRS = {"__pycache__", ".pytest_cache", "_sample"}
EXCLUDE_SUFFIX = (".pyc", ".pyo", ".log", ".DS_Store")
EXCLUDE_NAMES = {".DS_Store", "Thumbs.db", "conclusion_result.json"}

# ⛔ 严禁入包：运行期数据与产物。规则与仓库 .gitignore 中「离线版 PWA」一节保持一致，
#    二者必须同步维护——漏一条就可能把「用户上传的项目资料 / 生成的报告」打进分发包。
#    典型残留来源：本地跑 tools/smoke_pwa.py 冒烟、或直接双击 serve.py 试跑。
#      · py/data/、py/backend/data/  ：会话数据（uploads + md + output）
#      · **/conclusion_result.json   ：第11章技能 --result 默认输出名（含项目名等运行数据）
#      · _sample/、*.log、__pycache__ ：临时/缓存
EXCLUDE_REL_PREFIXES = ("pwa/py/data", "pwa/py/backend/data")


def excluded(path):
    parts = path.replace("\\", "/").split("/")
    if any(p in EXCLUDE_DIRS for p in parts):
        return True
    name = parts[-1]
    if name in EXCLUDE_NAMES or name.endswith(EXCLUDE_SUFFIX):
        return True
    return False


def collect():
    """返回 [(绝对路径, 归档内相对路径)]，pwa/ 打头。"""
    items = []
    skipped_sensitive = []
    for dp, dns, fns in os.walk(SRC):
        dns[:] = [d for d in dns if d not in EXCLUDE_DIRS]
        for fn in sorted(fns):
            fp = os.path.join(dp, fn)
            arc = "pwa/" + os.path.relpath(fp, SRC).replace(os.sep, "/")
            if any(arc == p or arc.startswith(p + "/") for p in EXCLUDE_REL_PREFIXES):
                skipped_sensitive.append(arc)
                continue
            if excluded(fp):
                continue
            items.append((fp, arc))
    items.sort(key=lambda x: x[1])
    if skipped_sensitive:
        print("[!] 已排除 %d 个运行时会话数据文件（严禁入包）：" % len(skipped_sensitive))
        for a in skipped_sensitive[:5]:
            print("      %s" % a)
        if len(skipped_sensitive) > 5:
            print("      …其余 %d 个" % (len(skipped_sensitive) - 5))
    return items


def build_note(note_path, version, date_str, entries, size_mb):
    raw = open(note_path, "r", encoding="utf-8").read()
    mapping = {
        "{{VERSION}}": version,
        "{{DATE}}": date_str,
        "{{ENTRIES}}": str(entries),
        "{{SIZE_MB}}": "%.1f" % size_mb,
    }
    for k, v in mapping.items():
        raw = raw.replace(k, v)
    return raw


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", help="zip 输出完整路径")
    ap.add_argument("--version", default=None, help="版本串，如 v20260912（默认取今天）")
    ap.add_argument("--note", default=DEFAULT_NOTE, help="使用说明模板路径")
    ap.add_argument("--no-note", action="store_true", help="不打包使用说明")
    ap.add_argument("--list", action="store_true", help="只列出文件，不写 zip")
    args = ap.parse_args()

    today = datetime.date.today()
    version = args.version or ("v" + today.strftime("%Y%m%d"))
    date_str = today.strftime("%Y-%m-%d")

    if not os.path.isdir(SRC):
        raise SystemExit("站点根不存在: %s" % SRC)

    items = collect()
    if args.list:
        for _, arc in items:
            print(arc)
        print("共 %d 个文件（不含使用说明）" % len(items))
        return 0

    out = args.out
    if not out:
        os.makedirs(DEFAULT_OUTDIR, exist_ok=True)
        out = os.path.join(DEFAULT_OUTDIR, "公路安评助手_离线版_%s.zip" % version)
    out = os.path.abspath(out)
    os.makedirs(os.path.dirname(out), exist_ok=True)

    # 先算解压后体积，供使用说明里的 {{SIZE_MB}} 使用
    raw_size = sum(os.path.getsize(p) for p, _ in items)

    note_text = None
    if not args.no_note:
        if not os.path.isfile(args.note):
            raise SystemExit("使用说明模板不存在: %s" % args.note)
        note_text = build_note(
            args.note, version, date_str, len(items) + 1, raw_size / 1048576.0
        )

    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as z:
        if note_text is not None:
            z.writestr("使用说明.txt", note_text.encode("utf-8"))
        for fp, arc in items:
            z.write(fp, arc)

    size = os.path.getsize(out)
    sha = hashlib.sha256(open(out, "rb").read()).hexdigest()
    print("输出: %s" % out)
    print("版本: %s   日期: %s" % (version, date_str))
    print("条目: %d 个（含使用说明）" % (len(items) + (0 if args.no_note else 1)))
    print("压缩: %.1f MB  解压后: %.1f MB" % (size / 1048576.0, raw_size / 1048576.0))
    print("sha256: %s" % sha)
    return 0


if __name__ == "__main__":
    sys.exit(main())
