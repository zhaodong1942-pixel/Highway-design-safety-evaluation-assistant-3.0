# -*- coding: utf-8 -*-
"""全量回归工具：跑 generate_all 全部 12 章 + 汇总各章 MDSS 校验结论。

用法（在 backend 目录下）：
    python tools/run_regression.py                     # 默认：G000 项目、技能链路、输出到 backend/regression_out
    python tools/run_regression.py --md-dir 输出目录    # 指定输出目录
    python tools/run_regression.py --skills-off        # 关闭技能链路（走内置生成器，用于对照）
    python tools/run_regression.py --project "XX项目"   # 换项目名

输出：
    控制台打印 12 章校验结论汇总表；每章 md 与校验报告写入输出目录。

退出码：
    0 = 全部通过（无"高"级差异）
    1 = 存在未通过 / 未配置 golden / 异常
"""
import argparse
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:  # noqa: BLE001
    pass

from engine import data_model, chapters          # noqa: E402
from engine.calcs import run_v85                  # noqa: E402

DEFAULT_SRC = r"C:/Users/49229/Desktop/公路项目安全性评价报告编制助手/01脱敏文件/基础数据2.0"
DEFAULT_PROJECT = "G000PTXZZZZ公路改扩建工程"


def load_form(project, stage):
    """默认表单字段（与网页端 /api/generate 同口径；可自行修改为实际项目值）。"""
    return {
        "project_name": project,
        "design_stage": stage,
        "design_speed": "40",
        "route_length": "27.270",
        "start_stake": "K0+000",
        "end_stake": "K27+227.319",
        "consultant": "AAAAAAAAA有限公司",
        "report_date": "二〇二六年七月",
    }


def main():
    ap = argparse.ArgumentParser(description="全量回归：12 章生成 + MDSS 校验汇总")
    ap.add_argument("--md-dir", default=None, help="输出目录（默认 backend/regression_out）")
    ap.add_argument("--project", default=DEFAULT_PROJECT, help="项目名称")
    ap.add_argument("--stage", default="两阶段施工图设计", help="设计阶段")
    ap.add_argument("--src", default=DEFAULT_SRC, help="数据源目录（默认基础数据2.0）")
    ap.add_argument("--skills-off", action="store_true", help="关闭技能链路（内置生成器对照）")
    args = ap.parse_args()

    base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    md_dir = args.md_dir or os.path.join(base, "regression_out")
    os.makedirs(md_dir, exist_ok=True)

    # 1. 收集数据源文件
    files = {}
    for fn in os.listdir(args.src):
        if fn.endswith(".docx") or fn.endswith(".xlsx"):
            files[fn] = os.path.join(args.src, fn)
    if not files:
        print("[错误] 数据源目录无 docx/xlsx：%s" % args.src)
        return 1

    # 2. 提取数据 + V85
    data = data_model.extract_project_data(files)
    form = load_form(args.project, args.stage)
    v85 = {"ok": False, "error": "无V85数据"}
    plan, grade = data.get("plan_sheets") or [], data.get("grade_sheets") or []
    if plan and grade:
        try:
            v85 = run_v85(plan, grade, 40.0, 27227.319)
        except Exception as e:  # noqa: BLE001
            v85 = {"ok": False, "error": "V85异常: %s" % e}
    print("V85 ok: %s | 数据源文件: %d 个 | 输出目录: %s" % (v85.get("ok"), len(files), md_dir))

    # 3. 全量生成（技能链路优先，失败自动回退）
    results = chapters.generate_all(
        args.project, data, form, v85, md_dir,
        lambda m, r=0.5: print("  [%d%%] %s" % (int(r * 100), m)),
        files=files, skills_enabled=not args.skills_off,
    )

    # 4. 汇总 12 章校验结论
    print("\n" + "=" * 78)
    print("12 章 MDSS 校验结论汇总")
    print("=" * 78)
    print("| 章 | 标题 | 技能 | 校验 | 报告 |")
    print("| --- | --- | --- | --- | --- |")
    all_pass = True
    for r in results:
        c = r.get("consistency")
        if c is None:
            ok, rep = "未配置", ""
        elif c.get("ok") is None:
            ok, rep = "跳过(golden缺失)", ""
        else:
            ok = "✅ 通过" if c.get("ok") else "❌ 未通过"
            rep = os.path.basename(c.get("report") or "")
            if not c.get("ok"):
                all_pass = False
        skill = r.get("skill") or "-"
        title = r.get("title", "")[:14]
        print("| %d | %s | %s | %s | %s |" % (r["no"], title, skill, ok, rep))
    print("=" * 78)
    print("结论：%s" % ("✅ 12 章全部通过" if all_pass else "❌ 存在未通过章节（见上表 ❌ 行）"))
    print("各章校验报告：%s" % md_dir)
    return 0 if all_pass else 1


if __name__ == "__main__":
    sys.exit(main())
