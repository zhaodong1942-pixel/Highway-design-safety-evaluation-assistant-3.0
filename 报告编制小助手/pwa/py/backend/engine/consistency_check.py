# -*- coding: utf-8 -*-
"""第1~3章一致性校验集成（MDSS 配套）。

generate_all 生成第1~3章后自动调用 tools/md_consistency_check.py 与 golden 样例
（提示词版）比对，校验报告写入 md 目录，供生成流程质检与长期回归。

用法（在 chapters.generate_all 尾部调用）：
    from engine.consistency_check import check_ch1_3
    cons = check_ch1_3(merged_path, golden=GOLDEN_CH1_3, allow=CONSISTENCY_ALLOW)
"""
import os
import subprocess
import sys

_TOOL = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
    "tools", "md_consistency_check.py")


def check_ch1_3(merged_md_path, golden=None, allow="", out_report=None,
                ignore_structure=False):
    """对合并后的第1~3章 md 执行一致性校验。

    参数：
        merged_md_path    待检 md 文件路径
        golden            golden 样例路径；None 或不存在则返回未启用
        allow             白名单数据点（逗号分隔）
        out_report        校验报告输出路径；None 则与 merged 同目录（_校验报告.md 后缀）
        ignore_structure  跳过与 golden 的标题结构比对（单章体系固有差异场景）

    返回：
        {"ok": bool|None, "report": str, "error": str|None}
        ok=None 表示未启用（golden 未配置/不存在）
    """
    if not golden or not os.path.exists(golden):
        return {"ok": None, "report": "", "error": None}
    if not os.path.exists(merged_md_path):
        return {"ok": False, "report": "", "error": "待检文件不存在"}
    if not os.path.exists(_TOOL):
        return {"ok": False, "report": "", "error": "校验脚本不存在: %s" % _TOOL}
    out_report = out_report or (os.path.splitext(merged_md_path)[0] + "_校验报告.md")
    cmd = [sys.executable, _TOOL, "--golden", golden,
           "--target", merged_md_path, "--allow", allow, "-o", out_report]
    if ignore_structure:
        cmd.append("--ignore-structure")
    try:
        r = subprocess.run(cmd, capture_output=True, text=True,
                           encoding="utf-8", timeout=120)
        if r.returncode == 0:
            return {"ok": True, "report": out_report, "error": None}
        tail = (r.stdout or "")[-400:] or (r.stderr or "")[-400:]
        return {"ok": False, "report": out_report, "error": "校验未通过：%s" % tail}
    except Exception as e:  # noqa: BLE001
        return {"ok": False, "report": "", "error": "校验执行异常: %s" % e}
