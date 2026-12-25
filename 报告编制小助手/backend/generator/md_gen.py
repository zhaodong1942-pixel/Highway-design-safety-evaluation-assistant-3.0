# -*- coding: utf-8 -*-
"""全文 md 汇总：封面说明 + 目录 + 各章拼接"""
import os


def build_full_md(project_name, chapters, out_path, report_date="", stage="", consultant=""):
    """chapters: [{no, title, md, ...}] 按章节顺序"""
    lines = []
    lines.append("# %s" % project_name)
    lines.append("")
    if stage:
        lines.append("（%s安全性评价报告）" % stage)
        lines.append("")
    lines.append("> **文件说明**：本文件为《%s》第1章～第%d章完整整合版，"
                  "由各分章节成果按章节顺序汇总而成，内容连续，可直接用于审阅与交付。" % (project_name, len(chapters)))
    if report_date:
        lines.append(">")
        lines.append("> **编写日期**：%s" % report_date)
    lines.append(">")
    lines.append("> **编写依据**：《公路项目安全性评价规范》（JTG B05—2015）及本项目设计文件等。")
    lines.append("")
    lines.append("---")
    lines.append("")
    lines.append("## 目录")
    lines.append("")
    for ch in chapters:
        lines.append("- [%s %s](#%s)" % (ch["no"], ch["title"], ch["title"].replace("：", "").replace(" ", "-")))
    lines.append("")
    lines.append("---")
    lines.append("")
    for ch in chapters:
        lines.append(ch["md"])
        lines.append("")
    with open(out_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    return out_path
