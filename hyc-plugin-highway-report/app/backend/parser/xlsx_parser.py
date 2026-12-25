# -*- coding: utf-8 -*-
"""xlsx 解析：统一输出 rows 结构供引擎使用"""
import re
import openpyxl

# 数据起始行判定：交点号（JD123）或桩号（K12+345，取第 2 列）
_DATA_ROW_RE = re.compile(r"JD\s*\d", re.I)
_STAKE_RE = re.compile(r"^K?\d+\+\d")


def merge_sheet_rows(sheets):
    """多标段（多 sheet）表格合并为单一 rows。

    背景（2026-09-09）：村道改扩建项目的「直线、曲线及转角表」含 3 个 sheet
    （直曲表001/002/003 = 三个连续标段，桩号 16.3~19.0 / 19.2~21.7 / 21.8~22.6 km
    首尾相接不重叠）。全链路此前一律取 sheets[0]，导致**只解析第 1 个标段**——
    平曲线 15 条 vs 实际 36 条，漏判 21 条（58%）。

    合并规则：
      · 第 1 个 sheet **整表保留**（含表头）——单 sheet 项目行为与改前完全一致；
      · 后续 sheet 先定位首个"数据行"（含 JD 号或第 2 列为桩号），跳过其之前的
        表头/标题/列号行，只追加数据区。
    这样既让下游 parser 仍能靠第 1 个 sheet 的表头定位列，又不会重复灌入表头行。
    """
    if not sheets:
        return []
    rows = [list(r) for r in (sheets[0].get("rows") or [])]
    for sh in sheets[1:]:
        sub = sh.get("rows") or []
        start = 0
        for i, r in enumerate(sub):
            hit = any(_DATA_ROW_RE.search(str(v or "")) for v in r)
            if not hit and len(r) > 1:
                hit = bool(_STAKE_RE.match(str(r[1] or "").strip()))
            if hit:
                start = i
                break
        # 定位失败则整表追加（宁可多表头行，也不丢数据）
        rows.extend(list(r) for r in sub[start:])
    return rows


def parse_workbook(path, max_rows=5000):
    """解析 xlsx，返回 [{"sheet": 名称, "rows": [[...], ...]}, ...]

    rows 为原始单元格值列表（strip 后），空行保留以兼容既有列索引约定。
    """
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = []
    for ws in wb.worksheets:
        rows = []
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i >= max_rows:
                break
            rows.append([("" if v is None else str(v).strip()) for v in row])
        out.append({"sheet": ws.title, "rows": rows})
    wb.close()
    return out
