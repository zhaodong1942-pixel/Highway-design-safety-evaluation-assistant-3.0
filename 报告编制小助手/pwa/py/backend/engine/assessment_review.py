"""生成前资料检查与 V85 计算记录导出。"""
import math
import os
import json
from bisect import bisect_right
from collections import defaultdict

from . import v85_engine
from . import reliability
from .rules import V85_INIT


def preflight(data, form=None):
    """检查解析结果和表单合并后的输入，不推断未提供的工程参数。"""
    values = dict(data)
    values.update({k: v for k, v in (form or {}).items() if v is not None and str(v).strip()})
    issues = []

    def add(level, field, message, chapters):
        issues.append(dict(level=level, field=field, message=message, chapters=chapters))

    for field, label in (("project_name", "项目名称"), ("road_class", "公路等级")):
        if not values.get(field):
            add("warning", field, label + "尚未填写或识别", [1, 2, 3, 11])
    try:
        speed = float(values.get("design_speed"))
        valid_speed = math.isfinite(speed) and speed.is_integer() and int(speed) in V85_INIT
    except (TypeError, ValueError, OverflowError):
        valid_speed = False
    if not valid_speed:
        add("warning", "design_speed", "设计速度缺失或不在 V85 支持档位内，请核实，现有计算可能使用默认档位", [4, 12])
    elif int(speed) in (20, 30):
        add("warning", "design_speed", "20/30 km/h 的 V85 初始参数为项目外推值，请专业复核", [4, 12])
    if any(label in str(values.get("road_class") or "") for label in ("高速", "一级")):
        add("warning", "road_class", "当前协调性分级采用二、三级公路阈值，请复核本项目适用性", [4, 12])
    if not values.get("end_stake") and not values.get("route_length"):
        add("warning", "route_length", "缺少终点桩号或路线全长，无法确定 V85 范围", [4, 12])
    for field, label, parser in (("plan_sheets", "直线曲线转角表", v85_engine.parse_horizontal_rows),
                                 ("grade_sheets", "纵坡竖曲线表", v85_engine.parse_vertical_rows)):
        sheets = values.get(field) or []
        if not sheets:
            add("warning", field, "未识别" + label, [4, 12])
            continue
        try:
            from parser.xlsx_parser import merge_sheet_rows
            rows = merge_sheet_rows(sheets)
            records = parser(rows)
            if not records:
                add("warning", field, label + "未解析出有效记录，请核对表头和数据", [4, 12])
            elif field == "grade_sheets" and any(r.get("grade") is None for r in records):
                add("warning", field, "纵坡表存在未识别坡度，计算可能按零坡度处理", [4, 12])
        except (ValueError, TypeError, KeyError, IndexError, AttributeError):
            add("warning", field, label + "解析异常，请核对表格", [4, 12])
    for field, label, chapter in (("bridges", "桥梁", 7), ("tunnels", "隧道", 8), ("junctions", "平交", 9)):
        if not values.get(field):
            add("info", field, "未识别" + label + "明细，请确认项目是否涉及", [chapter])
    return {"issues": issues, "warning_count": sum(i["level"] == "warning" for i in issues),
            "applicability": reliability.assess(data, form)}


def v85_trace(result, files, form, data=None):
    """保留引擎实际使用的参数、逐单元结果及公式说明。"""
    trace = {"model": "V85", "reference": "JTG B05—2015 附录B.4（项目内置模型）",
             "sources": [os.path.basename(str(name)) for name in files],
             "form": dict(form), "ok": bool(result.get("ok")), "error": result.get("error"),
             "parameters": result.get("params"), "directions": {}}
    trace["input_sheets"] = {
        key: [{"file": sheet.get("source_file"), "sheet": sheet.get("sheet")}
              for sheet in (data or {}).get(key, [])]
        for key in ("plan_sheets", "grade_sheets")}
    plan_rows, grade_rows = defaultdict(list), defaultdict(list)
    for sheet in (data or {}).get("plan_sheets", []):
        for i, row in enumerate(sheet.get("rows") or [], 1):
            if row:
                plan_rows[str(row[0]).strip()].append(
                    {"file": sheet.get("source_file"), "sheet": sheet.get("sheet"), "row": i})
    for sheet in (data or {}).get("grade_sheets", []):
        for i, row in enumerate(sheet.get("rows") or [], 1):
            if len(row) > 1:
                try:
                    stake = v85_engine.parse_stake(str(row[1]).strip())
                except ValueError:
                    continue
                if stake is not None:
                    grade_rows[stake].append({"file": sheet.get("source_file"),
                                              "sheet": sheet.get("sheet"), "row": i})
    boundaries = defaultdict(list)
    for curve in result.get("curves", []):
        for point in (curve.get("zh"), curve.get("hz")):
            if point is not None:
                boundaries[point].extend(plan_rows.get(curve.get("jd"), []))
    stakes = sorted(s["p"] for s in result.get("stakes", []))

    def sources(unit):
        start, end = unit["p0"], unit["p1"]
        grade_refs = []
        index = max(0, bisect_right(stakes, start) - 1)
        while index < len(stakes) and stakes[index] < end:
            grade_refs.extend(grade_rows.get(stakes[index], []))
            index += 1
        return {"plan_boundary_rows": boundaries.get(start, []) + boundaries.get(end, []),
                "grade_start_rows": grade_refs}
    for direction, key in (("上行", "recs_up"), ("下行", "recs_dn")):
        trace["directions"][direction] = [
            {"start_m": r["u"]["p0"], "end_m": r["u"]["p1"], "kind": r["u"]["kind"],
             "radius_m": r["u"].get("R"), "grade_percent": r["u"].get("grade"),
             "vehicle": r["typ"], "input_kmh": r["v0"], "mid_kmh": r.get("vm"),
             "output_kmh": r["v1"], "formula": r["formula"], "calculation": r["note"],
             "source_rows": sources(r["u"])}
            for r in result.get(key, [])]
    trace["limitations"] = "行号为原表从 1 起的行号，边界及纵坡起点按桩号或交点号匹配，可能有多个候选。30/20 档为项目外推值，需人工复核。"
    return trace


def save_v85_trace(root, result, files, form, data):
    """将本次生成使用的计算记录保存在项目目录。"""
    with open(os.path.join(root, "v85_trace.json"), "w", encoding="utf-8") as f:
        json.dump(v85_trace(result, files, form, data), f, ensure_ascii=False, indent=2)
