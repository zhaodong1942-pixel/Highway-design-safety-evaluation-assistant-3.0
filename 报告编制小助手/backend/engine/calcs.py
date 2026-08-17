# -*- coding: utf-8 -*-
"""计算函数库：V85（复用 v85_engine）、视距/竖曲线/净区/护栏核查

所有计算以 JTG B05-2015 / JTG D20-2017 模型公式为准。
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import v85_engine as v85

from rules import (STOPPING_SIGHT, MEETING_SIGHT, OVERTAKING_SIGHT,
                   MIN_SPIRAL, MIN_CURVE_LEN, VERTICAL_CURVE,
                   MIN_CURVE_RADIUS, NO_SUPER_RADIUS, MAX_GRADE,
                   COORD_STANDARD, VSD_STANDARD, guardrail_level)


# ============================================================
# 运行速度（第4章 / 第12章附件）
# ============================================================
def run_v85(plan_sheets, grade_sheets, design_speed, end_stake, start_stake=0.0):
    """执行 V85 全流程计算。

    plan_sheets/grade_sheets: data_model 提取的原始 sheets（含 rows）
    返回 dict: {units, recs_up, recs_dn, bad_up, bad_dn, ranges_up, ranges_dn,
                vsd_up, vsd_dn, ok, error}
    """
    result = {"ok": False, "error": None}
    try:
        if not plan_sheets or not grade_sheets:
            result["error"] = "缺少直线曲线转角表或纵坡竖曲线表"
            return result
        # 构造 v85_engine 需要的 rows 结构（从已解析的 sheets 提取）
        zt_rows = plan_sheets[0]["rows"]
        zg_rows = grade_sheets[0]["rows"]

        curves = _parse_zt_rows(zt_rows)
        stakes = _parse_zg_rows(zg_rows)
        if not curves:
            result["error"] = "转角表未解析出主曲线（检查第6列半径与13-17列桩号）"
            return result
        if not stakes:
            result["error"] = "纵坡表未解析出变坡点（检查第2列桩号格式 Kxx+xxx）"
            return result

        segments = v85.build_grade_segments(stakes)
        units = v85.build_units(curves, start_stake, end_stake)
        units = v85.classify_units(units, segments)
        params = _v85_params(design_speed)
        recs_up = v85.run_direction(units, params, "up")
        recs_dn = v85.run_direction(units, params, "down")
        bad_up, ranges_up, vsd_up = v85.evaluate(recs_up, params, "上行")
        bad_dn, ranges_dn, vsd_dn = v85.evaluate(recs_dn, params, "下行")
        result.update({
            "ok": True, "units": units, "curves": curves, "stakes": stakes,
            "recs_up": recs_up, "recs_dn": recs_dn,
            "bad_up": bad_up, "bad_dn": bad_dn,
            "ranges_up": ranges_up, "ranges_dn": ranges_dn,
            "vsd_up": vsd_up, "vsd_dn": vsd_dn,
            "params": params,
        })
    except Exception as e:
        result["error"] = "V85 计算异常：%s" % e
    return result


def _parse_zt_rows(rows):
    """按通用表列索引约定解析转角表 rows（与 v85_engine.parse_horizontal 一致）"""
    curves = []
    for r in rows[2:]:
        if len(r) < 18 or not r[0].strip() or not r[5].strip():
            continue
        try:
            R = float(r[5])
        except (TypeError, ValueError):
            continue
        zh, hz = v85.parse_stake(r[13]), v85.parse_stake(r[17])
        if zh is None or hz is None:
            continue
        curves.append({
            "jd": r[0].strip(), "R": R,
            "ls1": float(r[6]) if r[6].strip() else 0,
            "ls2": float(r[7]) if r[7].strip() else 0,
            "zh": zh, "hy": v85.parse_stake(r[14]), "qz": v85.parse_stake(r[15]),
            "yh": v85.parse_stake(r[16]), "hz": hz, "L": hz - zh,
        })
    curves.sort(key=lambda c: c["zh"])
    return curves


def _parse_zg_rows(rows):
    """按通用表列索引约定解析纵坡表 rows（与 v85_engine.parse_vertical 一致）"""
    import re as _re
    stakes = []
    i = 1
    while i < len(rows):
        row = rows[i]
        if len(row) < 3 or not _re.match(r"K\d+\+", str(row[1]).strip()):
            i += 1
            continue
        p = v85.parse_stake(row[1])
        grade = None
        if i + 1 < len(rows):
            nxt = rows[i + 1]
            if len(nxt) >= 10:
                for g in (nxt[7], nxt[8]):
                    if g is not None and str(g).strip():
                        try:
                            grade = float(g)
                            break
                        except (TypeError, ValueError):
                            pass
        stakes.append({"p": p, "grade": grade})
        i += 2
    stakes.sort(key=lambda s: s["p"])
    return stakes


def _v85_params(design_speed):
    from rules import V85_INIT
    ds = int(design_speed) if design_speed else 40
    ds = ds if ds in V85_INIT else 40
    p = V85_INIT[ds]
    return {"小": dict(p["small"], V0=p["small"]["v0"], Ve=p["small"]["ve"],
                       Vmin=p["small"]["vmin"]),
            "大": dict(p["large"], V0=p["large"]["v0"], Ve=p["large"]["ve"],
                       Vmin=p["large"]["vmin"])}


def v85_summary(v85_result, direction="上行"):
    """生成第4章 V85 小结文字"""
    if not v85_result.get("ok"):
        return "运行速度计算未能完成：%s" % v85_result.get("error", "未知错误")
    recs = v85_result["recs_up"] if direction == "上行" else v85_result["recs_dn"]
    ranges = v85_result["ranges_up"] if direction == "上行" else v85_result["ranges_dn"]
    bad = v85_result["bad_up"] if direction == "上行" else v85_result["bad_dn"]
    small = ranges.get("小", {})
    large = ranges.get("大", {})
    txt = ("%s方向：小型车运行速度 %.1f～%.1f km/h，大型车运行速度 %.1f～%.1f km/h。"
           % (direction, small.get("min", 0), small.get("max", 0),
              large.get("min", 0), large.get("max", 0)))
    if bad:
        txt += "相邻路段运行速度协调性不良路段共 %d 处，详见下表。" % len(bad)
    else:
        txt += "相邻路段运行速度协调性良好，无不协调路段。"
    return txt


# ============================================================
# 视距核查（D20-2017 表7.9）
# ============================================================
def sight_standards(design_speed):
    """返回该设计速度下停车/会车/超车视距标准值"""
    ds = int(design_speed) if design_speed else 40
    return {
        "stopping": STOPPING_SIGHT.get(ds, "？"),
        "meeting": MEETING_SIGHT.get(ds, "？"),
        "overtaking": OVERTAKING_SIGHT.get(ds, "？"),
        "min_spiral": MIN_SPIRAL.get(ds, "？"),
        "min_curve_len": MIN_CURVE_LEN.get(ds, ("？", "？")),
    }


def vertical_curve_standards(design_speed):
    """竖曲线最小半径/最小长度（D20-2017 表8.6.1）"""
    ds = int(design_speed) if design_speed else 40
    vc = VERTICAL_CURVE.get(ds)
    if not vc:
        return None
    return {"convex": vc["convex"], "concave": vc["concave"], "len": vc["len"]}


def alignment_standards(design_speed):
    """平面线形标准（D20-2017）"""
    ds = int(design_speed) if design_speed else 40
    return {
        "min_radius": MIN_CURVE_RADIUS.get(ds, ("？", "？")),
        "no_super": NO_SUPER_RADIUS.get(ds, "？"),
        "max_grade": MAX_GRADE.get(ds, "？"),
    }


# ============================================================
# 路侧净区核算（B05-2015 附录C）
# ============================================================
def net_zone_text(data, v85_result=None, traffic_volume=None):
    """生成路侧净区核算说明段落。

    计算净区宽度需按附录C图C.0.2-1/2/3查图，代码无法精确查图，
    输出以基础数据参数核算的实际净区宽度 + 查图占位 '？'。
    """
    ds = data.get("design_speed")
    cross = data.get("cross_section") or "？"
    shoulder = data.get("shoulder_width") or "？"
    fill_slope = data.get("fill_slope")
    cut_slope = data.get("cut_slope")
    ditch = data.get("ditch")

    # 运行速度区间
    speed_range = "？～？"
    if v85_result and v85_result.get("ok"):
        r = v85_result["ranges_up"].get("小", {})
        speed_range = "%.0f～%.0f" % (r.get("min", 0), r.get("max", 0))

    # 实际净区宽度
    fill_actual = "？"
    if shoulder and shoulder != "？":
        try:
            fill_actual = "%sm" % float(shoulder)
        except ValueError:
            pass
    cut_actual = fill_actual
    if fill_actual != "？":
        cut_actual = fill_actual + "（有碎落台路段另计）"

    txt = [
        "本项目设计速度%s km/h，根据运行速度预测结果，本项目小客车运行速度基本保持在%s km/h之间，路侧净区评价按不利条件取小客车运行速度60km/h档进行查图计算。"
        % (ds, speed_range),
        "本项目路基宽度为%s m，路基横断面组成为%s。" % (data.get("roadbed_width", "？"), cross),
        "经核查，本项目填方直线段实际净区宽度约%s、挖方直线段实际净区宽度约%s，"
        "与计算净区宽度（填方约？m、挖方约？m，按《公路项目安全性评价规范》（JTG B05—2015）附录C图C.0.2-1/2/3查得）比较，路侧安全净区不足。"
        "受地形条件及用地限制，实际净区宽度难以满足计算净区宽度要求，评价重点在于核查净区内障碍物处置是否科学合理。"
        % (fill_actual, cut_actual),
    ]
    if fill_slope:
        txt.append("本项目填方边坡坡率为1:%s，均陡于1:3.5，不能作为行车有效宽度。"
                   % fill_slope)
    if cut_slope:
        txt.append("本项目挖方边坡坡率为1:%s，不能作为行车有效宽度；"
                   "对未设置盖板的边沟区域不作有效宽度。" % cut_slope)
    if ditch:
        txt.append("本项目挖方路段路侧边沟为%s（未设置盖板），车辆驶出路外后无法安全穿越，存在安全隐患，应结合障碍物情况合理增设护栏。"
                   % ditch)
    return "\n\n".join(txt)


# ============================================================
# 护栏核查（D81-2017 表6.2.2）
# ============================================================
def guardrail_text(data):
    """生成护栏设置核查段落"""
    road_class = data.get("road_class") or "二级公路"
    ds = data.get("design_speed")
    lv = guardrail_level(road_class, ds)
    if lv:
        low, mid, high = lv
        txt = ("本项目为设计速度%s km/h的%s，路基护栏防护等级按《公路交通安全设施设计规范》（JTG D81—2017）选取，"
               "事故严重程度低时采用%s级、中时采用%s级、高时采用%s级护栏。"
               % (ds, road_class, low, mid, high))
    else:
        txt = ("本项目为设计速度%s km/h的%s，路基护栏防护等级按《公路交通安全设施设计规范》（JTG D81—2017）选取（未匹配到对应防护等级，请人工核查）。"
               % (ds, road_class))
    return txt
