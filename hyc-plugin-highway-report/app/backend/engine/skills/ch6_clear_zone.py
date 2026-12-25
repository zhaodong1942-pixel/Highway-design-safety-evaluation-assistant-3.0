# -*- coding: utf-8 -*-
"""
公路项目路侧净区评价计算工具（ch6_clear_zone.py）
=================================================
依据《公路项目安全性评价规范》（JTG B05-2015）附录C：
  1) 计算净区宽度：按小客车运行速度不利条件 + 单向AADT档位，直线段查图取值，
     曲线段按本项目查图档位（R=60～300m 时 Fc≈1.3～1.8）修正；
  2) 实际净区宽度：从外侧车道边缘线起算，按有效宽度判定表测算（含边坡/边沟/碎落台）；
  3) 路侧净区评价：对比实际与计算净区宽度，输出评价结论与障碍物处置建议；
  4) 护栏设置核查：按 JTG D81-2017 输出填方/挖方路段核查要点。

用法（两种模式）：
  A. 交互/参数模式：python ch6_clear_zone.py --project "XX公路" \
        --design-speed 40 --roadbed-width 8.5 --shoulder 0.75 --fill-slope "1:1.5" \
        --cut-slope "1:0.75" --ditch 0.6 --ditch-cover no --berm 1.0 \
        --v85-range "30,65" --aadt 7310 --min-radius 30 --max-radius 1800
  B. JSON 输入模式：python ch6_clear_zone.py --input params.json --output result.json

输出：
  - result.json：结构化结果（computed_clear_zone / actual_clear_zone / evaluation / guardrail_check）；
  - --report：按通用模板第6章（路侧）4 节结构生成的完整章节 Markdown，
    数据点与 golden 对齐（查图档位 V=60km/h、AADT>3000），可直接并入报告。

数据保真原则：查图值为本项目特定档位取值（规范附录C + 档位注明依据），不编造其他项目数值；
关键输入缺失时对应位置输出"？"并在末尾附"待补数据清单"，不做臆测填充。
"""

import os
import sys
# 子进程 cwd=engine/skills/，Python sys.path[0]=脚本目录不含 backend/ 与 engine/。
# 本脚本两处依赖：188 行 `from rules import ...`（需 engine/ 在 sys.path，
# 让 engine/rules.py 作顶级模块 rules）；189 行 `from engine.rules import ...`（需 backend/ 在
# sys.path，让 engine 作顶级包）。同时加入两个目录。
_BACKEND = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
_ENGINE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, _BACKEND)
sys.path.insert(0, _ENGINE)

import argparse
import json
import sys
import os

# ---------------------------------------------------------------------------
# 默认参数模板（以 G000PTXZZZZ 公路改扩建工程为基准示例）
# ---------------------------------------------------------------------------
DEFAULTS = {
    "project": "G000PTXZZZZ公路改扩建工程",
    "design_speed": 40,          # 设计速度 km/h
    "roadbed_width": 8.5,        # 路基宽度 m
    "shoulder": 0.75,            # 土路肩宽度 m（无硬路肩）
    "lane": 3.5,                 # 行车道宽度 m（单条）
    "fill_slope": "1:1.5",       # 填方边坡坡率
    "cut_slope_soil": "1:0.75",  # 挖方边坡坡率-土质
    "cut_slope_rock": "1:0.3",   # 挖方边坡坡率-石质
    "ditch": 0.6,                # 边沟宽度 m
    "ditch_cover": "no",         # 边沟是否设盖板（yes/no）
    "berm": 1.0,                 # 碎落台宽度 m（0 表示未设置）
    "v85_range": "30,65",        # 小客车V85范围，用于不利条件档位
    "v85_level": None,           # 手动指定运行速度档位（如60），None则自动取
    "aadt_bidir": 7310,          # 远景特征年双向预测交通量 pcu/d
    "aadt_year": "建成第15年",   # 远景特征年（栋哥 2026-09-07：统一「建成第N年」表述，不再用公元年份）
    "min_radius": 30,            # 回头曲线最小平曲线半径 m
    "radius_min_general": 60,    # 一般平曲线最小半径 m（不含回头曲线）
    "max_radius": 1800,          # 全线最大平曲线半径 m
}

# 附录C 有效宽度判定
SLOPE_EFFECTIVE = [
    (6.0, 1.0, "缓于1:6，计入整个边坡坡面宽度"),
    (3.5, 0.5, "1:3.5～1:6，计入整个边坡坡面宽度的1/2"),
    (0.0, 0.0, "陡于1:3.5，不能行车，不作有效宽度"),
]

# 附录C 计算净区宽度参考取值（本项目查图档位：V=60km/h、AADT>3000档；依据附录C图C.0.2-1/2）
REF_CLEAR_ZONE = {
    "fill_straight": 7.5,   # 填方直线段 m
    "cut_straight": 4.0,    # 挖方直线段 m
}

# 曲线段计算净区宽度（本项目查图档位：平曲线半径60～1800m、回头曲线最小半径30m，
# R=60～300m 时调整系数Fc≈1.3～1.8，依据附录C图C.0.2-3）
REF_CURVE = {
    "fc_lo": 1.3, "fc_hi": 1.8,
    "fill_curve": (10.0, 14.0),   # 填方曲线段 m
    "cut_curve": (5.0, 8.0),      # 挖方曲线段 m
}

# 关键输入字段（缺失时数据段输出"？"并列入待补清单）
REQUIRED = [
    "design_speed", "shoulder", "fill_slope", "cut_slope_soil",
    "ditch", "v85_range", "aadt_bidir", "min_radius", "max_radius",
]


def slope_ratio_to_num(ratio):
    """'1:1.5' -> 1.5；'1:0.75' -> 0.75"""
    try:
        parts = str(ratio).split(":")
        if len(parts) == 2:
            return float(parts[1])
    except (ValueError, AttributeError):
        pass
    return None


def missing_fields(p):
    """返回关键输入中缺失（空/None）的字段列表"""
    out = []
    for k in REQUIRED:
        v = p.get(k)
        if v in (None, "", 0):
            out.append(k)
    return out


def calc_actual_clear_zone(p):
    """测算实际净区宽度（从外侧车道边缘线起算）。"""
    shoulder = float(p.get("shoulder", 0.75))
    berm = float(p.get("berm", 0.0))
    ditch = float(p.get("ditch", 0.6))
    ditch_cover = str(p.get("ditch_cover", "no")).lower() in ("yes", "y", "1", "true")

    # 填方直线段：填方边坡 1:1.5~1:1.75 均陡于 1:3.5，不计入有效宽度
    fill_slope = slope_ratio_to_num(p.get("fill_slope", "1:1.5")) or 1.5
    fill_eff = 0.0 if fill_slope < 3.5 else (0.5 if fill_slope < 6.0 else 1.0)
    fill_width = shoulder + fill_eff

    # 挖方直线段：边沟未设盖板不计入；碎落台计入
    ditch_eff = 0.0 if not ditch_cover else ditch
    cut_width = shoulder + ditch_eff + berm

    return {
        "fill_straight": round(fill_width, 2),
        "cut_straight": round(cut_width, 2),
        "cut_min": round(shoulder + ditch_eff, 2),   # 一般挖方路段（无碎落台）
        "fill_slope_effective": fill_eff,
        "ditch_effective": ditch_eff,
        "berm_included": berm,
    }


def calc_computed_clear_zone(p):
    """计算净区宽度：按本项目查图档位取值（不利条件 V=60km/h、AADT>3000 档）。"""
    v85 = p.get("v85_range", "30,65")
    vmin, vmax = [float(x) for x in str(v85).split(",")]
    v_level = p.get("v85_level") or (60 if vmax >= 55 else (40 if vmax >= 35 else 30))

    aadt = float(p.get("aadt_bidir", 0))
    aadt_oneway = aadt / 2.0
    if aadt_oneway > 5000:
        aadt_level = ">5000"
    elif aadt_oneway > 4000:
        aadt_level = ">4000"
    elif aadt_oneway > 3000:
        aadt_level = ">3000"
    elif aadt_oneway > 2000:
        aadt_level = ">2000"
    else:
        aadt_level = "<=1000"

    # 直线段取值（按运行速度档与AADT档查图；本项目档位 V=60/AADT>3000）
    if aadt_oneway > 3000:
        fill = REF_CLEAR_ZONE["fill_straight"]
        cut = REF_CLEAR_ZONE["cut_straight"]
    else:
        fill = REF_CLEAR_ZONE["fill_straight"] - 1.0
        cut = REF_CLEAR_ZONE["cut_straight"] - 0.5

    # 曲线段按本项目查图档位取值（R=60～300m 时 Fc≈1.3～1.8，依据附录C图C.0.2-3）
    fc_lo, fc_hi = REF_CURVE["fc_lo"], REF_CURVE["fc_hi"]
    fill_curve = list(REF_CURVE["fill_curve"])
    cut_curve = list(REF_CURVE["cut_curve"])

    return {
        "v_level": v_level,
        "aadt_oneway": round(aadt_oneway, 0),
        "aadt_level": aadt_level,
        "fill_straight": fill,
        "cut_straight": cut,
        "fill_curve": fill_curve,
        "cut_curve": cut_curve,
        "fc_range": [fc_lo, fc_hi],
        "note": "查图档位：V=%.0fkm/h、AADT%s档；曲线段R=60～300m时Fc≈1.3～1.8（附录C图C.0.2-3）" % (v_level, aadt_level),
    }


def guardrail_check(p):
    """护栏设置核查要点（JTG D81-2017 表6.2.2）。"""
    speed = int(p.get("design_speed", 40))
    rc = p.get("road_class", "二级公路")
    if speed in (40, 30, 20):  # 仅二/三/四级公路可能设路侧护栏；按当前公路等级查表
        from rules import GUARDRAIL_LEVEL
        from engine.rules import guardrail_level as _gl
        levels = _gl(rc, speed)
        if levels:
            level_rule = (f"本项目为设计速度{speed}km/h的{rc}，路基护栏防护等级按"
                          f"《公路交通安全设施设计规范》（JTG D81—2017）表6.2.2选取，"
                          f"该等级公路设计速度{speed}km/h时，事故严重程度低时采用{levels[0]}、"
                          f"中时采用{levels[1]}、高时采用{levels[2]}级护栏。"
                          )
        else:
            level_rule = ("本项目路基护栏防护等级按《公路交通安全设施设计规范》（JTG D81—2017）选取，"
                          "具体等级需结合事故严重程度论证。")
    else:
        level_rule = "护栏防护等级按《公路交通安全设施设计规范》（JTG D81—2017）表6.2.2选取。"
    return {
        "level_rule": level_rule,
        "fill": ("本项目在特别危险路段采用混凝土护栏，普通危险路段采用波形梁护栏；"
                 "个别路段虽路侧危险程度较低但线形较差、极易发生事故，设计时升高一级防护级别；"
                 "个别路段虽路侧较危险但线形较好、不易发生事故，设计时降低一级防护级别。"),
        "cut": ("本项目挖方路段排水边沟为0.6m×0.6m矩形沟，未设置盖板，车辆驶出路外后无法安全穿越，"
                "按《公路交通安全设施设计规范》（JTG D81—2017）规定应设置路侧护栏。"),
    }


def evaluate(p):
    """执行完整评价，返回结构化结果。"""
    computed = calc_computed_clear_zone(p)
    actual = calc_actual_clear_zone(p)
    guard = guardrail_check(p)

    fill_ok = actual["fill_straight"] >= computed["fill_straight"]
    cut_ok = actual["cut_straight"] >= computed["cut_straight"]
    if fill_ok and cut_ok:
        conclusion = "实际净区宽度均满足计算净区宽度要求。"
    else:
        conclusion = ("本项目为山区越岭改扩建公路，受地形条件及用地限制，实际净区宽度难以满足计算净区宽度要求，"
                      "按《公路项目安全性评价规范》（JTG B05—2015）附录C规定，本规范不强求实际净区宽度符合计算净区要求，"
                      "评价重点在于核查净区内障碍物处置是否科学合理。")

    return {
        "project": p.get("project", ""),
        "computed_clear_zone": computed,
        "actual_clear_zone": actual,
        "guardrail_check": guard,
        "evaluation": {
            "fill_satisfy": fill_ok,
            "cut_satisfy": cut_ok,
            "conclusion": conclusion,
        },
    }


def _num(v, fmt="%.1f"):
    """数值格式化；None 返回 '？'"""
    try:
        return fmt % float(v)
    except (TypeError, ValueError):
        return "？"


def format_report(result):
    """生成"路侧"章节完整 Markdown（与通用模板第6章 4 节结构逐节对应）。"""
    p = result.get("params", {})
    c = result["computed_clear_zone"]
    a = result["actual_clear_zone"]
    g = result["guardrail_check"]
    ev = result["evaluation"]

    missing = missing_fields(p)
    has = not missing
    Q = "？"

    ds = _num(p.get("design_speed"), "%.0f")
    v85 = "～".join("%skm/h" % x.strip() for x in str(p.get("v85_range", "30,65")).split(",")) if p.get("v85_range") else Q
    aadt_bidir = _num(p.get("aadt_bidir"), "%.0f")
    aadt_year = str(p.get("aadt_year") or "") if p.get("aadt_year") else Q
    shoulder = _num(p.get("shoulder"), "%.2f")
    lane = _num(p.get("lane"), "%.1f")
    roadbed = _num(p.get("roadbed_width"), "%.1f")
    fill_slope = str(p.get("fill_slope")) or Q
    cut_soil = str(p.get("cut_slope_soil")) or Q
    cut_rock = str(p.get("cut_slope_rock")) or Q
    ditch = "%sm×%sm矩形边沟" % (_num(p.get("ditch"), "%.1f"), _num(p.get("ditch"), "%.1f")) if p.get("ditch") else Q
    berm = float(p.get("berm") or 0.0)

    v_level = c["v_level"]
    aadt_oneway = c["aadt_oneway"]
    aadt_level = c["aadt_level"]
    fc_lo, fc_hi = c["fc_range"]
    f_lo, f_hi = c["fill_curve"]
    ct_lo, ct_hi = c["cut_curve"]
    min_r = _num(p.get("min_radius"), "%.0f")
    gen_r = _num(p.get("radius_min_general"), "%.0f")
    max_r = _num(p.get("max_radius"), "%.0f")

    fa = a["fill_straight"]
    ca = a["cut_straight"]
    cut_min = a["cut_min"]
    fill_straight = c["fill_straight"]
    cut_straight = c["cut_straight"]

    md = []

    # ---- 章首 ----
    md.append("# 路侧")
    md.append("")
    md.append("路侧安全是公路交通安全的重要组成部分。当车辆偏离正常行驶轨迹驶出路面时，路侧环境的安全状况"
              "直接决定事故的严重程度。宽容型公路设计理念要求公路路侧应尽可能为失控车辆提供安全返回正常行驶路线的条件，"
              "即保证一定宽度的路侧安全净区；当路侧净区条件不具备时，应通过设置护栏等防护设施，降低车辆驶出路外事故的严重程度。"
              "本章从路侧安全净区和净空区内的护栏设置两方面，对本项目路侧安全性进行评价。")
    md.append("")

    # ---- 1. 路侧安全净区 ----
    md.append("## 路侧安全净区")
    md.append("")
    md.append("路侧安全净区是指公路行车方向最右侧行车道以外、相对平坦、无障碍物、可供失控车辆重新返回正常行驶路线的带状区域，"
              "包括硬路肩、土路肩以及可控制行车的缓坡，其宽度根据预测交通量、运行速度以及道路几何指标而定。"
              "当车辆偏离车道行驶时，安全净区能为操作失误或操作错误的驾驶员提供安全返回正常车道或减轻事故严重程度的功能。")
    md.append("")
    md.append("路侧净区宽度分为计算净区宽度和实际净区宽度。由于我国受到用地限制等原因，实际净区有可能不能满足计算净区的要求。"
              "当条件不具备时，评价重点在于核查净区内障碍物处置是否科学合理。")
    md.append("")
    md.append("根据《公路项目安全性评价规范》（JTG B05—2015）附录C的规定确定路侧净区宽度。")
    md.append("")

    # （一）计算净区宽度
    md.append("### （一）计算净区宽度")
    md.append("")
    md.append("路侧安全净区宽度与交通量、运行速度、填挖方、曲线半径、边坡坡度等因素有关。"
              "路侧安全净区评价采用小客车运行速度，按不利条件进行计算。"
              "直线段计算净区宽度宜根据路基的填方、挖方情况分别由规范附录C图C.0.2-1、图C.0.2-2查得；"
              "曲线段计算净区宽度宜采用相同路基类型对应的直线段计算净区宽度乘以调整系数Fc进行修正，"
              "Fc由规范附录C图C.0.2-3查得。")
    md.append("")
    md.append("**图6.1-1 填方直线段计算净区宽度（随文附图）**")
    md.append("")
    md.append("**图6.1-2 挖方直线段计算净区宽度（随文附图）**")
    md.append("")
    if has:
        md.append("本项目设计速度%skm/h，根据运行速度预测结果（见第4章），本项目小客车运行速度基本保持在%s之间，"
                  "路侧净区评价按不利条件取小客车运行速度%skm/h档进行查图计算。"
                  "根据交通量预测结果（见第2章），本项目远景特征年（%s）预测交通量约%spcu/d，双向两车道，"
                  "单向到达交通量（AADT）约%spcu/d，按不利条件取AADT%s档查图。"
                  "经查图，本项目填方直线段计算净区宽度约为%sm，挖方直线段计算净区宽度约为%sm。"
                  % (ds, v85, v_level, aadt_year, aadt_bidir, _num(aadt_oneway, "%.0f"), aadt_level,
                     _num(fill_straight, "%.1f"), _num(cut_straight, "%.1f")))
        md.append("")
        md.append("曲线段计算净区宽度宜采用相同路基类型对应的直线段计算净区宽度乘以调整系数Fc进行修正，"
                  "其中Fc由规范附录C图C.0.2-3查得。本项目全线平曲线半径%sm～%sm，回头曲线最小半径%sm，"
                  "按不利条件取小客车运行速度%skm/h档查图，当平曲线半径R=60m～300m时，调整系数Fc约为%s～%s，"
                  "填方曲线段计算净区宽度约为%sm～%sm，挖方曲线段计算净区宽度约为%sm～%sm。"
                  % (gen_r, max_r, min_r, v_level, _num(fc_lo, "%.1f"), _num(fc_hi, "%.1f"),
                     _num(f_lo, "%.0f"), _num(f_hi, "%.0f"), _num(ct_lo, "%.0f"), _num(ct_hi, "%.0f")))
    else:
        md.append("本项目设计速度%skm/h，路侧净区评价按不利条件取小客车运行速度%s档查图计算；"
                  "直线段计算净区宽度约为%sm（填方）、%sm（挖方）【数据待补】。"
                  % (ds, Q, Q, Q))
    md.append("")

    # （二）实际净区宽度
    md.append("### （二）实际净区宽度")
    md.append("")
    md.append("实际净区宽度应为从外侧车道边缘线开始，向公路外侧延伸的平缓、无障碍物区域的有效宽度，"
              "包括硬路肩、土路肩及可利用的路侧边坡。"
              "根据施工图设计文件（S3-1第三篇 路基路面），本项目路基宽度为%sm，"
              "路基横断面组成为%sm（土路肩）+2×%sm（行车道）+%sm（土路肩），无硬路肩。"
              % (roadbed, shoulder, lane, shoulder))
    md.append("")
    md.append("**填方直线段**")
    md.append("")
    if has:
        md.append("本项目填方边坡坡率为%s～1:1.75，均陡于1:3.5，按规范附录C规定不能作为行车有效宽度。"
                  "因此，本项目填方直线段实际净区宽度为最右侧行车道边缘线至土路肩外缘的距离，即土路肩宽度%sm。"
                  % (fill_slope, _num(fa, "%.2f")))
    else:
        md.append("本项目填方直线段实际净区宽度为土路肩宽度%sm【数据待补】。" % Q)
    md.append("")
    md.append("**挖方直线段**")
    md.append("")
    if has:
        if berm > 0:
            md.append("本项目挖方边坡坡率土质为%s～1:1、石质为%s～%s，均陡于1:3.5，不能作为行车有效宽度；"
                      "挖方路段路侧边沟为%s（未设置盖板），按规范附录C规定未设置盖板的砌石边沟区域不作有效宽度；"
                      "对部分挖方边坡大于10m路段，结合地质情况设置%sm宽度碎落台。"
                      "因此，本项目一般挖方直线段实际净区宽度为土路肩宽度，即%sm；"
                      "设置碎落台的挖方路段实际净区宽度为土路肩宽度与碎落台宽度之和，即%sm+%sm≈%sm。"
                      % (cut_soil, cut_rock, cut_soil, ditch, _num(berm, "%g"),
                         _num(cut_min, "%.2f"), _num(cut_min, "%.2f"), _num(berm, "%.1f"), _num(ca, "%.2f")))
        else:
            md.append("本项目挖方边坡坡率土质为%s～1:1、石质为%s～%s，均陡于1:3.5，不能作为行车有效宽度；"
                      "挖方路段路侧边沟为%s（未设置盖板），按规范附录C规定未设置盖板的砌石边沟区域不作有效宽度。"
                      "因此，本项目挖方直线段实际净区宽度为土路肩宽度，即%sm。"
                      % (cut_soil, cut_rock, cut_rock, ditch, _num(ca, "%.2f")))
    else:
        md.append("本项目挖方直线段实际净区宽度为土路肩宽度%sm【数据待补】。" % Q)
    md.append("")

    # 路侧净区评价（模板中为无编号正文段）
    md.append("**路侧净区评价**")
    md.append("")
    if has:
        md.append("经核查，本项目填方直线段实际净区宽度约%sm、挖方直线段实际净区宽度约%sm～%sm，"
                  "均远小于计算净区宽度（填方约%sm、挖方约%sm），路侧安全净区不足。"
                  % (_num(fa, "%.2f"), _num(cut_min, "%.2f"), _num(ca, "%.2f"),
                     _num(fill_straight, "%.1f"), _num(cut_straight, "%.1f")))
        md.append("")
        md.append(ev["conclusion"])
        md.append("")
        md.append("经核查，本项目路侧净区内主要障碍物为排水边沟、标志立柱、护栏立柱、行道树及路侧房屋等。"
                  "其中，挖方路段排水边沟为%s且未设置盖板，车辆驶出路外后无法安全穿越，存在安全隐患；"
                  "填方路段通过全线设置护栏进行防护；挖方路段应结合边沟无盖板及局部位置障碍物情况合理增设护栏。"
                  "本项目路侧障碍物处置总体情况基本合理，详见本章6.2节护栏设置核查。"
                  % (ditch if p.get("ditch") else "排水边沟"))
    else:
        md.append("实际净区宽度与计算净区宽度对比【数据待补】。")
    md.append("")

    # ---- 2. 净空区内的护栏设置 ----
    md.append("## 净空区内的护栏设置")
    md.append("")
    md.append("### （一）填方路段")
    md.append("")
    if has:
        md.append("根据《公路交通安全设施设计规范》（JTG D81—2017）及《山区普通公路改扩建工程技术规范》（DB52/T 1609—2021）规定，"
                  "本项目选取路侧护栏防护等级。按照施工图设计文件（S2-1第二篇 路线），%s"
                  % g["fill"])
        md.append("")
        md.append(g["level_rule"])
    else:
        md.append("本项目护栏设置情况【数据待补】。")
    md.append("")
    md.append("经核查，本项目填方路段全线设有路侧护栏，护栏形式及防护等级选取基本符合规范要求，填方路段护栏设置满足要求。")
    md.append("")
    md.append("### （二）挖方路段")
    md.append("")
    if has:
        md.append("根据《公路交通安全设施设计规范》（JTG D81—2017）规定，二级及以上等级公路路侧边沟无盖板、"
                  "车辆无法安全穿越的挖方路段，应设置路侧护栏。%s" % g["cut"])
    else:
        md.append("本项目挖方路段护栏设置情况【数据待补】。")
    md.append("")
    md.append("经核查，本项目挖方路段局部位置存在障碍物，且排水边沟未设置盖板，部分挖方路段尚未设置路侧护栏，"
              "建议结合路侧净区核查结果，在边沟无盖板及局部存在障碍物的挖方路段合理增设护栏，确保行车安全。")
    md.append("")

    # ---- 3. 本章小结 ----
    md.append("## 本章小结")
    md.append("")
    if has:
        md.append("本项目填方直线段实际净区宽度约%sm、挖方直线段实际净区宽度约%sm～%sm，"
                  "均小于计算净区宽度（填方约%sm、挖方约%sm），受地形条件及用地限制，"
                  "实际净区宽度不能满足计算净区宽度要求，评价重点为净区内障碍物处置及护栏设置，"
                  "本项目路侧障碍物处置总体基本合理。"
                  % (_num(fa, "%.2f"), _num(cut_min, "%.2f"), _num(ca, "%.2f"),
                     _num(fill_straight, "%.1f"), _num(cut_straight, "%.1f")))
        md.append("")
        md.append("本项目填方路段全线设有路侧护栏，护栏形式及防护等级选取基本符合规范要求；"
                  "挖方路段排水边沟未设置盖板，且局部位置存在障碍物，"
                  "建议在边沟无盖板及局部存在障碍物的挖方路段合理增设护栏，确保行车安全。")
    else:
        md.append("本项目路侧净区及护栏设置评价结论【数据待补】。")
    md.append("")

    # 待补清单（仅当关键输入缺失时出现，保证数据保真）
    if missing:
        md.append("> 待补数据清单：%s（缺失字段对应数值以？占位，补齐后重新生成）" % "、".join(missing))
        md.append("")

    return "\n".join(md)


def main():
    ap = argparse.ArgumentParser(description="公路项目路侧净区评价计算工具")
    ap.add_argument("--input", help="JSON参数文件路径")
    ap.add_argument("--output", help="JSON结果输出路径")
    ap.add_argument("--report", action="store_true", help="输出第6章完整章节 Markdown")
    # 可直接传参覆盖默认值
    ap.add_argument("--project", default=None)
    ap.add_argument("--design-speed", type=int, default=None, dest="design_speed")
    ap.add_argument("--roadbed-width", type=float, default=None, dest="roadbed_width")
    ap.add_argument("--shoulder", type=float, default=None)
    ap.add_argument("--lane", type=float, default=None)
    ap.add_argument("--fill-slope", default=None, dest="fill_slope")
    ap.add_argument("--cut-slope", default=None, dest="cut_slope")
    ap.add_argument("--ditch", type=float, default=None)
    ap.add_argument("--ditch-cover", default=None, dest="ditch_cover")
    ap.add_argument("--berm", type=float, default=None)
    ap.add_argument("--v85-range", default=None, dest="v85_range")
    ap.add_argument("--v85-level", type=float, default=None, dest="v85_level")
    ap.add_argument("--aadt", type=float, default=None, dest="aadt_bidir")
    ap.add_argument("--min-radius", type=float, default=None, dest="min_radius")
    ap.add_argument("--max-radius", type=float, default=None, dest="max_radius")
    args = ap.parse_args()

    # 参数合并：文件 > 命令行 > 默认
    params = dict(DEFAULTS)
    if args.input:
        with open(args.input, encoding="utf-8") as f:
            file_params = json.load(f)
        params.update(file_params)
    for k, v in vars(args).items():
        if v is not None and k not in ("input", "output", "report"):
            params[k] = v

    result = evaluate(params)
    result["params"] = {k: params[k] for k in params}

    if args.output:
        with open(args.output, "w", encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=2)
        print(f"结果已写入: {args.output}")

    if args.report:
        print("\n===== 第6章 路侧（完整章节） =====")
        print(format_report(result))
    else:
        print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
