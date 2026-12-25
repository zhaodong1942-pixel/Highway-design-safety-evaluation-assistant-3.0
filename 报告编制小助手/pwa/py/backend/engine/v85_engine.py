#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
公路项目运行速度协调性评价小工具 - 核心计算与评价脚本
================================================================
依据: 《公路项目安全性评价规范》(JTG B05-2015) 附录B.4
      (二级公路/三级公路运行速度预测模型)

功能:
  1. 运行速度计算: 从直线曲线转角表/纵坡竖曲线表(基础数据)解析线形,
     按附录B.4划分分析单元, 双向(上行/下行)×双车型(小型车/大型车)迭代计算V85
  2. 运行速度协调性评价: 按表4.5.1标准自动判定相邻路段协调性好/不良,
     计算速度梯度 |ΔIv|=|Δv85|/L×100 (条文说明公式4-1)
  3. 运行速度与设计速度协调性评价: 差值>20km/h判定为不良
  4. 输出结构化结果: JSON明细 + Markdown报告(表12.1-1参数表/表12.1-2/12.1-3计算表)

用法:
  python v85_coordination_eval.py \
      --zt "S2-4 直线、曲线及转角表.xlsx" \
      --zg "S2-5 纵坡、竖曲线表.xlsx" \
      --design-speed 40 --end-stake 27227.319 \
      --out-dir ./output [--start-stake 0] [--project "项目名称"]

参数:
  --zt            直线曲线转角表 xlsx 路径 (必填)
  --zg            纵坡竖曲线表 xlsx 路径 (必填)
  --design-speed  设计速度 km/h, 支持 80/60/40 (默认40)
  --start-stake   起点桩号 m (默认0)
  --end-stake     终点桩号 m (必填, 如 27227.319)
  --out-dir       输出目录 (默认 ./v85_output)
  --project       项目名称 (报告标题用, 默认"公路项目")

输出:
  v85_result.json          计算明细(单元/上下行/车型/特征点速度)
  v85_calculation_table.md 表12.1-1参数表+表12.1-2/12.1-3计算表
  v85_evaluation.md        协调性评价结论(不良路段清单+结论)
"""
import argparse
import json
import math
import os
import re
import sys
from collections import defaultdict

import openpyxl


# ============================================================
# 1. 参数表 (JTG B05-2015 附录B.4, 表B.4.4-1 ~ B.4.4-4)
# ============================================================
# 按设计速度索引: 80 / 60 / 40 / 30 / 20 (km/h)
# 30/20 档为三/四级公路，规范表B.4.4 未给，按三档规律外推（同 rules.V85_INIT）
PARAMS = {
    80: {
        "小": {"V0": 80.0, "Ve": 105.0, "Vmin": 30.0, "amin": 0.15, "amax": 0.50},
        "大": {"V0": 60.0, "Ve": 75.0,  "Vmin": 15.0, "amin": 0.20, "amax": 0.25},
    },
    60: {
        "小": {"V0": 60.0, "Ve": 85.0,  "Vmin": 30.0, "amin": 0.15, "amax": 0.50},
        "大": {"V0": 40.0, "Ve": 70.0,  "Vmin": 15.0, "amin": 0.20, "amax": 0.25},
    },
    40: {
        "小": {"V0": 40.0, "Ve": 65.0,  "Vmin": 30.0, "amin": 0.15, "amax": 0.50},
        "大": {"V0": 30.0, "Ve": 50.0,  "Vmin": 15.0, "amin": 0.20, "amax": 0.25},
    },
    30: {
        "小": {"V0": 30.0, "Ve": 55.0,  "Vmin": 30.0, "amin": 0.15, "amax": 0.50},
        "大": {"V0": 20.0, "Ve": 40.0,  "Vmin": 15.0, "amin": 0.20, "amax": 0.25},
    },
    20: {
        "小": {"V0": 20.0, "Ve": 45.0,  "Vmin": 20.0, "amin": 0.15, "amax": 0.50},
        "大": {"V0": 15.0, "Ve": 30.0,  "Vmin": 15.0, "amin": 0.20, "amax": 0.25},
    },
}
# 协调性评价标准 (JTG B05-2015 表4.5.1, 二级公路/三级公路)
# 好: |Δv85|<20 且 |ΔIv|≤15 ; 不良: |Δv85|≥20 或 |ΔIv|>15
GOOD_DV85, GOOD_DIV = 20.0, 15.0


# ============================================================
# 2. 工具函数
# ============================================================
def parse_stake(s):
    """桩号 'K12+345.678' -> 12345.678 (m); 失败返回 None"""
    if not s:
        return None
    m = re.match(r"K(\d+)\+([\d.]+)", str(s).strip())
    if not m:
        return None
    return int(m.group(1)) * 1000 + float(m.group(2))


def fmt_stake(v):
    """12345.678 -> 'K12+345.678' (补零对齐)"""
    k = int(v // 1000)
    m_ = v - k * 1000
    return "K%d+%07.3f" % (k, m_)


def fmt_range(p0, p1):
    return "%s～%s" % (fmt_stake(p0), fmt_stake(p1))


# ============================================================
# 3. 基础数据解析 (xlsx)
# ============================================================
def _norm_cell(v):
    """单元格去空白（含全角空格）"""
    return re.sub(r"\s+", "", str(v or ""))


def _locate_qz_col(rows):
    """在表头行中智能定位'曲线中点(QZ)'列索引。
    标准直曲表（多行表头）QZ 列含'曲线中点'；找不到返回 None（回退旧约定）。
    """
    for row in rows[:14]:
        for j, cell in enumerate(row):
            if cell is None:
                continue
            norm = _norm_cell(cell)
            if "曲线中点" in norm and "起点" not in norm and "终点" not in norm:
                return j
    return None


def _locate_Lc_col(rows):
    """在表头行中智能定位'平曲线总长'列索引（7.8.2 小转角/平曲线长度评价对象）。
    ⚠ 2026-09-04 栋哥核查发现：旧约定 Lc_i=9 在本项目直曲表（0-based）
    9=第二切线长T2、10=平曲线总长，导致全表 124 点 Lc 全部错取 T2——
    表5.1-10 七处小偏角全部误判不满足、5.1.6 最短平曲线长度误为 28.5m
    （golden 口径 70.2m）。改为按表头文本定位；找不到再回退 9（旧约定）。
    """
    for row in rows[:14]:
        for j, cell in enumerate(row):
            if cell is None:
                continue
            norm = _norm_cell(cell)
            if "平曲线总长" in norm or ("平曲线长" in norm and "最小" not in norm):
                return j
    return 9


def _locate_grade_cols(rows):
    """定位纵坡表'+/−'纵坡值列：返回 (plus_col, minus_col)；找不到返回 (7, 8) 旧约定"""
    plus = minus = None
    for row in rows[:12]:
        for j, cell in enumerate(row):
            if cell is None:
                continue
            norm = _norm_cell(cell)
            if norm == "+" and plus is None:
                plus = j
            elif norm in ("-", "－") and minus is None:
                minus = j
        if plus is not None and minus is not None:
            break
    return (plus if plus is not None else 7,
            minus if minus is not None else 8)


def parse_horizontal_rows(rows):
    """从转角表 rows（已清洗、去空行）解析主曲线。

    特性（修复 2026-08-19）：
      1. 智能定位 QZ 列（'曲线中点'）→ ZH/HY/QZ/YH/HZ = qz-2..qz+2；
         无关键词时回退旧约定 13~17（兼容老表）
      2. 数据行判据：交点号为 JD+数字（或 JDxx）且第5列（半径）为数字，
         天然跳过标题/表头/列编号行/直线段行
        （2026-09-01 修）交点号允许 **星号前缀**（`*JD3`）：设计文件用 `*`
        标记非标准交点，其中既含**回头曲线**（本项目 5 处，左215°/R=30m，
        正是技术指标表"回头曲线最小半径30m/5处"），也含复曲线/卵形的
        附属交点（JD1a/JD30b…）。原正则「^JD 可选D 数字」不接受 `*` → 24 条曲线
        被整体跳过，导致：①第5章回头曲线统计为 0 处（与第3/10/11章"5处"
        矛盾）②R=30 的最小半径曲线未进入运行速度分析与表5.1-6 半径核查
        （安全隐患级漏检）。jd 保留原始 `*JDx` 字样（下游 ch5_route_eval.py:1053
        渲染时已 `.replace('*','')`）；jd_map 亦须同步放宽，否则附加字段取不到
      3. HZ 缺失 fallback：先取曲线长(第9列) → 再 R×α+Ls1+Ls2 → 再下一条曲线 ZH
    返回: [{jd, R, ls1, ls2, zh, hy, qz, yh, hz, L}, ...] 按 zh 排序
    """
    qz_col = _locate_qz_col(rows)
    if qz_col is not None and qz_col >= 3 and qz_col + 2 < len(rows[0]):
        zh_i, hy_i, qz_i, yh_i, hz_i = (qz_col - 2, qz_col - 1, qz_col,
                                        qz_col + 1, qz_col + 2)
    else:  # 旧约定回退：13~17（兼容既有项目）
        zh_i, hy_i, qz_i, yh_i, hz_i = 13, 14, 15, 16, 17
    R_i, Ls1_i, Ls2_i = 5, 6, 7
    Lc_i = _locate_Lc_col(rows)  # 平曲线总长列（2026-09-04 修：原写死9错取T2列，见 _locate_Lc_col）

    def _cell(r, i):
        return str(r[i]).strip() if i < len(r) and r[i] is not None else ""

    raw = []
    for r in rows:
        if len(r) < 18:
            continue
        jd = _cell(r, 0)
        if not re.match(r"^\*?JD?\d+", jd, re.I):
            continue  # 非交点行（表头/列编号/直线段/说明行）
        try:
            R = float(_cell(r, R_i))
        except (TypeError, ValueError):
            continue
        zh = parse_stake(_cell(r, zh_i))
        if zh is None:
            # 单圆曲线（无缓和曲线）：第一缓和曲线起点列空，用圆曲线起点(ZY)列
            zh = parse_stake(_cell(r, hy_i))
        if zh is None:
            continue
        # HZ fallback 链
        hz = parse_stake(_cell(r, hz_i))
        if hz is None:
            try:
                Lc = float(_cell(r, Lc_i))  # 平曲线总长（表头动态定位，见 _locate_Lc_col）
                hz = zh + Lc
            except (TypeError, ValueError):
                hz = None
        if hz is None:
            angle = _cell(r, 4)
            m_ang = re.search(r"([\d.]+)°([\d.]+)?′?([\d.]+)?″?", angle)
            alpha = None
            if m_ang:
                deg = float(m_ang.group(1)) + (float(m_ang.group(2) or 0) / 60.0) \
                    + (float(m_ang.group(3) or 0) / 3600.0)
                alpha = math.radians(deg)
            ls1 = _safe_float(_cell(r, Ls1_i))
            ls2 = _safe_float(_cell(r, Ls2_i))
            if alpha is not None:
                hz = zh + R * alpha + ls1 + ls2
        raw.append({
            "jd": jd, "R": R,
            "ls1": _safe_float(_cell(r, Ls1_i)),
            "ls2": _safe_float(_cell(r, Ls2_i)),
            "zh": zh, "hy": parse_stake(_cell(r, hy_i)),
            "qz": parse_stake(_cell(r, qz_i)),
            "yh": parse_stake(_cell(r, yh_i)),
            "hz": hz, "L": (hz - zh) if hz else 0,
        })
    # 末级 fallback：HZ 仍未推定时用下一条曲线 ZH（相邻相接）
    raw.sort(key=lambda c: c["zh"])
    for i, c in enumerate(raw):
        if not c["hz"] and i + 1 < len(raw):
            nxt = raw[i + 1]["zh"]
            if nxt and nxt > c["zh"]:
                c["hz"] = nxt
                c["L"] = nxt - c["zh"]
    curves = [c for c in raw if c["hz"]]
    # 附加原始字段（供 assemble_ch5 / 报告渲染使用）
    jd_map = {}
    for r in rows:
        if len(r) < 18:
            continue
        jd = _cell(r, 0)
        if re.match(r"^\*?JD?\d+", jd, re.I):
            jd_map[jd] = r
    for c in curves:
        r = jd_map.get(c["jd"])
        if r is not None:
            c["jd_sta"] = _cell(r, 3)
            c["angle"] = _cell(r, 4)
            c["Lc"] = _cell(r, Lc_i)
            # 曲线间直线长 = 第 19 列（0-based 18）。
            # 注（2026-09-02 修）：原为 _cell(r, 17)，那是**第 18 列 HZ**，取到的是
            # 'K16+076.255' 这类桩号字符串，下游 to_num() 转不出数字 → straight_len
            # 恒为 None → 直线长度永远退回「ZH − 前HZ」计算值。后果：①第5章最大直线
            # 长度算成 376.7m（JD68→JD69），而 golden 口径是 275.5m（JD80→JD81）；
            # ②源表自身数据异常处（JD69/JD71/JD78，桩号有系统性偏差）算出负直线长
            # −81.137m。设计单位给的「曲线间直线长」列才是权威值，且 118/123 段与
            # 计算值一致，故修正列号、启用源表值（见 ch5 的 L_design 取值逻辑）。
            c["straight_len"] = _cell(r, 18)
        else:
            c.setdefault("jd_sta", "")
            c.setdefault("angle", "")
            c.setdefault("Lc", "")
            c.setdefault("straight_len", "")
    return curves


def _safe_float(s):
    try:
        return float(s)
    except (TypeError, ValueError):
        return 0.0


def _merge_blocks(blocks):
    """多标段（多 sheet）行块合并 —— 与 parser.xlsx_parser.merge_sheet_rows 同逻辑。

    自包含版本（供本模块被 ch7/ch8 子进程调用时使用，见 parse_horizontal 注释）。
      · 第 1 块整表保留（含表头）→ 单 sheet 项目行为与改前完全一致；
      · 后续块跳过表头区（定位首个含 JD 号 / 桩号的数据行）后追加。
    """
    if not blocks:
        return []
    out = list(blocks[0])
    for rows in blocks[1:]:
        start = 0
        for i, r in enumerate(rows):
            hit = any(re.search(r"JD\s*\d", str(v or ""), re.I) for v in r)
            if not hit and len(r) > 1:
                hit = bool(re.match(r"^K?\d+\+\d", str(r[1] or "").strip()))
            if hit:
                start = i
                break
        out.extend(rows[start:])
    return out


def parse_horizontal(zt_path):
    """解析直线曲线转角表文件 → parse_horizontal_rows 的 curves（按 zh 排序）

    2026-09-09：原取 worksheets[0]，多标段（每标段一个 sheet）项目只解析第 1 个
    标段。改为合并全部非空 sheet（第 2 个起跳过表头区），单 sheet 项目行为不变。
    """
    # ⚠ 不要 import parser.xlsx_parser：本函数会被 ch7/ch8 以**子进程**调用，
    #   其 sys.path 只有 backend/engine，`parser` 包在 backend/ 下会 ImportError
    #   （2026-09-09 实测导致第7/8章技能整体失败）。故此处自包含实现。
    wb = openpyxl.load_workbook(zt_path, read_only=True, data_only=True)
    blocks = []          # 各 sheet 的非空行
    for ws in wb.worksheets:
        rows = []
        for row in ws.iter_rows(values_only=True):
            vals = ["" if v is None else str(v) for v in row]
            if any(v.strip() for v in vals):
                rows.append(vals)
        if rows:
            blocks.append(rows)
    wb.close()
    return parse_horizontal_rows(_merge_blocks(blocks))


def parse_vertical_rows(rows):
    """从纵坡竖曲线表 rows（已清洗）解析变坡点。

    修复（2026-08-19）：智能定位 '+ / −' 纵坡值列（原硬编码第7/8列），
    兼容多行表头+列位偏移的表；找不到时回退旧约定。
    返回: [{p, grade}, ...] 按桩号排序; grade 为变坡点后的纵坡(%)
    """
    plus_col, minus_col = _locate_grade_cols(rows)
    stakes = []
    i = 1
    while i < len(rows):
        row = rows[i]
        if len(row) < 3 or not re.match(r"K\d+\+", _norm_cell(row[1])):
            i += 1
            continue
        p = parse_stake(_norm_cell(row[1]))
        grade = None
        if i + 1 < len(rows):
            nxt = rows[i + 1]
            for gi in (plus_col, minus_col):
                if gi >= len(nxt) or nxt[gi] is None or not str(nxt[gi]).strip():
                    continue
                try:
                    grade = float(nxt[gi])
                    if gi == minus_col:
                        grade = -abs(grade)  # 负坡列存绝对值时补负号
                    break
                except (TypeError, ValueError):
                    pass
        if p is not None:
            stakes.append({"p": p, "grade": grade})
        i += 2
    stakes.sort(key=lambda s: s["p"])
    return stakes


def parse_vertical(zg_path):
    """解析纵坡竖曲线表文件 → parse_vertical_rows 的变坡点列表

    2026-09-09：同 parse_horizontal，合并多标段 sheet，单 sheet 行为不变。
    """
    # ⚠ 同上：自包含实现，避免在 ch7/ch8 子进程中 import parser 失败
    wb = openpyxl.load_workbook(zg_path, read_only=True, data_only=True)
    blocks = []
    for ws in wb.worksheets:
        rows = []
        for row in ws.iter_rows(values_only=True):
            vals = ["" if v is None else str(v) for v in row]
            if any(v.strip() for v in vals):
                rows.append(vals)
        if rows:
            blocks.append(rows)
    wb.close()
    return parse_vertical_rows(_merge_blocks(blocks))
    return stakes


def build_grade_segments(stakes):
    """由变坡点列表构建坡度分段: [[p0, p1, grade%], ...]"""
    segs = []
    for j in range(len(stakes) - 1):
        g = stakes[j]["grade"] if stakes[j]["grade"] is not None else 0
        segs.append([stakes[j]["p"], stakes[j + 1]["p"], g])
    if stakes:
        g = stakes[-1]["grade"] if stakes[-1]["grade"] is not None else 0
        segs.append([stakes[-1]["p"], stakes[-1]["p"] + 500, g])
    return segs


def grade_at(segments, p0, p1):
    """[p0,p1] 区间加权平均坡度(%)"""
    tw = tg = 0.0
    for a, b, g in segments:
        o, c = max(a, p0), min(b, p1)
        if c > o:
            w = c - o
            tw += w
            tg += g * w
    return tg / tw if tw > 0 else 0.0


# ============================================================
# 4. 分析单元划分 (B.4.2)
# ============================================================
def build_units(curves, start_p, end_p):
    """由曲线列表构建分析单元链, 每条曲线前后插入直线单元"""
    units = []
    sp = start_p
    for c in curves:
        if c["zh"] > sp + 0.5:
            units.append({"type": "straight", "p0": sp, "p1": c["zh"], "R": None})
        units.append({"type": "curve", "p0": c["zh"], "p1": c["hz"], "R": c["R"], "jd": c["jd"]})
        sp = c["hz"]
    if end_p > sp + 0.5:
        units.append({"type": "straight", "p0": sp, "p1": end_p, "R": None})
    return units


def classify_units(units, segments):
    """按B.4.2划分原则标定单元类型(kind)与坡度(grade)
    R>600 且坡度<3% → 平直/短平直; R>600 且坡度≥3% → 纵坡
    R≤600 且坡度<3% → 平曲线; R≤600 且坡度≥3% → 弯坡组合
    """
    for u in units:
        u["grade"] = grade_at(segments, u["p0"], u["p1"])
        L = u["p1"] - u["p0"]
        if u["type"] == "curve":
            if u["R"] <= 600:
                u["kind"] = "弯坡组合路段" if abs(u["grade"]) >= 3 else "平曲线路段"
            else:
                u["kind"] = "纵坡路段" if abs(u["grade"]) >= 3 else ("平直路段" if L > 600 else "短平直路段")
        else:
            u["kind"] = "纵坡路段" if abs(u["grade"]) >= 3 else ("平直路段" if L > 600 else "短平直路段")
    return units


# ============================================================
# 5. 运行速度计算模型 (附录B.4)
# ============================================================
def _clamp(v, p):
    return min(max(v, p["Vmin"]), p["Ve"])


def _accel(vin, p):
    return p["amin"] + (p["amax"] - p["amin"]) * (1 - vin / p["Ve"])


def calc_straight(vin, p, s):
    """平直/短平直路段 B.4.5→B.2.3: >200m 加速公式, ≤200m 速度不变"""
    if s <= 200:
        return vin, "B.2.3", "s≤200m, v=vin=%.1f" % vin
    a = _accel(vin, p)
    v = _clamp(3.6 * math.sqrt((vin / 3.6) ** 2 + 2 * a * s), p)
    return v, "B.2.3-1/2", "a=%.3f, v=3.6√((%.1f/3.6)²+2×%.3f×%.1f)=%.1f" % (a, vin, a, s, v)


def calc_grade(vin, p, g, s, direction):
    """纵坡路段 B.4.7(=B.2.5): g为坡度绝对值, direction=up/down"""
    if direction == "up":
        if g <= 4:
            d = 5 if p["Ve"] > 60 else 8  # 小5大10, 用Ve区分车型不可靠→用amin区分
            d = 5 if p["amin"] == 0.15 else 10
            v = vin - d * (s / 1000.0)
            note = "上坡%.1f%%≤4%%, v=%.1f-%.0f×%.3f=%.1f" % (g, vin, d, s / 1000.0, v)
        else:
            d = 8 if p["amin"] == 0.15 else 20
            v = vin - d * (s / 1000.0)
            note = "上坡%.1f%%>4%%, v=%.1f-%.0f×%.3f=%.1f" % (g, vin, d, s / 1000.0, v)
    else:
        if g <= 4:
            d = 10 if p["amin"] == 0.15 else 7.5
            v = vin + d * (s / 500.0)
            note = "下坡%.1f%%≤4%%, v=%.1f+%.1f×%.3f=%.1f" % (g, vin, d, s / 500.0, v)
        else:
            d = 20 if p["amin"] == 0.15 else 15
            v = vin + d * (s / 500.0)
            note = "下坡%.1f%%>4%%, v=%.1f+%.0f×%.3f=%.1f" % (g, vin, d, s / 500.0, v)
    return _clamp(v, p), "B.4.7", note


def calc_curve(vin, p, R, is_small):
    """平曲线路段 B.4.6: 曲中点+曲线出口"""
    if is_small:
        vm = -244.123 + 0.6 * vin + 40 * math.log(R + 500)
        vo = -183.092 + 0.7 * vm + 30 * math.log(R + 500)
        n1 = "vm=-244.123+0.6×%.1f+40ln(%.0f)=%.1f" % (vin, R + 500, vm)
    else:
        vm = -80.179 + 0.7 * vin + 15 * math.log(R + 250)
        vo = -53.453 + 0.8 * vm + 10 * math.log(R + 250)
        n1 = "vm=-80.179+0.7×%.1f+15ln(%.0f)=%.1f" % (vin, R + 250, vm)
    n2 = "vo=%.1f" % vo
    return _clamp(vm, p), _clamp(vo, p), "B.4.6", n1 + "；" + n2


def calc_curve_grade(vin, p, R, g, direction, is_small):
    """弯坡组合路段 B.4.8: 曲中点+曲线出口, 含坡度修正项"""
    i1 = g if direction == "up" else -g
    i2 = g if direction == "up" else -g
    if is_small:
        if direction == "up":
            vm = -244.123 + 0.6 * vin + 40 * math.log(R + 500) - (600 - R) * (i1 - 3) / 600 - 0.324 * i1
            vo = -183.092 + 0.7 * vm + 30 * math.log(R + 500) - 1.2 * (600 - R) * (i2 - 3) / 600 - 0.324 * i2
        else:
            vm = -244.123 + 0.6 * vin + 40 * math.log(R + 500) - 0.6 * R * (i1 + 3) / 600 - 0.324 * i1
            vo = -183.092 + 0.7 * vm + 30 * math.log(R + 500) - 0.8 * R * (i2 + 3) / 600 - 0.324 * i2
    else:
        if direction == "up":
            vm = -80.179 + 0.7 * vin + 15 * math.log(R + 250) - 1.2 * (600 - R) * (i1 - 2) / 600 - 0.106 * i1
            vo = -53.453 + 0.8 * vm + 10 * math.log(R + 250) - 1.5 * (600 - R) * (i2 - 2) / 600 - 0.106 * i2
        else:
            vm = -80.179 + 0.7 * vin + 15 * math.log(R + 250) - 0.8 * R * (i1 + 2) / 600 - 0.106 * i1
            vo = -53.453 + 0.8 * vm + 10 * math.log(R + 250) - R * (i2 + 2) / 600 - 0.106 * i2
    n1 = "vm=%.1f" % vm
    n2 = "vo=%.1f" % vo
    return _clamp(vm, p), _clamp(vo, p), "B.4.8", n1 + "；" + n2


# ============================================================
# 6. 双向迭代计算
# ============================================================
def run_direction(units, params, direction):
    """direction: 'up'(桩号增) / 'down'(桩号减)
    返回 [{u, typ, v0, vm, v1, formula, note}, ...] 按 units 顺序
    """
    out = []
    seq = units if direction == "up" else list(reversed(units))
    for typ, p in params.items():
        v = p["V0"]
        for u in seq:
            L = u["p1"] - u["p0"]
            g = abs(u["grade"])
            kind = u["kind"]
            is_small = (typ == "小")
            if kind in ("平直路段", "短平直路段"):
                vin = v
                v, f, note = calc_straight(v, p, L)
                out.append({"u": u, "typ": typ, "v0": vin, "v1": v, "formula": f, "note": note})
            elif kind == "纵坡路段":
                d = "up" if (u["grade"] > 0 and direction == "up") or (u["grade"] < 0 and direction == "down") else "down"
                vin = v
                v, f, note = calc_grade(v, p, g, L, d)
                out.append({"u": u, "typ": typ, "v0": vin, "v1": v, "formula": f, "note": note})
            else:
                R = u["R"]
                if kind == "弯坡组合路段":
                    d = "up" if (u["grade"] > 0 and direction == "up") or (u["grade"] < 0 and direction == "down") else "down"
                    vm, vo, f, note = calc_curve_grade(v, p, R, g, d, is_small)
                else:
                    vm, vo, f, note = calc_curve(v, p, R, is_small)
                out.append({"u": u, "typ": typ, "v0": v, "vm": vm, "v1": vo, "formula": f, "note": note})
                v = vo
    return out


def diff_grad(rec):
    """单元内起终点速度差|Δv85|与速度梯度(条文说明公式4-1)"""
    dv = abs(rec["v1"] - rec["v0"])
    L = rec["u"]["p1"] - rec["u"]["p0"]
    grad = dv / L * 100 if L > 0 else 0
    return dv, grad


def speed_str(rec):
    """运行速度列: 曲线 v0→vm→v1; 直线 v0→v1"""
    if "vm" in rec:
        return "%.1f→%.1f→%.1f" % (rec["v0"], rec["vm"], rec["v1"])
    return "%.1f→%.1f" % (rec["v0"], rec["v1"])


def evaluate(recs, params, direction):
    """运行速度协调性评价 + 运行速度与设计速度协调性评价
    返回 (不良路段列表, 速度范围dict, 与设计速度协调性列表)
    """
    bad = []
    ranges = {}
    vsd = []
    for typ, p in params.items():
        group = [r for r in recs if r["typ"] == typ]
        vs = []
        for r in group:
            vs += [r["v0"], r["v1"]]
            if "vm" in r:
                vs.append(r["vm"])
            dv, grad = diff_grad(r)
            if dv >= GOOD_DV85 or grad > GOOD_DIV:
                bad.append({
                    "direction": direction, "typ": typ,
                    "p0": r["u"]["p0"], "p1": r["u"]["p1"],
                    "kind": r["u"]["kind"], "v0": r["v0"], "vm": r.get("vm"), "v1": r["v1"],
                    "dv": round(dv, 1), "grad": round(grad, 2),
                })
        ranges[typ] = {"min": min(vs), "max": max(vs)}
        # 与设计速度协调性: 运行速度与设计速度差值的绝对值最大值
        design = params["小"]["V0"]  # 设计速度=小型车V0
        max_diff = max(abs(min(vs) - design), abs(max(vs) - design))
        vsd.append({
            "direction": direction, "typ": typ, "design": design,
            "vmin": min(vs), "vmax": max(vs),
            "max_diff": round(max_diff, 1),
            "conclusion": "协调性不良" if max_diff > 20 else "协调性良好",
        })
    return bad, ranges, vsd


# ============================================================
# 7. 报告生成 (Markdown)
# ============================================================
def gen_report(project, design_speed, units, recs_up, recs_dn, bad_up, bad_dn, ranges_up, ranges_dn, vsd_up, vsd_dn, out_dir):
    params = PARAMS[design_speed]
    lines = []

    def fmt_unit_row(u, rs, rl):
        L = u["p1"] - u["p0"]
        R = ("%.0f" % u["R"]) if u["R"] else "—"
        dv_s, gr_s = diff_grad(rs)
        dv_l, gr_l = diff_grad(rl)
        return "| %s | %s | %.1f | %s | %+.2f | %s | %s | %s | %.1f | %.1f | %.2f | %.2f |" % (
            fmt_stake(u["p0"]), fmt_stake(u["p1"]), L, R, u["grade"], u["kind"],
            speed_str(rs), speed_str(rl), dv_s, dv_l, gr_s, gr_l,
        )

    # 小/大型车参数速查
    ps = params["小"]; pl = params["大"]
    lines.append("# %s 运行速度协调性评价" % project)
    lines.append("")
    lines.append("## 一、运行速度预测计算表（表12.1-1）")
    lines.append("")
    lines.append("| 参数 | 正向小型车 | 正向大型车 | 反向小型车 | 反向大型车 |")
    lines.append("| --- | --- | --- | --- | --- |")
    lines.append("| 设计速度（km/h） | %d | %d | %d | %d |" % (design_speed, design_speed, design_speed, design_speed))
    lines.append("| 初始运行速度（km/h） | %.0f | %.0f | %.0f | %.0f |" % (ps["V0"], pl["V0"], ps["V0"], pl["V0"]))
    lines.append("| 期望速度（km/h） | %.0f | %.0f | %.0f | %.0f |" % (ps["Ve"], pl["Ve"], ps["Ve"], pl["Ve"]))
    lines.append("| Amin（m/s²） | %.2f | %.2f | %.2f | %.2f |" % (ps["amin"], pl["amin"], ps["amin"], pl["amin"]))
    lines.append("| Amax（m/s²） | %.2f | %.2f | %.2f | %.2f |" % (ps["amax"], pl["amax"], ps["amax"], pl["amax"]))
    lines.append("| Amax-Amin（m/s²） | %.2f | %.2f | %.2f | %.2f |" % (ps["amax"] - ps["amin"], pl["amax"] - pl["amin"], ps["amax"] - ps["amin"], pl["amax"] - pl["amin"]))
    lines.append("| 最低运行速度（km/h） | %.0f | %.0f | %.0f | %.0f |" % (ps["Vmin"], pl["Vmin"], ps["Vmin"], pl["Vmin"]))
    lines.append("")
    lines.append("## 二、运行速度计算表")
    lines.append("")

    small_up = [r for r in recs_up if r["typ"] == "小"]
    large_up = [r for r in recs_up if r["typ"] == "大"]
    small_dn = list(reversed([r for r in recs_dn if r["typ"] == "小"]))
    large_dn = list(reversed([r for r in recs_dn if r["typ"] == "大"]))

    for title, tab, s, l in (("上行方向", "表12.1-2", small_up, large_up),
                             ("下行方向", "表12.1-3", small_dn, large_dn)):
        lines.append("### %s（%s）" % (title, tab))
        lines.append("")
        lines.append("| 桩号范围 |  | L | R | I | 路段类型 | 运行速度（km/h） |  | 相邻路段差（km/h） |  | 速度梯度（km/（h•m）） |  |")
        lines.append("| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |")
        lines.append("| 起点 | 终点 | 长度m | 半径m | 纵坡% | 路段类型 | 小型车 | 大型车 | 小型车 | 大型车 | 小型车 | 大型车 |")
        for u, rs, rl in zip(units, s, l):
            lines.append(fmt_unit_row(u, rs, rl))
        lines.append("")

    # 协调性评价
    lines.append("## 三、运行速度协调性评价")
    lines.append("")
    for tag, bad, rng in (("上行", bad_up, ranges_up), ("下行", bad_dn, ranges_dn)):
        lines.append("### %s方向" % tag)
        lines.append("")
        lines.append("- 小型车运行速度：%.1f～%.1f km/h；大型车运行速度：%.1f～%.1f km/h。" % (
            rng["小"]["min"], rng["小"]["max"], rng["大"]["min"], rng["大"]["max"]))
        b_s = [b for b in bad if b["typ"] == "小"]
        b_l = [b for b in bad if b["typ"] == "大"]
        lines.append("- 小型车协调性不良路段 %d 处；大型车协调性不良路段 %d 处。" % (len(b_s), len(b_l)))
        if bad:
            lines.append("")
            lines.append("| 起点桩号 | 终点桩号 | 车型 | 运行速度（km/h） | 相邻路段差（km/h） | 速度梯度（km/（h•m）） | 路段类型 |")
            lines.append("| --- | --- | --- | --- | --- | --- | --- |")
            for b in bad:
                vm = ("→%.1f" % b["vm"]) if b["vm"] is not None else ""
                lines.append("| %s | %s | %s | %.1f%s→%.1f | %.1f | %.2f | %s |" % (
                    fmt_stake(b["p0"]), fmt_stake(b["p1"]),
                    "小型车" if b["typ"] == "小" else "大型车",
                    b["v0"], vm, b["v1"], b["dv"], b["grad"], b["kind"]))
            lines.append("")
        else:
            lines.append("- 无协调性不良路段。")
            lines.append("")

    lines.append("## 四、运行速度与设计速度协调性评价")
    lines.append("")
    lines.append("| 方向 | 车型 | 设计速度（km/h） | 运行速度（km/h） | 速度差值（km/h） | 评价结论 |")
    lines.append("| --- | --- | --- | --- | --- | --- |")
    for item in vsd_up + vsd_dn:
        lines.append("| %s | %s | %.0f | %.1f～%.1f | %.1f | %s |" % (
            item["direction"], "小型车" if item["typ"] == "小" else "大型车",
            item["design"], item["vmin"], item["vmax"], item["max_diff"], item["conclusion"]))
    lines.append("")
    lines.append("> 评价标准：相邻路段运行速度协调性（二级公路）——|Δv85|＜20km/h且|ΔIv|≤15km/（h•m）为好；|Δv85|≥20km/h或|ΔIv|＞15km/（h•m）为不良。运行速度与设计速度差值＞20km/h时，应按JTG B05-2015规定对相关技术指标进行评价。")
    lines.append("")

    md_path = os.path.join(out_dir, "v85_calculation_table.md")
    with open(md_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    return md_path


def gen_eval_report(project, bad_up, bad_dn, vsd_up, vsd_dn, out_dir):
    lines = []
    lines.append("# %s 运行速度协调性评价结论" % project)
    lines.append("")
    lines.append("## 一、相邻路段运行速度协调性评价")
    lines.append("")
    for tag, bad in (("上行", bad_up), ("下行", bad_dn)):
        b_s = [b for b in bad if b["typ"] == "小"]
        b_l = [b for b in bad if b["typ"] == "大"]
        lines.append("### %s方向" % tag)
        lines.append("")
        lines.append("存在小型车协调性不良路段 %d 处、大型车协调性不良路段 %d 处。" % (len(b_s), len(b_l)))
        if bad:
            lines.append("")
            lines.append("| 起点桩号 | 终点桩号 | 车型 | 相邻路段差（km/h） | 速度梯度（km/（h•m）） | 路段类型 |")
            lines.append("| --- | --- | --- | --- | --- | --- |")
            for b in bad:
                lines.append("| %s | %s | %s | %.1f | %.2f | %s |" % (
                    fmt_stake(b["p0"]), fmt_stake(b["p1"]),
                    "小型车" if b["typ"] == "小" else "大型车",
                    b["dv"], b["grad"], b["kind"]))
            lines.append("")
        else:
            lines.append("")
    lines.append("## 二、运行速度与设计速度协调性评价")
    lines.append("")
    for item in vsd_up + vsd_dn:
        lines.append("- %s方向%s：运行速度 %.1f～%.1f km/h，与设计速度差值最大 %.1f km/h，%s。" % (
            item["direction"], "小型车" if item["typ"] == "小" else "大型车",
            item["vmin"], item["vmax"], item["max_diff"], item["conclusion"]))
    lines.append("")
    md_path = os.path.join(out_dir, "v85_evaluation.md")
    with open(md_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    return md_path


# ============================================================
# 8. 主流程
# ============================================================
def main():
    ap = argparse.ArgumentParser(description="公路项目运行速度协调性评价小工具 (JTG B05-2015 附录B.4)")
    ap.add_argument("--zt", required=True, help="直线曲线转角表 xlsx 路径")
    ap.add_argument("--zg", required=True, help="纵坡竖曲线表 xlsx 路径")
    ap.add_argument("--design-speed", type=int, default=40, choices=[80, 60, 40], help="设计速度 km/h (默认40)")
    ap.add_argument("--start-stake", type=float, default=0.0, help="起点桩号 m (默认0)")
    ap.add_argument("--end-stake", type=float, required=True, help="终点桩号 m (必填)")
    ap.add_argument("--out-dir", default="v85_output", help="输出目录")
    ap.add_argument("--project", default="公路项目", help="项目名称")
    args = ap.parse_args()

    os.makedirs(args.out_dir, exist_ok=True)
    params = PARAMS[args.design_speed]

    print("[1/6] 解析基础数据...")
    curves = parse_horizontal(args.zt)
    stakes = parse_vertical(args.zg)
    print("  主曲线 %d 条, 变坡点 %d 个" % (len(curves), len(stakes)))
    segments = build_grade_segments(stakes)

    print("[2/6] 划分分析单元...")
    units = build_units(curves, args.start_stake, args.end_stake)
    classify_units(units, segments)
    print("  分析单元 %d 个" % len(units))

    print("[3/6] 计算运行速度 (附录B.4, 双向×双车型)...")
    recs_up = run_direction(units, params, "up")
    recs_dn = run_direction(units, params, "down")
    print("  上行 %d 条, 下行 %d 条" % (len(recs_up), len(recs_dn)))

    print("[4/6] 协调性评价...")
    bad_up, rng_up, vsd_up = evaluate(recs_up, params, "上行")
    bad_dn, rng_dn, vsd_dn = evaluate(recs_dn, params, "下行")
    print("  上行不良: 小%d处/大%d处; 下行不良: 小%d处/大%d处" % (
        len([b for b in bad_up if b["typ"] == "小"]), len([b for b in bad_up if b["typ"] == "大"]),
        len([b for b in bad_dn if b["typ"] == "小"]), len([b for b in bad_dn if b["typ"] == "大"])))

    # 保存 JSON 明细
    result = {
        "project": args.project,
        "design_speed": args.design_speed,
        "params": params,
        "units": [{k: v for k, v in u.items()} for u in units],
        "recs_up": [{**{k: r[k] for k in ("typ", "v0", "vm", "v1", "formula", "note") if k in r},
                     "p0": r["u"]["p0"], "p1": r["u"]["p1"], "kind": r["u"]["kind"], "R": r["u"].get("R")} for r in recs_up],
        "recs_dn": [{**{k: r[k] for k in ("typ", "v0", "vm", "v1", "formula", "note") if k in r},
                     "p0": r["u"]["p0"], "p1": r["u"]["p1"], "kind": r["u"]["kind"], "R": r["u"].get("R")} for r in recs_dn],
        "bad_up": bad_up, "bad_dn": bad_dn,
        "ranges_up": rng_up, "ranges_dn": rng_dn,
        "vsd_up": vsd_up, "vsd_dn": vsd_dn,
    }
    with open(os.path.join(args.out_dir, "v85_result.json"), "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=1, default=str)

    print("[5/6] 生成计算表报告...")
    md1 = gen_report(args.project, args.design_speed, units, recs_up, recs_dn,
                     bad_up, bad_dn, rng_up, rng_dn, vsd_up, vsd_dn, args.out_dir)
    print("[6/6] 生成评价结论报告...")
    md2 = gen_eval_report(args.project, bad_up, bad_dn, vsd_up, vsd_dn, args.out_dir)

    print("\n完成! 输出目录: %s" % args.out_dir)
    print("  - v85_result.json         计算明细")
    print("  - v85_calculation_table.md 表12.1-1参数表+表12.1-2/12.1-3计算表")
    print("  - v85_evaluation.md        协调性评价结论")
    print("  - %s" % md1)
    print("  - %s" % md2)


if __name__ == "__main__":
    main()
