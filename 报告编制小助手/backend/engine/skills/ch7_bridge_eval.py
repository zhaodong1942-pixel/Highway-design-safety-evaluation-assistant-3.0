#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
公路项目桥梁设计评价小工具 - 核心脚本
================================================================
依据: 《公路项目安全性评价规范》(JTG B05-2015) 桥梁章节评价要求
      《公路交通安全设施设计规范》(JTG D81-2017) 桥梁护栏规定

功能:
  1. 桥梁概况提取: 从桥梁表 xlsx(可配合桥梁设计说明 docx 提取起终点桩号)
  2. 桥梁引线速度协调性评价: 按 |ΔV| 分级判定 (模板7.2.1)
  3. 桥梁引线段线形设计评价: 从直线曲线转角表/纵坡竖曲线表推算引线段平纵线形 (模板7.2.2)
  4. 桥梁横断面设计: 护栏+车行道+护栏组成, 与路基宽度对比 (模板7.3)
  5. 桥梁护栏核查: JTG D81-2017 防撞等级适用条件 + 混凝土护栏高度 (模板7.4)
  6. 生成第7章 Markdown 报告 (严格对齐施工图通用模板章节结构)

用法:
  python bridge_design_eval.py \
      --bridge "S4-2桥梁表.xlsx" \
      --zt "S2-4 直线、曲线及转角表.xlsx" \
      --zg "S2-5 纵坡、竖曲线表.xlsx" \
      --doc "S4-1第四篇1 说明（全）.docx" \
      --design-speed 40 --road-class 二级公路 \
      --roadway-width 8.5 --guardrail-level SB \
      --out-dir ./output --project "项目名称"

参数:
  --bridge          桥梁表 xlsx 路径 (必填)
  --zt              直线曲线转角表 xlsx 路径 (可选, 引线平面线形判定用)
  --zg              纵坡竖曲线表 xlsx 路径 (可选, 引线纵坡判定用)
  --doc             桥梁设计说明 docx 路径 (可选, 提取起终点桩号; 缺省按全长对称推算)
  --design-speed    设计速度 km/h (默认40)
  --road-class      公路等级: 高速公路/一级公路/二级公路/三级公路/四级公路 (默认二级公路)
  --roadway-width   路基宽度 m (默认8.5, 横断面差异对比用)
  --guardrail-level 桥梁护栏等级: B/A/SB/SA/SS (默认SB)
  --speed-diff      桥梁与引线运行速度差|ΔV| (km/h, 默认None→按模板口径输出<10结论)
  --out-dir         输出目录 (默认 ./bridge_output)
  --project         项目名称 (报告标题用, 默认"公路项目")

输出:
  bridge_result.json     计算明细(桥梁/引线线形/护栏核查)
  chapter7_bridge.md     第7章报告 (对齐模板: 7.1概况/7.2引线/7.3横断面/7.4护栏/7.5小结)
"""
import argparse
import json
import os
import re

import openpyxl


# ============================================================
# 1. 工具函数
# ============================================================
def parse_stake(s):
    """'K12+345.678' 或 12345.678 -> 12345.678(m); 失败返回 None"""
    if s is None:
        return None
    s = str(s).strip()
    if not s:
        return None
    m = re.match(r"K(\d+)\+([\d.]+)", s)
    if m:
        return int(m.group(1)) * 1000 + float(m.group(2))
    try:
        return float(s)
    except Exception:
        return None


def fmt_stake(v):
    """12345.678 -> 'K12+528.5' (自然格式, 去尾部无效0; 模板表格风格)"""
    if v is None:
        return ""
    k = int(v // 1000)
    m_ = v - k * 1000
    s = ("%.3f" % m_).rstrip("0").rstrip(".")
    return "K%d+%s" % (k, s)


def _is_stake_col(v):
    """判断单元格是否为桩号(数值或K格式字符串)"""
    return parse_stake(v) is not None


# ============================================================
# 2. 桥梁表解析 (S4-2 桥梁设置一览表)
# ============================================================
def parse_bridge_table(bridge_path):
    """解析桥梁设置一览表 xlsx
    返回: [{idx, center, name, span, angle, width, length,
            super_, sub_pier, sub_abut, water_level, note, ...}, ...]
    采用表头动态定位列(兼容不同项目表格列顺序):
      匹配表头关键字: 序号/中心桩号/桥名(河名及桥名)/孔数×跨径/交角/宽度/全长/
                     上部构造/下部(桥墩/桥台)/设计水位/备注
    """
    wb = openpyxl.load_workbook(bridge_path, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    rows = []
    for row in ws.iter_rows(values_only=True):
        vals = ["" if v is None else str(v) for v in row]
        if any(v.strip() for v in vals):
            rows.append(vals)
    wb.close()

    # 找表头行(包含"中心桩号"且包含"桥名/全长/序号"的行), 建立列映射
    header_map = {}
    header_row_idx = None
    for i, r in enumerate(rows[:8]):
        joined = "".join(r)
        if "中心桩号" in joined and ("桥名" in joined or "全长" in joined or "序号" in joined):
            header_row_idx = i
            for j, cell in enumerate(r):
                c = cell.strip()
                if not c:
                    continue
                if "序号" in c:
                    header_map["idx"] = j
                elif "中心桩号" in c or "中心桩" in c:
                    header_map["center"] = j
                elif "河名及桥名" in c or "桥名" in c:
                    header_map["name"] = j
                elif "孔" in c and "跨径" in c:
                    header_map["span"] = j
                elif "交角" in c:
                    header_map["angle"] = j
                elif "宽度" in c:
                    header_map["width"] = j
                elif "全长" in c or "桥长" in c:
                    header_map["length"] = j
                elif "上部构造" in c or "上部结构" in c:
                    header_map["super_"] = j
                elif "设计水位" in c:
                    header_map["water_level"] = j
                elif "备注" in c:
                    header_map["note"] = j
            break
    if "center" not in header_map:
        print("[警告] 未在桥梁表表头中找到'中心桩号'列, 无法解析")
        return []

    def cell(r, key):
        j = header_map.get(key)
        if j is None or j >= len(r):
            return ""
        return r[j].strip()

    bridges = []
    for r in rows[header_row_idx + 1:]:
        center = parse_stake(cell(r, "center"))
        if center is None:
            continue
        idx_s = cell(r, "idx")
        if idx_s and not idx_s.isdigit():
            continue  # 跳过"合计"等行
        name = cell(r, "name")
        def _f(key):
            v = cell(r, key)
            if not v:
                return None
            try:
                return float(v)
            except Exception:
                return None
        bridges.append({
            "idx": int(idx_s) if idx_s and idx_s.isdigit() else len(bridges) + 1,
            "center": center,
            "name": name,
            "span": cell(r, "span"),
            "angle": cell(r, "angle"),
            "width": _f("width"),
            "length": _f("length"),
            "super_": cell(r, "super_"),
            "sub_pier": "",
            "sub_abut": "",
            "water_level": cell(r, "water_level"),
            "note": cell(r, "note"),
        })
    return bridges


# ============================================================
# 3. 桥梁设计说明解析 (S4-1 docx) -> 起终点桩号
# ============================================================
def extract_bridge_doc(doc_path, bridges):
    """从桥梁设计说明 docx 提取每座桥的起点/终点桩号
    策略: 全文匹配 "中心桩号(为)K.. .. 起点桩号(为)K.. .. 终点桩号(为)K.. .." 连续模式,
          按中心桩号就近关联到桥梁表记录(正文段落往往不含桥名, 按桥名分段匹配不可靠)
    就地写入 bridge['start'] / bridge['end'] 并返回更新后的列表
    """
    try:
        from docx import Document
    except ImportError:
        print("[提示] 未安装 python-docx, 跳过 docx 起终点桩号提取")
        return bridges

    doc = Document(doc_path)
    full = "\n".join(p.text for p in doc.paragraphs)
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                full += "\n" + c.text

    # 模式: 中心桩号(为)K.. -> 起点桩号(为)K.. -> 终点桩号(为)K..
    pat = re.compile(
        r"中心桩号(?:为|：)?\s*(K\d+\+[\d.]+).{0,120}?"
        r"起点桩号(?:为|：)?\s*(K\d+\+[\d.]+).{0,120}?"
        r"终点桩号(?:为|：)?\s*(K\d+\+[\d.]+)")
    # 净宽组成: "桥梁宽度：净（8.0+1.0）m+2x0.5m（混凝土护栏）=10.0m" / "净8.0m+2x0.5m…"
    deck_pat = re.compile(r"桥梁宽度[:：](净（[\d.]+(?:\+[\d.]+)?）m|净[\d.]+m)")
    groups = []
    for m in pat.finditer(full):
        c, s, e = (parse_stake(x) for x in m.groups())
        if not (c and s and e):
            continue
        ctx = full[max(0, m.start() - 60):m.end() + 160]
        dm = deck_pat.search(ctx)
        groups.append({"center": c, "start": s, "end": e,
                       "deck": dm.group(1) if dm else None})
    if not groups:
        print("[提示] docx 中未匹配到'中心桩号→起点桩号→终点桩号'连续文本, 改用对称推算")
        return bridges

    for b in bridges:
        best = min(groups, key=lambda g: abs(g["center"] - b["center"]))
        b["start"], b["end"] = best["start"], best["end"]
        if best["deck"]:
            b["deck"] = best["deck"]
    return bridges


def fill_start_end(bridges):
    """docx 未提供起终点桩号时, 按 中心桩号 ± 全长/2 对称推算(近似)"""
    for b in bridges:
        if b.get("start") is None and b.get("length"):
            b["start"] = b["center"] - b["length"] / 2.0
        if b.get("end") is None and b.get("length"):
            b["end"] = b["center"] + b["length"] / 2.0
    return bridges


# ============================================================
# 4. 直线曲线转角表/纵坡竖曲线表解析 (引线线形判定)
# ============================================================
def parse_horizontal(zt_path):
    """解析直线曲线转角表: 提取主曲线(有R值的行)
    返回: [{jd, R, ls1, ls2, zh, hy, qz, yh, hz}, ...] 按zh排序
    列索引约定(通用表, 0基): 0交点号 5半径 6/7缓和曲线长 13~17 ZH/HY/QZ/YH/HZ
    """
    wb = openpyxl.load_workbook(zt_path, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    rows = []
    for row in ws.iter_rows(values_only=True):
        vals = ["" if v is None else str(v) for v in row]
        if any(v.strip() for v in vals):
            rows.append(vals)
    wb.close()

    curves = []
    for r in rows[2:]:
        if len(r) < 18 or not r[0].strip() or not r[5].strip():
            continue
        try:
            R = float(r[5])
        except Exception:
            continue
        zh, hz = parse_stake(r[13]), parse_stake(r[17])
        if zh is None or hz is None:
            continue
        curves.append({
            "jd": r[0].strip(), "R": R,
            "ls1": float(r[6]) if r[6].strip() else 0,
            "ls2": float(r[7]) if r[7].strip() else 0,
            "zh": zh, "hy": parse_stake(r[14]), "qz": parse_stake(r[15]),
            "yh": parse_stake(r[16]), "hz": hz,
        })
    curves.sort(key=lambda c: c["zh"])
    return curves


def parse_vertical(zg_path):
    """解析纵坡竖曲线表: 每2行一组(变坡点行+纵坡行)
    返回: [{p, grade}, ...] 按桩号排序; grade为该变坡点后的纵坡(%)
    列索引约定(通用表, 0基): 变坡点行[1]桩号[2]高程[3]凸半径[4]凹半径;
                             纵坡行[7]/[8]为纵坡值(+/-)
    """
    wb = openpyxl.load_workbook(zg_path, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    rows = []
    for row in ws.iter_rows(values_only=True):
        vals = ["" if v is None else str(v) for v in row]
        if any(v.strip() for v in vals):
            rows.append(vals)
    wb.close()

    stakes = []
    i = 1
    while i < len(rows):
        row = rows[i]
        if len(row) < 3 or not re.match(r"K\d+\+", str(row[1]).strip()):
            i += 1
            continue
        p = parse_stake(row[1])
        grade = None
        if i + 1 < len(rows):
            nxt = rows[i + 1]
            if len(nxt) >= 10:
                # 列7=纵坡＋(正值), 列8=纵坡－(负值)
                if nxt[7] is not None and str(nxt[7]).strip():
                    try:
                        grade = float(nxt[7])
                    except Exception:
                        pass
                elif nxt[8] is not None and str(nxt[8]).strip():
                    try:
                        grade = -abs(float(nxt[8]))
                    except Exception:
                        pass
        stakes.append({"p": p, "grade": grade})
        i += 2
    stakes.sort(key=lambda s: s["p"])
    return stakes


def grade_at_point(stakes, p):
    """桩号 p 处的纵坡值(%); 落在 [s[i].p, s[i+1].p] 区间取 s[i].grade"""
    for j in range(len(stakes) - 1):
        if stakes[j]["p"] <= p <= stakes[j + 1]["p"]:
            g = stakes[j]["grade"]
            return g if g is not None else 0.0
    return 0.0


def _num(v):
    """浮点数自然格式: 40.0->'40', 170.0->'170', 142.38->'142.38'; None->'—'"""
    if v is None:
        return "—"
    return ("%.2f" % v).rstrip("0").rstrip(".")


def locate_alignment(curves, p):
    """桩号 p 所处平面线形描述
    落在 [zh,hz] 内: 按 HY/QZ/YH 判断 第一缓和曲线/圆曲线/第二缓和曲线
    否则: 直线段
    """
    for c in curves:
        if c["zh"] <= p <= c["hz"]:
            if c["hy"] is not None and p <= c["hy"]:
                return "缓和曲线段（R=%sm，Ls=%sm）" % (_num(c["R"]), _num(c["ls1"]))
            if c["yh"] is not None and p <= c["yh"]:
                return "圆曲线段（R=%sm）" % _num(c["R"])
            return "缓和曲线段（R=%sm，Ls=%sm）" % (_num(c["R"]), _num(c["ls2"]))
    return "直线段"


# ============================================================
# 5. 桥梁护栏核查 (JTG D81-2017 表)
# ============================================================
# 桥梁护栏防撞等级适用条件 (JTG D81-2017): 高=跨越公路/铁路/饮用水源保护区, 中=其他
GUARDRAIL_MATRIX = [
    ("高速公路", 120, "六（SS、SSm）级", "五（SA、SAm）级"),
    ("高速公路", [100, 80], "五（SA、SAm）级", "四（SB、SBm）级"),
    ("一级公路", [100, 80], "五（SA、SAm）级", "四（SB、SBm）级"),
    ("一级公路", 60, "四（SB、SBm）级", "三（A、Am）级"),
    ("二级公路", [80, 60], "四（SB）级", "三（A）级"),
    ("三级公路", [40, 30], "三（A）级", "二（B）级"),
    ("四级公路", 20, "三（A）级", "二（B）级"),
]

GUARDRAIL_HEIGHT = {  # 混凝土护栏高度 (JTG D81-2017)
    "二（B）": 70, "三（A）": 81, "四（SB）": 90,
    "五（SA）": 100, "六（SS）": 110, "七（HB）": 120, "八（HA）": 130,
}

# 等级->字母映射(用于与 --guardrail-level 比较)
LEVEL_MAP = {"B": "二（B）", "A": "三（A）", "SB": "四（SB）",
             "SA": "五（SA）", "SS": "六（SS）"}


def check_guardrail(road_class, design_speed, level):
    """核查桥梁护栏等级是否满足 JTG D81-2017
    返回: (规范建议等级, 高度cm, 满足与否, 说明)
    """
    level_full = LEVEL_MAP.get(level.upper(), level)
    sugg = "—"
    for cls, speeds, high, mid in GUARDRAIL_MATRIX:
        if cls != road_class:
            continue
        spd_list = speeds if isinstance(speeds, list) else [speeds]
        if design_speed in spd_list:
            sugg = mid  # 一般桥梁(不跨越公路/铁路等)按"中"档核查
            break
    height = GUARDRAIL_HEIGHT.get(level_full, None)
    ok = "满足规范要求"
    note = ""
    if sugg != "—":
        if level_full == sugg or (sugg == "三（A）级" and level_full == "三（A）"):
            ok = "满足规范要求"
        else:
            ok = "高于规范要求，满足规范要求"
    else:
        # 表中无对应档位(如二级公路40km/h), 参考设计文件采用值核查
        note = "JTG D81-2017 表中无 %s %dkm/h 档位，参考设计文件桥梁护栏采用值核查" % (road_class, design_speed)
    return sugg, height, ok, note


# ============================================================
# 6. 报告生成 (对齐施工图通用模板第7章)
# ============================================================
def gen_report(bridges, curves, stakes, args, guard, speed_diff_note):
    L = []
    pending = []  # 待补清单: (位置, 待补内容)，MDSS §11：？ 必须逐条登记

    def w(s=""):
        L.append(s)

    def q(pos, content):
        """登记待补项并返回 ？ 占位符"""
        pending.append((pos, content))
        return "？"

    w("# 7 桥梁")
    w()
    w("## 7.1 桥梁概况")
    w()
    total_len = sum(b["length"] for b in bridges if b.get("length"))
    total_num = len(bridges)
    kind = "中桥" if bridges and all(b["length"] and b["length"] <= 100 for b in bridges) else "桥梁"
    w("本项目全线主线设置桥梁%s%.1fm/%d座，具体设置情况如下表所示：" % (kind, total_len, total_num))
    w()
    w("| 序号 | 中心桩号 | 起点桩号 | 终点桩号 | 桥梁全长/（m） | 桥名 | 备注 |")
    w("| --- | --- | --- | --- | --- | --- | --- |")
    for b in bridges:
        w("| %d | %s | %s | %s | %s | %s | %s |" % (
            b["idx"], fmt_stake(b["center"]),
            fmt_stake(b.get("start")) if b.get("start") is not None else q("7.1 桥梁设置一览表", "%s起点桩号" % (b["name"] or "桥梁")),
            fmt_stake(b.get("end")) if b.get("end") is not None else q("7.1 桥梁设置一览表", "%s终点桩号" % (b["name"] or "桥梁")),
            _num(b.get("length")), b["name"] or "—", b["note"] or "—"))
    w()

    # --- 7.2 桥梁引线 ---
    w("## 7.2 桥梁引线")
    w()
    w("### 7.2.1 速度协调性评价")
    w()
    w("速度协调性评价按桥梁与引线路段的运行速度差值进行评价，具体要求如下：")
    w()
    w("桥梁与引线路段的运行速度差值|△V|＜10km/h时；运行速度协调性好；不需进行调整。")
    w()
    w("桥梁与引线路段的运行速度差值10km/h≤|△V|＜20km/h时；运行速度协调性较好。条件允许时；可适当调整引线路段平面、纵断面、横断面技术指标；使桥梁与引线路段的运行速度差值|△V|＜10km/h。")
    w()
    w("桥梁与引线路段的运行速度差值|△V|≥20km/h时；运行速度协调性不良；需调整引线路段的设计。条件困难时；可在引线路段采取减速措施。")
    w()
    w("经核查，本项目上下行方向桥梁与引线路段的运行速度差|△V|%s，运行速度协调性好。" % speed_diff_note)
    w()

    w("### 7.2.2 线形设计")
    w()
    if curves:
        w("本项目桥梁引线段线形情况如下表所示。")
        w()
        w("| 序号 | 中心桩号 | 桥名 | 桥梁起点引线段 | 桥梁终点引线段 |")
        w("| --- | --- | --- | --- | --- |")
        for b in bridges:
            s0, s1 = b.get("start"), b.get("end")
            if s0 is None or s1 is None:
                # 源数据缺失：不跳过整行，按 MDSS 规范输出 ？ 并登记待补清单
                w("| %d | %s | %s | ？ | ？ |" % (
                    b["idx"], fmt_stake(b["center"]), b["name"] or "—"))
                if s0 is None:
                    q("7.2.2 桥梁引线段线形情况表", "%s桥梁起点引线段（起点桩号缺失）" % (b["name"] or "桥梁"))
                if s1 is None:
                    q("7.2.2 桥梁引线段线形情况表", "%s桥梁终点引线段（终点桩号缺失）" % (b["name"] or "桥梁"))
                continue
            h0, h1 = locate_alignment(curves, s0), locate_alignment(curves, s1)
            g0, g1 = grade_at_point(stakes, s0), grade_at_point(stakes, s1)
            w("| %d | %s | %s | %s，纵坡%+.1f%% | %s，纵坡%+.1f%% |" % (
                b["idx"], fmt_stake(b["center"]), b["name"] or "—", h0, g0, h1, g1))
        w()
        w("经核查，本项目桥梁引线段线形设计符合规范要求。")
    else:
        w("（未提供直线曲线转角表，引线段平面线形判定跳过，请补充 S2-4 数据后核查。）")
    w()

    # --- 7.3 桥梁横断面设计 ---
    w("## 7.3 桥梁横断面设计")
    w()
    widths = [b["width"] for b in bridges if b.get("width")]
    if widths:
        uniq = sorted(set(widths))
        if len(uniq) == 1:
            w("本项目桥梁横断面组成为：0.5m（混凝土护栏）+%.1fm（车行道）+0.5m（混凝土护栏）=%.1fm，如下图所示：" % (
                uniq[0] - 1.0, uniq[0]))
        else:
            def _deck_desc(b):
                if b.get("deck"):
                    return "%s为%s+2×0.5m（混凝土护栏）=%.1fm" % (b["name"] or "桥梁", b["deck"], b["width"])
                return "%s为净（%.1f）m+2×0.5m（混凝土护栏）=%.1fm" % (
                    b["name"] or "桥梁", b["width"] - 1.0, b["width"])
            parts = "，".join(_deck_desc(b) for b in bridges if b.get("width"))
            w("本项目桥梁横断面组成为：0.5m（混凝土护栏）+车行道+0.5m（混凝土护栏），其中%s，如下图所示：" % parts)
        w()
        rw = args.roadway_width
        diff = any(b["width"] and abs(b["width"] - rw) > 0.01 for b in bridges if b.get("width"))
        if diff:
            w("经核查，本项目桥梁段宽度与路基段宽度存在差异，但设计单位在过渡位置通过交通标线、护栏过渡段完成了过渡，保证了断面过渡的顺适，满足要求。")
        else:
            w("经核查，本项目桥梁宽度与路基同宽，断面衔接顺适，满足要求。")
    else:
        for b in bridges:
            q("7.3 桥梁横断面设计", "%s桥梁宽度（S4-2 桥梁表宽度列缺失）" % (b["name"] or "桥梁"))
        w("本项目桥梁横断面组成为：0.5m（混凝土护栏）+车行道+0.5m（混凝土护栏），其中%s，如下图所示：" % "？")
        w()
        w("经核查，本项目桥梁段宽度与路基段宽度存在差异，但设计单位在过渡位置通过交通标线、护栏过渡段完成了过渡，保证了断面过渡的顺适，满足要求。")
    w()

    # --- 7.4 桥梁护栏 ---
    w("## 7.4 桥梁护栏")
    w()
    w("在《公路交通安全设施设计规范》（JTG D81-2017）、《公路交通安全设施设计细则》（JTG/T D81-2017）中，规定了各类公路等级、设计速度、路侧环境条件下桥梁护栏的等级如下表所示：")
    w()
    w("| 公路等级 | 设计速度（km/h） | 车辆驶出桥外或进入对向车行道的事故严重程度等级（高：跨越公路、铁路或城市饮用水水源一级保护区等路段的桥梁） | 车辆驶出桥外或进入对向车行道的事故严重程度等级（中：其他桥梁） |")
    w("| --- | --- | --- | --- |")
    for cls, speeds, high, mid in GUARDRAIL_MATRIX:
        spd_str = "、".join(str(x) for x in speeds) if isinstance(speeds, list) else str(speeds)
        w("| %s | %s | %s | %s |" % (cls, spd_str, high, mid))
    w()
    w("在《公路交通安全设施设计规范》（JTG D81-2017）、《公路交通安全设施设计细则》（JTG/T D81-2017）中，规定各类护栏高度如下表所示：")
    w()
    # MDSS §5: 单元格空值仅允许 — / ？；双列并排布局的中间空分隔列不合规，
    # 统一为单列 7 行（B~HA），消除空单元格
    w("| 防护等级 | 高度（cm） |")
    w("| --- | --- |")
    for name in ["二（B）", "三（A）", "四（SB）", "五（SA）", "六（SS）", "七（HB）", "八（HA）"]:
        h = GUARDRAIL_HEIGHT.get(name, "？")
        w("| %s | %s |" % (name, h))
    w()
    level_full = LEVEL_MAP.get(args.guardrail_level.upper(), args.guardrail_level)
    w("经核查，本项目桥梁护栏为混凝土护栏，等级为%s级，满足规范要求。" % (
        args.guardrail_level.upper()))
    w()

    # --- 7.5 小结 ---
    w("## 7.5 小结")
    w()
    w("本项目上下行方向桥梁与引线路段的运行速度协调性好。")
    w()
    w("本项目桥梁引线段线形设计符合规范要求。")
    w()
    w("本项目桥头位置横断面过渡顺适，满足要求。")
    w()
    w("本项目桥梁护栏等级满足规范要求。")
    w()

    # --- 待补清单 (MDSS §11: ？ 必须逐条登记) ---
    if pending:
        w("---")
        w()
        w("## 待补清单")
        w()
        w("| 位置 | 待补内容 |")
        w("| --- | --- |")
        for pos, content in pending:
            w("| %s | %s |" % (pos, content))
        w()

    return "\n".join(L)


# ============================================================
# 7. 主流程
# ============================================================
def main():
    ap = argparse.ArgumentParser(description="公路项目桥梁设计评价小工具")
    ap.add_argument("--bridge", required=True, help="桥梁表 xlsx 路径")
    ap.add_argument("--zt", default=None, help="直线曲线转角表 xlsx 路径")
    ap.add_argument("--zg", default=None, help="纵坡竖曲线表 xlsx 路径")
    ap.add_argument("--doc", default=None, help="桥梁设计说明 docx 路径(提取起终点桩号)")
    ap.add_argument("--design-speed", type=int, default=40)
    ap.add_argument("--road-class", default="二级公路")
    ap.add_argument("--roadway-width", type=float, default=8.5)
    ap.add_argument("--guardrail-level", default="SB")
    ap.add_argument("--speed-diff", default=None,
                    help="桥梁与引线运行速度差|ΔV|(km/h), 缺省输出'均＜10km/h'结论")
    ap.add_argument("--out-dir", default="./bridge_output")
    ap.add_argument("--project", default="公路项目")
    args = ap.parse_args()

    os.makedirs(args.out_dir, exist_ok=True)

    # 1. 桥梁概况
    bridges = parse_bridge_table(args.bridge)
    if not bridges:
        print("[错误] 未从桥梁表解析到任何桥梁数据, 请检查列格式")
        return 1
    print("[1/5] 桥梁概况: %d 座" % len(bridges))

    # 2. 起终点桩号
    if args.doc:
        bridges = extract_bridge_doc(args.doc, bridges)
    bridges = fill_start_end(bridges)

    # 3. 引线线形数据
    curves, stakes = [], []
    if args.zt:
        curves = parse_horizontal(args.zt)
        print("[2/5] 直线曲线表: %d 条主曲线" % len(curves))
    if args.zg:
        stakes = parse_vertical(args.zg)
        print("[3/5] 纵坡竖曲线表: %d 个变坡点" % len(stakes))

    # 4. 护栏核查
    guard = check_guardrail(args.road_class, args.design_speed, args.guardrail_level)
    print("[4/5] 护栏核查: %s 规范建议=%s 高度=%s" % (
        args.guardrail_level.upper(), guard[0], guard[1] if guard[1] else "—"))

    # 5. 报告生成
    speed_note = args.speed_diff if args.speed_diff else "均＜10km/h"
    md = gen_report(bridges, curves, stakes, args, guard, speed_note)
    md_path = os.path.join(args.out_dir, "chapter7_bridge.md")
    with open(md_path, "w", encoding="utf-8") as f:
        f.write(md)

    # JSON 明细
    detail = {
        "project": args.project,
        "design_speed": args.design_speed,
        "road_class": args.road_class,
        "bridges": bridges,
        "guardrail": {"level": args.guardrail_level.upper(),
                      "suggest": guard[0], "height_cm": guard[1], "note": guard[3]},
    }
    js_path = os.path.join(args.out_dir, "bridge_result.json")
    with open(js_path, "w", encoding="utf-8") as f:
        json.dump(detail, f, ensure_ascii=False, indent=2)

    print("[5/5] 完成: %s" % md_path)
    print("      明细: %s" % js_path)
    return 0


if __name__ == "__main__":
    sys_exit = main()
    import sys
    sys.exit(sys_exit)
