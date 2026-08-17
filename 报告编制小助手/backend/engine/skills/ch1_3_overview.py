# -*- coding: utf-8 -*-
"""
公路项目设计概况及总体评价小工具 - 主生成脚本
生成安全性评价报告第1~3章（概述、建设项目概况、总体评价）Markdown 内容。

用法：
    python build_overview.py input.json -o report_ch1_3.md [--summary summary.md]
    python build_overview.py --example           # 生成示例报告

仅使用 Python 标准库，无第三方依赖。
"""
import argparse
import json
import os
import sys

# ============================================================
# 通用模板内容（依据《公路施工图设计安全性评价--通用模版》内嵌，全项目保持一致）
# ============================================================

EVAL_BACKGROUND_DEF = (
    "公路安全性评价是从公路使用者的角度，按一定的评价程序，采用定性和定量的方法，"
    "对公路交通安全性进行全面、系统的分析与评价。"
)

STAGE_ANNOUNCE = (
    "本次安全性评价的阶段为项目施工图设计阶段，在施工图设计阶段开展安全评价工作能有效地把安全理念"
    "融入施工图设计的各项工作中，及时发现不利于安全的设计，提高项目设计质量，给项目后期运营和养护工作"
    "带来潜在的经济利益和社会效益。根据《公路项目安全性评价规范》（JTG B05-2015），施工图设计阶段"
    "安全性评价的重点为路线技术指标的运用情况、结构物布设的合理性、交通工程及沿线设施建设规模的合理性等；"
    "评价内容包括总体评价和设计要素评价，设计要素评价应针对推荐方案进行；"
    "评价方法包括经验分析法、安全检查清单法、运行速度协调性分析法等。"
)

# ---- 项目建设意义长版补充（对齐 golden 加强版，标准政策文字，不依赖项目数据） ----
POLICY_CTJGQ_2STEP = (
    "2019年中共中央、国务院印发了《交通强国建设纲要》，交通强国大体上要分两步走：第一步，2020年到2035年，"
    "中国基本建成交通强国，进入世界交通强国的行列；第二步，2036年到本世纪中叶，全面建成交通强国，"
    "使中国进入世界交通强国的前列。"
)
POLICY_3D_NET = (
    "为加快建设交通强国，构建现代化高质量国家综合立体交通网，支撑现代化经济体系和社会主义现代化强国建设，"
    "2021年2月，中共中央、国务院印发了《国家综合立体交通网规划纲要（2021—2035年）》，提出加快建设高效率"
    "国家综合立体交通网骨架，以京津冀、长三角、粤港澳大湾区和成渝地区双城经济圈4个地区作为极，构建"
    "“6轴、7廊、8通道”国家综合立体交通网主骨架布局。2022年7月，经国务院批准同意，国家发展改革委、"
    "交通运输部联合印发了《国家公路网规划（2022-2035）》，规划提出：到2035年，全国公路总规模约46.1万公里，"
    "其中国家高速公路约16.2万公里，普通国道约29.9万公里，基本建成覆盖广泛、功能完备、集约高效、绿色智能、"
    "安全可靠的现代化高质量国家公路网。"
)

EVAL_PURPOSES = [
    "对施工图设计中同路线、路侧、桥梁、隧道、平面交叉、交通工程及沿线设施进行全面的安全性评价工作，找出影响行车安全的潜在因素并进行识别和分析；",
    "为完善施工图设计，提出改善措施和优化建议；",
    "对重点路段的安全处置措施提出合理的建议。",
]

LAWS = [
    "《中华人民共和国安全生产法》（2014年中华人民共和国主席令第13号）（2021修正）。",
    "《中华人民共和国劳动法》（1994年中华人民共和国主席令第28号）（2018年第二次修正）。",
    "《中华人民共和国道路交通安全法》（2021年中华人民共和国主席令第81号）。",
    "《中华人民共和国公路法》（中华人民共和国主席令第86号，第十二届全国人民代表大会常务委员会第三十次会议修订2017年）。",
    "《公路安全保护条例》（中华人民共和国国务院令第593号）。",
    "《国务院关于加强道路交通安全工作的意见》（国发〔2012〕30号）。",
]

STANDARDS = [
    "《公路工程技术标准》（JTG B01—2014）。",
    "《公路项目安全性评价规范》（JTG B05—2015）。",
    "《公路项目安全性评价规范释义手册》。",
    "《公路路线设计规范》（JTG D20—2017）。",
    "《公路路基设计规范》（JTG D30—2015）。",
    "《公路桥涵设计通用规范》（JTG D60—2015）。",
    "《公路涵洞设计规范》（JTG/T3365-02-2020）。",
    "《公路桥梁抗风设计规范》（JTG/T 3360-01-2018）。",
    "《公路桥涵施工技术规范》（JTG/T 3650-2020）。",
    "《公路立体交叉设计细则》（JTG/T D21-2014)。",
    "《道路交通标志和标线》（GB 5768.1、GB 5768.3-2025）。",
    "《道路交通标志和标线》（GB 5768.2-2022）。",
    "《道路交通标志和标线》（GB 5768.4-6-2017）。",
    "《高速公路交通工程及沿线设施设计通用规范》（JTG D80—2006）。",
    "《公路交通安全设施设计规范》（JTG D81—2017）。",
    "《公路交通安全设施设计细则》（JTG/T D81—2017）。",
    "《公路交通标志和标线设置规范》（JTG D82—2009）。",
    "《公路限速标志设计规范》（JTG/T 3381-02—2020）。",
    "《公路项目安全性评价规程》(T/CECS G:E10-2021)。",
    "《提升公路连续长陡下坡路段安全通行能力专项行动技术指南》。",
    "《公路隧道设计规范》（第一册土建工程）（JTG-3370.1-2018）。",
    "《公路隧道设计细则》（JTG/TD70-2010）。",
    "《公路隧道设计规范 第二册交通工程与附属设施》（JTG D70/2-2014）。",
    "《收费公路车辆通行车型分类》（JT/T 489-2019）。",
    "《山区普通公路改扩建工程技术规范》（DB52/T 1609-2021）。",
]

PROJECT_DOCS = [
    "本项目合同资料。",
    "工可资料。",
    "初步设计资料。",
    "施工图设计资料。",
    "业主提供的其他相关资料。",
]

WORK_PROCESS_P1 = "接受委托后，我公司立即组织各相关专业技术人员，成立了安全性评价项目组，着手开展安全性评价工作。"
WORK_PROCESS_P2 = "成立安全性评价项目组，在接到委托后，本单位在第一时间成立项目组，并与业主单位和设计单位进行了初步沟通。"
WORK_PROCESS_P3 = "后续随时与设计单位沟通，并根据设计文件的编制及时修编报告，形成了本项目安全性评价报告的送审稿。"

TECH_ROUTE_P1 = (
    "本次安全性评价遵循“预防胜于改造，防患于未然”的原则，运用安全系统工程的原理和方法"
    "对道路可能存在的危险及可能产生的后果进行评价和预测，并提出相应改善措施，预防事故发生或降低事故严重性，"
    "以期达到提高道路系统安全水平的目的。"
)
TECH_ROUTE_P2 = (
    "为确保本项目建设工程的顺利实施，全面保障项目通车后的行车安全，项目组以规范符合性检查、运行速度一致性评价、"
    "交通运行分析为主要安全评价方法，在有关图纸、交通量及车型构成等资料的收集和内业分析的基础上，"
    "对路线、路基路面、桥梁、隧道、路线交叉及交通工程的安全性进行核查评价，明确存在的安全问题和需要改造的路段，"
    "最后根据可能产生的风险的危险程度提出相应的安全对策和建议。"
)

OTHER_NOTE = "本文所述，上行方向为桩号由小至大方向，反之则为下行方向。"

# 二级公路设计服务水平下的最大服务交通量（表2.3-3）
SERVICE_TABLE = [
    ["设计速度（km/h）", "基准通行能力(pcu/h)", "不准超车区比例（%）", "v/C", "设计服务水平下的最大服务交通量(pcu/h)"],
    ["80", "2800", "＜30", "0.64", "1800"],
    ["60", "1400", "30～70", "0.48", "650"],
    ["40", "1300", "＞70", "0.35", "450"],
]

# 车型折算系数（表2.3-4）
VEHICLE_COEF_TABLE = [
    ["代表车型", "折算系数", "说明", "对应收费车型"],
    ["小客车", "1", "座位≤19座的客车和载质量≤2t的货车", "一型车、其他车"],
    ["中型车", "1.5", "座位＞19座的客车和2t＜载质量≤7t的货车", "二、三型车"],
    ["大型车", "2.5", "7t＜载质量≤20t的货车", "四型车"],
    ["汽车列车", "4", "载质量＞20t的货车", "五型车"],
]

PLACEHOLDER = "？"


# ============================================================
# 工具函数
# ============================================================

def md_table(headers, rows):
    """生成 Markdown 管道表格。"""
    lines = ["| " + " | ".join(str(h) for h in headers) + " |",
             "| " + " | ".join("---" for _ in headers) + " |"]
    for r in rows:
        lines.append("| " + " | ".join(str(c) for c in r) + " |")
    return "\n".join(lines)


def val(data, key, default=""):
    """安全取值：None/空字符串 → 占位符。"""
    v = data.get(key, default) if isinstance(data, dict) else default
    if v is None or v == "":
        return PLACEHOLDER
    return v


def first_nonempty(*vals):
    for v in vals:
        if v and v != PLACEHOLDER:
            return v
    return PLACEHOLDER


# ============================================================
# 章节生成
# ============================================================

def gen_ch1(p):
    """第1章 概述"""
    proj = p.get("project", {})
    name = val(proj, "name")
    stage = val(proj, "stage")
    lines = []
    lines.append("# 概述\n")
    lines.append("## 评价背景\n")
    lines.append(EVAL_BACKGROUND_DEF + "\n")

    # 1.1.1 项目建设意义
    lines.append("### 项目建设意义\n")
    sig = p.get("significance", "")
    # 长版增强（对齐 golden 加强版）：significance 输入含【政策短版句+项目定位+老路状况】，
    # 若缺《交通强国建设纲要》两步走与《国家综合立体交通网规划纲要》等标准政策补充段，则在
    # 第一段（政策句）后插入长版文字（栋哥反馈：网页端生成的政策描述比提示词版短）。
    if sig and "两步走" not in sig:
        _paras = [s for s in sig.split("\n\n") if s.strip()]
        if _paras:
            sig = (_paras[0] + "\n\n" + POLICY_CTJGQ_2STEP + "\n\n" + POLICY_3D_NET
                   + ("\n\n" + "\n\n".join(_paras[1:]) if len(_paras) > 1 else ""))
    lines.append(sig + "\n" if sig else PLACEHOLDER + "\n")

    # 1.1.2 项目概况
    lines.append("### 项目概况\n")
    brief = p.get("project_brief", "")
    lines.append(brief + "\n" if brief else PLACEHOLDER + "\n")
    lines.append(STAGE_ANNOUNCE + "\n")

    # 1.2 评价目的
    lines.append("## 评价目的\n")
    lines.append("本次评价工作主要针对施工图设计成果展开具体安全性评价，实现以下目的：\n")
    for i, purpose in enumerate(EVAL_PURPOSES, 1):
        lines.append(f"{i}. {purpose}\n")

    # 1.3 评价依据
    lines.append("## 评价依据\n")
    lines.append("本次评价工作主要评价的技术标准规范和相关文献资料如下：\n")
    lines.append("### （一）依据的法律、法规、规章和文件\n")
    for item in LAWS:
        lines.append(f"- {item}")
    lines.append("")
    lines.append("### （二）主要的技术标准、规范和规程\n")
    for item in STANDARDS:
        lines.append(f"- {item}")
    lines.append("")
    lines.append("### （三）工程项目有关技术文件、资料\n")
    for item in PROJECT_DOCS:
        lines.append(f"- {item}")
    lines.append("")

    # 1.4 工作过程
    lines.append("## 工作过程\n")
    lines.append(WORK_PROCESS_P1 + "\n")
    lines.append(WORK_PROCESS_P2 + "\n")
    lines.append("### 工作时间\n")
    work_time = p.get("work_time", "")
    lines.append((work_time + "\n") if work_time else PLACEHOLDER + "\n")
    lines.append(WORK_PROCESS_P3 + "\n")

    # 1.5 技术路线
    lines.append("## 技术路线\n")
    lines.append(TECH_ROUTE_P1 + "\n")
    lines.append(TECH_ROUTE_P2 + "\n")

    # 1.6 其他说明
    lines.append("## 其他说明\n")
    lines.append(OTHER_NOTE + "\n")
    return "\n".join(lines)


def gen_ch2(p):
    """第2章 建设项目概况"""
    proj = p.get("project", {})
    name = val(proj, "name")
    lines = []
    lines.append("# 建设项目概况\n")

    # 2.1 工程概况
    lines.append("## 工程概况\n")
    lines.append("### 项目区位\n")
    loc = p.get("location_desc", "")
    lines.append((loc + "\n") if loc else PLACEHOLDER + "\n")
    lines.append("**图2.1-1 项目区位图**\n")
    lines.append("（项目区位图，随文附图）\n")

    lines.append("### 主要控制点\n")
    cps = p.get("control_points", [])
    if cps:
        lines.append("本项目推荐线主要控制点为" + "、".join(str(c) for c in cps) + "。\n")
    else:
        lines.append(PLACEHOLDER + "\n")

    lines.append("### 主要工程规模\n")
    lines.append("本项目推荐线的建设规模及主要工程内容见下表：\n")
    lines.append("**表2.1-2 推荐线建设规模及主要工程内容一览表**\n")
    sc = p.get("scale", {})
    scale_rows = [
        ["1", "路线长度", "km", val(sc, "road_length_km")],
        ["2", "计价土石方", "万m³", val(sc, "earthwork_wanm3")],
        ["3", "路面", "千m³", val(sc, "pavement_1000m3")],
        ["4", "软基处理", "千m³", val(sc, "softsoil_1000m3")],
        ["5", "防护工程", "千m³", val(sc, "protection_1000m3")],
        ["6", "排水工程", "千m³", val(sc, "drainage_1000m3")],
        ["7", "大桥", "m/座", val(sc, "bridge_big", "—")],
        ["7", "中桥", "m/座", val(sc, "bridge_medium", "—")],
        ["7", "小桥", "m/座", val(sc, "bridge_small", "—")],
        ["8", "涵洞", "m/道", val(sc, "culvert", "—")],
        ["9", "隧道", "m/座", val(sc, "tunnel_short", "—")],
        ["10", "征地", "亩", val(sc, "land_mu")],
        ["11", "平面交叉", "处", val(sc, "intersection")],
        ["12", "分离式立体交叉", "处", val(sc, "interchange", "—")],
        ["13", "管线交叉", "处", val(sc, "pipeline_cross")],
    ]
    lines.append(md_table(["序号", "指标", "单位", "数量"], scale_rows) + "\n")

    # 2.2 自然地理状况
    lines.append("## 自然地理状况\n")
    nat = p.get("nature", {})
    lines.append("### 地理位置\n")
    lines.append((val(nat, "geo_location") + "\n") if val(nat, "geo_location") != PLACEHOLDER else PLACEHOLDER + "\n")
    lines.append("### 地形地貌\n")
    lines.append((val(nat, "landform") + "\n") if val(nat, "landform") != PLACEHOLDER else PLACEHOLDER + "\n")
    lines.append("### 水文气象\n")
    lines.append("#### 气象\n")
    lines.append((val(nat, "climate") + "\n") if val(nat, "climate") != PLACEHOLDER else PLACEHOLDER + "\n")
    lines.append("#### 水文\n")
    lines.append("##### 地表水\n")
    lines.append((val(nat, "hydrology_surface") + "\n") if val(nat, "hydrology_surface") != PLACEHOLDER else PLACEHOLDER + "\n")
    lines.append("##### 地下水\n")
    lines.append((val(nat, "hydrology_ground") + "\n") if val(nat, "hydrology_ground") != PLACEHOLDER else PLACEHOLDER + "\n")
    lines.append("### 地质条件\n")
    lines.append((val(nat, "geology") + "\n") if val(nat, "geology") != PLACEHOLDER else PLACEHOLDER + "\n")
    bg = nat.get("bad_geology", [])
    if bg:
        lines.append("沿线不良地质现象主要有：\n")
        for i, item in enumerate(bg, 1):
            lines.append(f"{i}. {item}")
        lines.append("")
    lines.append((val(nat, "earthquake") + "\n") if val(nat, "earthquake") != PLACEHOLDER else PLACEHOLDER + "\n")

    # 2.3 交通量及服务水平
    lines.append("## 交通量及服务水平\n")
    lines.append("### 交通量\n")
    tr = p.get("traffic", {})
    lines.append("根据工可资料，本项目各特征年的远景交通量预测结果见下表：\n")
    lines.append("**表2.3-1 本项目远景交通量（单位：辆（小客车）/日）**\n")
    pred = tr.get("prediction", [])
    if pred:
        years = [str(x["year"]) for x in pred]
        lines.append(md_table(["路段", "年份/车型"] + years, [
            ["G000", "客车"] + [str(x.get("passenger", "")) for x in pred],
            ["G000", "货车"] + [str(x.get("freight", "")) for x in pred],
            ["—", "合计"] + [str(x.get("total", "")) for x in pred],
        ]) + "\n")
    else:
        lines.append(PLACEHOLDER + "\n")
    mix = tr.get("vehicle_mix", [])
    if mix:
        lines.append("未来年份车型构成预测结果（折算数，单位：%）如下表所示：\n")
        lines.append("**表2.3-2 未来年份车型构成预测结果（折算数）**\n")
        lines.append(md_table(["车型比例", "小货", "中货", "大货", "小客", "大客"], [
            [str(x["year"])] + [str(x.get(k, "")) + "%" for k in
                                ("small_freight", "mid_freight", "big_freight", "small_passenger", "big_passenger")]
            for x in mix
        ]) + "\n")

    lines.append("### 服务水平\n")
    lines.append("#### （一）基本规定\n")
    lines.append(
        "服务水平，是指道路使用者从道路状况、交通条件、运行环境等方面可能得到的服务程度或服务质量，"
        "如可以提供的行车速度、舒适、方便、司机的视野以及经济安全等方面所能得到的实际效果和服务程度。\n")
    lines.append(
        "在不同的服务水平条件下，交通安全影响的突出重点有所不同。具体表现为：服务水平高，驾驶员行车自由度大，"
        "虽然受交通流中其他车辆的干扰影响小，但通常会伴随着较快的行车速度，通行效率往往较高；服务水平较低时，"
        "车流处于不稳定状态，驾驶自由度低，表现为车辆间干扰大，容易发生剐蹭、追尾等事故。\n")
    lines.append("根据《公路工程技术标准》（JTGB01-2014）、《公路路线设计规范》（JTG D20-2017）的相关规定，"
                 "二级公路服务水平应不低于四级。\n")
    lines.append("《公路路线设计规范》（JTG D20-2017）规定，二级公路设计服务水平下的最大服务交通量应按下表选用：\n")
    lines.append("**表2.3-3 二级公路设计服务水平下的最大服务交通量**\n")
    lines.append(md_table(SERVICE_TABLE[0], SERVICE_TABLE[1:]) + "\n")
    lines.append("服务水平的计算，应结合道路交通量和通行能力计算。\n")
    lines.append("#### （二）车型折算\n")
    lines.append("在进行服务水平计算时，需要对各种不同车型进行归一折算，一般而言，不同车型折算系数如下表所示：\n")
    lines.append("**表2.3-4 车型折算系数表**\n")
    lines.append(md_table(VEHICLE_COEF_TABLE[0], VEHICLE_COEF_TABLE[1:]) + "\n")
    lines.append("#### （三）通行能力\n")
    lines.append(
        "根据《公路路线设计规范》（JTG D20-2017）3.4.2的规定，二级公路通行能力应结合设计通行能力、"
        "设计服务水平下的最大服务交通量、交通组成修正系数、方向分布系数、车道宽度、路肩宽度修正系数、"
        "路侧干扰修正系数综合确定。一般通过下式计算：\n")
    lines.append("（式2.3-1）\n")
    lines.append("#### （四）服务水平\n")
    sl = tr.get("service_level", "")
    lines.append((sl + "\n") if sl else PLACEHOLDER + "\n")

    # 2.4 主要技术指标
    lines.append("## 主要技术指标\n")
    lines.append("根据施工图设计相关资料，本项目推荐线主要指标采用如下表：\n")
    lines.append("**表2.4-1 主要技术指标表**\n")
    ti = p.get("tech_indicators", [])
    if ti:
        lines.append(md_table(["序号", "项目", "单位", "指标"], [
            [str(i + 1), x.get("item", ""), x.get("unit", ""), x.get("value", "")] for i, x in enumerate(ti)
        ]) + "\n")
    else:
        lines.append(PLACEHOLDER + "\n")

    # 2.5 与本项目相关的交通情况
    lines.append("## 与本项目相关的交通情况\n")
    rt = p.get("related_traffic", {})
    lines.append("### （一）铁路、航空\n")
    lines.append((val(rt, "rail_air") + "\n") if val(rt, "rail_air") != PLACEHOLDER else PLACEHOLDER + "\n")
    lines.append("### （二）高速公路\n")
    lines.append((val(rt, "expressway") + "\n") if val(rt, "expressway") != PLACEHOLDER else PLACEHOLDER + "\n")
    lines.append("### （三）国道\n")
    lines.append((val(rt, "national_road") + "\n") if val(rt, "national_road") != PLACEHOLDER else PLACEHOLDER + "\n")
    lines.append("### （四）其他公路\n")
    lines.append((val(rt, "other_road") + "\n") if val(rt, "other_road") != PLACEHOLDER else PLACEHOLDER + "\n")
    return "\n".join(lines)


def gen_ch3(p):
    """第3章 总体评价"""
    ov = p.get("overall", {})
    lines = []
    lines.append("# 总体评价\n")
    lines.append("## 项目特点分析\n")
    feats = ov.get("features", [])
    if feats:
        for i, f in enumerate(feats, 1):
            lines.append(f"{i}. {f}\n")
    else:
        lines.append(PLACEHOLDER + "\n")

    lines.append("## 初步设计阶段相关意见执行情况\n")
    opinions = ov.get("init_design_opinions", [])
    if opinions:
        lines.append("根据初步设计会议纪要及评审意见，设计单位在施工图设计阶段对相关意见的执行情况如下：\n")
        for i, op in enumerate(opinions, 1):
            lines.append(f"**（{'一二三四五六七八九十'[i-1] if i <= 10 else i}）意见及执行情况**\n")
            lines.append(f"初步设计审查意见：{op.get('opinion', PLACEHOLDER)}\n")
            lines.append(f"执行情况：{op.get('execution', PLACEHOLDER)}\n")
    else:
        lines.append(PLACEHOLDER + "\n")

    lines.append("## 对外验收意见的执行情况\n")
    acc = ov.get("acceptance", "")
    lines.append((acc + "\n") if acc else PLACEHOLDER + "\n")
    return "\n".join(lines)


def build_report(p):
    """汇总第1~3章。"""
    proj = p.get("project", {})
    name = val(proj, "name")
    stage = val(proj, "stage")
    date = val(proj, "report_date")
    company = val(proj, "company")

    parts = []
    # 报告标题：name 常已含设计阶段（如"…两阶段施工图设计"），stage 若已包含在 name 中则不再重复拼接
    title_name = name
    if stage and stage not in title_name:
        title_name += stage
    parts.append(f"# {title_name}安全性评价报告\n")
    parts.append(f"**（第1章～第3章）**\n")
    parts.append("---\n")
    parts.append(gen_ch1(p))
    parts.append("---\n")
    parts.append(gen_ch2(p))
    parts.append("---\n")
    parts.append(gen_ch3(p))
    parts.append("---\n")
    parts.append(f"*（第4章及以后章节将按施工图设计安全性评价通用模板要求另行编制）*\n")
    return "\n".join(parts)


def gen_summary(p):
    """要点清单（供人工复核）。"""
    proj = p.get("project", {})
    sc = p.get("scale", {})
    tr = p.get("traffic", {})
    lines = ["# 设计概况与总体评价要点清单", ""]
    lines.append(f"- 项目名称：{val(proj, 'name')}")
    lines.append(f"- 报告阶段：{val(proj, 'stage')}")
    lines.append(f"- 技术标准：{val(proj, 'road_class')}，设计速度 {val(proj, 'design_speed')} km/h")
    lines.append(f"- 路线长度：{val(proj, 'route_length_km')} km（{val(proj, 'chain_start')}~{val(proj, 'chain_end')}）")
    if val(proj, "new_road_km") != PLACEHOLDER:
        lines.append(f"- 新建 {val(proj, 'new_road_km')} km + 改建 {val(proj, 'rebuilt_km')} km，老路利用率 {val(proj, 'old_util_ratio')}%")
    lines.append(f"- 工程规模：中桥 {val(sc, 'bridge_medium', '—')}，涵洞 {val(sc, 'culvert', '—')}，隧道 {val(sc, 'tunnel_short', '—')}，平面交叉 {val(sc, 'intersection')} 处")
    pred = tr.get("prediction", [])
    if pred:
        last = pred[-1]
        lines.append(f"- 远景交通量（{last['year']}年）：{last.get('total', PLACEHOLDER)} pcu/d")
    lines.append("")
    lines.append("## 待补数据项")
    lines.append("")
    lines.append("（人工核对：以上含占位符字段需补充）")
    return "\n".join(lines)


def find_placeholders(p):
    """扫描 JSON 中缺失字段，输出待补清单。"""
    missing = []

    def walk(node, path):
        if isinstance(node, dict):
            for k, v in node.items():
                walk(v, f"{path}.{k}" if path else k)
        elif isinstance(node, list):
            for i, v in enumerate(node):
                walk(v, f"{path}[{i}]")
        elif node is None or node == "":
            missing.append(path)

    walk(p, "")
    return missing


def main():
    ap = argparse.ArgumentParser(description="公路项目设计概况及总体评价小工具 - 生成安评报告第1~3章")
    ap.add_argument("input", nargs="?", help="输入 JSON 文件路径")
    ap.add_argument("-o", "--output", default="report_ch1_3.md", help="输出 Markdown 文件路径")
    ap.add_argument("--summary", help="可选：输出要点清单文件路径")
    ap.add_argument("--example", action="store_true", help="使用 examples/example_input_g000.json 生成示例报告")
    args = ap.parse_args()

    if args.example:
        here = os.path.dirname(os.path.abspath(__file__))
        input_path = os.path.join(here, "..", "examples", "example_input_g000.json")
        args.output = os.path.join(here, "..", "examples", "example_report_ch1_3.md")
    else:
        if not args.input:
            ap.error("请输入输入 JSON 文件路径（或使用 --example）")
        input_path = args.input

    with open(input_path, "r", encoding="utf-8") as f:
        data = json.load(f)

    report = build_report(data)
    with open(args.output, "w", encoding="utf-8") as f:
        f.write(report)
    print(f"[OK] 第1~3章报告已生成：{args.output}")

    if args.summary:
        with open(args.summary, "w", encoding="utf-8") as f:
            f.write(gen_summary(data))
        print(f"[OK] 要点清单已生成：{args.summary}")

    missing = find_placeholders(data)
    if missing:
        print("[提示] 以下字段缺失（报告中以'？'占位，请补充）：")
        for m in missing:
            print(f"  - {m}")
    else:
        print("[提示] 输入数据完整，无占位符。")


if __name__ == "__main__":
    main()
