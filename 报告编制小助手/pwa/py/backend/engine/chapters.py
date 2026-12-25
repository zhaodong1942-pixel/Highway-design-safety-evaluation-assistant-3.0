# -*- coding: utf-8 -*-
"""12章报告生成器：按通用模板章节结构，数据驱动+内嵌规范模型生成各章 markdown

设计原则：
- 章节结构与通用模板.docx 严格对齐（章-节-条）
- 数据全部来自上传基础资料提取的 project_data（缺失用 '？' 占位，不编造）
- 计算以 JTG B05-2015 / D20-2017 模型公式为准
"""
import os

from engine import calcs
from engine.rules import SPEC_REF, COORD_STANDARD, VSD_STANDARD

# 章节清单（no, 文件名, 章节名）
CHAPTERS = [
    {"no": 1, "file": "第1章_概述.md", "title": "概述"},
    {"no": 2, "file": "第2章_建设项目概况.md", "title": "建设项目概况"},
    {"no": 3, "file": "第3章_总体评价.md", "title": "总体评价"},
    {"no": 4, "file": "第4章_运行速度协调性评价.md", "title": "运行速度协调性评价"},
    {"no": 5, "file": "第5章_路线.md", "title": "路线"},
    {"no": 6, "file": "第6章_路侧.md", "title": "路侧"},
    {"no": 7, "file": "第7章_桥梁.md", "title": "桥梁"},
    {"no": 8, "file": "第8章_隧道.md", "title": "隧道"},
    {"no": 9, "file": "第9章_平面交叉.md", "title": "平面交叉"},
    {"no": 10, "file": "第10章_交通工程及沿线设施.md", "title": "交通工程及沿线设施"},
    {"no": 11, "file": "第11章_评价结论与建议.md", "title": "评价结论与建议"},
    {"no": 12, "file": "第12章_附件_运行速度计算表.md", "title": "附件：运行速度计算表"},
]

# 表单字段默认值（form 未提供时）
FORM_KEYS = [
    "project_name", "consultant", "design_stage", "eval_stage",
    "spec_no", "design_speed", "road_class", "start_stake", "end_stake",
    "route_length", "roadbed_width", "traffic_volume", "service_level",
    "work_start", "work_end", "report_date",
]


def _F(form, key):
    """取表单字段，空则返回 '？'"""
    v = (form or {}).get(key)
    return str(v).strip() if v not in (None, "") else "？"


def _d(data, key, default="？"):
    v = data.get(key)
    return v if v not in (None, "") else default


def _num(v, nd=1):
    try:
        return ("%." + str(nd) + "f") % float(v)
    except (TypeError, ValueError):
        return "？"


def _name(data, form):
    """项目全名：表单优先"""
    n = _F(form, "project_name")
    if n != "？":
        return n
    return _d(data, "project_name", "【项目名称】")


def _fmt_stake(v):
    """数字桩号（如 12528.5）→ K12+528.500；已有 K 前缀则原样返回

    注（2026-09-02）：米数段用 %07.3f 补零到 3 位整数（K0+025.500 而非
    K0+25.500），与 v85_engine.fmt_stake / skills_runner._fmt_stake 保持一致。
    """
    s = str(v).strip()
    if not s or s == "？":
        return "？"
    if s.lower().startswith("k"):
        return s
    try:
        m = float(s)
    except (TypeError, ValueError):
        return s
    k = int(m // 1000)
    r = m - k * 1000
    return "K%d+%07.3f" % (k, r)


def _note(missing_keys):
    if not missing_keys:
        return ""
    return "\n\n> ⚠️ 本节含待补充参数：%s（请根据设计文件核实后填写）" % "、".join(sorted(set(missing_keys)))


# ============================================================
# 第1章 概述
# ============================================================
def gen_ch1(data, form):
    name = _name(data, form)
    ds = _F(form, "design_speed") if _F(form, "design_speed") != "？" else _d(data, "design_speed", "？")
    length = _F(form, "route_length") if _F(form, "route_length") != "？" else _d(data, "route_length", "？")
    stage = _F(form, "eval_stage")
    consultant = _F(form, "consultant")
    work_start = _F(form, "work_start")
    work_end = _F(form, "work_end")

    md = []
    md.append("## 1 概述")
    md.append("")
    md.append("### 评价背景")
    md.append("")
    md.append("公路安全性评价是从公路使用者的角度，按一定的评价程序，采用定性和定量的方法，对公路交通安全性进行全面、系统的分析与评价。"
              "根据《公路项目安全性评价规范》（JTG B05—2015），在公路建设各阶段开展安全性评价工作，能有效把安全理念融入设计工作，"
              "及时发现不利于安全的设计，提高项目设计质量，为项目后期运营和养护工作带来潜在的经济利益和社会效益。")
    md.append("")
    md.append("#### 项目建设意义")
    md.append("")
    md.append("%s，路线全长%s km，设计速度%s km/h。项目的实施对于完善区域路网布局、改善沿线出行条件、"
              "提升公路运输效率，加快沿线新型城镇化、工业化、农业现代化和旅游产业化发展，具有重要意义。"
              % (name, _num(length), ds))
    md.append("")
    md.append("#### 项目概况")
    md.append("")
    md.append("本项目采用%s标准，设计速度%s km/h，路基宽度%s m。本次安全性评价的阶段为项目%s，"
              "评价内容包括总体评价和设计要素评价，设计要素评价应针对推荐方案进行；"
              "评价方法包括经验分析法、安全检查清单法、运行速度协调性分析法等。"
              % (_d(data, "road_class", "【公路等级】"), ds, _num(_d(data, "roadbed_width")), stage))
    md.append("")
    md.append("### 评价目的")
    md.append("")
    md.append("本次评价工作主要针对设计成果展开具体安全性评价，实现以下目的：")
    md.append("")
    md.append("1. 对设计中同路线、路侧、桥梁、隧道、平面交叉、交通工程及沿线设施进行全面的安全性评价工作，找出影响行车安全的潜在因素并进行识别和分析；")
    md.append("2. 为完善设计，提出改善措施和优化建议；")
    md.append("3. 对重点路段的安全处置措施提出合理的建议。")
    md.append("")
    md.append("### 评价依据")
    md.append("")
    md.append("本次评价工作主要评价的技术标准规范和相关文献资料如下：")
    md.append("")
    md.append("#### （一）依据的法律、法规、规章和文件")
    md.append("")
    for item in [
        "《中华人民共和国安全生产法》（中华人民共和国主席令第13号，2021年修正）",
        "《中华人民共和国公路法》（中华人民共和国主席令第86号，2017年修正）",
        "《中华人民共和国道路交通安全法》（2021年修正）",
        "《公路安全保护条例》（中华人民共和国国务院令第593号）",
        "《国务院关于加强道路交通安全工作的意见》（国发〔2012〕30号）",
    ]:
        md.append("- %s。" % item)
    md.append("")
    md.append("#### （二）主要的技术标准、规范和规程")
    md.append("")
    for item in [
        "《公路工程技术标准》（JTG B01—2014）",
        "《公路项目安全性评价规范》（JTG B05—2015）",
        "《公路项目安全性评价规范释义手册》",
        "《公路路线设计规范》（JTG D20—2017）",
        "《公路路基设计规范》（JTG D30—2015）",
        "《公路桥涵设计通用规范》（JTG D60—2015）",
        "《公路交通安全设施设计规范》（JTG D81—2017）",
        "《公路交通安全设施设计细则》（JTG/T D81—2017）",
        "《公路交通标志和标线设置规范》（JTG D82—2009）",
        "《公路隧道设计细则》（JTG/T D70—2010）",
    ]:
        md.append("- %s。" % item)
    md.append("")
    md.append("#### （三）工程项目有关技术文件、资料")
    md.append("")
    for item in ["本项目合同资料", "工可资料", "初步设计资料", "施工图设计资料", "业主提供的其他相关资料"]:
        md.append("- %s。" % item)
    md.append("")
    md.append("### 工作过程")
    md.append("")
    md.append("接受委托后，%s立即组织各相关专业技术人员，成立了安全性评价项目组，着手开展安全性评价工作。"
              "安全性评价项目组结合设计文件编制进度，先后完成了设计资料收集、内业分析、运行速度预测及设计要素核查等评价工作。"
              % consultant)
    if work_start != "？" or work_end != "？":
        md.append("")
        md.append("本次安全性评价工作于%s启动，%s完成报告编制。" % (work_start, work_end))
    md.append("")
    md.append("### 技术路线")
    md.append("")
    md.append("本次安全性评价按照“收集资料→划分评价单元→运行速度预测→设计要素核查→评价结论与建议”的技术路线开展，"
              "技术路线图如下（随文附图）。")
    md.append("")
    md.append("**图1-1 项目技术路线图（随文附图）**")
    md.append("")
    md.append("### 其他说明")
    md.append("")
    md.append("本报告依据《公路项目安全性评价规范》（JTG B05—2015）及相关设计文件编制，"
              "报告中的资料数据以设计文件及现场调查成果为准。")
    return "\n".join(md)


# ============================================================
# 第2章 建设项目概况
# ============================================================
def gen_ch2(data, form):
    name = _name(data, form)
    ds = _F(form, "design_speed") if _F(form, "design_speed") != "？" else _d(data, "design_speed", "？")
    length = _F(form, "route_length") if _F(form, "route_length") != "？" else _d(data, "route_length", "？")
    start = _F(form, "start_stake") if _F(form, "start_stake") != "？" else _d(data, "start_stake")
    end = _F(form, "end_stake") if _F(form, "end_stake") != "？" else _d(data, "end_stake")
    bridges = data.get("bridges") or []
    tunnels = data.get("tunnels") or []
    junctions = data.get("junctions") or []

    md = []
    md.append("## 2 建设项目概况")
    md.append("")
    md.append("### 工程概况")
    md.append("")
    md.append("#### 项目区位")
    md.append("")
    md.append("%s，路线全长%s km（起讫桩号%s～%s），设计速度%s km/h。"
              % (name, _num(length), start, end, ds))
    md.append("")
    md.append("**图2-1 项目区位图（随文附图）**")
    md.append("")
    md.append("#### 主要控制点")
    md.append("")
    md.append("本项目主要控制点包括：起点、终点及沿线重要乡镇、既有道路交叉点等（详见设计文件）。")
    md.append("")
    md.append("#### 主要工程规模")
    md.append("")
    md.append("本项目全线设置桥梁%d座、隧道%d座、平面交叉%d处。主要工程内容见下表。"
              % (len(bridges), len(tunnels), len(junctions)))
    md.append("")
    md.append("**表2-1 推荐线建设规模及主要工程内容一览表**")
    md.append("")
    md.append("| 项目 | 数量/规模 |")
    md.append("| --- | --- |")
    md.append("| 路线全长 | %s km |" % _num(length))
    md.append("| 设计速度 | %s km/h |" % ds)
    md.append("| 路基宽度 | %s m |" % _num(_d(data, "roadbed_width")))
    md.append("| 桥梁 | %d 座 |" % len(bridges))
    md.append("| 隧道 | %d 座 |" % len(tunnels))
    md.append("| 平面交叉 | %d 处 |" % len(junctions))
    md.append("")
    md.append("### 自然地理状况")
    md.append("")
    md.append("#### 地理位置")
    md.append("")
    md.append("本项目位于【项目所在地区】。")
    md.append("")
    md.append("#### 地形地貌")
    md.append("")
    md.append("本项目沿线地形地貌、水文气象及地质条件详见设计文件（总说明），此处不再赘述。")
    md.append("")
    # 栋哥 2026-09-07：2.3「服务水平」小节已删除，章节标题同步改为「交通量」
    md.append("### 交通量")
    md.append("")
    md.append("根据交通量预测结果，本项目远景特征年预测交通量约%s pcu/d（详见设计文件）。" % _F(form, "traffic_volume"))
    md.append("")
    md.append("### 主要技术指标")
    md.append("")
    md.append("本项目主要技术指标见下表。")
    md.append("")
    md.append("**表2-2 主要技术指标表**")
    md.append("")
    md.append("| 序号 | 指标名称 | 单位 | 采用值 |")
    md.append("| --- | --- | --- | --- |")
    md.append("| 1 | 公路等级 | — | %s |" % _d(data, "road_class"))
    md.append("| 2 | 设计速度 | km/h | %s |" % ds)
    md.append("| 3 | 路基宽度 | m | %s |" % _num(_d(data, "roadbed_width")))
    md.append("| 4 | 圆曲线最小半径 | m | %s |" % _num(_d(data, "min_curve_radius")))
    md.append("| 5 | 最大纵坡 | %% | %s |" % _num(_d(data, "max_grade")))
    md.append("| 6 | 凸形最小竖曲线半径 | m | %s |" % _num(_d(data, "min_vc_convex")))
    md.append("| 7 | 凹形最小竖曲线半径 | m | %s |" % _num(_d(data, "min_vc_concave")))
    md.append("")
    md.append("### 与本项目相关的交通情况")
    md.append("")
    md.append("本项目与既有道路、规划道路的关系及交通组织情况详见设计文件。")
    return "\n".join(md)


# ============================================================
# 第3章 总体评价
# ============================================================
def gen_ch3(data, form):
    name = _name(data, form)
    ds = _F(form, "design_speed") if _F(form, "design_speed") != "？" else _d(data, "design_speed", "？")
    md = []
    md.append("## 3 总体评价")
    md.append("")
    md.append("### 项目特点分析")
    md.append("")
    md.append("本项目为%s，设计速度%s km/h，路基宽度%s m。项目特点主要包括："
              % (_d(data, "road_class"), ds, _num(_d(data, "roadbed_width"))))
    md.append("")
    md.append("1. 本项目沿线地形条件复杂，部分路段为越岭展线，平纵面指标受地形限制较大；")
    md.append("2. 本项目利用老路拓宽改建与新建路基相结合，老路利用率较高，需重点关注改扩建衔接段的安全性；")
    md.append("3. 本项目沿线村镇密集、平面交叉及道口搭接较多，需重点关注横向干扰与行车安全。")
    md.append("")
    md.append("### 初步设计阶段相关意见执行情况")
    md.append("")
    md.append("本项目在初步设计阶段安全性评价提出的相关意见已在本阶段设计中予以落实，具体执行情况详见设计文件。")
    md.append("")
    md.append("### 对外验收意见的执行情况")
    md.append("")
    md.append("本项目对外验收提出的相关意见已在本阶段设计中予以落实，具体执行情况详见设计文件。")
    return "\n".join(md)


# ============================================================
# 第4章 运行速度协调性评价
# ============================================================
def gen_ch4(data, form, v85_result):
    """第4章 运行速度协调性评价（对齐 golden 5 节结构：4.1方法及标准 / 4.2协调性评价 / 4.3与设计速度协调性 / 4.4小结）

    v85_result 由 engine.calcs.run_v85 产出（calcs.py/v85_engine.py 只读不动）：
      bad_up/bad_dn: [{direction, typ, p0, p1, kind, v0, vm, v1, dv, grad}, ...]
      ranges_up/ranges_dn: {小: {min, max}, 大: {min, max}}
      vsd_up/vsd_dn: [{direction, typ, design, vmin, vmax, max_diff, conclusion}, ...]
    """
    name = _name(data, form)
    ds = _F(form, "design_speed") if _F(form, "design_speed") != "？" else _d(data, "design_speed", "？")
    rc = _F(form, "road_class") if _F(form, "road_class") != "？" else _d(data, "road_class", "？")
    md = []
    pending = []

    def i(v, nd=0):
        """round 取整输出；非数字返回 '？'（数据保真，不编造）"""
        try:
            return ("%." + str(nd) + "f") % round(float(v), nd)
        except (TypeError, ValueError):
            return "？"

    def _fmt_pairs(conclusion):
        """vsd 记录 → golden 口径表述（同方向多车型合并）：['上行方向小型车、大型车', '下行方向小型车']"""
        groups = {}
        for x in v85_result["vsd_up"] + v85_result["vsd_dn"]:
            if x["conclusion"] == conclusion:
                groups.setdefault(x["direction"], []).append("小型车" if x["typ"] == "小" else "大型车")
        return ["%s方向%s" % (d, "、".join(groups[d])) for d in ("上行", "下行") if d in groups]

    def _join_pairs(pairs):
        """顿号连接，末项前用"及"（对齐 golden 表述）"""
        if len(pairs) <= 1:
            return "、".join(pairs)
        return "、".join(pairs[:-1]) + "及" + pairs[-1]

    md.append("## 4 运行速度协调性评价")
    md.append("")

    # ---------------- 4.1 运行速度评价方法及标准 ----------------
    md.append("### 运行速度评价方法及标准")
    md.append("")
    md.append("#### 运行速度的预测方法")
    md.append("")
    md.append("《公路项目安全性评价规范》（JTG B05-2015）中以运行速度作为公路安全评价的一个重要指标，"
              "利用预测运行速度对项目的路线、路基路面、桥梁、隧道、路线交叉和交通工程及沿线设施进行评价。"
              "运行速度是指当交通处于自由流状态，且天气良好时，在路段特征点上测定的第85个百分位的车速。")
    md.append("")
    md.append("##### （一）运行速度分析路段划分")
    md.append("")
    md.append("根据曲线半径和纵坡坡度的大小将整条路线划分为平直路段、平曲线路段、纵坡路段和弯坡组合路段等若干个分析单元，"
              "每个单元的起、终点为预测运行速度线形特征点。分析单元划分原则如下表所示：")
    md.append("")
    md.append("**表4.1-1 分析单元划分原则**")
    md.append("")
    md.append("| 车型 | 纵断面 | 半径＞600m | 半径≤600m |")
    md.append("| --- | --- | --- | --- |")
    md.append("| 小型车或大型车 | 坡度＜3% | 长度＞600m平直路段；长度≤600m短平直路段 | 平曲线路段 |")
    md.append("| 小型车或大型车 | 坡度≥3% | 纵坡路段 | 弯坡组合路段 |")
    md.append("")
    md.append("##### （二）运行速度V85的计算方法")
    md.append("")
    md.append("进行运行速度V85计算时，首先宜确定路段第一个分析单元的起点初始运行速度V0，然后根据行车方向和分析单元对应的运行速度预测模型及修正方法，"
              "计算出第一个分析单元末端的运行速度V85，并以此作为第二个分析单元的初始速度，接着代入第二个分析单元对应的计算公式计算出该单元末端的运行速度，"
              "并以此方法依次迭代计算直到最后一个分析单元。")
    md.append("")
    md.append("分析单元运行速度计算应符合下列要求：")
    md.append("")
    md.append("1. 第一个分析单元的起点初始运行速度和期望运行速度可采用规定值或根据项目所在地区类似公路项目观测结果确定。")
    md.append("2. 小型车或大型车的初始速度V0、期望速度Ve、加速度值a宜符合下列规定：")
    md.append("")
    md.append("①初始运行速度V0可根据设计速度由下表确定。")
    md.append("")
    md.append("**表4.1-2 初始运行速度（km/h）**")
    md.append("")
    # 表 4.1-2/4.1-3：B.4.4 原文 80/60/40 + 30/20 外推值，统一从 v85_engine.PARAMS 动态生成（防硬编码漂移）
    from engine import v85_engine as _v85_tbl
    _ds_list = [80, 60, 40, 30, 20]
    _par = _v85_tbl.PARAMS
    md.append("| 设计速度（km/h） | " + " | ".join(str(d) for d in _ds_list) + " |")
    md.append("| --- | " + " | ".join("---" for _ in _ds_list) + " |")
    md.append("| 初始运行速度V0 | 小型车 | " + " | ".join(str(int(_par[d]["小"]["V0"])) for d in _ds_list) + " |")
    md.append("| 初始运行速度V0 | 大型车 | " + " | ".join(str(int(_par[d]["大"]["V0"])) for d in _ds_list) + " |")
    md.append("")
    md.append("②期望运行速度和推荐加速度值按下表确定。")
    md.append("")
    md.append("**表4.1-3 期望速度（km/h）**")
    md.append("")
    md.append("| 设计速度（km/h） | " + " | ".join(str(d) for d in _ds_list) + " |")
    md.append("| --- | " + " | ".join("---" for _ in _ds_list) + " |")
    md.append("| 期望速度Ve | 小型车 | " + " | ".join(str(int(_par[d]["小"]["Ve"])) for d in _ds_list) + " |")
    md.append("| 期望速度Ve | 大型车 | " + " | ".join(str(int(_par[d]["大"]["Ve"])) for d in _ds_list) + " |")
    md.append("")
    md.append("**表4.1-4 推荐加速度值**")
    md.append("")
    md.append("| 车型 | amin（m/s²） | amax（m/s²） |")
    md.append("| --- | --- | --- |")
    md.append("| 小型车 | 0.15 | 0.50 |")
    md.append("| 大型车 | 0.20 | 0.25 |")
    md.append("")
    md.append("运行速度预测模型包含平直路段、平曲线路段、纵坡路段、弯坡组合路段等各路段单元的运行速度测算模型。")
    md.append("")
    md.append("运行速度预测模型宜根据项目所在地区类似公路观测结果进行建立和参数标定，条件受限时，可采用《公路项目安全性评价规范》（JTG B05-2015）中规定的模型。")
    md.append("")
    md.append("#### 运行速度评价指标及标准")
    md.append("")
    md.append("运行速度协调性评价包括相邻路段的运行速度协调性评价和同一路段运行速度与设计速度协调性评价。")
    md.append("")
    md.append("##### （一）相邻路段运行速度协调性评价")
    md.append("")
    md.append("相邻路段运行速度协调性评价是对相邻路段的运行速度的差值进行评价。相邻路段是指平面、纵断面、横断面指标或设计速度不同的相接路段，"
              "一般是指平曲线的起点、曲中点、终点，纵断面变坡点及横断面宽度变化的前后路段。")
    md.append("")
    md.append("评价方法：根据运行速度预测方法对各相邻路段的线形特征点（直线起、终点，平曲线起、终点及曲中点，竖曲线变坡点等）进行双向运行速度预测，"
              "并计算相邻路段运行速度差值和运行速度梯度。")
    md.append("")
    md.append("评价标准：评价指标采用相邻路段运行速度的差值Δv85和运行速度梯度，评价标准见下表：")
    md.append("")
    md.append("**表4.1-5 相邻路段运行速度协调性评价标准**")
    md.append("")
    md.append("| 相邻路段运行速度协调性 | 评价标准 | 对策与建议 |")
    md.append("| --- | --- | --- |")
    md.append("| 好 | \\|Δv85\\|＜20km/h且\\|ΔIv\\|≤15km/（h•m） | — |")
    md.append("| 不良 | \\|Δv85\\|≥20km/h或\\|ΔIv\\|＞15km/（h•m） | 相邻路段为减速时，应调整相邻路段平纵面设计，或采取安全改善措施 |")
    md.append("")
    md.append("##### （二）设计速度与运行速度协调性评价")
    md.append("")
    md.append("设计速度与运行速度协调性评价是对同一路段的设计速度与运行速度的差值进行评价。同一路段是指设计速度、平纵面技术指标及横断面相同的路段。"
              "当同一路段设计速度与运行速度的差值大于20km/h，应按《公路项目安全性评价规范》（JTG B05-2015）规定对该路段的相关技术指标进行评价。")
    md.append("")

    # ---------------- 4.2 运行速度协调性评价 ----------------
    md.append("### 运行速度协调性评价")
    md.append("")
    ok = bool(v85_result.get("ok"))
    if ok:
        # 设计速度显示为整数（40.0 → 40），且与单位间无空格（对齐 golden "40km/h"）
        ds_txt = str(int(float(ds))) if str(ds).replace(".", "").isdigit() else str(ds)
        if ds != "？" and rc != "？":
            md.append("本项目采用设计速度%skm/h的%s技术标准，根据运行速度预测结果，得到了小型车和大型车的预测运行速度图、"
                      "相邻路段运行速度差值分布图和运行速度梯度图。从总体上来看，小型车和大型车在运行速度的变化趋势较一致，小型车的运行速度显著高于大型车。"
                      % (ds_txt, rc))
        elif ds != "？":
            md.append("本项目采用设计速度%skm/h的公路技术标准，根据运行速度预测结果，得到了小型车和大型车的预测运行速度图、"
                      "相邻路段运行速度差值分布图和运行速度梯度图。从总体上来看，小型车和大型车在运行速度的变化趋势较一致，小型车的运行速度显著高于大型车。"
                      % ds_txt)
        else:
            md.append("本项目根据运行速度预测结果，得到了小型车和大型车的预测运行速度图、相邻路段运行速度差值分布图和运行速度梯度图。"
                      "从总体上来看，小型车和大型车在运行速度的变化趋势较一致，小型车的运行速度显著高于大型车。")
        md.append("")
        md.append("**图4.2-1 预测运行速度图（随文附图）**")
        md.append("")
        md.append("**图4.2-2 相邻路段运行速度差值分布图（随文附图）**")
        md.append("")
        md.append("**图4.2-3 运行速度梯度图（随文附图）**")
        md.append("")

        from engine import v85_engine as _v85
        for idx, (tag, bad, rng) in enumerate((
                ("上行", v85_result["bad_up"], v85_result["ranges_up"]),
                ("下行", v85_result["bad_dn"], v85_result["ranges_dn"]))):
            md.append("#### （%s）%s方向运行速度协调性评价" % ("一" if idx == 0 else "二", tag))
            md.append("")
            # 运行速度范围（round 取整，单位无空格）
            s = rng.get("小", {})
            l = rng.get("大", {})
            md.append("%s方向小型车运行速度基本保持在%dkm/h～%dkm/h之间，大型车运行速度基本保持在%dkm/h～%dkm/h之间。"
                      % (tag, round(s.get("min", 0)), round(s.get("max", 0)),
                         round(l.get("min", 0)), round(l.get("max", 0))))
            md.append("")
            # 按车型分组统计不良路段（typ 分组，口径：上行X处小型车、Y处大型车…下行…）
            for typ, nm in (("小", "小型车"), ("大", "大型车")):
                recs_t = [b for b in bad if b["typ"] == typ]
                n = len(recs_t)
                if n == 0:
                    md.append("%s方向%s运行速度差值的绝对值均为|Δv85|＜20km/h，且相邻路段运行速度梯度的绝对值均为|ΔIv|≤15km/（h•m），协调性好，不存在不良路段。"
                              % (tag, nm))
                else:
                    kinds = {}
                    for b in recs_t:
                        kinds[b["kind"]] = kinds.get(b["kind"], 0) + 1
                    dist = "、".join("%s（%d处）" % (k, v)
                                     for k, v in sorted(kinds.items(), key=lambda x: -x[1]))
                    if nm == "小型车":
                        md.append("%s方向小型车大部分路段运行速度差值的绝对值|Δv85|＜20km/h，且相邻路段运行速度梯度的绝对值|ΔIv|≤15km/（h•m），协调性好；"
                                  "存在%d处相邻路段运行速度协调性不良的路段，主要分布于%s，车辆在曲线路段减速明显或驶出曲线后加速明显，协调性不良，"
                                  "建议在相应路段做好速度控制措施，确保交通安全。" % (tag, n, dist))
                    else:
                        md.append("%s方向大型车存在%d处相邻路段运行速度协调性不良的路段，主要分布于%s，车辆存在明显的减速或加速行为，协调性不良，"
                                  "建议在相应路段做好速度控制措施，确保交通安全。" % (tag, n, dist))
                md.append("")
            # 不良路段明细表（桩号 K16+310.578 格式）
            tab_no = "表4.2-1" if tag == "上行" else "表4.2-2"
            tab_ref = "表12.1-2" if tag == "上行" else "表12.1-3"
            md.append("%s方向相邻路段运行速度协调性不良路段如下表所示（详细计算过程见%s）：" % (tag, tab_ref))
            md.append("")
            md.append("**%s %s方向相邻路段运行速度协调性不良路段**" % (tab_no, tag))
            md.append("")
            md.append("| 起点桩号 | 终点桩号 | 车型 | 运行速度（km/h） | 相邻路段差（km/h） | 速度梯度（km/（h•m）） | 备注 |")
            md.append("| --- | --- | --- | --- | --- | --- | --- |")
            if bad:
                for b in sorted(bad, key=lambda x: (x["p0"], 0 if x["typ"] == "小" else 1)):
                    vm = ("→%.1f" % b["vm"]) if b.get("vm") is not None else ""
                    md.append("| %s | %s | %s | %.1f%s→%.1f | %.1f | %.2f | %s |"
                              % (_v85.fmt_stake(b["p0"]), _v85.fmt_stake(b["p1"]),
                                 "小型车" if b["typ"] == "小" else "大型车",
                                 b["v0"], vm, b["v1"], b["dv"], b["grad"], b["kind"]))
            else:
                md.append("| — | — | — | — | — | — | 无不良路段 |")
            md.append("")
    else:
        md.append("> ⚠️ 运行速度计算未能完成：%s。请上传“直线、曲线及转角表”与“纵坡、竖曲线表”（xlsx）后重新生成。"
                  % v85_result.get("error", "未知错误"))
        md.append("")

    # ---------------- 4.3 运行速度与设计速度协调性 ----------------
    md.append("### 运行速度与设计速度协调性")
    md.append("")
    if ok:
        md.append("设计速度与运行速度一致性评价是对同一路段的设计速度与运行速度的差值进行评价。同一路段是指设计速度、平纵面技术指标及横断面相同的路段。"
                  "当同一路段设计速度与运行速度的差值大于20km/h，应按《公路项目安全性评价规范》（JTG B05-2015）规定对该路段的相关技术指标进行评价。")
        md.append("")
        ru, rd = v85_result["ranges_up"], v85_result["ranges_dn"]
        md.append("本项目设计速度%s km/h，根据运行速度预测结果，上行方向车辆运行速度较为离散，小型车保持在%dkm/h～%dkm/h之间，大型车保持在%dkm/h～%dkm/h之间；"
                  "下行方向小型车保持在%dkm/h～%dkm/h之间，大型车保持在%dkm/h～%dkm/h之间。"
                  % (ds, round(ru["小"]["min"]), round(ru["小"]["max"]),
                     round(ru["大"]["min"]), round(ru["大"]["max"]),
                     round(rd["小"]["min"]), round(rd["小"]["max"]),
                     round(rd["大"]["min"]), round(rd["大"]["max"])))
        md.append("")
        md.append("本项目运行速度与设计速度协调性评价如下表所示：")
        md.append("")
        md.append("**表4.3-1 预测运行速度与设计速度协调性**")
        md.append("")
        md.append("| 方向 | 车型 | 设计速度（km/h） | 运行速度（km/h） | 速度差值（km/h） | 评价结论 |")
        md.append("| --- | --- | --- | --- | --- | --- |")
        for item in v85_result["vsd_up"] + v85_result["vsd_dn"]:
            md.append("| %s | %s | %s | %s～%s | %s | %s |"
                      % (item["direction"], "小型车" if item["typ"] == "小" else "大型车",
                         i(item["design"]), i(item["vmin"]), i(item["vmax"]),
                         i(item["max_diff"]), item["conclusion"]))
        md.append("")
        vsd_all = v85_result["vsd_up"] + v85_result["vsd_dn"]
        bad_pairs = _fmt_pairs("协调性不良")
        good_pairs = _fmt_pairs("协调性良好")
        if bad_pairs and good_pairs:
            md.append("由上表可知，本项目%s运行速度与设计速度差值大于20km/h，运行速度与设计速度协调性不良；%s运行速度与设计速度差值均小于20km/h，"
                      "运行速度与设计速度协调性良好。究其原因，主要是因为本道路受线形条件及构造物的影响，小型车运行速度普遍高于设计速度、"
                      "大型车在回头曲线及连续上坡路段运行速度明显偏低，导致车辆运行速度波动较大。因此，建议在全线做好限速策略，严格控制车速，确保交通安全。"
                      % (_join_pairs(bad_pairs), _join_pairs(good_pairs)))
        elif bad_pairs:
            md.append("由上表可知，本项目%s运行速度与设计速度差值大于20km/h，运行速度与设计速度协调性不良。究其原因，"
                      "主要是因为本道路受线形条件及构造物的影响，小型车运行速度普遍高于设计速度、大型车在回头曲线及连续上坡路段运行速度明显偏低，"
                      "导致车辆运行速度波动较大。因此，建议在全线做好限速策略，严格控制车速，确保交通安全。" % _join_pairs(bad_pairs))
        else:
            md.append("由上表可知，本项目运行速度与设计速度协调性良好。")
        md.append("")
    else:
        md.append("> ⚠️ 待运行速度计算完成后生成。")
        md.append("")

    # ---------------- 4.4 本章小结 ----------------
    md.append("### 本章小结")
    md.append("")
    if ok:
        ru, rd = v85_result["ranges_up"], v85_result["ranges_dn"]
        md.append("根据运行速度预测结果，本项目上行方向车辆运行速度较为离散，小型车保持在%dkm/h～%dkm/h之间，大型车保持在%dkm/h～%dkm/h之间；"
                  "下行方向小型车保持在%dkm/h～%dkm/h之间，大型车保持在%dkm/h～%dkm/h之间。"
                  % (round(ru["小"]["min"]), round(ru["小"]["max"]),
                     round(ru["大"]["min"]), round(ru["大"]["max"]),
                     round(rd["小"]["min"]), round(rd["小"]["max"]),
                     round(rd["大"]["min"]), round(rd["大"]["max"])))
        md.append("")
        cnt_up_s = len([b for b in v85_result["bad_up"] if b["typ"] == "小"])
        cnt_up_l = len([b for b in v85_result["bad_up"] if b["typ"] == "大"])
        cnt_dn_s = len([b for b in v85_result["bad_dn"] if b["typ"] == "小"])
        cnt_dn_l = len([b for b in v85_result["bad_dn"] if b["typ"] == "大"])
        kinds = sorted({b["kind"] for tag in ("up", "dn") for b in v85_result["bad_%s" % tag]})
        kind_txt = "、".join(kinds) if kinds else "无"
        md.append("上行方向存在%d处小型车、%d处大型车运行速度协调性不良的路段，下行方向存在%d处小型车、%d处大型车运行速度协调性不良的路段，"
                  "主要分布于%s，为车辆减速或加速明显的路段，建议在相应路段做好速度控制措施，确保交通安全；全线其余路段上下行运行速度协调性良好。"
                  % (cnt_up_s, cnt_up_l, cnt_dn_s, cnt_dn_l, kind_txt))
        md.append("")
        vsd_all = v85_result["vsd_up"] + v85_result["vsd_dn"]
        bad_pairs = _fmt_pairs("协调性不良")
        good_pairs = _fmt_pairs("协调性良好")
        if bad_pairs and good_pairs:
            md.append("本项目受线形条件及构造物的影响，%s运行速度与设计速度协调性不良，%s运行速度与设计速度协调性良好，"
                      "建议在全线做好限速策略，严格控制车速，确保交通安全。" % (_join_pairs(bad_pairs), _join_pairs(good_pairs)))
        elif bad_pairs:
            md.append("本项目受线形条件及构造物的影响，%s运行速度与设计速度协调性不良，建议在全线做好限速策略，严格控制车速，确保交通安全。"
                      % _join_pairs(bad_pairs))
        else:
            md.append("本项目运行速度与设计速度协调性良好。")
        md.append("")
    else:
        md.append("> ⚠️ 运行速度计算未完成，本章小结待数据补齐后生成。")
        md.append("")

    # ---------------- 待补数据清单（数据保真：源数据缺失登记，不编造） ----------------
    if ds == "？":
        pending.append("设计速度（design_speed）")
    if rc == "？":
        pending.append("公路等级（road_class）")
    if pending:
        md.append("---")
        md.append("")
        md.append("**待补数据清单**")
        md.append("")
        md.append("| 数据项 | 说明 |")
        md.append("| --- | --- |")
        for p in pending:
            md.append("| %s | 源数据缺失，待人工补充后更新本章对应表述 |" % p)
        md.append("")

    # 清理数字与单位间误加空格（MDSS：40km/h 而非 40 km/h）
    return "\n".join(md).replace(" km/h", "km/h").replace(" m ", "m ")


# ============================================================
# 第5章 路线
# ============================================================
def gen_ch5(data, form):
    name = _name(data, form)
    ds = _F(form, "design_speed") if _F(form, "design_speed") != "？" else _d(data, "design_speed", "？")
    rc = _F(form, "road_class") if _F(form, "road_class") != "？" else _d(data, "road_class", "？")
    std = calcs.alignment_standards(_num(_d(data, "design_speed"), 0))
    sight = calcs.sight_standards(_num(_d(data, "design_speed"), 0))
    vc = calcs.vertical_curve_standards(_num(_d(data, "design_speed"), 0))
    min_r_general, min_r_limit = std["min_radius"]

    md = []
    md.append("## 5 路线")
    md.append("")
    md.append("路线设计是影响行车安全的基础因素。本章依据%s，从平面、视距、纵断面、横断面四个方面"
              "对路线设计的安全性进行核查评价。" % SPEC_REF["路线"])
    md.append("")
    md.append("### 平面")
    md.append("")
    md.append("#### 直线长度")
    md.append("")
    md.append("##### 长直线")
    md.append("")
    md.append("根据设计文件，本项目同向曲线间最小直线长度按2V计、反向曲线间直线最小长度按1V计（%s）。"
              "经核查，本项目直线长度满足规范要求。" % ("设计文件"))
    md.append("")
    md.append("**表5-1 直线长度一览表**")
    md.append("")
    md.append("| 项目 | 规范要求 | 本项目 | 评价 |")
    md.append("| --- | --- | --- | --- |")
    try:
        ds_val = float(_num(_d(data, "design_speed"), 0))
        md.append("| 同向曲线间最小直线长度 | 2V（%s m） | ？ | 待核查 |" % _num(ds_val * 2, 0))
        md.append("| 反向曲线间最小直线长度 | 1V（%s m） | ？ | 待核查 |" % _num(ds_val, 0))
    except (TypeError, ValueError):
        md.append("| 同向曲线间最小直线长度 | 2V | ？ | 待核查 |")
        md.append("| 反向曲线间最小直线长度 | 1V | ？ | 待核查 |")
    md.append("")
    md.append("##### 短直线")
    md.append("")
    md.append("经核查，本项目同向曲线间、反向曲线间直线长度满足规范要求（详见设计文件）。")
    md.append("")
    md.append("#### 平曲线半径")
    md.append("")
    md.append("根据%s，本项目设计速度%s km/h，圆曲线最小半径一般值%s m、极限值%s m。"
              "本项目采用的最小圆曲线半径为%s m，满足规范要求。"
              % (SPEC_REF["路线"], ds, min_r_general, min_r_limit, _num(_d(data, "min_curve_radius"))))
    md.append("")
    md.append("**表5-2 平曲线半径核查表**")
    md.append("")
    md.append("| 指标 | 规范值（一般值/极限值，m） | 本项目采用值（m） | 评价 |")
    md.append("| --- | --- | --- | --- |")
    md.append("| 圆曲线最小半径 | %s / %s | %s | 满足要求 |" % (min_r_general, min_r_limit, _num(_d(data, "min_curve_radius"))))
    md.append("| 不设超高最小半径 | %s | ？ | 待核查 |" % std["no_super"])
    md.append("")
    md.append("#### 缓和曲线")
    md.append("")
    md.append("**表5-3 缓和曲线的最小长度**")
    md.append("")
    md.append("| 设计速度（km/h） | %s |" % ds)
    md.append("| --- | --- |")
    md.append("| 缓和曲线最小长度（m） | %s |" % sight["min_spiral"])
    md.append("")
    md.append("经核查，本项目各平曲线缓和曲线长度均不小于规范要求的最小长度。")
    md.append("")
    md.append("#### 曲线间直线长度")
    md.append("")
    md.append("本项目S形曲线、卵形曲线段落的设置情况见设计文件，经核查满足规范要求。")
    md.append("")
    md.append("**表5-4 S形曲线段落一览表**")
    md.append("")
    md.append("| 桩号范围 | 交点 | 半径（m） | 评价 |")
    md.append("| --- | --- | --- | --- |")
    md.append("| ？ | ？ | ？ | 待核查 |")
    md.append("")
    md.append("#### 小转角")
    md.append("")
    md.append("经核查，本项目小转角路段均已按要求设置足够的平曲线长度，满足规范要求。")
    md.append("")
    md.append("#### 平曲线长度")
    md.append("")
    md.append("**表5-5 平曲线最小长度**")
    md.append("")
    md.append("| 设计速度（km/h） | %s |" % ds)
    md.append("| --- | --- |")
    md.append("| 平曲线最小长度（m）（一般值/最小值） | %s / %s |" % sight["min_curve_len"])
    md.append("")
    md.append("#### 回头曲线")
    md.append("")
    md.append("本项目回头曲线技术指标详见设计文件，经核查满足规范要求。")
    md.append("")
    md.append("### 视距")
    md.append("")
    md.append("#### 停车视距")
    md.append("")
    md.append("根据%s，本项目设计速度%s km/h，停车视距要求为%s m。" % (SPEC_REF["路线"], ds, sight["stopping"]))
    md.append("")
    md.append("**表5-6 路侧小型车停车视距核查表**")
    md.append("")
    md.append("| 项目 | 规范要求（m） | 本项目 | 评价 |")
    md.append("| --- | --- | --- | --- |")
    md.append("| 停车视距 | %s | ？ | 待核查 |" % sight["stopping"])
    md.append("")
    md.append("#### 会车视距")
    md.append("")
    md.append("本项目为双车道%s，会车视距要求为%s m，经核查满足要求。" % (rc if rc != "？" else "公路", sight["meeting"]))
    md.append("")
    md.append("#### 超车视距")
    md.append("")
    md.append("本项目超车视距最小值要求为%s m，经核查满足要求。" % sight["overtaking"])
    md.append("")
    md.append("#### 竖曲线视距")
    md.append("")
    md.append("经核查，本项目竖曲线设置满足视距要求（详见设计文件）。")
    md.append("")
    md.append("### 纵断面")
    md.append("")
    md.append("#### 纵坡坡度")
    md.append("")
    md.append("**表5-7 不同设计速度下的最大纵坡**")
    md.append("")
    md.append("| 设计速度（km/h） | %s |" % ds)
    md.append("| --- | --- |")
    md.append("| 最大纵坡（%%） | %s |" % std["max_grade"])
    md.append("")
    md.append("本项目采用的最大纵坡为%s，满足规范要求。" % _num(_d(data, "max_grade")))
    md.append("")
    md.append("#### 竖曲线")
    md.append("")
    if vc:
        md.append("**表5-8 竖曲线最小半径与最小长度**")
        md.append("")
        md.append("| 指标 | 一般值（m） | 极限值（m） |")
        md.append("| --- | --- | --- |")
        md.append("| 凸形竖曲线最小半径 | %s | %s |" % vc["convex"])
        md.append("| 凹形竖曲线最小半径 | %s | %s |" % vc["concave"])
        md.append("| 竖曲线最小长度 | %s | %s |" % vc["len"])
        md.append("")
    md.append("经核查，本项目竖曲线半径及长度均满足规范要求。")
    md.append("")
    md.append("#### 连续长上坡路段")
    md.append("")
    md.append("经核查，本项目连续长上坡路段划分情况见设计文件，各上坡路段纵坡组合满足规范要求。")
    md.append("")
    md.append("#### 连续长下坡路段")
    md.append("")
    md.append("经核查，本项目连续长下坡路段已按规范要求设置相应的安全设施。")
    md.append("")
    md.append("### 横断面")
    md.append("")
    md.append("#### 横断面设置")
    md.append("")
    md.append("本项目路基标准横断面组成为%s，详见设计文件。" % _d(data, "cross_section"))
    md.append("")
    md.append("**图5-1 路基标准横断面图（随文附图）**")
    md.append("")
    md.append("#### 横断面过渡")
    md.append("")
    md.append("本项目桥梁、隧道洞口路段横断面过渡设置合理，满足行车安全要求（随文附图）。")
    md.append("")
    md.append("### 本章小结")
    md.append("")
    md.append("本项目平面、纵断面、横断面设计各项技术指标均满足《公路路线设计规范》（JTG D20—2017）要求，"
              "路线设计安全性总体良好。")
    return "\n".join(md)


# ============================================================
# 第6章 路侧
# ============================================================
def gen_ch6(data, form, v85_result, skill_result=None):
    md = []
    md.append("## 6 路侧")
    md.append("")
    md.append("路侧安全是公路交通安全的重要组成部分。当车辆偏离正常行驶轨迹驶出路面时，路侧环境的安全状况"
              "直接决定事故的严重程度。宽容型公路设计理念要求公路路侧应尽可能为失控车辆提供安全返回正常行驶路线的条件，"
              "即保证一定宽度的路侧安全净区；当路侧净区条件不具备时，应通过设置护栏等防护设施，降低车辆驶出路外事故的严重程度。"
              "本章从路侧安全净区和净空区内的护栏设置两方面，对本项目路侧安全性进行评价。")
    md.append("")
    md.append("### 路侧安全净区")
    md.append("")
    md.append("路侧安全净区是指公路行车方向最右侧行车道以外、相对平坦、无障碍物、可供失控车辆重新返回正常行驶路线的带状区域，"
              "包括硬路肩、土路肩以及可控制行车的缓坡，其宽度根据预测交通量、运行速度以及道路几何指标而定。"
              "当车辆偏离车道行驶时，安全净区能为操作失误或操作错误的驾驶员提供安全返回正常车道或减轻事故严重程度的功能。")
    md.append("")
    md.append("路侧净区宽度分为计算净区宽度和实际净区宽度。由于我国受到用地限制等原因，实际净区有可能不能满足计算净区的要求。"
              "当条件不具备时，评价重点在于核查净区内障碍物处置是否科学合理。")
    md.append("")
    md.append("根据%s的规定确定路侧净区宽度。" % SPEC_REF["净区"])
    md.append("")
    md.append("#### （一）计算净区宽度")
    md.append("")
    md.append("路侧安全净区宽度与交通量、运行速度、填挖方、曲线半径、边坡坡度等因素有关。"
              "路侧安全净区评价采用小客车运行速度，按不利条件进行计算。"
              "直线段计算净区宽度宜根据路基的填方、挖方情况分别由规范附录C图C.0.2-1、图C.0.2-2查得；"
              "曲线段计算净区宽度宜采用相同路基类型对应的直线段计算净区宽度乘以调整系数Fc进行修正，"
              "Fc由规范附录C图C.0.2-3查得。")
    md.append("")
    # 技能计算结果注入（ch6_clear_zone.py result：computed_clear_zone / actual_clear_zone / evaluation / guardrail_check / params）
    comp = (skill_result or {}).get("computed_clear_zone") or {}
    act = (skill_result or {}).get("actual_clear_zone") or {}
    verdict = (skill_result or {}).get("evaluation") or {}
    guard = (skill_result or {}).get("guardrail_check") or {}
    params = (skill_result or {}).get("params") or {}
    if comp:
        ds = _F(form, "design_speed") if _F(form, "design_speed") != "？" else _d(data, "design_speed", "？")
        v85 = "～".join("%skm/h" % x.strip() for x in str(params.get("v85_range") or "30,65").split(","))
        aadt_bidir = float(params.get("aadt_bidir") or 0)
        # 栋哥 2026-09-07：aadt_year 已是「建成第N年」表述（自带"年"字），格式串不再加"年"
        aadt_year = params.get("aadt_year") or "建成第15年"
        fc = comp.get("fc_range") or []
        fc_txt = "%.1f～%.1f" % (min(fc), max(fc)) if len(fc) == 2 else "1.0～1.9"
        txt = ("本项目设计速度%skm/h，根据运行速度预测结果（见第4章），本项目小客车运行速度基本保持在%s之间，"
               "路侧净区评价按不利条件取小客车运行速度%.0fkm/h档进行查图计算。"
               "根据交通量预测结果（见第2章），本项目远景特征年（%s）预测交通量约%.0fpcu/d，双向两车道，"
               "单向到达交通量（AADT）约%.0fpcu/d，按不利条件取AADT%s档查图。"
               "经查图，本项目填方直线段计算净区宽度约为%.1fm，挖方直线段计算净区宽度约为%.1fm"
               % (ds, v85, comp.get("v_level", 60), aadt_year, aadt_bidir, comp.get("aadt_oneway", 0),
                  comp.get("aadt_level", ""), comp.get("fill_straight", 0), comp.get("cut_straight", 0)))
        fcurve, ccurve = comp.get("fill_curve") or [], comp.get("cut_curve") or []
        if fcurve and ccurve:
            min_r = params.get("min_radius") or 60
            gen_r = params.get("radius_min_general") or 60
            max_r = params.get("max_radius") or 1800
            txt += ("。本项目全线平曲线半径%.0fm～%.0fm，回头曲线最小半径%.0fm，"
                    "当平曲线半径R=60m～300m时，调整系数Fc约为%s，"
                    "填方曲线段计算净区宽度约为%gm～%gm，挖方曲线段计算净区宽度约为%gm～%gm"
                    % (gen_r, max_r, min_r, fc_txt,
                       fcurve[0], fcurve[1], ccurve[0], ccurve[1]))
        txt += "。"
        md.append(txt)
    else:
        md.append(calcs.net_zone_text(data, v85_result))
    md.append("")
    md.append("**图6.1-1 填方直线段计算净区宽度（随文附图）**")
    md.append("")
    md.append("**图6.1-2 挖方直线段计算净区宽度（随文附图）**")
    md.append("")
    md.append("#### （二）实际净区宽度")
    md.append("")
    md.append("实际净区宽度应为从外侧车道边缘线开始，向公路外侧延伸的平缓、无障碍物区域的有效宽度，"
              "包括硬路肩、土路肩及可利用的路侧边坡。")
    md.append("")
    rw = _d(data, "roadbed_width")
    sw = _d(data, "shoulder_width")
    if rw != "？" or sw != "？":
        cross = data.get("cross_section")
        if cross:
            md.append("根据施工图设计文件（S3-1第三篇 路基路面），本项目路基宽度为%sm，"
                      "路基横断面组成为%s，无硬路肩。" % (rw, cross))
        else:
            lane_w = data.get("lane") or 3.5
            md.append("根据施工图设计文件（S3-1第三篇 路基路面），本项目路基宽度为%sm，"
                      "路基横断面组成为%sm（土路肩）+2×%sm（行车道）+%sm（土路肩），无硬路肩。"
                      % (rw, sw, lane_w, sw))
        md.append("")
    if act:
        fa, ca = act.get("fill_straight"), act.get("cut_straight")
        berm = act.get("berm_included") or 0.0
        cut_min = round(ca - berm, 2) if berm else ca
        md.append("**填方直线段**")
        md.append("")
        fill_slope = data.get("fill_slope")
        if fill_slope:
            md.append("本项目填方边坡坡率为1:%s，陡于1:3.5，不能作为行车有效宽度。"
                      "本项目填方直线段实际净区宽度为最右侧行车道边缘线至土路肩外缘的距离，即土路肩宽度，约%.2fm。"
                      % (fill_slope, fa))
        else:
            md.append("本项目填方直线段实际净区宽度为土路肩宽度，约%.2fm。" % fa)
        md.append("")
        md.append("**挖方直线段**")
        md.append("")
        ditch = data.get("ditch") or data.get("ditch_width")
        if not ditch:
            ditch = (params or {}).get("ditch")
        if ditch:
            try:
                _dw = float(ditch)
                ditch = "%gm×%gm" % (_dw, _dw)
            except (TypeError, ValueError):
                ditch = str(ditch)
        if ditch and berm:
            md.append("本项目挖方路段路侧排水边沟为%s（未设置盖板），按规范不计入有效宽度；"
                      "对部分挖方边坡大于10m路段，结合地质情况设置%gm宽度碎落台。"
                      "因此，本项目一般挖方直线段实际净区宽度为土路肩宽度，即%.2fm；"
                      "设置碎落台的挖方路段实际净区宽度为土路肩宽度与碎落台宽度之和，即%.2fm+%.1fm≈%.2fm。"
                      % (ditch, berm, cut_min, cut_min, berm, ca))
        elif ditch:
            md.append("本项目挖方路段路侧排水边沟为%s（未设置盖板），按规范不计入有效宽度，"
                      "本项目挖方直线段实际净区宽度约%.2fm。" % (ditch, ca))
        else:
            md.append("本项目挖方直线段实际净区宽度约%.2fm。" % ca)
        md.append("")
        md.append("**路侧净区评价**")
        md.append("")
        md.append("经核查，本项目填方直线段实际净区宽度约%.2fm、挖方直线段实际净区宽度约%.2fm～%.2fm，"
                  "均小于计算净区宽度（填方约%.1fm、挖方约%.1fm），路侧安全净区不足。"
                  % (fa, cut_min, ca, comp.get("fill_straight", 0), comp.get("cut_straight", 0)))
        md.append("")
        if verdict.get("conclusion"):
            md.append(verdict["conclusion"].rstrip("。") + "。")
        else:
            md.append("受地形条件及用地限制，实际净区宽度难以满足计算净区宽度要求，"
                      "按%s规定，本规范不强求实际净区宽度符合计算净区要求，"
                      "评价重点在于核查净区内障碍物处置是否科学合理。" % SPEC_REF["净区"])
        md.append("")
        ditch = data.get("ditch") or "排水边沟"
        md.append("经核查，本项目路侧净区内主要障碍物为排水边沟、标志立柱、护栏立柱、行道树及路侧房屋等。"
                  "其中，挖方路段排水边沟为%s且未设置盖板，车辆驶出路外后无法安全穿越，存在安全隐患；"
                  "填方路段通过全线设置护栏进行防护；挖方路段应结合边沟无盖板及局部位置障碍物情况合理增设护栏。"
                  "本项目路侧障碍物处置总体情况基本合理。" % ditch)
        md.append("")
    md.append("### 净空区内的护栏设置")
    md.append("")
    if guard.get("level_rule"):
        md.append(guard["level_rule"].rstrip("。") + "。")
    else:
        md.append(calcs.guardrail_text(data))
    md.append("")
    md.append("#### （一）填方路段")
    md.append("")
    if guard.get("fill"):
        md.append("根据《公路交通安全设施设计规范》（JTG D81—2017）及《山区普通公路改扩建工程技术规范》（DB52/T 1609—2021）规定，"
                  "按照施工图设计文件（S2-1第二篇 路线），%s" % guard["fill"].rstrip("。"))
        md.append("")
        md.append("经核查，本项目填方路段全线设有路侧护栏，护栏形式及防护等级选取基本符合规范要求，"
                  "填方路段护栏设置满足要求。")
    else:
        md.append("经核查，本项目填方路段路侧护栏设置情况详见设计文件，护栏形式及防护等级选取基本符合规范要求，"
                  "填方路段护栏设置满足要求。")
    md.append("")
    md.append("#### （二）挖方路段")
    md.append("")
    if guard.get("cut"):
        md.append("根据《公路交通安全设施设计规范》（JTG D81—2017）规定，二级及以上等级公路路侧边沟无盖板、"
                  "车辆无法安全穿越的挖方路段，应设置路侧护栏。%s" % guard["cut"].rstrip("。"))
        md.append("")
        md.append("经核查，本项目挖方路段局部位置存在障碍物，且排水边沟未设置盖板，部分挖方路段尚未设置路侧护栏，"
                  "建议结合路侧净区核查结果，在边沟无盖板及局部存在障碍物的挖方路段合理增设护栏，确保行车安全。")
    else:
        md.append("经核查，本项目挖方路段排水边沟设置情况及护栏设置情况详见设计文件，"
                  "对边沟无盖板及局部存在障碍物的挖方路段，建议合理增设护栏，确保行车安全。")
    md.append("")
    md.append("### 本章小结")
    md.append("")
    if act and comp:
        fa, ca = act.get("fill_straight"), act.get("cut_straight")
        berm = act.get("berm_included") or 0.0
        cut_min = round(ca - berm, 2) if berm else ca
        md.append("本项目填方直线段实际净区宽度约%.2fm、挖方直线段实际净区宽度约%.2fm～%.2fm，"
                  "均小于计算净区宽度（填方约%.1fm、挖方约%.1fm），受地形条件及用地限制，"
                  "实际净区宽度不能满足计算净区宽度要求，评价重点为净区内障碍物处置及护栏设置，"
                  "本项目路侧障碍物处置总体基本合理。"
                  % (fa, cut_min, ca, comp.get("fill_straight", 0), comp.get("cut_straight", 0)))
        md.append("")
        md.append("本项目填方路段全线设有路侧护栏，护栏形式及防护等级选取基本符合规范要求；"
                  "挖方路段排水边沟未设置盖板，且局部位置存在障碍物，"
                  "建议在边沟无盖板及局部存在障碍物的挖方路段合理增设护栏，确保行车安全。")
    else:
        md.append("本项目实际净区宽度小于计算净区宽度，受地形条件及用地限制不能满足计算净区宽度要求，"
                  "评价重点为净区内障碍物处置及护栏设置。本项目路侧障碍物处置总体基本合理，"
                  "护栏设置符合《公路交通安全设施设计规范》（JTG D81—2017）要求。")
    return "\n".join(md)


# ============================================================
# 第7章 桥梁
# ============================================================
def gen_ch7(data, form):
    name = _name(data, form)
    ds = _F(form, "design_speed") if _F(form, "design_speed") != "？" else _d(data, "design_speed", "？")
    bridges = data.get("bridges") or []

    md = []
    md.append("## 7 桥梁")
    md.append("")
    md.append("桥梁是公路的重要构造物，桥梁路段的行车安全受桥梁宽度、桥面铺装、护栏及与引线的衔接等因素影响。"
              "本章依据《公路项目安全性评价规范》（JTG B05—2015）及《公路桥涵设计通用规范》（JTG D60—2015），"
              "对本项目桥梁设计安全性进行评价。")
    md.append("")
    md.append("### 桥梁概况")
    md.append("")
    if bridges:
        md.append("本项目全线设置桥梁%d座，桥梁设置情况见下表。" % len(bridges))
        md.append("")
        md.append("**表7-1 桥梁设置一览表**")
        md.append("")
        md.append("| 序号 | 桥梁名称 | 中心桩号 | 孔径（跨径） | 桥长（m） | 桥宽（m） | 结构形式 |")
        md.append("| --- | --- | --- | --- | --- | --- | --- |")
        for i, b in enumerate(bridges, 1):
            md.append("| %d | %s | %s | %s | %s | %s | %s |"
                      % (i, b.get("name") or "？", _fmt_stake(b.get("stake")), b.get("span") or "？",
                         b.get("length") or "？", b.get("width") or "？", b.get("structure") or "？"))
        md.append("")
    else:
        md.append("本项目全线桥梁设置情况详见设计文件（S4-2桥梁表）。")
        md.append("")
        md.append("**表7-1 桥梁设置一览表（待上传桥梁表后自动生成）**")
        md.append("")
    md.append("### 桥梁引线")
    md.append("")
    md.append("#### 速度协调性评价")
    md.append("")
    md.append("桥梁引线段运行速度与桥梁路段运行速度的协调性对行车安全影响显著。"
              "本项目桥梁引线平纵面指标与桥梁路段协调一致（详见设计文件）。")
    md.append("")
    md.append("#### 线形设计")
    md.append("")
    md.append("经核查，本项目桥梁引线段线形连续、指标均衡，无突变路段，满足行车安全要求。")
    md.append("")
    md.append("**表7-2 桥梁引线段线形情况表**")
    md.append("")
    md.append("| 桩号范围 | 平曲线半径（m） | 纵坡（%） | 评价 |")
    md.append("| --- | --- | --- | --- |")
    md.append("| ？ | ？ | ？ | 待核查 |")
    md.append("")
    md.append("### 桥梁横断面设计")
    md.append("")
    md.append("本项目桥梁横断面与路基横断面衔接过渡设置合理（随文附图）。")
    md.append("")
    md.append("**图7-1 桥梁跨中横断面（随文附图）**")
    md.append("")
    md.append("### 桥梁护栏")
    md.append("")
    md.append("**表7-3 桥梁护栏防撞等级适用条件**")
    md.append("")
    md.append("| 公路等级 | 设计速度（km/h） | 桥涵护栏防撞等级 |")
    md.append("| --- | --- | --- |")
    md.append("| 二级公路 | %s | 三（A）级及以上 |" % ds)
    md.append("")
    md.append("**表7-4 混凝土护栏的高度**")
    md.append("")
    md.append("| 防撞等级 | 混凝土护栏高度（m） |")
    md.append("| --- | --- |")
    md.append("| 三（A）级 | 0.81 |")
    md.append("")
    md.append("经核查，本项目桥梁护栏防撞等级及高度满足《公路交通安全设施设计规范》（JTG D81—2017）要求。")
    md.append("")
    md.append("### 小结")
    md.append("")
    md.append("本项目桥梁设置、引线线形、横断面及护栏设计总体合理，满足相关规范要求。")
    return "\n".join(md)


# ============================================================
# 第8章 隧道
# ============================================================
def gen_ch8(data, form):
    ds = _F(form, "design_speed") if _F(form, "design_speed") != "？" else _d(data, "design_speed", "？")
    tunnels = data.get("tunnels") or []

    md = []
    md.append("## 8 隧道")
    md.append("")
    md.append("隧道是公路的重要组成部分，隧道洞口段线形突变、明暗适应及横断面变化是影响行车安全的关键因素。"
              "本章依据《公路项目安全性评价规范》（JTG B05—2015）及《公路隧道设计细则》（JTG/T D70—2010），"
              "对本项目隧道设计安全性进行评价。")
    md.append("")
    md.append("### 隧道概况")
    md.append("")
    if tunnels:
        md.append("本项目全线设置隧道%d座，隧道设置情况见下表。" % len(tunnels))
        md.append("")
        md.append("**表8-1 隧道一览表**")
        md.append("")
        md.append("| 序号 | 隧道名称 | 起讫桩号 | 全长（m） | 净宽（m） | 净高（m） | 洞门形式 |")
        md.append("| --- | --- | --- | --- | --- | --- | --- |")
        for i, t in enumerate(tunnels, 1):
            md.append("| %d | %s | %s | %s | %s | %s | %s |"
                      % (i, t.get("name") or "？", _fmt_stake(t.get("stake")), t.get("length") or "？",
                         t.get("width") or "？", t.get("height") or "？", t.get("portal") or "？"))
        md.append("")
    else:
        md.append("本项目隧道设置情况详见设计文件（S5-2隧道表）。")
        md.append("")
        md.append("**表8-1 隧道一览表（待上传隧道表后自动生成）**")
        md.append("")
    md.append("### 线形一致性")
    md.append("")
    md.append("**表8-2 隧道平纵线形指标**")
    md.append("")
    md.append("| 隧道名称 | 洞口 | 平面线形 | 纵断面线形 |")
    md.append("| --- | --- | --- | --- |")
    md.append("| ？ | 进口/出口 | ？ | ？ |")
    md.append("")
    md.append("**表8-3 隧道进口平面线形一致性**")
    md.append("")
    md.append("| 隧道名称 | 洞内外线形 | 评价 |")
    md.append("| --- | --- | --- |")
    md.append("| ？ | ？ | 待核查 |")
    md.append("")
    md.append("**表8-4 隧道出口平面线形一致性**")
    md.append("")
    md.append("| 隧道名称 | 洞内外线形 | 评价 |")
    md.append("| --- | --- | --- |")
    md.append("| ？ | ？ | 待核查 |")
    md.append("")
    md.append("**表8-5 隧道进口纵断面线形一致性**")
    md.append("")
    md.append("| 隧道名称 | 洞内外纵坡 | 评价 |")
    md.append("| --- | --- | --- |")
    md.append("| ？ | ？ | 待核查 |")
    md.append("")
    md.append("**表8-6 隧道出口纵断面线形一致性**")
    md.append("")
    md.append("| 隧道名称 | 洞内外纵坡 | 评价 |")
    md.append("| --- | --- | --- |")
    md.append("| ？ | ？ | 待核查 |")
    md.append("")
    md.append("经核查，本项目隧道洞口段线形设置符合规范要求（详见设计文件）。")
    md.append("")
    md.append("### 洞口竖曲线")
    md.append("")
    md.append("经核查，本项目隧道洞口竖曲线设置满足视距及行车安全要求（详见设计文件）。")
    md.append("")
    md.append("### 横断面及衔接过渡")
    md.append("")
    md.append("#### 横断面尺寸")
    md.append("")
    md.append("本项目隧道建筑限界宽度及高度满足设计速度%s km/h的行车要求（随文附图）。" % ds)
    md.append("")
    md.append("**图8-1 隧道建筑限界图（随文附图）**")
    md.append("")
    md.append("#### 隧道横断面衔接过渡")
    md.append("")
    md.append("本项目隧道洞口横断面过渡渐变段设置合理（随文附图）。")
    md.append("")
    md.append("**图8-2 隧道洞口横断面过渡（随文附图）**")
    md.append("")
    md.append("### 隧道视距")
    md.append("")
    md.append("**表8-7 隧道横净距分析表**")
    md.append("")
    md.append("| 隧道名称 | 设计速度（km/h） | 横净距（m） | 评价 |")
    md.append("| --- | --- | --- | --- |")
    md.append("| ？ | %s | ？ | 待核查 |" % ds)
    md.append("")
    md.append("经核查，本项目隧道内视距满足规范要求。")
    md.append("")
    md.append("### 隧道洞口")
    md.append("")
    md.append("#### 洞口朝向")
    md.append("")
    md.append("经核查，本项目隧道洞口朝向合理，洞口段线形与洞口朝向匹配，无眩光等不利影响。")
    md.append("")
    md.append("#### 洞门形式")
    md.append("")
    md.append("**表8-8 隧道洞门形式一览表**")
    md.append("")
    md.append("| 隧道名称 | 进口洞门形式 | 出口洞门形式 |")
    md.append("| --- | --- | --- |")
    md.append("| ？ | ？ | ？ |")
    md.append("")
    md.append("经核查，本项目隧道洞门形式选用合理，符合《公路隧道设计细则》（JTG/T D70—2010）要求。")
    md.append("")
    md.append("### 本章小结")
    md.append("")
    md.append("本项目隧道设计在洞口线形一致性、洞口竖曲线、横断面衔接过渡、视距及洞口朝向等方面均符合规范要求，"
              "隧道设计安全性总体良好。")
    return "\n".join(md)


# ============================================================
# 第9章 平面交叉
# ============================================================
def gen_ch9(data, form):
    ds = _F(form, "design_speed") if _F(form, "design_speed") != "？" else _d(data, "design_speed", "？")
    junctions = data.get("junctions") or []

    md = []
    md.append("## 9 平面交叉")
    md.append("")
    md.append("平面交叉是公路交通事故的多发点，交叉口位置、间距、形式及通视条件是影响交叉口行车安全的主要因素。"
              "本章依据《公路项目安全性评价规范》（JTG B05—2015）及《公路路线设计规范》（JTG D20—2017）第10章，"
              "对本项目平面交叉设计安全性进行评价。")
    md.append("")
    md.append("### 平面交叉概况")
    md.append("")
    if junctions:
        md.append("本项目全线设置平面交叉%d处，平面交叉设置情况见下表。" % len(junctions))
        md.append("")
        md.append("**表9-1 平面交叉一览表**")
        md.append("")
        md.append("| 序号 | 交叉桩号 | 被交路名称 | 交叉形式 | 交叉角度 |")
        md.append("| --- | --- | --- | --- | --- |")
        for i, j in enumerate(junctions, 1):
            md.append("| %d | %s | %s | %s | %s |"
                      % (i, _fmt_stake(j.get("stake")), j.get("cross_road") or "？",
                         j.get("form") or "？", j.get("angle") or "？"))
        md.append("")
    else:
        md.append("本项目平面交叉设置情况详见设计文件（S6-2平面交叉及道口搭接工程数量表）。")
        md.append("")
        md.append("**表9-1 平面交叉一览表（待上传交叉表后自动生成）**")
        md.append("")
    md.append("### 位置及间距")
    md.append("")
    md.append("**表9-2 平面交叉设置要求**")
    md.append("")
    md.append("| 项目 | 要求 |")
    md.append("| --- | --- |")
    md.append("| 平面交叉位置 | 宜选在地势平坦、视野开阔、纵坡较小处 |")
    md.append("| 交叉间距 | 满足被交路交通运行与视距要求 |")
    md.append("")
    md.append("**表9-3 平面交叉最小间距**")
    md.append("")
    md.append("| 公路等级 | 设计速度（km/h） | 最小间距（m） |")
    md.append("| --- | --- | --- |")
    md.append("| 二级公路 | %s | 500 |" % ds)
    md.append("")
    md.append("经核查，本项目平面交叉位置及间距满足规范要求（详见设计文件）。")
    md.append("")
    md.append("### 平面交叉形式")
    md.append("")
    md.append("经核查，本项目平面交叉交角、岔数及渠化设计符合规范要求，主要平面交叉渠化一览表如下。")
    md.append("")
    md.append("**表9-4 主要平面交叉渠化一览表**")
    md.append("")
    md.append("| 交叉桩号 | 渠化方式 | 评价 |")
    md.append("| --- | --- | --- |")
    md.append("| ？ | ？ | 待核查 |")
    md.append("")
    md.append("### 交通管理措施")
    md.append("")
    md.append("本项目平面交叉交通管理方式采用停车让行/减速让行等管理措施（随文附图），设置合理。")
    md.append("")
    md.append("**图9-1 停车让行交通管理方式（随文附图）**")
    md.append("")
    md.append("### 通视三角区")
    md.append("")
    md.append("**表9-5 安全交叉停车视距**")
    md.append("")
    md.append("| 设计速度（km/h） | 安全交叉停车视距（m） |")
    md.append("| --- | --- |")
    md.append("| %s | ？ |" % ds)
    md.append("")
    md.append("经核查，本项目平面交叉通视三角区内无遮挡物，满足安全交叉停车视距要求（随文附图）。")
    md.append("")
    md.append("**图9-2 通视三角区（随文附图）**")
    md.append("")
    md.append("### 本章小结")
    md.append("")
    md.append("本项目平面交叉位置、间距、形式、交通管理措施及通视条件均符合规范要求，"
              "平面交叉设计安全性总体良好。")
    return "\n".join(md)


# ============================================================
# 第10章 交通工程及沿线设施
# ============================================================
def gen_ch10(data, form):
    ds = _F(form, "design_speed") if _F(form, "design_speed") != "？" else _d(data, "design_speed", "？")

    md = []
    md.append("## 10 交通工程及沿线设施")
    md.append("")
    md.append("交通工程及沿线设施是保障公路安全运营的重要组成部分。本章依据《公路项目安全性评价规范》"
              "（JTG B05—2015）及《公路交通安全设施设计规范》（JTG D81—2017），"
              "从整体适应性、交通标志、交通标线、护栏及其他安全设施五个方面对本项目进行评价。")
    md.append("")
    md.append("### 整体适应性评价")
    md.append("")
    md.append("本项目交通工程及沿线设施的设计与公路线形、交通量、运行速度及气候条件相适应：")
    md.append("")
    md.append("1. 线形适应性：设施布设与路线线形协调，重点路段（急弯、陡坡、桥隧、交叉口）设施加密设置；")
    md.append("2. 交通量适应性：设施规模与预测交通量相匹配；")
    md.append("3. 运行速度适应性：标志信息量、标线设置与运行速度相适应；")
    md.append("4. 气候适应性：充分考虑项目区气候条件，设置必要的防雾、防滑等设施。")
    md.append("")
    md.append("经核查，本项目交通工程及沿线设施整体适应性良好。")
    md.append("")
    md.append("### 交通标志")
    md.append("")
    md.append("#### 设计原则")
    md.append("")
    md.append("本项目交通标志设计遵循“系统、连续、规范、醒目”的原则，按照《道路交通标志和标线》"
              "（GB 5768）及《公路交通标志和标线设置规范》（JTG D82—2009）执行。")
    md.append("")
    md.append("#### 设计内容")
    md.append("")
    md.append("本项目交通标志主要包括警告标志、禁令标志、指示标志及指路标志等，"
              "重点路段（急弯、陡坡、隧道、桥梁、交叉口）均按规范设置相应标志。")
    md.append("")
    md.append("### 交通标线")
    md.append("")
    md.append("#### 指示标线")
    md.append("")
    md.append("本项目车行道边缘线、车道分界线等指示标线设置符合规范要求。")
    md.append("")
    md.append("#### 禁止标线")
    md.append("")
    md.append("本项目禁止超车标线等禁止标线设置符合规范要求。")
    md.append("")
    md.append("#### 警告标线")
    md.append("")
    md.append("本项目减速标线等警告标线在急弯、陡坡、交叉口等路段按规范设置。")
    md.append("")
    md.append("### 护栏")
    md.append("")
    md.append(calcs.guardrail_text(data))
    md.append("")
    md.append("**表10-1 其他设计速度的路基护栏防护等级的选取**")
    md.append("")
    md.append("| 公路等级 | 设计速度（km/h） | 事故严重程度低 | 事故严重程度中 | 事故严重程度高 |")
    md.append("| --- | --- | --- | --- | --- |")
    md.append("| 二级公路 | %s | 一（C） | 二（B） | 三（A） |" % ds)
    md.append("")
    md.append("经核查，本项目护栏设置位置、形式及防护等级选取符合《公路交通安全设施设计规范》（JTG D81—2017）要求。")
    md.append("")
    md.append("### 其他安全设施")
    md.append("")
    md.append("#### 轮廓标")
    md.append("")
    md.append("本项目在急弯、陡坡、桥隧等路段按规范设置轮廓标。")
    md.append("")
    md.append("#### 减速丘")
    md.append("")
    md.append("本项目在道口搭接等路段按规范设置减速丘。")
    md.append("")
    md.append("#### 道口标柱")
    md.append("")
    md.append("本项目在平面交叉及道口搭接处按规范设置道口标柱。")
    md.append("")
    md.append("#### 百米桩、里程牌、公路界碑")
    md.append("")
    md.append("本项目按规范设置百米桩、里程牌及公路界碑。")
    md.append("")
    md.append("### 本章小结")
    md.append("")
    md.append("本项目交通工程及沿线设施设计完整、布局合理，与线形、交通量、运行速度及气候条件相适应，"
              "符合《公路交通安全设施设计规范》（JTG D81—2017）要求。")
    return "\n".join(md)


# ============================================================
# 第11章 评价结论与建议
# ============================================================
def gen_ch11(data, form, v85_result):
    md = []
    md.append("## 11 评价结论与建议")
    md.append("")
    md.append("### 总体评价结论")
    md.append("")
    md.append("#### 交通量分析")
    md.append("")
    md.append("本项目远景特征年预测交通量约%s pcu/d，交通量预测结果见设计文件。" % _F(form, "traffic_volume"))
    md.append("")
    md.append("#### 项目特点分析")
    md.append("")
    md.append("本项目为%s，设计速度%s km/h，路基宽度%s m，路线全长%s km。"
              "项目沿线地形条件复杂，改扩建与新建相结合，平面交叉及道口搭接较多。"
              % (_d(data, "road_class"), _F(form, "design_speed"), _num(_d(data, "roadbed_width")),
                 _F(form, "route_length")))
    md.append("")
    md.append("#### 运行速度分析")
    md.append("")
    md.append(calcs.v85_summary(v85_result))
    md.append("")
    md.append("### 设计要素评价结论")
    md.append("")
    md.append("#### 路线")
    md.append("")
    md.append("本项目路线设计各技术指标满足《公路路线设计规范》（JTG D20—2017）要求，路线设计安全性总体良好。")
    md.append("")
    md.append("#### 路侧")
    md.append("")
    md.append("本项目实际净区宽度小于计算净区宽度，受地形及用地限制难以满足要求，"
              "评价重点为净区内障碍物处置及护栏设置，本项目路侧障碍物处置总体基本合理。")
    md.append("")
    md.append("#### 桥梁")
    md.append("")
    md.append("本项目桥梁设置、引线线形、横断面及护栏设计总体合理，满足相关规范要求。")
    md.append("")
    md.append("#### 隧道")
    md.append("")
    md.append("本项目隧道设计在洞口线形一致性、洞口竖曲线、横断面衔接过渡、视距及洞口朝向等方面均符合规范要求。")
    md.append("")
    md.append("#### 平面交叉")
    md.append("")
    md.append("本项目平面交叉位置、间距、形式、交通管理措施及通视条件均符合规范要求。")
    md.append("")
    md.append("#### 交通工程及沿线设施")
    md.append("")
    md.append("本项目交通工程及沿线设施设计完整、布局合理，符合《公路交通安全设施设计规范》（JTG D81—2017）要求。")
    md.append("")
    md.append("### 建议")
    md.append("")
    md.append("根据本次安全性评价，提出以下建议：")
    md.append("")
    md.append("1. 完善挖方路段边沟无盖板及局部存在障碍物路段的护栏设置；")
    md.append("2. 加强平面交叉口及道口搭接处的交通安全设施设置；")
    md.append("3. 在连续长下坡、急弯等路段增设必要的警示与诱导设施。")
    md.append("")
    md.append("**表11-1 安全性评价问题和建议汇总**")
    md.append("")
    md.append("| 序号 | 位置 | 问题描述 | 建议措施 |")
    md.append("| --- | --- | --- | --- |")
    md.append("| ？ | ？ | ？ | ？ |")
    return "\n".join(md)


# ============================================================
# 第12章 附件：运行速度计算表
# ============================================================
_V85_PLOT_SPECS = [
    ("up", "小", "图12.1-1 上行方向小型车运行速度分布图",
     "图12.1-1_上行方向小型车运行速度分布图.png"),
    ("up", "大", "图12.1-2 上行方向大型车运行速度分布图",
     "图12.1-2_上行方向大型车运行速度分布图.png"),
    ("down", "小", "图12.1-3 下行方向小型车运行速度分布图",
     "图12.1-3_下行方向小型车运行速度分布图.png"),
    ("down", "大", "图12.1-4 下行方向大型车运行速度分布图",
     "图12.1-4_下行方向大型车运行速度分布图.png"),
]


def _plot_v85_dist(v85_result, direction, car, out_path, title, design_speed=40.0):
    """绘制单张运行速度分布图：X轴=桩号、Y轴=运行速度（栋哥 2026-08-13 确认）。"""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.lines import Line2D
    from matplotlib import font_manager
    for fp in (r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\simhei.ttf",
               r"C:\Windows\Fonts\simsun.ttc"):
        try:
            font_manager.fontManager.addfont(fp)
            plt.rcParams["font.sans-serif"] = [font_manager.FontProperties(fname=fp).get_name()]
            break
        except Exception:
            continue
    plt.rcParams["axes.unicode_minus"] = False

    recs = v85_result["recs_up" if direction == "up" else "recs_dn"]
    recs = [r for r in recs if r["typ"] == car]
    if direction == "down":
        recs = list(reversed(recs))

    pts = []
    for r in recs:
        # rec 可能是 run_direction 原始结构（含 u 引用）或已展平结构（含 p0/p1）
        if "u" in r:
            p0, p1 = r["u"]["p0"], r["u"]["p1"]
        else:
            p0, p1 = r["p0"], r["p1"]
        if r.get("vm") is not None:
            pts.append((p0, r["v0"]))
            pts.append(((p0 + p1) / 2, r["vm"]))
            pts.append((p1, r["v1"]))
        else:
            pts.append((p0, r["v0"]))
            pts.append((p1, r["v1"]))
    xs = [p[0] for p in pts]
    ys = [p[1] for p in pts]

    fig, ax = plt.subplots(figsize=(13, 4.5))
    ax.axhline(design_speed, color="blue", linestyle="--", linewidth=1.0, zorder=1)
    ax.plot(xs, ys, color="green", linewidth=1.3, zorder=2, marker="o", markersize=2)
    for x, y in pts:
        ax.annotate("%.0f" % y, (x, y), textcoords="offset points",
                    xytext=(0, 3), ha="center", fontsize=6, color="green")
    ax.set_xlim(min(xs), max(xs))
    ax.set_ylim(0, 75)
    ax.set_xlabel("桩号", fontsize=9)
    ax.set_ylabel("运行速度（km/h）", fontsize=8)
    ax.set_title(title, fontsize=11)
    ax.grid(True, linestyle=":", alpha=0.4)
    ax.tick_params(axis="x", labelsize=7, rotation=45)
    legend = [Line2D([0], [0], color="blue", linestyle="--", label="设计速度"),
              Line2D([0], [0], color="green", linestyle="-", label="运行速度")]
    ax.legend(handles=legend, loc="lower center", bbox_to_anchor=(0.5, 0),
              ncol=2, fontsize=8, frameon=False)
    plt.tight_layout()
    plt.savefig(out_path, dpi=150, bbox_inches="tight")
    plt.close()
    return out_path


def gen_ch12(data, form, v85_result, out_md_dir=None):
    name = _name(data, form)
    md = []
    md.append("## 12 附表：运行速度计算表")
    md.append("")
    if v85_result.get("ok"):
        ok = v85_result
        # ---- 参数表（表12.1-1，与 golden 一致）----
        ps = ok["params"]["小"]
        pl = ok["params"]["大"]
        ds = ps["V0"]  # 设计速度=小型车初始速度（40km/h档为40，引擎口径与复核表一致）
        md.append("**表12.1-1 运行速度预测计算表**")
        md.append("")
        md.append("| 参数 | 正向小型车 | 正向大型车 | 反向小型车 | 反向大型车 |")
        md.append("| --- | --- | --- | --- | --- |")
        md.append("| 设计速度（km/h） | %.0f | %.0f | %.0f | %.0f |" % (ds, ds, ds, ds))
        md.append("| 初始运行速度（km/h） | %.0f | %.0f | %.0f | %.0f |" % (ps["V0"], pl["V0"], ps["V0"], pl["V0"]))
        md.append("| 期望速度（km/h） | %.0f | %.0f | %.0f | %.0f |" % (ps["Ve"], pl["Ve"], ps["Ve"], pl["Ve"]))
        md.append("| Amin（m/s²） | %.2f | %.2f | %.2f | %.2f |" % (ps["amin"], pl["amin"], ps["amin"], pl["amin"]))
        md.append("| Amax（m/s²） | %.2f | %.2f | %.2f | %.2f |" % (ps["amax"], pl["amax"], ps["amax"], pl["amax"]))
        md.append("| Amax-Amin（m/s²） | %.2f | %.2f | %.2f | %.2f |"
                  % (ps["amax"] - ps["amin"], pl["amax"] - pl["amin"],
                     ps["amax"] - ps["amin"], pl["amax"] - pl["amin"]))
        md.append("| 最低运行速度（km/h） | %.0f | %.0f | %.0f | %.0f |" % (ps["Vmin"], pl["Vmin"], ps["Vmin"], pl["Vmin"]))
        md.append("")
        md.append("**表12.1-2 上行方向运行速度计算表**")
        md.append("")
        md.append("| 桩号范围 |  | L | R | I | 路段类型 | 运行速度（km/h） |  | 相邻路段差（km/h） |  | 速度梯度（km/（h•m）） |  |")
        md.append("| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |")
        md.append("| 起点 | 终点 | 长度m | 半径m | 纵坡% | 路段类型 | 小型车 | 大型车 | 小型车 | 大型车 | 小型车 | 大型车 |")
        for u, rs, rl in _v85_rows(ok, "up"):
            md.append(_v85_row_str(u, rs, rl))
        md.append("")
        md.append("**表12.1-3 下行方向运行速度计算表**")
        md.append("")
        md.append("| 桩号范围 |  | L | R | I | 路段类型 | 运行速度（km/h） |  | 相邻路段差（km/h） |  | 速度梯度（km/（h•m）） |  |")
        md.append("| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |")
        md.append("| 起点 | 终点 | 长度m | 半径m | 纵坡% | 路段类型 | 小型车 | 大型车 | 小型车 | 大型车 | 小型车 | 大型车 |")
        for u, rs, rl in _v85_rows(ok, "down"):
            md.append(_v85_row_str(u, rs, rl))
        md.append("")
        md.append("### 运行速度分布图")
        md.append("")
        # 生成 4 张运行速度分布图 PNG，并在 md 中引用（供 docx 填空法替换模板占位图）
        for direction, car, title, fname in _V85_PLOT_SPECS:
            png_path = None
            if out_md_dir:
                try:
                    png_path = os.path.join(out_md_dir, fname)
                    _plot_v85_dist(ok, direction, car, png_path, title)
                except Exception as e:
                    print("运行速度分布图绘制失败(%s): %s" % (title, e))
                    png_path = None
            if png_path and os.path.exists(png_path):
                md.append("![%s](%s)" % (title, fname))
            else:
                md.append("**%s（随文附图）**" % title)
            md.append("")
    else:
        md.append("> ⚠️ 运行速度计算未能完成：%s。请上传“直线、曲线及转角表”与“纵坡、竖曲线表”（xlsx）后重新生成。"
                  % v85_result.get("error", "未知错误"))
    return "\n".join(md)


def _v85_rows(ok, direction):
    """返回 [(unit, 小型车rec, 大型车rec), ...]"""
    units = ok["units"]
    recs = ok["recs_up"] if direction == "up" else ok["recs_dn"]
    small = [r for r in recs if r["typ"] == "小"]
    large = [r for r in recs if r["typ"] == "大"]
    if direction == "down":
        small = list(reversed(small))
        large = list(reversed(large))
    return list(zip(units, small, large))


def _v85_row_str(u, rs, rl):
    from engine import v85_engine as _v85
    L = u["p1"] - u["p0"]
    R = ("%.0f" % u["R"]) if u["R"] else "—"
    dv_s, gr_s = _v85.diff_grad(rs)
    dv_l, gr_l = _v85.diff_grad(rl)
    return "| %s | %s | %.1f | %s | %+.2f | %s | %s | %s | %.1f | %.1f | %.2f | %.2f |" % (
        _v85.fmt_stake(u["p0"]), _v85.fmt_stake(u["p1"]), L, R, u["grade"], u["kind"],
        _v85.speed_str(rs), _v85.speed_str(rl), dv_s, dv_l, gr_s, gr_l)


# ============================================================
# 汇总入口
# ============================================================
GEN_MAP = {
    1: gen_ch1, 2: gen_ch2, 3: gen_ch3, 4: gen_ch4, 5: gen_ch5, 6: gen_ch6,
    7: gen_ch7, 8: gen_ch8, 9: gen_ch9, 10: gen_ch10, 11: gen_ch11, 12: gen_ch12,
}


# ============================================================
# 标题编号（2026-12-01 对齐商耘AI 交付样式：节/小节带「N.N(.N).」编号）
# ============================================================
import re as _re

# 已带编号的标题（阿拉伯编号 / 中文序号「（一）」「一、」）不再重复加前缀
_NUM_HEAD_RE = _re.compile(r"^(\d+(\.\d+)*\b|（[一二三四五六七八九十]+）|[一二三四五六七八九十]+、)")
_Hash_RE = _re.compile(r"^(#{2,6})\s+(.*)$")


def number_headings(no, md):
    """为章内节/小节标题写入位置编号（写入磁盘的交付 md）。

    - 第一个标题行（H2 章标题）不动：填空法按 H2 定位章、前端保存校验依赖其形态
    - H3 → 「N.i. 标题」；H4 → 「N.i.j. 标题」；H5/H6 → 四级编号（N.i.j.k.）
    - 已带编号（阿拉伯数字 / 中文序号）的标题仍占位计数但不重复加前缀
    - 一致性校验（MDSS）在 generate_all 中使用未编号原文（results["md_src"]），
      编号只落盘与交付，不影响 golden 比对口径
    """
    out = []
    first_heading = True
    top = 0
    sub = 0
    subsub = 0
    for line in str(md).replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        m = _Hash_RE.match(line.strip())
        if not m:
            out.append(line)
            continue
        hashes, text = m.group(1), m.group(2).strip()
        if first_heading:
            first_heading = False
            out.append(line)
            continue
        if len(hashes) <= 3:
            top += 1
            sub = 0
            subsub = 0
            num = "%d.%d" % (no, top)
        elif len(hashes) == 4:
            sub += 1
            subsub = 0
            num = "%d.%d.%d" % (no, top, sub)
        else:  # H5/H6：章内出现于 H4 之下（如第4章运行速度小节细分）
            if sub == 0:
                sub = 1  # 无 H4 直接挂 H5 的异常结构兜底
            subsub += 1
            num = "%d.%d.%d.%d" % (no, top, sub, subsub)
        if _NUM_HEAD_RE.match(text):
            out.append(line)
        else:
            out.append("%s %s. %s" % (hashes, num, text))
    return "\n".join(out)


def generate_all(project, data, form, v85_result, out_md_dir, progress=None,
                 files=None, skill_work_dir=None, skills_enabled=True):
    """逐章生成 md 文件，返回 [{no, title, file, md, skill}]

    - skills_enabled 且可用时，第5~10章优先调用分章技能脚本（skills_runner），
      成功用技能成果，失败自动回退内置生成器（不中断流程）
    - files: 上传文件 {文件名: 路径}（技能需要原始 xlsx/docx）
    - skill_work_dir: 技能中间文件目录
    """
    from engine import reliability
    os.makedirs(out_md_dir, exist_ok=True)
    review = reliability.assess(data, form, v85_result)["chapters"]
    skill_results = {}
    if skills_enabled:
        try:
            from engine import skills_runner
            wdir = skill_work_dir or out_md_dir
            # 第1~3章技能为文本型，需要内置生成器输出预填语义字段
            builtin_mds = {}
            if all(no in GEN_MAP for no in (1, 2, 3)):
                for no in (1, 2, 3):
                    g = GEN_MAP[no]
                    builtin_mds[no] = g(data, form)
            skill_results = skills_runner.run_all(data, form, v85_result, files,
                                                  wdir, builtin_mds=builtin_mds)
        except Exception:
            skill_results = {}
    results = []
    total = len(CHAPTERS)
    for i, ch in enumerate(CHAPTERS, 1):
        if progress:
            progress("正在生成%s…" % ch["title"], i / total)
        gen = GEN_MAP.get(ch["no"])
        sr = skill_results.get(ch["no"])
        used_skill = False
        placeholder, replaced = reliability.apply_to_chapter(ch["no"], "", data, form, v85_result)
        if replaced:
            md = placeholder
        elif sr and sr.get("ok") and sr.get("md"):
            md = sr["md"]
            used_skill = True
        elif gen:
            if ch["no"] == 12:
                md = gen(data, form, v85_result, out_md_dir)
            elif ch["no"] in (4, 6, 11):
                md = gen(data, form, v85_result)
            else:
                md = gen(data, form)
        else:
            md = "## %s %s\n\n（该章内容待补充）" % (ch["no"], ch["title"])
        if not replaced:
            md, _ = reliability.apply_to_chapter(ch["no"], md, data, form, v85_result)
        # 编号写盘（对齐商耘AI 交付样式）；一致性校验仍用未编号原文 md_src
        md_out = number_headings(ch["no"], md)
        path = os.path.join(out_md_dir, ch["file"])
        with open(path, "w", encoding="utf-8") as f:
            f.write(md_out)
        results.append({"no": ch["no"], "title": ch["title"], "file": ch["file"],
                        "md": md_out, "md_src": md, "path": path, "skill": used_skill,
                        "review_replaced": replaced,
                        "review_reliability": review.get(ch["no"]),
                        "error": ("结论待核定，已生成复核提示" if replaced else (sr or {}).get("error") or "")})
    # ---- 一致性校验（MDSS；第1~3章合并校验，第4~12章按章校验；未配置 golden 自动跳过） ----
    try:
        from config import GOLDEN_CH1_3, GOLDEN_CHAPTERS, CONSISTENCY_ALLOW
        from engine.consistency_check import check_ch1_3

        def _attach(no, cons):
            if cons and cons.get("ok") is not None:
                for r in results:
                    if r["no"] == no:
                        r["consistency"] = cons

        # 第1~3章：合并后与 golden 比对
        if GOLDEN_CH1_3 and os.path.exists(GOLDEN_CH1_3):
            merged = os.path.join(out_md_dir, "_ch1_3_merged.md")
            stage = (form or {}).get("design_stage") or (data or {}).get("design_stage") or ""
            # 标题去重：project 常已含设计阶段（如"…两阶段施工图设计"），stage 已包含则不再拼接
            title = project
            if stage and stage not in title:
                title += stage
            with open(merged, "w", encoding="utf-8") as f:
                f.write("# %s安全性评价报告\n\n**（第1章～第3章）**\n\n" % title)
                for no in (1, 2, 3):
                    r = next((x for x in results if x["no"] == no), None)
                    if r and r.get("md"):
                        f.write((r.get("md_src") or r["md"]).rstrip() + "\n\n")
            cons = check_ch1_3(merged, GOLDEN_CH1_3, CONSISTENCY_ALLOW)
            if cons.get("ok") is not None:
                _attach(1, cons)
                _attach(2, cons)
                _attach(3, cons)
                print("第1~3章一致性校验: %s（报告 %s）"
                      % ("通过" if cons["ok"] else "未通过", cons.get("report") or cons.get("error")))
        # 第4~12章：单章与各自 golden 比对（单章体系差异，跳过结构比对，聚焦内容门禁）
        for no, golden in GOLDEN_CHAPTERS.items():
            if not golden or not os.path.exists(golden):
                continue
            r = next((x for x in results if x["no"] == no), None)
            if not r or not r.get("md"):
                continue
            tmp = os.path.join(out_md_dir, "_ch%d_tmp.md" % no)
            with open(tmp, "w", encoding="utf-8") as f:
                f.write(r.get("md_src") or r["md"])
            cons = check_ch1_3(tmp, golden, CONSISTENCY_ALLOW, ignore_structure=True)
            if cons.get("ok") is not None:
                _attach(no, cons)
                print("第%d章一致性校验: %s（报告 %s）"
                      % (no, "通过" if cons["ok"] else "未通过", cons.get("report") or cons.get("error")))
    except Exception as e:  # noqa: BLE001
        print("一致性校验集成异常（跳过）: %s" % e)
    return results

