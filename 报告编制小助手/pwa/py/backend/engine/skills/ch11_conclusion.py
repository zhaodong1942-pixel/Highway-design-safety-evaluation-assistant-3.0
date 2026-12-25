# -*- coding: utf-8 -*-
"""
公路项目设计评价结论与建议小工具 - 主生成脚本
生成安全性评价报告第11章（评价结论与建议）Markdown 内容。

功能：
1. 将设计概况与总体评价的结论提炼为标准化的"主要结论"与"后续建议"
2. 依据《公路施工图设计安全性评价--通用模版》第11章文本框架生成
3. 输出可嵌入报告第11章的标准化内容（11.1总体评价结论 / 11.2设计要素评价结论 / 11.3建议+汇总表）

用法：
    python build_conclusion.py input.json -o chapter11_conclusion.md [--result result.json]
    python build_conclusion.py --example                 # 生成示例报告

可选参数（覆盖输入 JSON）：
    --project "项目名称"    指定项目名称
    --stage "两阶段施工图设计"  指定设计阶段
    --sections 路线,路侧,桥梁,隧道,平面交叉,交通工程及沿线设施  指定分项范围（逗号分隔）

仅使用 Python 标准库，无第三方依赖。
"""
import argparse
import json
import os
import sys

# ============================================================
# 通用模板内容（依据《公路施工图设计安全性评价--通用模版》第11章内嵌，全项目保持一致）
# ============================================================

# 默认分项顺序与模板 11.2 一致
DEFAULT_SECTIONS = [
    "alignment",          # 路线
    "roadside",           # 路侧
    "bridge",             # 桥梁
    "tunnel",             # 隧道
    "intersection",       # 平面交叉
    "traffic_facilities", # 交通工程及沿线设施
]

SECTION_DISPLAY = {
    "alignment": "路线",
    "roadside": "路侧",
    "bridge": "桥梁",
    "tunnel": "隧道",
    "intersection": "平面交叉",
    "traffic_facilities": "交通工程及沿线设施",
}

PLACEHOLDER = "？"


def _val(v):
    """缺失值转换为占位符"""
    if v is None or v == "" or v == []:
        return PLACEHOLDER
    return str(v)


def _ensure_list(v):
    """确保为列表；空值返回空列表（调用方自行处理占位）"""
    if v is None:
        return []
    if isinstance(v, list):
        return v
    return [v]


def load_input(path):
    """加载输入 JSON"""
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


# ============================================================
# 第11章生成
# ============================================================

def build_header(project):
    """报告标题与项目信息"""
    name = _val(project.get("name"))
    stage = _val(project.get("stage"))
    lines = [
        "# G000PTXZZZZ公路改扩建工程两阶段施工图设计安全性评价报告"
        if name == PLACEHOLDER or "G000" in name
        else f"# {name}安全性评价报告",
        "",
        f"**（第11章）**",
        "",
        "---",
        "",
        "# 评价结论与建议",
        "",
    ]
    return lines


def build_intro(data):
    """引言总述（模板两段式：总体良好 + 存在不足需优化）"""
    intro = data.get("intro", {})
    ok = _val(intro.get("overall_ok", "本项目全线线形总体良好，主要设计指标的采用、沿线设施的布设、安全设施的设置等基本符合设计速度条件下现行相关标准规范的规定。"))
    issue = _val(intro.get("issue", "但本项目在运行速度条件下部分指标存在不足，需要进一步优化平纵指标，加强安全保障措施。建议设计单位结合相关设计优化及安全保障措施，消除事故隐患，规范驾驶行为，提高道路安全水平。"))
    return [ok, "", issue, ""]


def build_overall(data):
    """11.1 总体评价结论"""
    overall = data.get("overall", {})
    lines = ["## 总体评价结论", ""]

    # 11.1.1 交通量分析
    lines += ["### 交通量分析", ""]
    ta = overall.get("traffic_analysis", {})
    year = _val(ta.get("traffic_year"))
    vol = _val(ta.get("traffic_volume"))
    ratio = _val(ta.get("passenger_ratio"))
    freight = _val(ta.get("freight_note"))
    # 栋哥 2026-09-07：2.3 已删除「服务水平」小节，结论句不再引用服务水平；
    # 特征年统一「建成第N年」表述（traffic_year 自带"年"字，不再加"（特征年…）"括注）。
    lines.append(
        f"根据交通量预测结果，本项目{year}预测交通量约{vol}pcu/d，整体交通量较小，"
        f"运行交通量中主要以小型客车为主（占比约{ratio}），{freight}。"
    )
    lines += ["", _val(ta.get("extra", "结合本项目运行速度预测结果，本项目整体运行速度较高，因此在设计中除考虑安全性之外，还应重点考虑行车的舒适性，尽可能提高全线的平纵面指标，重点考虑交通安全，包括一些主动和被动的安全措施。")), ""]

    # 11.1.2 项目特点分析
    lines += ["### 项目特点分析", ""]
    feats = _ensure_list(overall.get("project_features"))
    if not feats:
        lines += [PLACEHOLDER, ""]
    else:
        for i, feat in enumerate(feats):
            lines += [_val(feat), ""]

    # 11.1.3 运行速度分析
    lines += ["### 运行速度分析", ""]
    rs = overall.get("run_speed_analysis", {})
    up = _val(rs.get("v85_up"))
    down = _val(rs.get("v85_down"))
    poor = _val(rs.get("poor_coordination"))
    cons = _val(rs.get("speed_design_consistency"))
    lines += [
        f"根据运行速度预测结果，本项目{up}；{down}。",
        "",
        f"{poor}。",
        "",
        f"{cons}。",
        "",
    ]
    return lines


def build_design_elements(data, sections):
    """11.2 设计要素评价结论（严格按模板11.2文本框架：每要素若干条'本项目……'结论句）"""
    elements = data.get("design_elements", {})
    lines = ["## 设计要素评价结论", ""]
    for sec in sections:
        el = elements.get(sec, {})
        display = SECTION_DISPLAY.get(sec, sec)
        lines += [f"### {display}", ""]
        concls = _ensure_list(el.get("conclusions"))
        if not concls:
            lines += [PLACEHOLDER, ""]
        else:
            for c in concls:
                lines += [_val(c), ""]
    return lines


def build_recommendations(data):
    """11.3 建议（分条列出，每条含标题/对象/措施/依据/预期效果 + 汇总表）"""
    recs = _ensure_list(data.get("recommendations"))
    lines = ["## 建议", ""]
    lines += [
        "项目组根据相关标准规范规定以及国内外交通安全相关研究成果，以安全性评价工作实施期间获取的几何线形数据和设计文件等数据资料作为支撑，从路线、路侧、桥梁、隧道、平面交叉、交通工程及沿线设施等角度进行了系统分析和评价，分析了主要存在的交通安全不利因素，并从预防为主的理念和可操作性角度出发，重点从“路”的角度提出了安全对策措施，供设计单位和建设单位参考。具体建议如下：",
        "",
    ]
    if not recs:
        lines += [PLACEHOLDER, ""]
    else:
        for i, r in enumerate(recs, 1):
            title = _val(r.get("title"))
            target = _val(r.get("target"))
            action = _val(r.get("action"))
            basis = _val(r.get("basis"))
            effect = _val(r.get("effect"))
            lines += [
                f"**（{i}）{title}。** 针对{target}，建议{action}。**依据：** {basis}。**预期效果：** {effect}。",
                "",
            ]

    # 汇总表：优先用问题明细（summary_rows，19 行问题口径），否则回退建议条目
    lines += ["本项目安全性评价问题和建议汇总见下表：", "", "**表11.3-1 安全性评价问题和建议汇总表**", ""]
    lines += ["| 序号 | 评价项目 | 存在问题和相关路段 | 改善要求和建议 |", "| --- | --- | --- | --- |"]
    srows = _ensure_list(data.get("summary_rows"))
    if srows:
        for i, r in enumerate(srows, 1):
            lines += [
                f"| {i} | {_val(r.get('item'))} | {_val(r.get('problem'))} | {_val(r.get('action'))} |"
            ]
    elif not recs:
        lines += [f"| 1 | {PLACEHOLDER} | {PLACEHOLDER} | {PLACEHOLDER} |"]
    else:
        for i, r in enumerate(recs, 1):
            lines += [
                f"| {i} | {_val(r.get('title'))} | {_val(r.get('target'))} | {_val(r.get('action'))} |"
            ]
    lines += ["", "本评价报告作出的评价结论仅反映了项目组开展评价工作期间收集的设计文件资料情况，所提出的安全对策措施重点考虑了交通安全需求，而未考虑用地、经济、管理难度等方面的因素，仅供设计单位和建设单位参考，最终实施方案请设计单位和建设单位综合考虑各因素确定。", ""]
    return lines


def build_report(data, sections):
    """组装完整第11章 Markdown"""
    lines = []
    lines += build_header(data.get("project", {}))
    lines += build_intro(data)
    lines += build_overall(data)
    lines += build_design_elements(data, sections)
    lines += build_recommendations(data)
    return "\n".join(lines)


# ============================================================
# 结构化结果输出（result.json，供复核）
# ============================================================

def build_result(data, sections):
    """生成结构化结论与建议清单（每条结论注明分项与依据）"""
    project = data.get("project", {})
    result = {
        "project": {
            "name": project.get("name"),
            "stage": project.get("stage"),
            "road_class": project.get("road_class"),
            "design_speed": project.get("design_speed"),
            "route_length_km": project.get("route_length_km"),
        },
        "conclusions": [],
        "recommendations": [],
        "todo": [],
    }
    # 11.1 总体结论
    overall = data.get("overall", {})
    ta = overall.get("traffic_analysis", {})
    if ta:
        result["conclusions"].append({
            "section": "11.1.1 交通量分析",
            "design_item": "交通量",
            # 栋哥 2026-09-07：去掉 service_level；traffic_year 已是「建成第N年」表述
            "conclusion": f"{_val(ta.get('traffic_year'))}交通量约{_val(ta.get('traffic_volume'))}pcu/d，以小型客车为主（{_val(ta.get('passenger_ratio'))}）",
            "basis": "第2章交通量预测成果",
        })
    feats = _ensure_list(overall.get("project_features"))
    if feats:
        result["conclusions"].append({
            "section": "11.1.2 项目特点分析",
            "design_item": "项目总体特点",
            "conclusion": _val(feats[0]) if len(_val(feats[0])) > 20 else "；".join(_val(f) for f in feats[:2]),
            "basis": "第3章总体评价结论",
        })
    rs = overall.get("run_speed_analysis", {})
    if rs:
        result["conclusions"].append({
            "section": "11.1.3 运行速度分析",
            "design_item": "运行速度协调性",
            "conclusion": f"{_val(rs.get('poor_coordination'))}；{_val(rs.get('speed_design_consistency'))}",
            "basis": "第4章运行速度协调性评价结论",
        })
    # 11.2 设计要素结论
    elements = data.get("design_elements", {})
    for sec in sections:
        el = elements.get(sec, {})
        concls = _ensure_list(el.get("conclusions"))
        if not concls:
            result["todo"].append(f"{SECTION_DISPLAY.get(sec, sec)}：未提供结论（design_elements.{sec}.conclusions 为空）")
        result["conclusions"].append({
            "section": f"11.2.{sections.index(sec) + 1} {SECTION_DISPLAY.get(sec, sec)}",
            "design_item": SECTION_DISPLAY.get(sec, sec),
            "conclusion": "；".join(_val(c) for c in concls) or PLACEHOLDER,
            "basis": _val(el.get("basis", f"第{sections.index(sec) + 5}章相关评价结论")),
        })
    # 11.3 建议
    for r in _ensure_list(data.get("recommendations")):
        result["recommendations"].append({
            "title": r.get("title"),
            "target": r.get("target"),
            "action": r.get("action"),
            "basis": r.get("basis"),
            "effect": r.get("effect"),
        })
    # 待补项检查
    if not result["conclusions"]:
        result["todo"].append("未提供任何结论数据（overall / design_elements 均为空）")
    if not result["recommendations"]:
        result["todo"].append("未提供建议数据（recommendations 为空）")
    return result


# ============================================================
# 入口
# ============================================================

def _resolve_sections(args_sections):
    """解析 --sections 参数（中文或英文键名，逗号分隔）"""
    if not args_sections:
        return DEFAULT_SECTIONS
    rev = {v: k for k, v in SECTION_DISPLAY.items()}
    out = []
    for s in args_sections.replace("，", ",").split(","):
        s = s.strip()
        if not s:
            continue
        key = rev.get(s, s)
        if key in SECTION_DISPLAY:
            out.append(key)
        else:
            print(f"警告：未知分项 '{s}'，已忽略（可选：{'、'.join(SECTION_DISPLAY.values())}）", file=sys.stderr)
    return out or DEFAULT_SECTIONS


def main():
    parser = argparse.ArgumentParser(description="公路项目设计评价结论与建议小工具：生成安评报告第11章")
    parser.add_argument("input", nargs="?", help="输入 JSON 文件路径（格式见 templates/input_template.json）")
    parser.add_argument("-o", "--output", default="chapter11_conclusion.md", help="输出 md 文件路径")
    parser.add_argument("--result", default="conclusion_result.json", help="输出结构化结果 JSON 路径")
    parser.add_argument("--project", help="覆盖项目名称")
    parser.add_argument("--stage", help="覆盖设计阶段")
    parser.add_argument("--sections", help="指定分项范围（逗号分隔：路线,路侧,桥梁,隧道,平面交叉,交通工程及沿线设施）")
    parser.add_argument("--example", action="store_true", help="生成示例报告（使用 examples/example_input_g000.json）")
    args = parser.parse_args()

    if args.example:
        example = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                               "examples", "example_input_g000.json")
        if not os.path.exists(example):
            print("错误：示例输入文件不存在", file=sys.stderr)
            sys.exit(1)
        args.input = example

    if not args.input:
        parser.print_help()
        sys.exit(1)

    data = load_input(args.input)

    # 命令行覆盖
    if args.project:
        data.setdefault("project", {})["name"] = args.project
    if args.stage:
        data.setdefault("project", {})["stage"] = args.stage
    sections = _resolve_sections(args.sections)

    report = build_report(data, sections)
    with open(args.output, "w", encoding="utf-8") as f:
        f.write(report)

    result = build_result(data, sections)
    with open(args.result, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    print(f"✅ 已生成报告：{args.output}")
    print(f"✅ 已生成结构化结果：{args.result}")
    if result["todo"]:
        print("\n⚠️ 待补项提醒：")
        for t in result["todo"]:
            print(f"  - {t}")


if __name__ == "__main__":
    main()
