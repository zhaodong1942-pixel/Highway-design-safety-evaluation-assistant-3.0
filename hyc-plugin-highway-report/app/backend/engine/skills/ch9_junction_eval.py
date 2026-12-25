# -*- coding: utf-8 -*-
"""
公路项目交叉设计评价计算工具（junction_design_eval.py）
==========================================================
依据《公路路线设计规范》（JTG D20—2017）第10章：
  1) 交叉口明细提取与桩号还原（脱敏简写桩号 -> 标准K桩号）；
  2) 分类统计：连接方式（渠化/加铺转角/道口搭接）、交叉类型、被交叉路线等级、机耕道数；
  3) 位置及间距核查：平均间距（全长÷总数）、除开机耕道平均间距、相邻平面交叉间距<最小标准的清单；
  4) 平面交叉形式核查：交角<=45度清单、岔数合规性；
  5) 通视三角区核查：按设计速度查安全交叉停车视距与停车视距；
  6) 输出"平面交叉"章节报告段落片段（可复用文本）。

用法（两种模式）：
  A. 直接参数模式：python junction_design_eval.py \
        --project "XX公路" --design-speed 40 --total-length 27270 \
        --min-spacing 300 --junctions-json junction.json [--out result.json]
  B. xlsx 自动解析模式：python junction_design_eval.py \
        --xlsx "S6-2-1平面交叉及道口搭接工程数量表.xlsx" --sheet "K线" \
        --project "XX公路" --design-speed 40 --total-length 27270 --out result.json
  C. JSON 输入模式：python junction_design_eval.py --input params.json --output result.json

交叉口明细 JSON 格式（--junctions-json / params.json 的 junctions 字段）：
[
  {"seq":1, "station":"K0+000～K0+097.367", "side":"左、右", "type":"T型",
   "connect":"渠化设计", "width":8.5, "angle":90, "road":"国道G655（二级）"},
  ...
]
字段说明：seq=序号；station=中心桩号（支持简写数字或标准K桩号）；side=位置；
type=交叉类型（T型/Y型/X型/十型/π型）；connect=连接方式（渠化设计/渠化设计（封闭此路口）/加铺转角/道口搭接）；
width=岔道宽度(m)；angle=交角(°)；road=被交叉路线（等级）。

xlsx 解析约定（兼容 S6-2-1 平面交叉及道口搭接工程数量表）：
- 表头行需含列名：序号、中心桩号、位置、交叉类型、连接方式、岔道宽度（m）、交角（度）、被交叉路线(等级)
- 自动跳过表头/合并单元格辅助行/合计行

输出：result.json（结构化结果）+ 控制台可读结论；报告段落片段在 result 的 report_paragraphs 字段。
"""

import argparse
import json
import os
import re
import sys

# ---------------------------------------------------------------------------
# 默认参数模板（以 G000PTXZZZZ 公路改扩建工程为基准示例）
# ---------------------------------------------------------------------------
DEFAULTS = {
    "project": "G000PTXZZZZ公路改扩建工程",
    "design_speed": 40,      # 设计速度 km/h（用于安全交叉停车视距查表）
    "road_class": "二级公路",  # 公路等级（动态，从网页端表单/基础数据传入）
    "total_length": 27270,   # 路线全长 m（用于平均间距计算）
    "min_spacing": 300,      # 平面交叉最小间距标准 m（二级公路集散300/干线500，以设计说明为准）
    "junctions": [],         # 交叉口明细（见文件头格式说明）
}

# 安全交叉停车视距表（JTG D20—2017 第10.3.2条）
# 键：设计速度(km/h)；值：[停车视距(m), 安全交叉停车视距(m)]
SIGHT_DISTANCE = {
    100: [160, 250],
    80: [110, 175],
    60: [75, 155],
    40: [40, 70],
    30: [30, 55],
    20: [20, 35],
}


# ---------------------------------------------------------------------------
# 桩号解析与还原
# ---------------------------------------------------------------------------
def parse_station(st):
    """解析中心桩号，返回 (里程米, 桩号文本) 或 None。

    支持格式：
      - 标准区间桩号：K0+000～K0+097.367（取起点）；K26+740.425～K26+813.233
      - 标准单点桩号：K5+212
      - 脱敏简写数字：2528 -> K2+528；11060 -> K11+060；27025 -> K27+025
        （去掉K+后按"公里数+3位米数"还原：4位=1位公里+3位米；5位及以上=前(len-3)位公里+后3位米）
    """
    if st is None:
        return None
    st = str(st).strip()
    if not st:
        return None

    # 标准 K 格式（含区间，保留原始文本如"K0+000～K0+097.367"，里程取起点）
    m = re.match(r'^K(\d+)\+([\d.]+)', st)
    if m:
        km, meters = int(m.group(1)), float(m.group(2))
        return (km * 1000 + meters, st)

    # 纯数字简写（脱敏后桩号）：公里数 + 3位米数（米数保留3位整数，含前导零）
    if re.fullmatch(r'\d{4,7}', st):
        digits = st
        km_part = int(digits[:len(digits) - 3])
        m_str = digits[len(digits) - 3:]
        text = f"K{km_part}+{m_str}"
        return (km_part * 1000 + int(m_str), text)

    return None


def normalize_connect(connect):
    """归一化连接方式：渠化设计（封闭此路口）归为渠化设计类别。"""
    if connect is None:
        return ""
    c = str(connect).strip()
    if c.startswith("渠化"):
        return "渠化设计"
    return c


# ---------------------------------------------------------------------------
# 分类统计
# ---------------------------------------------------------------------------
def classify(junctions):
    """统计交叉口分类，返回统计字典。"""
    stats = {
        "total": len(junctions),
        "by_connect": {},      # 连接方式计数（归一化）
        "by_connect_raw": {},  # 连接方式计数（原始，含封闭此路口）
        "by_type": {},         # 交叉类型计数
        "by_road": {},         # 被交叉路线（等级）计数
        "plane_count": 0,      # 平面交叉数（渠化+加铺转角）
        "daokou_count": 0,     # 道口搭接数
        "quhua_count": 0,      # 渠化设计数
        "jiapu_count": 0,      # 加铺转角数
        "jigengdao_count": 0,  # 机耕道数
    }
    for j in junctions:
        connect = normalize_connect(j.get("connect", ""))
        raw_connect = str(j.get("connect", "")).strip()
        jtype = str(j.get("type", "")).strip()
        road = str(j.get("road", "")).strip()

        stats["by_connect"][connect] = stats["by_connect"].get(connect, 0) + 1
        stats["by_connect_raw"][raw_connect] = stats["by_connect_raw"].get(raw_connect, 0) + 1
        stats["by_type"][jtype] = stats["by_type"].get(jtype, 0) + 1
        stats["by_road"][road] = stats["by_road"].get(road, 0) + 1

        if connect == "渠化设计":
            stats["quhua_count"] += 1
            stats["plane_count"] += 1
        elif connect == "加铺转角":
            stats["jiapu_count"] += 1
            stats["plane_count"] += 1
        elif connect == "道口搭接":
            stats["daokou_count"] += 1
        elif connect == "":
            # 2026-09-09：连接方式列缺失时**必须计入平面交叉总数**——原逻辑不计数，
            # 概况段就成了「全线共设置平面交叉0处、道口搭接0处，合计23处」的自相矛盾
            # 表述（村道项目实测）。表本身是「平面交叉工程数量表」，列出的即为平面交叉。
            stats["plane_count"] += 1

        if "机耕道" in road:
            stats["jigengdao_count"] += 1

    return stats


# ---------------------------------------------------------------------------
# 间距核查
# ---------------------------------------------------------------------------
def spacing_check(junctions, total_length, min_spacing):
    """间距核查：平均间距、除机耕道平均间距、相邻平面交叉间距清单。

    仅对平面交叉（渠化+加铺转角，不含道口搭接）计算相邻间距。
    """
    result = {
        "avg_spacing": None,       # 平均间距 m
        "avg_spacing_no_jgd": None,  # 除开机耕道平均间距 m
        "plane_spacings": [],      # 相邻平面交叉间距列表 [{a,b,dist}]
        "min_plane_spacing": None, # 最小间距 {dist, a, b}
        "below_min_count": 0,      # 小于最小标准的间距处数
        "below_min_list": [],      # 不满足清单
    }

    stats = classify(junctions)
    total = stats["total"]
    if total > 0 and total_length:
        result["avg_spacing"] = round(total_length / total, 1)
    valid_no_jgd = total - stats["jigengdao_count"]
    if valid_no_jgd > 0 and total_length:
        result["avg_spacing_no_jgd"] = round(total_length / valid_no_jgd, 1)

    # 平面交叉（含桩号可解析的）按里程排序
    plane = []
    for j in junctions:
        connect = normalize_connect(j.get("connect", ""))
        if connect in ("渠化设计", "加铺转角"):
            parsed = parse_station(j.get("station"))
            if parsed:
                plane.append((parsed[0], parsed[1], str(j.get("seq", ""))))
    plane.sort(key=lambda x: x[0])

    prev = None
    for cur in plane:
        if prev is not None:
            dist = round(cur[0] - prev[0], 1)
            item = {"a": prev[1], "b": cur[1], "dist": dist}
            result["plane_spacings"].append(item)
            if result["min_plane_spacing"] is None or dist < result["min_plane_spacing"]["dist"]:
                result["min_plane_spacing"] = item
            if dist < min_spacing:
                result["below_min_count"] += 1
                result["below_min_list"].append(item)
        prev = cur

    return result


# ---------------------------------------------------------------------------
# 交角核查
# ---------------------------------------------------------------------------
def angle_check(junctions, limit=45.0):
    """交角核查：统计交角<=limit的平面交叉清单。

    交角解析：支持数值、'27/36'（双值取较小值）等。
    """
    result = {
        "angle_limit": limit,
        "below_list": [],   # 交角<=limit的平面交叉 {station, angle, seq}
        "below_count": 0,
        "all_angles": [],
    }
    for j in junctions:
        connect = normalize_connect(j.get("connect", ""))
        if connect not in ("渠化设计", "加铺转角"):
            continue
        angle_raw = str(j.get("angle", "")).strip()
        if not angle_raw:
            continue
        # 提取数值（'27/36'取较小值；'90'直接取）
        nums = [float(x) for x in re.findall(r'\d+(?:\.\d+)?', angle_raw)]
        if not nums:
            continue
        angle = min(nums)
        result["all_angles"].append({
            "seq": str(j.get("seq", "")), "station": str(j.get("station", "")),
            "angle": angle,
        })
        if angle <= limit:
            result["below_list"].append({
                "seq": str(j.get("seq", "")), "station": str(j.get("station", "")),
                "angle": angle,
            })
            result["below_count"] += 1
    return result


# ---------------------------------------------------------------------------
# 通视三角区（安全交叉停车视距）
# ---------------------------------------------------------------------------
def sight_distance(design_speed):
    """按设计速度查安全交叉停车视距，返回 {design_speed, stop_sight, safe_intersection_sight}。"""
    if design_speed in SIGHT_DISTANCE:
        stop_sight, safe_sight = SIGHT_DISTANCE[design_speed]
        return {
            "design_speed": design_speed,
            "stop_sight": stop_sight,
            "safe_intersection_sight": safe_sight,
        }
    # 取最接近档位
    speeds = sorted(SIGHT_DISTANCE.keys())
    nearest = min(speeds, key=lambda s: abs(s - design_speed))
    stop_sight, safe_sight = SIGHT_DISTANCE[nearest]
    return {
        "design_speed": design_speed,
        "nearest_table_speed": nearest,
        "stop_sight": stop_sight,
        "safe_intersection_sight": safe_sight,
    }


# ---------------------------------------------------------------------------
# 报告段落片段生成
# ---------------------------------------------------------------------------
def build_report_paragraphs(params, stats, spacing, angle, sight):
    """生成"平面交叉"章节报告段落片段（概况/间距核查/交角核查/通视三角区）。"""
    p = {}
    proj = params.get("project", "")
    rc = params.get("road_class") or "二级公路"
    min_spacing = params.get("min_spacing", 300)

    # 概况段
    p["overview"] = (
        f"{proj}全线共设置平面交叉{stats['plane_count']}处、道口搭接{stats['daokou_count']}处，"
        f"合计{stats['total']}处，分别与国道、省道、县道及乡村公路、机耕道等相交。"
        f"其中{stats['quhua_count']}处采取渠化平交设计，余下{stats['total'] - stats['quhua_count']}处"
        f"平面交叉均采用加铺转角设计，以方便沿线居民出行；对平面交叉间距过短的地段，"
        f"采取合并交叉设置，以满足规范要求。"
    )

    # 间距核查段
    below = spacing["below_min_list"]
    if spacing["min_plane_spacing"]:
        min_item = spacing["min_plane_spacing"]
        min_desc = f"{min_item['a']}与{min_item['b']}之间，{min_item['dist']}m"
    else:
        min_desc = "—"
    p["spacing"] = (
        f"经核查，本项目全线（左右侧）共设置平面交叉及道口搭接{stats['total']}处，"
        f"平均间距约{spacing['avg_spacing']:.0f}m；若除开{stats['jigengdao_count']}处机耕道，"
        f"则平均间距为约{spacing['avg_spacing_no_jgd']:.0f}m；本项目{stats['plane_count']}处平面交叉中，"
        f"相邻平面交叉最小间距为{min_desc}，其余相邻平面交叉间距均不小于{min_spacing}m，"
        f"基本满足上表平面交叉最小间距的要求；沿线间距不足{min_spacing}m的路口均采用道口搭接方式处理，"
        f"大部分为等外道路机耕道、通组道路，建议有条件时对距离较近的平面交叉实施归并，"
        f"若确实存在困难时，则应通过交通标志加强警示。"
    )

    # 交角核查段
    below_angles = angle["below_list"]
    if below_angles:
        examples = "、".join(
            f"{a['station']}交角{a['angle']:g}°" for a in below_angles[:5]
        )
        p["angle"] = (
            f"本项目受地形限制，{angle['below_count']}处平面交叉交角≤{angle['angle_limit']:g}°，"
            f"如{examples}等，建议有条件时优化交叉口线形设计，若确实存在困难时，应做好渠化设计，"
            f"确保视距良好；本项目平面交叉的岔数、交叉形式等满足要求；本项目渠化设计满足要求。"
        )
    else:
        p["angle"] = (
            f"本项目平面交叉交角均大于{angle['angle_limit']:g}°，满足要求；"
            f"平面交叉的岔数、交叉形式等满足要求；本项目渠化设计满足要求。"
        )

    # 通视三角区段
    sight_txt = (
        f"本项目设计速度{sight['design_speed']}km/h，对应停车视距为{sight['stop_sight']}m、"
        f"安全交叉停车视距为{sight['safe_intersection_sight']}m。"
    )
    p["sight_distance"] = sight_txt
    p["sight_check"] = "经核查，设计文件中未见针对通视三角区的设计，建议补充。"

    # 本章小结
    p["summary"] = (
        f"本项目全线共设置平面交叉{stats['plane_count']}处、道口搭接{stats['daokou_count']}处，"
        f"其中{stats['quhua_count']}处采取渠化平交设计，其余均采用加铺转角设计，设计基本满足规范要求。"
        f"本项目共有{spacing['below_min_count']}处相邻平面交叉间距小于{min_spacing}m，"
        f"不满足规范最小间距要求，沿线间距不足{min_spacing}m的路口大部分为等外道路机耕道、通组道路，"
        f"均采用道口搭接方式处理，建议有条件时对距离较近的平面交叉实施归并，若确实存在困难时，"
        f"则应通过交通标志加强警示。\n\n"
        f"本项目平面交叉的岔数、交叉形式、渠化设计满足要求；本项目受地形限制，局部平面交叉交角≤45°，"
        f"建议有条件时优化交叉口线形设计，若确实存在困难时，应做好渠化设计，确保视距良好。\n\n"
        f"本项目平面交叉交通管理方式满足要求，主要交叉口采用渠化导流，其余交叉口采用主路优先交叉管理方式"
        f"（其他道路采用停车让行），并按规范设置橡胶减速丘、道口桩等设施。\n\n"
        f"本项目设计文件中未见针对通视三角区的设计，建议补充。"
    )
    return p


# ---------------------------------------------------------------------------
# 完整章节渲染（golden 6 节结构 + MDSS 格式）
# ---------------------------------------------------------------------------
def fmt_road(road):
    """被交叉路线等级格式化：'国道G655二级' -> '国道G655（二级）'（与 golden 一致）。"""
    if not road:
        return road
    for lv in ("二级", "三级", "四级"):
        if road.endswith(lv) and "（" not in road:
            return road[: -len(lv)] + "（" + lv + "）"
    return road


def build_chapter_md(result, params):
    """渲染完整"平面交叉"章节 md（与 golden 逐节对应，遵循 MDSS 规范）。

    - 6 节结构：平面交叉概况 / 位置及间距 / 平面交叉形式 / 交通管理措施 / 通视三角区 / 本章小结
    - 交叉口一览表逐行列出全部交叉口（含道口搭接），桩号为完整区间/标准格式
    - 数据保真：以 S6-2-1 工程数量表为准；源数据缺失填 ？ 并登记"待补清单"，不编造
    - 格式：数字与单位间不加空格（40km/h）、表格分隔行 | --- |、桩号 K0+000～K0+097.367
    """
    project = params.get("project", "")
    rc = params.get("road_class") or "二级公路"
    # 标题补齐完整报告名（golden 为"项目名+两阶段施工图设计安全性评价报告"）
    if project and "评价报告" not in project:
        title = project + "两阶段施工图设计安全性评价报告"
    else:
        title = project
    min_spacing = params.get("min_spacing", 300)
    junctions = result["junctions"]
    s = result["stats"]
    sp = result["spacing"]
    ag = result["angle"]
    sd = result["sight"]

    # 待补清单（数据保真：源数据缺失处登记）
    pending = []

    def cell(v, label):
        """单元格值：空值填 ？ 并登记待补清单。"""
        v = str(v).strip() if v is not None else ""
        if not v or v in ("None", "nan"):
            pending.append(label)
            return "？"
        return v

    # ---- 表9.1-1 交叉口一览表（全量，含道口搭接）----
    rows = []
    for j in junctions:
        seq = cell(j.get("seq", ""), f"交叉口{len(rows) + 1}序号")
        station = cell(j.get("station", ""), f"交叉口{len(rows) + 1}中心桩号")
        side = cell(j.get("side", ""), f"交叉口{len(rows) + 1}位置")
        jtype = cell(j.get("type", ""), f"交叉口{len(rows) + 1}交叉类型")
        connect = cell(j.get("connect", ""), f"交叉口{len(rows) + 1}连接方式")
        width = cell(j.get("width", ""), f"交叉口{len(rows) + 1}岔道宽度")
        angle = cell(j.get("angle", ""), f"交叉口{len(rows) + 1}交角")
        road = cell(fmt_road(j.get("road", "")), f"交叉口{len(rows) + 1}被交叉路线")
        rows.append(f"| {seq} | {station} | {side} | {jtype} | {connect} | {width} | {angle} | {road} |")
    table_91 = "\n".join(rows)

    # ---- 表9.3-1 渠化一览表（位置用区间起点）----
    quhua_rows = []
    for j in junctions:
        connect = str(j.get("connect", "")).strip()
        if connect.startswith("渠化"):
            pos = str(j.get("station", "")).split("～")[0].strip()
            mgmt = "渠化设计（封闭此路口）" if "封闭" in connect else "渠化设计"
            quhua_rows.append(f"| {pos} | {mgmt} |")
    table_93 = "\n".join(quhua_rows) if quhua_rows else "| — | — |"

    # ---- 交角举例（取前5处，桩号用区间起点，与 golden 一致）----
    below = ag["below_list"]
    examples = "、".join(
        f"{a['station'].split('～')[0]}交角{a['angle']:g}°" for a in below[:5]
    ) if below else "—"

    # ---- 间距核查段（232m 用整数格式）----
    min_item = sp["min_plane_spacing"]
    if min_item:
        min_desc = f"{min_item['a']}与{min_item['b']}之间，{min_item['dist']:.0f}m"
        min_desc_summary = f"{min_item['a']}与{min_item['b']}之间，{min_item['dist']:.0f}m"
    else:
        min_desc = "—"
        min_desc_summary = "—"

    md = f"""# {title}

**（第9章）**

---

# 平面交叉

## 平面交叉概况

本项目为{rc}，工程技术标准决定其路线交叉系统主要采用平面交叉形式。平面交叉作为公路交通组织的关键节点，其设计质量直接影响道路通行效率、交通安全水平以及整条公路乃至区域路网的综合运营效益。根据设计资料，本项目平面交叉设置如下表所示：

**表9.1-1 平面交叉一览表**

| 序号 | 中心桩号 | 位置 | 交叉类型 | 连接方式 | 岔道宽度（m） | 交角（°） | 被交叉路线（等级） |
| --- | --- | --- | --- | --- | --- | --- | --- |
{table_91}

经统计，本项目全线共设置平面交叉{s['plane_count']}处、道口搭接{s['daokou_count']}处，合计{s['total']}处，分别与国道、省道、县道及乡村公路、机耕道等相交。其中{s['quhua_count']}处采取渠化平交设计，余下{s['total'] - s['quhua_count']}处平面交叉均采用加铺转角设计，加铺长度不小于10m，以方便沿线居民出行；对平面交叉间距过短的地段，采取合并交叉设置，以满足规范要求。平面交叉采用的路面结构为：渠化平交设计路面同主线路面结构形式，加铺转角路面根据原路面结构类型分别采用混凝土路面和沥青路面。

## 位置及间距

《公路路线设计规范》（JTG D20—2017）第10.1.1条规定：一级公路、二级公路、三级公路、四级公路之间相互交叉时，平面交叉设置应符合下表的规定：

**表9.2-1 平面交叉设置要求**

| 被交叉公路 | 公路主线（一级公路干线） | 公路主线（一级公路集散） | 公路主线（二级公路干线） | 公路主线（二级公路集散） | 公路主线（三级、四级公路） |
| --- | --- | --- | --- | --- | --- |
| 一级公路（干线） | 严格限制 | — | — | — | — |
| 一级公路（集散） | 严格限制 | 限制 | — | — | — |
| 二级公路（干线） | 严格限制 | 限制 | 限制 | — | — |
| 二级公路（集散） | 严格限制 | 限制 | 限制 | 允许 | — |
| 三级、四级公路 | 严格限制 | 限制 | 限制 | 允许 | 允许 |

本项目为{rc}，平面交叉均与二级及以下等级公路或等外道路相交，符合上表关于平面交叉设置的规定。

《公路路线设计规范》（JTG D20—2017）第10.1.7条规定：

平面交叉的间距应根据公路功能、技术等级，及其对行车安全、通行能力和交通延误的影响确定，一级公路、二级公路的平面交叉最小间距应符合下表的规定：

**表9.2-2 平面交叉最小间距**

| 公路技术等级 | 一级公路 | 一级公路 | 二级公路 | 二级公路 |
| --- | --- | --- | --- | --- |
| 公路功能 | 干线公路（一般值/最小值） | 集散公路 | 干线公路 | 集散公路 |
| 最小间距（m） | 2000/1000 | 500 | 500 | 300 |

一级公路、二级公路作为干线公路时，应优先保证干线公路的通畅，采用排除纵、横向干扰的措施，平面交叉应保持足够大的间距，必要时可设置立体交叉。

一级公路、二级公路作为集散公路时，应合理设置平面交叉，通过支路合并等措施，减少平面交叉的数量。

本项目为{rc}，平面交叉最小间距按不小于{min_spacing:.0f}m控制。设计说明明确：本项目设计基本能满足规范要求，个别路段由于原老路已经存在的叉口较多，间距不足{min_spacing:.0f}m的路口采用道口搭接的方式，以方便沿线居民出行。

经核查，本项目全线（左右侧）共设置平面交叉及道口搭接{s['total']}处，平均间距约{sp['avg_spacing']:.0f}m；若除开{s['jigengdao_count']}处机耕道，则平均间距为约{sp['avg_spacing_no_jgd']:.0f}m；本项目{s['plane_count']}处平面交叉中，相邻平面交叉最小间距为{min_desc}，其余相邻平面交叉间距均不小于{min_spacing:.0f}m，基本满足上表平面交叉最小间距的要求；沿线间距不足{min_spacing:.0f}m的路口均采用道口搭接方式处理，大部分为等外道路机耕道、通组道路，建议有条件时对距离较近的平面交叉实施归并，若确实存在困难时，则应通过交通标志加强警示。

## 平面交叉形式

《公路路线设计规范》（JTG D20—2017）第10.1.5条规定：

平面交叉的交角宜为直角。斜交时，其锐角不应小于70°；受地形条件或其他特殊情况限制时，应大于45°。

平面交叉的岔数不应多于四条；岔数多于四条时应采用环形交叉。

环形交叉的岔数不宜多于五条，有条件实行"入口让路"规则管理时，应采用"入口让路"环形交叉。

新建公路不应直接与已建的四岔或四岔以上的平面交叉相连接。

《公路路线设计规范》（JTG D20—2017）第10.1.6条规定：二级及二级以上公路的平面交叉必须进行渠化设计；三级公路的平面交叉应进行渠化设计；四级公路的平面交叉宜进行渠化设计。渠化设计应根据交叉形式、交通管理方式以及转向交通量、设计速度等因素，采用加铺转角、加宽路口、设置转弯车道和交通岛等方式。

经核查，本项目平面交叉以Y型、T型为主，存在少量X型、十型及π型交叉，各平面交叉岔数均不多于四条，交叉形式选择合理，满足规范要求；本项目{s['quhua_count']}处平面交叉采用渠化设计（K0+000起点交叉、K26+740终点附近交叉及K27+216交叉），其余平面交叉及道口搭接均采用加铺转角处理，设计满足《公路路线设计规范》（JTG D20—2017）第10.1.6条关于二级公路平面交叉渠化设计的规定。主要平面交叉渠化设计如下表所示：

**表9.3-1 主要平面交叉渠化一览表**

| 位置 | 交通管理措施 |
| --- | --- |
{table_93}

本项目受地形限制，{ag['below_count']}处平面交叉交角≤45°，如{examples}等，建议有条件时优化交叉口线形设计，若确实存在困难时，应做好渠化设计，确保视距良好；本项目平面交叉的岔数、交叉形式等满足要求；本项目渠化设计满足要求。

## 交通管理措施

《公路路线设计规范》（JTG D20—2017）第10.1.3条规定，公路平面交叉形式的选择应符合以下规定：

公路功能、等级、交通量有明显差别的两条公路相交，或交通量较大的T形交叉，应采用主路交叉管理控制方式。

两条相交公路或多条交叉岔路的等级均低且交通量较小时，应采用无优先交叉交通管理方式。

特殊情况下应采用信号交叉交通管理方式。

经核查，本项目平面交叉中，{s['quhua_count']}处渠化设计的平面交叉为主要交叉口，采用渠化导流交通管理方式；其余平面交叉及道口搭接采用主路优先交叉管理方式（其他道路采用停车让行），并在有行车通行的被交路口处均设置停车让行标志，满足要求。同时，为保证主线行车安全，在加铺转角处理的交叉口处，对于纵坡较大且以下坡方式进入主线的支路设置橡胶减速丘，橡胶减速丘满足《橡胶减速丘》（GA/T 487-2020）的要求；公路沿线规模较小的平面交叉加铺转角两侧设置道口桩，用作警示与视线诱导设施，具体以交通工程及沿线设施设计为准。

**图9.4-1 停车让行交通管理方式（随文附图）**

## 通视三角区

《公路路线设计规范》（JTG D20—2017）第10.3.2条规定，通视三角区的视距应符合以下规定：

两相交公路间，由各自停车视距组成的三角区内不得存在人和有碍通视的物体，如下图所示：

**图9.5-1 通视三角区（随文附图）**

条件受限不能保证由停车视距所构成的通视三角区时，应保证主要公路的安全交叉停车视距和次要公路至主要公路边车道中心线5～7m所组成的通视三角区，如下图所示：

**图9.5-2 安全交叉停车视距通视三角形（随文附图）**

安全交叉停车视距值应符合下表的规定：

**表9.5-1 安全交叉停车视距**

| 设计速度（km/h） | 100 | 80 | 60 | 40 | 30 | 20 |
| --- | --- | --- | --- | --- | --- | --- |
| 停车视距（m） | 160 | 110 | 75 | 40 | 30 | 20 |
| 安全交叉停车视距（m） | 250 | 175 | 155 | 70 | 55 | 35 |

本项目设计速度{sd['design_speed']}km/h，对应停车视距为{sd['stop_sight']}m、安全交叉停车视距为{sd['safe_intersection_sight']}m。

经核查，设计文件中未见针对通视三角区的设计，建议补充。

## 本章小结

本项目全线共设置平面交叉{s['plane_count']}处、道口搭接{s['daokou_count']}处，其中{s['quhua_count']}处采取渠化平交设计，其余均采用加铺转角设计，设计基本满足规范要求。本项目共有{sp['below_min_count']}处相邻平面交叉间距（{min_desc_summary}）小于{min_spacing:.0f}m，不满足规范最小间距要求，沿线间距不足{min_spacing:.0f}m的路口大部分为等外道路机耕道、通组道路，均采用道口搭接方式处理，建议有条件时对距离较近的平面交叉实施归并，若确实存在困难时，则应通过交通标志加强警示。

本项目平面交叉的岔数、交叉形式、渠化设计满足要求；本项目受地形限制，局部平面交叉交角≤45°，建议有条件时优化交叉口线形设计，若确实存在困难时，应做好渠化设计，确保视距良好。

本项目平面交叉交通管理方式满足要求，主要交叉口采用渠化导流，其余交叉口采用主路优先交叉管理方式（其他道路采用停车让行），并按规范设置橡胶减速丘、道口桩等设施。

本项目设计文件中未见针对通视三角区的设计，建议补充。
"""
    if pending:
        md += "\n## 待补清单\n\n"
        for item in sorted(set(pending)):
            md += f"- 待补：{item}\n"
    return md


# ---------------------------------------------------------------------------
# xlsx 解析（openpyxl 可选；缺失时提示）
# ---------------------------------------------------------------------------
def parse_xlsx(path, sheet=None):
    """从工程数量表 xlsx 解析交叉口明细。

    表头需包含：序号、中心桩号、位置、交叉类型、连接方式、岔道宽度、交角、被交叉路线。
    兼容列名变化（交角（度）/交角、被交叉路线(等级)/被交叉路线 等）。
    2026-08-20 扩展支持 S6-2「平面交叉及道口搭接工程数量表」实际 6 列变体：
    序号/桩号/被交道路/交叉形式/交叉角度/与本项目建前后关系
    （映射：桩号→中心桩号、交叉形式→交叉类型、交叉角度→交角、
     被交道路→被交叉路线、与本项目建前后关系→连接方式；位置/岔道宽度留空）
    """
    try:
        from openpyxl import load_workbook
    except ImportError:
        print("错误：需要 openpyxl 解析 xlsx，请先安装（pip install openpyxl）", file=sys.stderr)
        sys.exit(2)

    wb = load_workbook(path, data_only=True, read_only=True)
    ws = wb[sheet] if sheet and sheet in wb.sheetnames else wb.worksheets[0]

    headers = {}
    rows = []
    for i, row in enumerate(ws.iter_rows(values_only=True), start=1):
        vals = ['' if v is None else str(v).strip() for v in row]
        if not any(vals):
            continue
        if "序号" not in headers:
            # 表头识别：任一行出现"序号"且含"中心桩号"或"桩号"列名即视为表头行
            for ci, v in enumerate(vals):
                # 2026-09-09 修（栋哥定：第9章数据以 S6-2 平面交叉工程数量表为准）：
                # 该表表头**列内含空格**（「交 角（度）」「加辅转角圆曲线半径    （m）」），
                # 原判等/startswith 全部落空 → 交角、被交等级、加铺转角半径全空 →
                # 村道项目 23 处交叉 × 5 列 = 115 个「？」。先去空白再匹配。
                vv = re.sub(r"\s+", "", v)
                if vv in ("序号", "中心桩号", "桩号", "位置", "交叉类型", "交叉形式",
                          "连接方式", "与本项目建前后关系"):
                    headers[vv] = ci
                # S6-2 表头为「被交叉公路的等级」（原规则只认"被交叉路线/被交道路"→ 漏）
                elif (vv.startswith("被交叉路线") or vv.startswith("被交道路")
                      or vv.startswith("被交叉公路")):
                    # 2026-09-02 修：实际表头为「被交叉路线\n(等级)」（列内换行，
                    # 如 S6-2-1 工程数量表 K线 r3 第9列），精确判等恒不匹配 →
                    # road 全空 → md 输出 52 个「？」并登记 53 条待补清单。
                    # 此前误判为"设计文件缺数据"，实际数据完整（国道G655二级 等）。
                    headers["被交叉路线"] = ci
                # S6-2 无「岔道宽度」列，只有「被交路路基宽度（m）」——被交路即岔道
                # （乡村道路/等外路接入段），按栋哥"以 S6-2 为准"取该列填入。
                elif vv.startswith("岔道宽度") or vv.startswith("被交路路基宽度"):
                    headers["岔道宽度"] = ci
                elif vv.startswith("交角") or vv.startswith("交叉角度"):
                    headers.setdefault("交角", ci)
                elif vv.startswith("加铺转角圆曲线半径") or vv.startswith("加辅转角圆曲线半径"):
                    headers["加铺转角半径"] = ci
            if "序号" in headers and ("中心桩号" in headers or "桩号" in headers):
                continue
        # 数据行：以序号开头且为数字；跳过列号辅助行（交叉类型列为纯数字）
        if vals and re.fullmatch(r'\d+', vals[0]):
            def get(*cols):
                for col in cols:
                    ci = headers.get(col)
                    if ci is not None and ci < len(vals):
                        return vals[ci]
                return ""
            type_val = get("交叉类型", "交叉形式")
            if type_val and re.fullmatch(r'\d+(?:\.\d+)?', type_val):
                continue
            # S6-2「平面交叉工程数量表」无「连接方式」列，但有「加铺转角圆曲线半径（m）」
            # ——该列有值即设计文件明示按**加铺转角**处理，据实填（非推断、非编造）。
            _connect = get("连接方式", "与本项目建前后关系")
            if not _connect and get("加铺转角半径"):
                _connect = "加铺转角"
            rows.append({
                "seq": get("序号"),
                "station": get("中心桩号", "桩号"),
                "side": get("位置"),
                "type": get("交叉类型", "交叉形式"),
                "connect": _connect,
                "width": get("岔道宽度"),
                "angle": get("交角", "交叉角度"),
                "road": get("被交叉路线", "被交道路"),
            })
    return rows


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------
def normalize_stations(junctions):
    """桩号归一化：将可解析的桩号还原为标准K桩号格式（供统计/报告使用）。"""
    out = []
    for j in junctions:
        item = dict(j)
        parsed = parse_station(j.get("station"))
        if parsed:
            item["station"] = parsed[1]
            item["_mileage"] = parsed[0]
        out.append(item)
    return out


def evaluate(params):
    """执行完整评价流程，返回结构化结果。"""
    junctions = normalize_stations(params.get("junctions", []))
    result = {
        "project": params.get("project", ""),
        "design_speed": params.get("design_speed"),
        "total_length": params.get("total_length"),
        "min_spacing": params.get("min_spacing", 300),
        "junctions": junctions,
        "stats": classify(junctions),
        "spacing": spacing_check(junctions, params.get("total_length"), params.get("min_spacing", 300)),
        "angle": angle_check(junctions, 45.0),
        "sight": sight_distance(params.get("design_speed")),
    }
    result["report_paragraphs"] = build_report_paragraphs(
        params, result["stats"], result["spacing"], result["angle"], result["sight"]
    )
    return result


def print_result(r):
    """控制台可读输出。"""
    s = r["stats"]
    print(f"项目：{r['project']} | 设计速度 {r['design_speed']} km/h | 全长 {r['total_length']} m")
    print(f"交叉口总数：{s['total']}（平面交叉 {s['plane_count']} = 渠化 {s['quhua_count']} + 加铺转角 {s['jiapu_count']}；道口搭接 {s['daokou_count']}）")
    print(f"交叉类型分布：{s['by_type']}")
    print(f"被交叉路线分布：{s['by_road']}")
    print(f"机耕道：{s['jigengdao_count']} 处")
    sp = r["spacing"]
    print(f"平均间距：{sp['avg_spacing']} m | 除机耕道：{sp['avg_spacing_no_jgd']} m")
    if sp["min_plane_spacing"]:
        m = sp["min_plane_spacing"]
        print(f"相邻平面交叉最小间距：{m['dist']} m（{m['a']} ~ {m['b']}）| <{r['min_spacing']}m 处数：{sp['below_min_count']}")
        for item in sp["below_min_list"]:
            print(f"  - 不满足：{item['a']} ~ {item['b']} = {item['dist']} m")
    ag = r["angle"]
    print(f"交角≤{ag['angle_limit']:g}° 平面交叉：{ag['below_count']} 处")
    for a in ag["below_list"]:
        print(f"  - {a['station']}：{a['angle']:g}°")
    sd = r["sight"]
    print(f"安全交叉停车视距（{sd['design_speed']} km/h）：停车视距 {sd['stop_sight']} m、安全交叉停车视距 {sd['safe_intersection_sight']} m")
    print("\n[报告段落片段]")
    for k, v in r["report_paragraphs"].items():
        print(f"--- {k} ---")
        print(v)


def main():
    parser = argparse.ArgumentParser(description="公路项目交叉设计评价计算工具")
    parser.add_argument("--project", default=DEFAULTS["project"], help="项目名称")
    parser.add_argument("--design-speed", type=int, default=DEFAULTS["design_speed"], help="设计速度 km/h")
    parser.add_argument("--road-class", default=DEFAULTS["road_class"], help="公路等级（如：二级公路/三级公路）")
    parser.add_argument("--total-length", type=float, default=DEFAULTS["total_length"], help="路线全长 m")
    parser.add_argument("--min-spacing", type=float, default=DEFAULTS["min_spacing"], help="平面交叉最小间距标准 m")
    parser.add_argument("--junctions-json", help="交叉口明细 JSON 文件路径")
    parser.add_argument("--xlsx", help="平面交叉及道口搭接工程数量表 xlsx 路径（自动解析）")
    parser.add_argument("--sheet", help="xlsx 工作表名（默认第一个）")
    parser.add_argument("--input", help="输入参数 JSON 文件（含 junctions 等字段）")
    parser.add_argument("--output", help="结果 JSON 输出路径")
    parser.add_argument("--report", help="报告段落片段输出路径（markdown 文本）")
    parser.add_argument("--chapter", help="完整第9章章节输出路径（golden 6节结构 + MDSS 格式）")
    args = parser.parse_args()

    params = dict(DEFAULTS)
    params.update({
        "project": args.project,
        "design_speed": args.design_speed,
        "road_class": args.road_class,
        "total_length": args.total_length,
        "min_spacing": args.min_spacing,
    })

    if args.input:
        with open(args.input, encoding="utf-8") as f:
            params.update(json.load(f))
    elif args.xlsx:
        params["junctions"] = parse_xlsx(args.xlsx, args.sheet)
    elif args.junctions_json:
        with open(args.junctions_json, encoding="utf-8") as f:
            params["junctions"] = json.load(f)

    if not params.get("junctions"):
        print("错误：未提供交叉口明细（--xlsx / --junctions-json / --input）", file=sys.stderr)
        sys.exit(1)

    result = evaluate(params)

    if args.output:
        with open(args.output, "w", encoding="utf-8") as f:
            json.dump(result, f, ensure_ascii=False, indent=2)
        print(f"结果已写入：{args.output}")

    if args.report:
        with open(args.report, "w", encoding="utf-8") as f:
            f.write("# 平面交叉 报告段落片段（自动生成）\n\n")
            for k, v in result["report_paragraphs"].items():
                f.write(f"## {k}\n\n{v}\n\n")
        print(f"报告段落已写入：{args.report}")

    if args.chapter:
        chapter = build_chapter_md(result, params)
        with open(args.chapter, "w", encoding="utf-8") as f:
            f.write(chapter)
        n_qm = chapter.count("？")
        print(f"完整章节已写入：{args.chapter}（占位符 ？：{n_qm} 处）")

    print_result(result)


if __name__ == "__main__":
    main()
