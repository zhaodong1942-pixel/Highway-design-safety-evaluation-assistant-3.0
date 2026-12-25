# -*- coding: utf-8 -*-
"""基础数据参数提取：文件名分类 + docx 全文正则提取 + xlsx 智能表头解析

输出统一 project_data 字典，缺失字段为 None，由章节生成器以 '？' 占位。
"""
import os
import re

from parser.docx_parser import extract_text
from parser.xlsx_parser import parse_workbook

# ---------------- 文件类别识别 ----------------
CATEGORY_KEYWORDS = [
    ("overview", ["总说明", "第一篇"]),
    ("alignment", ["路线", "第二篇"]),
    ("plan_table", ["直线、曲线及转角表"]),
    ("grade_table", ["纵坡、竖曲线表"]),
    ("roadbed", ["路基路面", "第三篇"]),
    ("superelevation", ["超高"]),
    ("clearance", ["横净距"]),
    ("bridge", ["桥梁", "第四篇"]),
    ("tunnel", ["隧道", "第五篇"]),
    ("junction", ["平交", "交叉", "第六篇"]),
    ("traffic", ["交通工程", "第七篇"]),
    ("environment", ["环保", "环境保护", "第八篇"]),
    ("retaining", ["挡墙", "第九篇"]),
    ("material", ["筑路材料", "第十篇"]),
    ("general11", ["第十一篇"]),
]


def infer_file_category(filename):
    base = os.path.basename(filename)
    for cat, kws in CATEGORY_KEYWORDS:
        if any(k in base for k in kws):
            return cat
    return "other"


def is_docx(fn):
    return fn.lower().endswith(".docx") or fn.lower().endswith(".doc")


def is_xlsx(fn):
    return fn.lower().endswith(".xlsx") or fn.lower().endswith(".xls")


# ---------------- 数值/桩号工具 ----------------
_NUM = r"(\d+(?:\.\d+)?)"


def rv(pattern, text, flags=re.S):
    m = re.search(pattern, text, flags)
    return m.group(1).strip() if m else None


def rv_num(pattern, text, flags=re.S):
    v = rv(pattern, text, flags)
    return float(v) if v else None


def fmt_num(v, nd=1):
    if v is None:
        return "？"
    return ("%." + str(nd) + "f") % v


# ---------------- docx 全文提取 ----------------
def _extract_from_docx(path):
    text, paras, tables = extract_text(path)
    return text, paras, tables


def _parse_tech_table(tables):
    """从 docx 表格中按指标名提取技术参数（主要技术指标表）"""
    out = {}
    index_map = {
        "设计速度": "design_speed",
        "路基宽度": "roadbed_width",
        "圆曲线最小半径": "min_curve_radius",
        "最大纵坡": "max_grade",
        "凸形一般最小竖曲线半径": "min_vc_convex",
        "凹形一般最小竖曲线半径": "min_vc_concave",
        "停车视距": "stopping_sight",
        "会车视距": "meeting_sight",
        "超车视距": "overtaking_sight",
        "路线全长": "route_length",
        "公路等级": "road_class",
    }
    for tbl in tables:
        for row in tbl:
            for i, cell in enumerate(row):
                for kw, key in index_map.items():
                    if kw in cell and i + 1 < len(row):
                        # 取值：同行下一格，或表格最后一行该列的数值
                        for cand in row[i + 1:]:
                            if re.match(r"^" + _NUM + r"$", cand):
                                out[key] = cand
                                break
                        if key not in out:
                            out[key] = cand
    return out


def _extract_overview(text, paras, tables, data):
    """第一篇总说明：项目概况与主要技术指标"""
    data["project_name"] = data.get("project_name") or rv(
        r"拟建(?:的)?([\u4e00-\u9fa5A-Z0-9]+?公路(?:改扩建|新建|提等改造)?工程)", text)
    data["road_class"] = data.get("road_class") or rv(
        r"(?:采用|按)([\u4e00-\u9fa5]{0,4}(?:高速|一级|二级|三级|四级)公路(?:标准)?)", text)
    if data["road_class"]:
        data["road_class"] = re.sub(r"(?:标准|，|。|$) *$", "", data["road_class"])
    data["design_speed"] = data.get("design_speed") or rv_num(
        r"设计速度(?:按|为|采用)?\s*" + _NUM + r"\s*km/?h", text)
    data["roadbed_width"] = data.get("roadbed_width") or rv_num(
        r"路基宽度(?:为|按)?\s*" + _NUM + r"\s*m", text)
    data["route_length"] = data.get("route_length") or rv_num(
        r"路线全长(?:约|为|长)?\s*" + _NUM + r"\s*公里", text)
    if data["route_length"] is None:
        data["route_length"] = rv_num(r"(?<!境)(?<!约)全长(?:约|为|长)?\s*" + _NUM + r"\s*公里", text)
    if data["route_length"] is None:
        data["route_length"] = rv_num(r"路线全长(?:约|为|长)?\s*" + _NUM + r"\s*km", text, flags=re.I | re.S)
    data["start_stake"] = data.get("start_stake") or rv(r"起点(?:桩号)?\s*(K?\d+\+\d+(?:\.\d+)?)", text)
    data["end_stake"] = data.get("end_stake") or rv(r"终点(?:桩号)?\s*(K?\d+\+\d+(?:\.\d+)?)", text)
    # 主要技术指标表
    tech = _parse_tech_table(tables)
    for k, v in tech.items():
        if data.get(k) is None and v is not None:
            try:
                data[k] = float(v) if k in ("design_speed", "roadbed_width", "min_curve_radius",
                                            "max_grade", "min_vc_convex", "min_vc_concave",
                                            "stopping_sight", "meeting_sight", "overtaking_sight",
                                            "route_length") else v
            except (TypeError, ValueError):
                data[k] = v
    # 断面组成
    m = re.search(r"路基横断面(?:组成为|由|为)?(.{0,60}?)行车道", text)
    if m:
        data["cross_section"] = m.group(1).strip()
    # 桥梁/隧道/交叉数量
    data["bridge_count"] = rv(r"([\u4e00-\u9fa5A-Z0-9]+?/[0-9]+座)", text) or rv(
        r"(?:桥梁|大桥|中桥|小桥)(?:共)?\s*" + _NUM + r"\s*座", text)
    data["tunnel_count"] = rv(r"隧道(?:共)?\s*" + _NUM + r"\s*座", text)
    data["junction_count"] = rv(r"平面交叉(?:共)?\s*" + _NUM + r"\s*处", text)


def _extract_alignment(text, data):
    """第二篇路线：平纵设计参数"""
    data["min_curve_radius"] = data.get("min_curve_radius") or rv_num(
        r"圆曲线(?:最小半径|最小半径采用|半径最小值)[^0-9]*" + _NUM, text)
    data["max_grade"] = data.get("max_grade") or rv_num(
        r"最大纵坡(?:为|采用|值)?\s*" + _NUM, text)
    data["min_vc_convex"] = data.get("min_vc_convex") or rv_num(
        r"凸形(?:竖曲线)?(?:一般)?最小(?:竖曲线)?半径(?:为|采用)?\s*" + _NUM, text)
    data["min_vc_concave"] = data.get("min_vc_concave") or rv_num(
        r"凹形(?:竖曲线)?(?:一般)?最小(?:竖曲线)?半径(?:为|采用)?\s*" + _NUM, text)
    m = re.search(r"同向曲线间最小直线长度(?:按|为)?\s*([\d.]+V)", text)
    if m:
        data["min_straight_same"] = m.group(1)
    m = re.search(r"反向曲线间直线最小长度(?:按|为)?\s*([\d.]+V)", text)
    if m:
        data["min_straight_rev"] = m.group(1)


def _extract_roadbed(text, data):
    """第三篇路基路面：横断面组成、边坡、边沟"""
    # 断面组成（要求以 数字m 开头，避免误匹配说明性段落）
    m = re.search(r"路基(?:标准)?横断面(?:形式|组成|布置)(?:为|由|是|如下)?[:：]?\s*([\d.]+m[^。\n]{0,40})", text)
    if m:
        data["cross_section"] = data.get("cross_section") or m.group(1).strip()
    m = re.search(r"填方边坡(?:坡率|为|采用)?\s*1[:：]\s*([\d.]+)", text)
    if m:
        data["fill_slope"] = m.group(1)
    m = re.search(r"挖方边坡(?:坡率|为|采用)?\s*1[:：]\s*([\d.]+)", text)
    if m:
        data["cut_slope"] = m.group(1)
    m = re.search(r"边沟(?:尺寸|为|采用)?\s*([\d.]+m×[\d.]+m[^，。]*(?:盖板|沟)?)", text)
    if m:
        data["ditch"] = m.group(1)
    m = re.search(r"土路肩(?:宽度)?(?:为)?\s*([\d.]+)m", text)
    if m:
        data["shoulder_width"] = m.group(1)
    # 从横断面组成提取土路肩（如 0.75m（土路肩））
    if not data.get("shoulder_width") and data.get("cross_section"):
        m = re.search(r"([\d.]+)m[（(]土路肩", data["cross_section"])
        if m:
            data["shoulder_width"] = m.group(1)


# ---------------- xlsx 智能表头解析 ----------------
_COL_RULES = {
    "桥名": "name", "桥梁名称": "name", "名称": "name",
    "桩号": "stake", "中心桩号": "stake", "起讫桩号": "stake",
    "跨径": "span", "孔数": "span", "桥长": "length", "桥梁全长": "length",
    "隧道全长": "length", "长度": "length",
    "结构形式": "structure", "结构类型": "structure", "结构": "structure",
    "上部结构": "structure", "设计荷载": "load", "桥宽": "width", "宽度": "width",
    "隧道名称": "name", "净宽": "width", "净高": "height",
    "限界": "bounded", "洞门": "portal", "洞 门": "portal",
    "交叉桩号": "stake", "被交叉路": "cross_road", "交叉类型": "form",
    "交叉形式": "form", "交角": "angle", "交叉角度": "angle",
    "半径": "radius", "交点桩号": "jd_stake", "交点号": "jd_no",
    "缓和曲线长": "ls", "切线长": "tangent", "曲线长": "curve_len",
    "纵坡": "grade", "变坡点桩号": "bpd_stake", "变坡点高程": "elevation",
    "竖曲线半径": "vc_radius", "凸": "vc_radius", "凹": "vc_radius",
    "设计高程": "elevation", "路面高程": "elevation", "填挖": "cut_fill",
    "路侧护栏": "guardrail", "防护等级": "guard_class",
}


def _find_header_row(rows):
    """找到表头行（含关键词的行），返回 (行索引, 列名→索引 映射)。
    表头单元格先去空白（含全角空格）再匹配关键词，兼容“起  讫  桩  号”等写法。
    """
    for i, row in enumerate(rows[:10]):
        mapping = {}
        for j, cell in enumerate(row):
            norm = re.sub(r"\s+", "", str(cell))
            for kw, key in _COL_RULES.items():
                if kw in norm:
                    mapping[key] = j
                    break
        if len(mapping) >= 2:
            return i, mapping
    return None, {}


def _looks_like_data(rec):
    """数据行特征：有名称；或桩号为数字/K桩号且另有其他字段（排除子表头/说明行）"""
    name = str(rec.get("name", "")).strip()
    stake = str(rec.get("stake", "")).strip()
    if name:
        return True
    if stake and re.match(r"^[\d.]+$|^K\d", stake):
        others = [v for k, v in rec.items() if k not in ("name", "stake") and v]
        return bool(others)
    return False


def parse_table_rows(rows, min_cols=1):
    """识别表头并将数据行转为 [ {字段:值}, ... ]，同时保留原始行"""
    hi, mapping = _find_header_row(rows)
    items = []
    if hi is None:
        return [], []
    for row in rows[hi + 1:]:
        if not any(str(c).strip() for c in row):
            continue
        rec = {}
        for key, idx in mapping.items():
            if idx < len(row):
                rec[key] = str(row[idx]).strip()
        if _looks_like_data(rec):
            items.append(rec)
    return items, mapping


def _extract_from_xlsx(path):
    """解析 xlsx：返回 {sheets: [...], tables: [ {sheet, items, mapping} ]}"""
    sheets = parse_workbook(path)
    tables = []
    for sh in sheets:
        items, mapping = parse_table_rows(sh["rows"])
        tables.append({"sheet": sh["sheet"], "items": items, "mapping": mapping,
                       "rows": sh["rows"]})
    return {"sheets": sheets, "tables": tables}


def _num(v):
    try:
        return float(str(v).replace(",", ""))
    except (TypeError, ValueError):
        return None


def _clean_items(items):
    """过滤表头残留行、合计行、纯数字列号行；清理 '-' 占位；拆分隧道限界"""
    out = []
    for it in items:
        name = it.get("name", "").strip()
        stake = it.get("stake", "").strip()
        if name and "合计" in name:
            continue
        if not name and not stake:
            continue  # 表头残留（无名称无桩号）
        vals = [v for v in it.values() if v]
        if vals and all(v.isdigit() and len(v) <= 3 for v in vals):
            continue  # 纯短数字列号行
        # '-' 占位清理
        for k, v in list(it.items()):
            if str(v).strip() in ("-", "—"):
                it[k] = ""
        # 隧道限界拆分宽×高
        bounded = it.get("bounded", "")
        if bounded and "×" in bounded and not it.get("width"):
            try:
                w, h = re.split(r"[×xX]", bounded)[:2]
                it["width"] = w.strip()
                it["height"] = h.strip()
            except (ValueError, IndexError):
                pass
        out.append(it)
    return out


# ---------------- 主入口 ----------------
def extract_project_data(uploaded_files):
    """uploaded_files: {文件名: 路径} → project_data 字典"""
    data = {}
    docx_texts = {}
    xlsx_tables = []
    for fn, path in uploaded_files.items():
        cat = infer_file_category(fn)
        if is_docx(fn):
            text, paras, tables = _extract_from_docx(path)
            docx_texts[cat] = {"text": text, "paras": paras, "tables": tables, "file": fn}
            if cat == "overview":
                _extract_overview(text, paras, tables, data)
            elif cat == "alignment":
                _extract_alignment(text, data)
            elif cat == "roadbed":
                _extract_roadbed(text, data)
        elif is_xlsx(fn):
            parsed = _extract_from_xlsx(path)
            for sheet in parsed["sheets"]:
                sheet["source_file"] = fn
            xlsx_tables.append({"file": fn, "cat": cat, **parsed})

    # 桥梁/隧道/交叉表
    for t in xlsx_tables:
        cat = t["cat"]
        if cat in ("plan_table", "grade_table"):
            key = "plan_sheets" if cat == "plan_table" else "grade_sheets"
            data.setdefault(key, []).extend(t["sheets"])
            continue
        for tbl in t["tables"]:
            items = _clean_items(tbl["items"])
            if cat == "bridge":
                data.setdefault("bridges", []).extend(items)
            elif cat == "tunnel":
                data.setdefault("tunnels", []).extend(items)
            elif cat == "junction":
                data.setdefault("junctions", []).extend(items)
            elif cat == "clearance":
                data["clearance_tables"] = t["tables"]
            elif cat == "superelevation":
                data["superelevation_tables"] = t["tables"]

    # 汇总统计
    if data.get("bridges"):
        data["bridge_total"] = "%d座" % len(data["bridges"])
    if data.get("tunnels"):
        data["tunnel_total"] = "%d座" % len(data["tunnels"])
    if data.get("junctions"):
        data["junction_total"] = "%d处" % len(data["junctions"])

    data["_docx_texts"] = docx_texts
    data["_xlsx"] = xlsx_tables
    return data
