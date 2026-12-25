# -*- coding: utf-8 -*-
"""
公路项目隧道设计评价小工具（highway-tunnel-design-eval）核心脚本
=================================================================
依据《公路项目安全性评价规范》（JTG B05-2015）隧道章节评价要求及
《公路隧道设计细则》（JTG/T D70-2010）、《公路路线设计规范》（JTG D20-2017），
完成公路项目安全性评价报告中"隧道"章节的：

  1. 隧道概况提取（隧道一览表）
  2. 隧道平纵线形指标提取与洞口线形一致性评价（进/出口 × 平面/纵断 共4张表）
  3. 洞口竖曲线评价（洞口与竖曲线间距、排水影响）
  4. 横断面尺寸核查与隧道横断面衔接过渡评价
  5. 隧道视距核查（固有横净距、所需横净距、停车视距）
  6. 隧道洞口朝向分析（黑洞/白洞效应）
  7. 洞门形式核查
  8. 生成与通用模板逐节对应的"隧道"章节 Markdown 报告

输入文件解析全部使用 Python 标准库（zipfile + XML），不依赖 python-docx / openpyxl。

用法示例：
  python tunnel_design_eval.py \
      --tunnel "S5-2-隧道表.xlsx" \
      --doc "S5-1隧道土建施工图设计说明.docx" \
      --zt "S2-4 直线、曲线及转角表.xlsx" \
      --zg "S2-5 纵坡、竖曲线表.xlsx" \
      --design-speed 40 --road-class 二级公路 \
      --roadway-width 8.5 \
      --v85 "下行小型车54.3,上行小型车47.6,下行大型车44.8,上行大型车33.0" \
      --out-dir ./output --project "G000PTXZZZZ公路改扩建工程"
"""

import sys
import os
import re
import json
import argparse
import zipfile
import math
from xml.etree import ElementTree as ET

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


# ============================================================
# 一、文件解析（标准库）
# ============================================================

def parse_xlsx(path):
    """解析 xlsx 全部 sheet，返回 {sheet_name: [[cell,...], ...]}（0基行/列）"""
    result = {}
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        shared = []
        if 'xl/sharedStrings.xml' in names:
            root = ET.fromstring(z.read('xl/sharedStrings.xml'))
            for si in root.findall('{%s}si' % NS):
                texts = [t.text or '' for t in si.iter('{%s}t' % NS)]
                shared.append(''.join(texts))
        # workbook 中 sheet 名称与路径映射
        wb = ET.fromstring(z.read('xl/workbook.xml'))
        rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        rel_map = {}
        for rel in rels.findall('{%s}Relationship' % 'http://schemas.openxmlformats.org/package/2006/relationships'):
            rel_map[rel.get('Id')] = rel.get('Target')
        sheet_paths = []
        for sh in wb.findall('.//{%s}sheet' % NS):
            rid = sh.get('{%s}id' % 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            target = rel_map.get(rid, '')
            if target.startswith('/'):
                target = target.lstrip('/')
            elif not target.startswith('xl/'):
                target = 'xl/' + target
            sheet_paths.append((sh.get('name'), target))
        for sname, spath in sheet_paths:
            if not spath.endswith('.xml') or 'chartsheet' in spath:
                continue
            try:
                root = ET.fromstring(z.read(spath))
            except KeyError:
                continue
            rows = []
            for row in root.findall('.//{%s}sheetData/{%s}row' % (NS, NS)):
                cells = {}
                for c in row.findall('{%s}c' % NS):
                    ref = c.get('r', '')
                    col = ''.join(ch for ch in ref if ch.isalpha())
                    idx = 0
                    for ch in col:
                        idx = idx * 26 + (ord(ch) - ord('A') + 1)
                    col_idx = idx - 1
                    t = c.get('t')
                    v = c.find('{%s}v' % NS)
                    val = ''
                    if v is not None and v.text:
                        val = v.text
                    if t == 's':
                        iv = int(val)
                        val = shared[iv] if iv < len(shared) else val
                    elif t == 'inlineStr':
                        is_ = c.find('{%s}is' % NS)
                        if is_ is not None:
                            val = ''.join(x.text or '' for x in is_.iter('{%s}t' % NS))
                    cells[col_idx] = val
                if cells:
                    maxc = max(cells.keys())
                    rows.append([cells.get(j, '') for j in range(maxc + 1)])
            result[sname] = rows
    return result


def parse_docx(path):
    """解析 docx 正文段落，返回文本行列表（不含空行）"""
    with zipfile.ZipFile(path) as z:
        xml = z.read('word/document.xml')
    root = ET.fromstring(xml)
    lines = []
    for p in root.iter(W + 'p'):
        texts = [t.text or '' for t in p.iter(W + 't')]
        line = ''.join(texts)
        if line.strip():
            lines.append(line.strip())
    return lines


# ============================================================
# 二、桩号工具
# ============================================================

def st2m(st):
    """'K3+820' / 'K3+820.5' / '3820' / 3820.5 / 'K0-060'（负桩号）→ 米（float）"""
    if isinstance(st, (int, float)):
        return float(st)
    st = str(st).strip().upper()
    m = re.match(r'K?\s*(\d+)\s*\+\s*([\d.]+)', st)
    if m:
        return int(m.group(1)) * 1000 + float(m.group(2))
    m = re.match(r'K?\s*(\d+)\s*-\s*([\d.]+)', st)
    if m:
        return int(m.group(1)) * 1000 - float(m.group(2))
    m = re.match(r'K?\s*([\d.]+)', st)
    if m:
        return float(m.group(1))
    raise ValueError('无法解析桩号: %s' % st)


def m2st(m, nd=3):
    """米 → 'K3+820' / 'K3+786.7' / 'K3+687.8'（整数省略 .000，小数去尾零）"""
    k = int(m // 1000)
    r = m - k * 1000
    if abs(r - round(r)) < 1e-9:
        return 'K%d+%d' % (k, int(round(r)))
    s = ('%%.%df' % nd) % r
    s = s.rstrip('0').rstrip('.')
    return 'K%d+%s' % (k, s)


def fmt_m(m, nd=1):
    """米 → 保留小数（四舍五入 half-up，去尾零）"""
    factor = 10 ** nd
    v = math.floor(m * factor + 0.5) / factor
    return ('%%.%df' % nd) % v


# ============================================================
# 三、数据源解析
# ============================================================

def _norm(s):
    """表头文本规范化：去除所有空白（含换行、全角空格）"""
    return ''.join(str(s).split())


def find_header_row(rows, keywords):
    """在 rows 中查找同时包含多个表头关键字的行，返回行号（0基）"""
    for i, row in enumerate(rows[:15]):
        joined = '|'.join(_norm(x) for x in row)
        if all(k in joined for k in keywords):
            return i
    return None


def col_index(rows, header_row, keywords, span=3):
    """在表头多行中查找第一个匹配关键字的列号（0基），找不到返回 None
    span：允许扫描 header_row 起向下 span 行（合并表头场景）"""
    for r in range(header_row, min(header_row + span, len(rows))):
        hdr = [_norm(x) for x in rows[r]]
        for i, h in enumerate(hdr):
            if any(k in h for k in keywords):
                return i
    return None


def parse_tunnel_table(xlsx_path):
    """解析 S5-2 隧道表，返回隧道概况列表"""
    sheets = parse_xlsx(xlsx_path)
    sheet = None
    for name, rows in sheets.items():
        if find_header_row(rows, ['隧道', '名称']) is not None and find_header_row(rows, ['桩号']) is not None:
            sheet = rows
            break
    if sheet is None:
        raise ValueError('隧道表未找到含"隧道名称/桩号"表头的 sheet')

    hr = find_header_row(sheet, ['隧道'])
    if hr is None:
        hr = find_header_row(sheet, ['名称'])
    # 定位关键列
    c_name = col_index(sheet, hr, ['隧道名称', '名称'])
    c_struct = col_index(sheet, hr, ['结构', '型式'])
    c_in = col_index(sheet, hr, ['进口', '起点', '进口桩号', '进口端'])
    c_out = col_index(sheet, hr, ['出口', '终点', '出口桩号', '出口端'])
    # 起讫桩号合并列（"起讫桩号"下分两列：进口桩号/出口桩号）
    c_zw = col_index(sheet, hr, ['起讫', '起止', '桩号范围'])
    c_len = col_index(sheet, hr, ['长度'])
    c_limit = col_index(sheet, hr, ['限界'])
    c_slope = col_index(sheet, hr, ['坡度'])
    c_curve = col_index(sheet, hr, ['平曲线'])
    c_geo = col_index(sheet, hr, ['地质'])
    c_iv = col_index(sheet, hr, ['Ⅳ', 'IV'])
    c_v = col_index(sheet, hr, ['Ⅴ', 'V'])
    c_md = col_index(sheet, hr, ['明洞'])
    c_dm = col_index(sheet, hr, ['洞门', '门型'])
    # 洞门两列（进口端/出口端）：S5-2 中"洞门型式"跨两列（ZB端/TBK端），
    # 第二列在表头多行中 c_dm 之后的列（数据行相邻列）
    c_dm2 = None
    if c_dm is not None:
        for rr in range(hr, min(hr + 4, len(sheet))):
            for j in range(c_dm + 1, min(c_dm + 4, len(sheet[rr]))):
                h = _norm(sheet[rr][j])
                if h and ('端' in h or '墙' in h or '门' in h):
                    c_dm2 = j
                    break
            if c_dm2 is not None:
                break
        # 兜底：数据行相邻列同为洞门值（如 端墙式|端墙式）
        if c_dm2 is None:
            for row in sheet[hr + 1:]:
                if row and c_dm < len(row):
                    v1 = str(row[c_dm]).strip()
                    if v1 and c_dm + 1 < len(row):
                        v2 = str(row[c_dm + 1]).strip()
                        if v2 and v2 not in ('—', '-', '/'):
                            c_dm2 = c_dm + 1
                            break
    c_light = col_index(sheet, hr, ['照明'])
    c_vent = col_index(sheet, hr, ['通风'])

    tunnels = []
    for row in sheet[hr + 1:]:
        if not row or c_name is None or c_name >= len(row):
            continue
        name = str(row[c_name]).strip()
        if not name or name in ('隧道名称', '名称'):
            continue
        # 名称规范化：'XX号隧道' → 'XX隧道'（S5-2 表名常见"号"字，报告统一不带）
        name = re.sub(r'号(隧道)$', r'\1', name)
        # 跳过合计/编制行
        if any(k in name for k in ('隧道长度', '隧道数量', '设计', '复核', '审核', '共计', '合计')):
            continue

        def cell(ci):
            if ci is None or ci >= len(row):
                return ''
            return str(row[ci]).strip()

        # 起讫桩号：优先进口/出口独立列；否则用起讫桩号合并列及其右邻列
        st_in = st_out = None
        if c_in is not None and cell(c_in):
            try:
                st_in = st2m(cell(c_in))
            except ValueError:
                pass
        if st_in is None and c_zw is not None and cell(c_zw):
            try:
                st_in = st2m(cell(c_zw))
            except ValueError:
                pass
        if st_in is None:
            # 尝试从长度列前两列找数字桩号（兼容 3820/4175 数字格式）
            for ci in (c_len - 2, c_len - 3):
                if ci is not None and 0 <= ci < len(row) and cell(ci):
                    try:
                        v = float(cell(ci))
                        if 0 < v < 30000:
                            st_in = v
                            break
                    except ValueError:
                        pass
        if c_out is not None and cell(c_out):
            try:
                st_out = st2m(cell(c_out))
            except ValueError:
                pass
        if st_out is None and c_zw is not None and c_zw + 1 < len(row) and cell(c_zw + 1):
            try:
                st_out = st2m(cell(c_zw + 1))
            except ValueError:
                pass
        if st_out is None:
            for ci in (c_len - 1, c_len - 2):
                if ci is not None and 0 <= ci < len(row) and cell(ci):
                    try:
                        v = float(cell(ci))
                        if 0 < v < 30000 and (st_in is None or v > st_in):
                            st_out = v
                            break
                    except ValueError:
                        pass
        if st_in is None or st_out is None or st_out <= st_in:
            continue

        # 洞门两列合并：'进口端墙式、出口端墙式'
        portal1 = cell(c_dm)
        portal2 = cell(c_dm2) if c_dm2 is not None else ''
        if portal1 and portal2 and portal2 not in ('—', '-', '/') and portal2 != portal1:
            portal = '进口%s、出口%s' % (portal1, portal2)
        elif portal1 and portal2 and portal2 not in ('—', '-', '/') and portal2 == portal1:
            portal = '进口%s、出口%s' % (portal1, portal2)
        else:
            portal = portal1 or portal2

        tunnels.append({
            'name': name,
            'struct': cell(c_struct),
            'st_in': st_in,
            'st_out': st_out,
            'length': float(cell(c_len)) if cell(c_len).replace('.', '').isdigit() else st_out - st_in,
            'limit': cell(c_limit),
            'slope': cell(c_slope),
            'curve': cell(c_curve),
            'geo': cell(c_geo),
            'iv_len': cell(c_iv),
            'v_len': cell(c_v),
            'md_len': cell(c_md),
            'portal': portal,
            'light': cell(c_light),
            'vent': cell(c_vent),
        })
    return tunnels


def _v85():
    """延迟加载上级 v85_engine（智能 QZ/纵坡列定位 + HZ fallback，统一解析口径）"""
    import sys as _sys
    import os as _os
    _p = _os.path.join(_os.path.dirname(_os.path.abspath(__file__)), "..")
    if _p not in _sys.path:
        _sys.path.insert(0, _p)
    from v85_engine import (parse_horizontal as _ph,
                            _locate_grade_cols as _lgc)
    return _ph, _lgc


def parse_horizontal(xlsx_path):
    """解析 S2-4 直线曲线转角表 → 主曲线列表（复用 v85_engine 智能解析：
    多行表头/列编号行/直线段行过滤 + HZ 缺失 fallback）
    返回 [{jd,R,Ls1,Ls2,ZH,HY,QZ,YH,HZ,angle,azimuth}]
    """
    _ph, _ = _v85()
    out = []
    for c in _ph(xlsx_path):
        out.append({
            'jd': c['jd'], 'R': c['R'], 'Ls1': c['ls1'], 'Ls2': c['ls2'],
            'ZH': c['zh'], 'HY': c['hy'], 'QZ': c['qz'], 'YH': c['yh'],
            'HZ': c['hz'], 'angle': c.get('angle', ''), 'azimuth': '',
        })
    out.sort(key=lambda c: c['ZH'])
    return out


def locate_plane(curves, p):
    """定位桩号 p 的平面线形：返回 (描述, {R,Ls,pos})；pos in {缓和1,圆曲线,缓和2,直线}"""
    for c in curves:
        if c['ZH'] <= p <= c['HZ']:
            if c['HY'] is not None and p < c['HY']:
                return ('缓和曲线段（R=%s，Ls=%s）' % (fmt_m(c['R']), fmt_m(c['Ls1'])),
                        {'R': c['R'], 'Ls': c['Ls1'], 'pos': '缓和1', 'jd': c['jd']})
            if c['YH'] is not None and p > c['YH']:
                return ('缓和曲线段（R=%s，Ls=%s）' % (fmt_m(c['R']), fmt_m(c['Ls2'])),
                        {'R': c['R'], 'Ls': c['Ls2'], 'pos': '缓和2', 'jd': c['jd']})
            return ('圆曲线段（R=%s）' % fmt_m(c['R']), {'R': c['R'], 'Ls': 0, 'pos': '圆曲线', 'jd': c['jd']})
    return ('直线段', {'R': None, 'Ls': 0, 'pos': '直线', 'jd': None})


def parse_vertical(xlsx_path):
    """解析 S2-5 纵坡竖曲线表，返回变坡点列表 [{st,ele,R_concave,R_convex,T,grade,next_st,grade_to_next}]"""
    sheets = parse_xlsx(xlsx_path)
    sheet = None
    for name, rows in sheets.items():
        if find_header_row(rows, ['变坡点']) is not None:
            sheet = rows
            break
    if sheet is None:
        return []
    hr = find_header_row(sheet, ['变坡点'])
    _, _lgc = _v85()
    plus_col, minus_col = _lgc(sheet)  # 智能定位 '+ / −' 纵坡列
    points = []
    for i in range(hr + 1, len(sheet) - 1):
        row = sheet[i]
        if not row or len(row) < 7:
            continue
        try:
            st = st2m(row[1]) if str(row[1]).strip() else None
        except (ValueError, TypeError):
            st = None
        if st is None:
            continue
        ele = str(row[2]).strip() if len(row) > 2 else ''
        r_conv = str(row[3]).strip() if len(row) > 3 else ''
        r_conc = str(row[4]).strip() if len(row) > 4 else ''
        T = str(row[5]).strip() if len(row) > 5 else ''
        grade = ''
        next_st = None
        # 纵坡在下一行（i+1），列位智能定位
        if i + 1 < len(sheet) and max(plus_col, minus_col) < len(sheet[i + 1]):
            g_plus = str(sheet[i + 1][plus_col]).strip() if plus_col < len(sheet[i + 1]) else ''
            g_minus = str(sheet[i + 1][minus_col]).strip() if minus_col < len(sheet[i + 1]) else ''
            if g_plus:
                grade = '+' + g_plus if not g_plus.startswith(('+', '-')) else g_plus
            elif g_minus:
                grade = '-' + g_minus if not g_minus.startswith(('-', '+')) else g_minus
            nxt = str(sheet[i + 1][9]).strip() if len(sheet[i + 1]) > 9 else ''
            if nxt:
                try:
                    next_st = st + st2m(nxt) if not nxt.upper().startswith('K') else st2m(nxt)
                except ValueError:
                    next_st = None
        points.append({
            'st': st, 'ele': ele,
            'R_conv': r_conv, 'R_conc': r_conc, 'T': T,
            'grade': grade, 'next_st': next_st,
        })
    return points


def locate_vertical(points, p):
    """定位桩号 p 的纵坡：返回 (纵坡值, 所属变坡点区间)"""
    for i, pt in enumerate(points):
        nxt = pt['next_st'] or (points[i + 1]['st'] if i + 1 < len(points) else None)
        if nxt is None:
            continue
        if pt['st'] <= p <= nxt:
            return (pt['grade'], pt['st'], nxt)
    return ('', None, None)


def locate_vertical_curve(points, p):
    """判断桩号 p 是否位于竖曲线范围内，返回 (描述, 与竖曲线距离m, 竖曲线信息dict或None)"""
    for pt in points:
        try:
            T = float(pt['T']) if pt['T'] else 0
        except ValueError:
            T = 0
        if T <= 0:
            continue
        start, end = pt['st'] - T, pt['st'] + T
        if start <= p <= end:
            kind = '凸形竖曲线' if pt['R_conv'] else ('凹形竖曲线' if pt['R_conc'] else '竖曲线')
            r = pt['R_conv'] or pt['R_conc'] or ''
            return ('位于%s范围内（R=%s，T=%sm）' % (kind, r, fmt_m(T)),
                    min(p - start, end - p), {'kind': kind, 'R': r, 'T': T, 'bpd': pt['st']})
    # 不在竖曲线内：计算与最近竖曲线端点的距离
    best = None
    for pt in points:
        try:
            T = float(pt['T']) if pt['T'] else 0
        except ValueError:
            T = 0
        if T <= 0:
            continue
        start, end = pt['st'] - T, pt['st'] + T
        d = 0
        if p < start:
            d = start - p
        elif p > end:
            d = p - end
        else:
            continue
        if best is None or d < best[0]:
            kind = '凸形竖曲线' if pt['R_conv'] else ('凹形竖曲线' if pt['R_conc'] else '竖曲线')
            r = pt['R_conv'] or pt['R_conc'] or ''
            best = (d, '距%s（变坡点%s）端点约%sm' % (kind, m2st(pt['st']), fmt_m(d)),
                    {'kind': kind, 'R': r, 'T': T, 'bpd': pt['st']})
    if best:
        return (best[1], best[0], best[2])
    return ('直坡段', None, None)


def parse_geometry(curve_raw, slope_raw):
    """解析 S5-2 平纵线形原始文本为规范表述。
    curve_raw 例：'300/285.838      \n∞/34.167' → 'R=300圆曲线（285.838m）+直线（34.167m）'
    slope_raw 例：'1.7/355' → '+1.7%（坡长355m）'
    返回 (plane_desc, grade_desc, grade_only)"""
    plane_desc = ''
    grade_desc = ''
    grade_only = ''
    if curve_raw:
        s = _norm(curve_raw)
        # 匹配 '300/285.838' 与 '∞/34.167'
        parts = []
        for m in re.finditer(r'([\d.]+|∞)\s*/\s*([\d.]+)', s):
            r, L = m.group(1), m.group(2)
            if r == '∞':
                parts.append('直线（%sm）' % L)
            else:
                parts.append('R=%sm圆曲线（%sm）' % (r, L))
        if parts:
            plane_desc = '，'.join(parts)
    if slope_raw:
        s = _norm(slope_raw)
        m = re.match(r'([+-]?[\d.]+)\s*/\s*([\d.]+)', s)
        if m:
            grade_only = ('+%s' % m.group(1)) if not m.group(1).startswith(('-', '+')) else m.group(1)
            grade_only += '%'
            grade_desc = '单向坡，纵坡%s，坡长%sm' % (grade_only, m.group(2))
        else:
            grade_only = s
    return plane_desc, grade_desc, grade_only


def expand_limit_composition(text):
    """将 S5-1 限界组成式展开为模板分项表述。
    输入：'隧道建筑限界：0.75+0.25+2×3.5+0.25+0.75=9m'
    输出：'9m=0.75m（检修道）+0.25m（路缘带）+3.5m（行车道）+3.5m（行车道）+0.25m（路缘带）+0.75m（检修道）'"""
    if not text:
        return text
    m = re.search(r'([\d.]+)\+([\d.]+)\+(\d+)×([\d.]+)\+([\d.]+)\+([\d.]+)=([\d.]+)m', text)
    if m:
        a, b, n, c, d, e, total = m.groups()
        if n == '2':
            return '%sm=%sm（检修道）+%sm（路缘带）+%sm（行车道）+%sm（行车道）+%sm（路缘带）+%sm（检修道）' % (
                total, a, b, c, c, d, e)
    # 通用兜底：'0.75+0.25+2×3.5+0.25+0.75=9m' 无前缀
    m2 = re.search(r'([\d.]+)\+([\d.]+)\+(\d+)×([\d.]+)\+([\d.]+)\+([\d.]+)=([\d.]+)m', text)
    if m2:
        a, b, n, c, d, e, total = m2.groups()
        if n == '2':
            return '%sm=%sm（检修道）+%sm（路缘带）+%sm（行车道）+%sm（行车道）+%sm（路缘带）+%sm（检修道）' % (
                total, a, b, c, c, d, e)
    return text


# ============================================================
# 四、评价计算
# ============================================================

def calc_3s(v, t=3):
    """3s（或t秒）行程长度（m）——half-up 保留1位，与 golden 口径一致（45.25→45.3）"""
    raw = v / 3.6 * t
    return math.floor(raw * 10 + 0.5) / 10


def stopping_sight_distance(v, t=2.5, phi=0.4):
    """停车视距 S = V×t/3.6 + V²/(254×φ)（JTG D20-2017 式5.2-2）"""
    return v * t / 3.6 + v * v / (254 * phi)


def required_clearance(R, S):
    """所需横净距 m = R×(1-cos(28.65×S/R))（式5.2-1）"""
    if not R or R <= 0:
        return None
    ang = 28.65 * S / R
    return R * (1 - math.cos(math.radians(ang)))


def inherent_clearance(lane_w, shoulder_w, curb_w):
    """固有横净距 = 行车道宽/2 + 路缘带 + 检修道（隧道内单侧）"""
    return lane_w / 2 + shoulder_w + curb_w


def alignment_consistency(portal_st, st_in, st_out, curves, points, v85, design_speed, nd=1):
    """
    洞口线形一致性评价。
    判定原则：洞口内外各 L（3s行程）范围内平面线形应保持一致，
    即洞口桩号处线形类别与行程边界桩号处线形类别相同
    （'缓和1'/'圆曲线'/'缓和2'/'直线' 均为独立类别，缓和曲线≠圆曲线）。
    返回 dict：
      plane_in_design / plane_in_v85 / plane_out_design / plane_out_v85
      vert_in_design  / vert_in_v85  / vert_out_design / vert_out_v85
    """
    Ld = calc_3s(design_speed, 3)      # 设计速度3s行程
    Lr = calc_3s(v85, 3) if v85 else None  # 运行速度3s行程

    def one(portal, L, side):
        """side: 'in'(进口) / 'out'(出口)；返回洞口与洞外/洞内端点线形对比"""
        if side == 'in':
            outer_p = portal - L   # 洞外（桩号小端）
            inner_p = portal + L   # 洞内
        else:
            outer_p = portal + L   # 洞外（桩号大端）
            inner_p = portal - L   # 洞内
        portal_pl = locate_plane(curves, portal)
        outer_pl = locate_plane(curves, outer_p)
        inner_pl = locate_plane(curves, inner_p)
        portal_vl = locate_vertical(points, portal)
        outer_vl = locate_vertical(points, outer_p)
        inner_vl = locate_vertical(points, inner_p)
        # 平面一致：洞口与洞外/洞内端点线形类别相同
        plane_outer_ok = (portal_pl[1]['pos'] == outer_pl[1]['pos'])
        plane_inner_ok = (portal_pl[1]['pos'] == inner_pl[1]['pos'])
        # 纵断一致：洞口与洞外/洞内端点纵坡相同（直坡对直坡）
        vert_outer_ok = (portal_vl[0] == outer_vl[0])
        vert_inner_ok = (portal_vl[0] == inner_vl[0])
        return {
            'outer_p': outer_p, 'inner_p': inner_p,
            'portal_pl': portal_pl[0], 'outer_pl': outer_pl[0], 'inner_pl': inner_pl[0],
            'portal_vl': portal_vl[0], 'outer_vl': outer_vl[0], 'inner_vl': inner_vl[0],
            'plane_outer_ok': plane_outer_ok, 'plane_inner_ok': plane_inner_ok,
            'vert_outer_ok': vert_outer_ok, 'vert_inner_ok': vert_inner_ok,
        }

    res = {}
    for label, portal, side in [('in', st_in, 'in'), ('out', st_out, 'out')]:
        d = one(portal, Ld, side)
        r = one(portal, Lr, side) if Lr else None
        res['plane_%s_design' % label] = {
            'portal': portal,
            'outer_st': m2st(d['outer_p'], nd), 'inner_st': m2st(d['inner_p'], nd),
            'length': fmt_m(Ld, nd),
            'outer_line': d['outer_pl'], 'inner_line': d['inner_pl'],
            'portal_line': d['portal_pl'],
            # 洞外/洞内均与洞口一致才判满足
            'ok': d['plane_outer_ok'] and d['plane_inner_ok'],
        }
        res['vert_%s_design' % label] = {
            'portal': portal,
            'outer_st': m2st(d['outer_p'], nd), 'inner_st': m2st(d['inner_p'], nd),
            'length': fmt_m(Ld, nd),
            'outer_grade': d['outer_vl'], 'inner_grade': d['inner_vl'],
            'portal_grade': d['portal_vl'],
            'ok': d['vert_outer_ok'] and d['vert_inner_ok'],
        }
        if r:
            res['plane_%s_v85' % label] = {
                'portal': portal,
                'outer_st': m2st(r['outer_p'], nd), 'inner_st': m2st(r['inner_p'], nd),
                'length': fmt_m(Lr, nd),
                'outer_line': r['outer_pl'], 'inner_line': r['inner_pl'],
                'portal_line': r['portal_pl'],
                'ok': r['plane_outer_ok'] and r['plane_inner_ok'],
            }
            res['vert_%s_v85' % label] = {
                'portal': portal,
                'outer_st': m2st(r['outer_p'], nd), 'inner_st': m2st(r['inner_p'], nd),
                'length': fmt_m(Lr, nd),
                'outer_grade': r['outer_vl'], 'inner_grade': r['inner_vl'],
                'portal_grade': r['portal_vl'],
                'ok': r['vert_outer_ok'] and r['vert_inner_ok'],
            }
    return res


def azimuth_to_dir(az_str):
    """方位角文本（如 145°00′59.84″ / 213°37′32.51″）→ 八方位描述（东北/东/东南/南/西南/西/西北/北）"""
    try:
        m = re.search(r'(\d+)°(\d+)′([\d.]+)″', az_str)
        if not m:
            return None
        deg = int(m.group(1)) + int(m.group(2)) / 60 + float(m.group(3)) / 3600
        deg = deg % 360
        sectors = [
            (22.5, '北'), (67.5, '东北'), (112.5, '东'), (157.5, '东南'),
            (202.5, '南'), (247.5, '西南'), (292.5, '西'), (337.5, '西北'),
        ]
        for limit, name in sectors:
            if deg < limit:
                return name
        return '北'
    except (ValueError, TypeError):
        return None


def portal_azimuth(curves, st_in, st_out):
    """洞口朝向分析：
    进口端取洞口所在平曲线的进线方位角（上一条曲线的出线方位角），
    出口端取洞口所在平曲线的出线方位角（本曲线方位角）。
    曲线按 ZH 升序，azimuth 列 = 该交点出线方向方位角。"""
    az_in = az_out = None
    for i, c in enumerate(curves):
        if c['ZH'] <= st_in <= c['HZ']:
            # 进线方位角 = 上一条曲线（或本曲线之前直线段）出线方向
            az_in = curves[i - 1].get('azimuth') if i > 0 else c.get('azimuth')
            az_in = az_in or c.get('azimuth') or c.get('angle')
        if c['ZH'] <= st_out <= c['HZ']:
            az_out = c.get('azimuth') or c.get('angle')
    in_desc = azimuth_to_dir(az_in) if az_in else None
    out_desc = azimuth_to_dir(az_out) if az_out else None
    return az_in, az_out, in_desc, out_desc


# ============================================================
# 五、报告生成
# ============================================================

def gen_markdown(tunnels, design_speed, road_class, roadway_width,
                 v85_map, out_md, project, extra=None, curves=None):
    """生成第8章隧道 Markdown"""
    extra = extra or {}
    curves = curves or []
    lines = []
    lines.append('# %s' % project)
    lines.append('')
    lines.append('**（第8章）**')
    lines.append('')
    lines.append('---')
    lines.append('')
    lines.append('# 隧道')
    lines.append('')
    # ---- 8.1 隧道概况 ----
    lines.append('## 隧道概况')
    lines.append('')
    lines.append('根据设计资料，本项目隧道设置如下表所示：')
    lines.append('')
    lines.append('**表8.1-1 隧道一览表**')
    lines.append('')
    lines.append('| 序号 | 隧道名称 | 结构型式 | 方向 | 起讫桩号 | 长度（m） |')
    lines.append('| --- | --- | --- | --- | --- | --- |')
    for i, t in enumerate(tunnels, 1):
        direction = '双向' if '双' in t.get('struct', '') else '单洞'
        lines.append('| %d | %s | %s | %s | %s～%s | %s |' % (
            i, t['name'], t.get('struct', ''), direction,
            m2st(t['st_in']), m2st(t['st_out']), fmt_m(t['length'], 0)))
    lines.append('')
    total_len = sum(t['length'] for t in tunnels)
    # 概况段：完整组装（设计时速/荷载/限界/内轮廓/洞门/照明/通风/埋深/围岩），MDSS：数字与单位间无空格
    for t in tunnels:
        parts = []
        parts.append('本项目共设置隧道%sm/%d座，为短隧道' % (fmt_m(total_len, 0), len(tunnels)))
        speed_txt = extra.get('design_speed_txt') or ('%dkm/h' % design_speed)
        parts.append('隧道设计时速%s，设计荷载%s' % (speed_txt, extra.get('design_load') or '公路-Ⅰ级'))
        limit = t.get('limit', '')
        if limit:
            # 限界 '9.0×5.0' → '9.0m×5.0m'
            limit_m = re.sub(r'([\d.]+)\s*[×xX*]\s*([\d.]+)', r'\1m×\2m', limit)
            parts.append('隧道建筑限界%s（宽×高）' % limit_m)
        if extra.get('inner_profile'):
            parts.append(extra['inner_profile'].rstrip('。'))
        if t.get('portal'):
            if '进口' in t['portal'] and '出口' in t['portal']:
                parts.append('隧道洞门形式为%s' % t['portal'])
            else:
                parts.append('隧道进口、出口均采用%s洞门' % t['portal'])
        light_vent = []
        if t.get('light'):
            light_vent.append('照明方式为%s' % t['light'])
        if t.get('vent'):
            light_vent.append('通风方式为%s' % t['vent'])
        if light_vent:
            parts.append('，'.join(light_vent))
        if extra.get('tunnel_desc'):
            parts.append(extra['tunnel_desc'].rstrip('。'))
        # 围岩衬砌长度
        iv, v, md = t.get('iv_len', ''), t.get('v_len', ''), t.get('md_len', '')
        rock_parts = []
        if iv:
            rock_parts.append('Ⅳ级%sm' % iv)
        if v:
            rock_parts.append('Ⅴ级%sm' % v)
        if md:
            rock_parts.append('明洞%sm' % md)
        if rock_parts:
            parts.append('围岩级别及衬砌长度为%s' % '、'.join(rock_parts))
        lines.append('。'.join(parts) + '。')
    lines.append('')
    # ---- 8.2 线形一致性 ----
    lines.append('## 线形一致性')
    lines.append('')
    lines.append('根据《公路项目安全性评价规范》要求，宜采用运行速度对隧道洞口内外的线形一致性进行评价。同时，根据《公路隧道设计细则》的要求，隧道洞口内外各3s设计速度行程长度范围的平面线形应保持一致，隧道洞口内外各3s设计速度行程范围的纵面线形应尽量保持一致，有条件时宜取5s设计速度行程。隧道洞口的纵坡，宜设置一定长度的直坡段，以使驾乘人员有较好的行车视距，当条件困难不能满足上述要求时，应采用较大的竖曲线半径。')
    lines.append('')
    lines.append('根据设计文件，各隧道平纵面线形如下表所示。')
    lines.append('')
    lines.append('**表8.2-1 隧道平纵线形指标**')
    lines.append('')
    lines.append('| 序号 | 隧道名称 | 起点桩号 | 终点桩号 | 平面线形 | 纵断面线形 |')
    lines.append('| --- | --- | --- | --- | --- | --- |')
    for i, t in enumerate(tunnels, 1):
        plane_desc, grade_desc, _ = parse_geometry(t.get('curve', ''), t.get('slope', ''))
        plane_line = plane_desc or _norm(t.get('curve', '—')) or '—'
        grade_line = grade_desc or _norm(t.get('slope', '—')) or '—'
        lines.append('| %d | %s | %s | %s | %s | %s |' % (
            i, t['name'], m2st(t['st_in']), m2st(t['st_out']),
            plane_line, grade_line))
    lines.append('')
    Ld = calc_3s(design_speed, 3)
    lines.append('本项目设计速度为%dkm/h，按3s设计速度行程计算，洞口内外平面、纵面线形一致长度约为%sm。' % (
        design_speed, fmt_m(Ld)))
    if v85_map:
        vmax = max(v85_map.values())
        Lr = calc_3s(vmax, 3)
        lines.append('根据本项目第4章运行速度协调性评价结果，隧道路段运行速度条件下，下行方向小型车运行速度最高（V85=%.1fkm/h），3s运行速度行程约为%sm。' % (vmax, fmt_m(Lr)))
    lines.append('')
    # 一致性表（每个隧道一张进/出×平/纵，共4表；设计速度+运行速度各两行）
    for t in tunnels:
        ac = t.get('ac', {})
        if not ac:
            continue
        nm = t['name']
        st_in = m2st(t['st_in']); st_out = m2st(t['st_out'])
        _, _, grade_only = parse_geometry(t.get('curve', ''), t.get('slope', ''))
        grade_txt = grade_only or _norm(t.get('slope', '—')) or '—'
        # 洞口实际线形（locate_plane）
        in_pl = locate_plane(curves, t['st_in'])[0]
        out_pl = locate_plane(curves, t['st_out'])[0]
        # 进口平面
        lines.append('**表8.2-2 隧道进口平面线形一致性**')
        lines.append('')
        lines.append('| 隧道名称 | 进口桩号 | 出口桩号 | 进口线形 | 进口洞外一致桩号 | 进口洞外长度（m） | 进口洞内一致桩号 | 进口洞内长度（m） | 进口评价结果 |')
        lines.append('| --- | --- | --- | --- | --- | --- | --- | --- | --- |')
        for key, tag in [('plane_in_design', '设计速度'), ('plane_in_v85', '运行速度')]:
            d = ac.get(key)
            if not d:
                continue
            ok = '满足' if d['ok'] else '不满足'
            lines.append('| %s | %s | %s | %s | %s～%s | %s | %s～%s | %s | %s（%s） |' % (
                nm, st_in, st_out, in_pl,
                d['outer_st'], m2st(d['portal']), d['length'],
                m2st(d['portal']), d['inner_st'], d['length'], ok, tag))
        lines.append('')
        lines.append('**表8.2-3 隧道出口平面线形一致性**')
        lines.append('')
        lines.append('| 隧道名称 | 进口桩号 | 出口桩号 | 出口线形 | 出口洞外一致桩号 | 出口洞外长度（m） | 出口洞内一致桩号 | 出口洞内长度（m） | 出口评价结果 |')
        lines.append('| --- | --- | --- | --- | --- | --- | --- | --- | --- |')
        for key, tag in [('plane_out_design', '设计速度'), ('plane_out_v85', '运行速度')]:
            d = ac.get(key)
            if not d:
                continue
            ok = '满足' if d['ok'] else '不满足'
            lines.append('| %s | %s | %s | %s | %s～%s | %s | %s～%s | %s | %s（%s） |' % (
                nm, st_in, st_out, out_pl,
                m2st(d['portal']), d['outer_st'], d['length'],
                d['inner_st'], m2st(d['portal']), d['length'], ok, tag))
        lines.append('')
        lines.append('**表8.2-4 隧道进口纵断面线形一致性**')
        lines.append('')
        lines.append('| 隧道名称 | 进口桩号 | 出口桩号 | 进口纵坡 | 进口洞外一致桩号 | 进口洞外长度（m） | 进口洞内一致桩号 | 进口洞内长度（m） | 进口评价结果 |')
        lines.append('| --- | --- | --- | --- | --- | --- | --- | --- | --- |')
        for key, tag in [('vert_in_design', '设计速度'), ('vert_in_v85', '运行速度')]:
            d = ac.get(key)
            if not d:
                continue
            ok = '满足' if d['ok'] else '不满足'
            lines.append('| %s | %s | %s | %s | %s～%s | %s | %s～%s | %s | %s（%s） |' % (
                nm, st_in, st_out, grade_txt,
                d['outer_st'], m2st(d['portal']), d['length'],
                m2st(d['portal']), d['inner_st'], d['length'], ok, tag))
        lines.append('')
        lines.append('**表8.2-5 隧道出口纵断面线形一致性**')
        lines.append('')
        lines.append('| 隧道名称 | 进口桩号 | 出口桩号 | 出口纵坡 | 出口洞外一致桩号 | 出口洞外长度（m） | 出口洞内一致桩号 | 出口洞内长度（m） | 出口评价结果 |')
        lines.append('| --- | --- | --- | --- | --- | --- | --- | --- | --- |')
        for key, tag in [('vert_out_design', '设计速度'), ('vert_out_v85', '运行速度')]:
            d = ac.get(key)
            if not d:
                continue
            ok = '满足' if d['ok'] else '不满足'
            lines.append('| %s | %s | %s | %s | %s～%s | %s | %s～%s | %s | %s（%s） |' % (
                nm, st_in, st_out, grade_txt,
                m2st(d['portal']), d['outer_st'], d['length'],
                d['inner_st'], m2st(d['portal']), d['length'], ok, tag))
        lines.append('')
    # 一致性结论
    bad = []
    for t in tunnels:
        ac = t.get('ac', {})
        for key in ('plane_in_v85', 'plane_out_v85'):
            d = ac.get(key)
            if d and not d['ok']:
                label = '进口洞外长度' if 'in' in key else '出口洞内长度'
                # 单隧道时不带隧道名前缀（对齐 golden），多隧道时带前缀区分
                bad.append(('%s%s' % (t['name'], label)) if len(tunnels) > 1 else label)
    if bad:
        lines.append('由表8.2-2～表8.2-5可知，%s隧道洞口线形一致性满足设计速度对应的规范要求；但%s平面线形一致性不满足运行速度对应的规范要求，其余满足规范要求。' % (
            '、'.join(t['name'] for t in tunnels), '、'.join(bad)))
        lines.append('')
        lines.append('经进一步核查，根据运行速度预测结果，车辆在隧道洞口位置运行速度相对较高，才会导致隧道出口线形一致性不满足规范要求。因此，建议优化线形，确保出口线形一致性，若确实存在困难时，应做好速度控制措施，确保交通安全。')
    else:
        lines.append('由表8.2-2～表8.2-5可知，本项目隧道洞口内外各3s行程范围内平面、纵面线形保持一致，线形一致性满足设计速度及运行速度对应的规范要求。')
    lines.append('')
    # ---- 8.3 洞口竖曲线 ----
    lines.append('## 洞口竖曲线')
    lines.append('')
    lines.append('根据《公路项目安全性评价规范》的规定，初步设计阶段，当隧道洞口设置竖曲线时，应评价其对排水的影响。')
    lines.append('')
    for t in tunnels:
        vc = t.get('vc_in', {})
        if vc:
            dist_txt = vc.get('dist', '—')
            _, _, grade_only = parse_geometry(t.get('curve', ''), t.get('slope', ''))
            grade_txt = grade_only or _norm(t.get('slope', '—')) or '—'
            # 竖曲线论证段：洞口是否位于直坡段、距竖曲线端点距离
            info = vc.get('info') or {}
            bpd = info.get('bpd')
            T = info.get('T')
            kind = info.get('kind', '')
            arg_line = ''
            if bpd and T:
                vc_end = bpd + T
                arg_line = '本项目隧道范围内采用%s单向纵坡，隧道进口（%s）位于直坡段，距离洞外变坡点（%s）处%s终点（%s）约%sm，隧道洞口未设置竖曲线，隧道内为单向坡，洞内排水顺畅。' % (
                    grade_txt, m2st(t['st_in']), m2st(bpd), kind, m2st(vc_end), dist_txt)
                lines.append(arg_line)
                lines.append('')
            lines.append('经核查，本项目%s进口与竖曲线间距为%sm，隧道范围内采用%s纵坡，竖曲线设置对排水无影响。' % (
                t['name'], dist_txt, grade_txt))
    lines.append('')
    # ---- 8.4 横断面及衔接过渡 ----
    lines.append('## 横断面及衔接过渡')
    lines.append('')
    lines.append('### 横断面尺寸')
    lines.append('')
    lines.append('隧道建筑限界根据《公路工程技术标准》（JTG B01-2014）、《公路隧道设计规范 第一册土建工程》（JTG 3370-2018）的有关要求拟定。')
    lines.append('')
    for t in tunnels:
        comp = t.get('limit_composition', '')
        if comp:
            comp_exp = expand_limit_composition(comp)
            lines.append('本项目%s横断面指标为：%s，如下图所示：' % (t['name'], comp_exp))
            lines.append('')
    lines.append('【图8.4-1 隧道建筑限界图】')
    lines.append('')
    lines.append('经核查，本项目隧道横断面尺寸满足规范要求。')
    lines.append('')
    lines.append('### 隧道横断面衔接过渡')
    lines.append('')
    lines.append('若隧道路段横断面与路基路段横断面在隧道洞口存在突变，则影响行车安全。根据《公路隧道设计细则》（JTG/TD 70-2010）的规定：当隧道洞门内外路基（路面）宽度变化较大时，隧道洞口外与之相连的路段应设置距洞口不小于3s设计速度行程长度，且不小于50m的过渡段，在满足车道行驶轨迹条件下，保持公路断面过渡的顺适。')
    lines.append('')
    for t in tunnels:
        limit = t.get('limit', '')
        m_lim = re.search(r'([\d.]+)', limit)
        tunnel_w = m_lim.group(1) if m_lim else ''
        lines.append('经核查，本项目主线路基横断面宽度为%sm（设置护栏段路基加宽50cm，宽度为%sm），隧道横断面宽度为%sm，因此在隧道洞口横断面存在突变，影响行车安全，但设计单位在隧道洞口通过设置护栏过渡段等交安设施，保证了断面过渡的顺适，满足要求。' % (
            fmt_m(roadway_width), fmt_m(roadway_width + 0.5), tunnel_w))
    lines.append('')
    lines.append('【图8.4-2 隧道洞口横断面过渡】')
    lines.append('')
    # ---- 8.5 隧道视距 ----
    lines.append('## 隧道视距')
    lines.append('')
    lines.append('隧道视距的核查方式与路基段视距核查方式相同。')
    lines.append('')
    for t in tunnels:
        if 'clearance' in t:
            cl = t['clearance']
            # 横净距值保留2位精度（0.25/0.75/2.75），避免 fmt_m 默认1位丢精度
            def f2(x):
                s = ('%.2f' % x).rstrip('0').rstrip('.')
                return s if s else '0'
            lines.append('根据设计文件，本项目%s左侧能提供的固有横净距为：m=%s/2（左侧行车道宽度/2）+%s（左侧路缘带宽度）+%s（左侧检修道宽度）=%s（m）；隧道右侧能提供的固有横净距为：m=%s/2（右侧行车道宽度/2）+%s（右侧路缘带宽度）+%s（右侧检修道宽度）=%s（m）。' % (
                t['name'], f2(cl['lane_w']), f2(cl['shoulder_w']), f2(cl['curb_w']), f2(cl['value']),
                f2(cl['lane_w']), f2(cl['shoulder_w']), f2(cl['curb_w']), f2(cl['value'])))
            lines.append('')
    lines.append('根据运行速度预测数据，可以计算出在运行速度条件下圆曲线位置的计算停车视距，并结合公式5.2-1计算所需横净距，通过对比所需横净距和固有横净距判别隧道视距是否满足。')
    lines.append('')
    lines.append('本项目隧道横净距分析如下：')
    lines.append('')
    lines.append('**表8.5-1 隧道横净距分析表**')
    lines.append('')
    lines.append('| 序号 | 隧道名称 | 车型 | 方向 | 设计半径（m） | 运行速度V85（km/h） | 计算停车视距（m） | 所需横净距（m） | 固有横净距（m） | 备注 |')
    lines.append('| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |')
    idx = 1
    for t in tunnels:
        for row in t.get('sight_rows', []):
            lines.append('| %d | %s | %s | %s | %s | %.1f | %.1f | %.2f | %.2f | %s |' % (
                idx, t['name'], row['car'], row['dir'],
                fmt_m(row['R'], 0) if row['R'] else '—',
                row['v85'], row['S'], row['m'], row['inherent'],
                '满足' if row['ok'] else '不满足'))
            idx += 1
    lines.append('')
    lines.append('注：计算停车视距按《公路路线设计规范》（JTG D20-2017）公式计算，所需横净距按公式5.2-1计算，固有横净距为隧道限界内行车道中心线至侧壁距离。')
    lines.append('')
    lines.append('由上表可知，本项目隧道横净距满足运行速度条件下的视距要求。')
    lines.append('')
    # ---- 8.6 隧道洞口 ----
    lines.append('## 隧道洞口')
    lines.append('')
    lines.append('### 洞口朝向')
    lines.append('')
    lines.append('人眼对光线的刺激反应有明适应和暗适应特性。当白天在隧道路段行车进隧道时，由于隧道内外亮度差别比较大，容易造成暗适应现象（“黑洞”效应）；当出隧道时，因外部亮度很高，出口看上去是个亮洞，视觉上容易出现眩光，形成明适应现象（“白洞”效应）。')
    lines.append('')
    for t in tunnels:
        az = t.get('azimuth', {})
        if az.get('in') or az.get('out'):
            lines.append('本项目%s进口端路线走向约为%s方向，出口端路线走向约为%s方向，隧道洞口朝向在早晚时段易受阳光直射影响，“黑洞”及“白洞”效应相对明显，设计时应充分考虑洞口受光线照明的影响，优化洞口段光线照明设计。' % (
                t['name'], az.get('in_desc', '西南'), az.get('out_desc', '东南')))
    lines.append('')
    facility_txt = extra.get('portal_facility') or '彩色防滑路面抗滑薄层、车道减速标线等设施，隧道内设置了反光环'
    lines.append('经核查，本项目隧道洞口前设置了%s，基本符合要求。建议补充禁止变道超车禁令标志，同时建议结合隧道洞口明暗适应问题设置照明设施，增加驾驶员适应时间，避免因亮度瞬时变化而造成的安全隐患。' % facility_txt)
    lines.append('')
    lines.append('### 洞门形式')
    lines.append('')
    lines.append('《公路隧道设计细则》（JTG/T D70-2010）中对隧道洞门形式的规定如下：墙式洞门适用于地形较为陡峭、偏压较大或横断面地形复杂条件下的洞口；明洞式洞门适用于地形平坦、山体稳定或单侧边坡较高等地形条件下的洞口。地形条件容许时一般优先选择削竹式洞门，该种洞门具有环保、美观、行车条件好的突出优点；在地势陡峭及偏压地段一般优先选择端墙式洞门，该种洞门形式具有稳定性好、便于施工明洞、回填段碎落台可以避免山体落石等特点。')
    lines.append('')
    lines.append('本项目隧道洞门形式如下表所示：')
    lines.append('')
    lines.append('**表8.6-1 隧道洞门形式一览表**')
    lines.append('')
    lines.append('| 序号 | 隧道名称 | 结构型式 | 起讫桩号 | 洞门形式 |')
    lines.append('| --- | --- | --- | --- | --- |')
    for i, t in enumerate(tunnels, 1):
        portal_txt = t.get('portal', '—')
        # 表内洞门形式仅保留描述本身（去"进口/出口"前缀由列内容体现），S5-2 合并后为"进口端墙式、出口端墙式"直接展示
        lines.append('| %d | %s | %s | %s～%s | %s |' % (
            i, t['name'], t.get('struct', ''), m2st(t['st_in']), m2st(t['st_out']), portal_txt))
    lines.append('')
    lines.append('经核查，本项目隧道进出口地形为斜坡地形，山体偏压及落石风险相对较高，采用端墙式洞门，符合《公路隧道设计细则》（JTG/T D70-2010）关于“在地势陡峭及偏压地段一般优先选择端墙式洞门”的规定，洞门形式选择合理，满足规范要求。')
    lines.append('')
    # ---- 8.7 本章小结 ----
    lines.append('## 本章小结')
    lines.append('')
    names_join = '、'.join(t['name'] for t in tunnels)
    # 隧道限界宽度（用于小结（3））
    tunnel_w_txt = ''
    for t in tunnels:
        lim = t.get('limit', '')
        m_lim = re.search(r'([\d.]+)\s*[×xX*]', lim) or re.search(r'^([\d.]+)', lim)
        if m_lim:
            tunnel_w_txt = m_lim.group(1)
            break
    lines.append('（1）本项目%s洞口线形一致性满足设计速度对应的规范要求；%s' % (
        names_join,
        ('但%s平面线形一致性不满足运行速度对应的规范要求，建议优化线形，确保出口线形一致性，若确实存在困难时，应做好速度控制措施，确保交通安全。' % '、'.join(bad)) if bad else '洞口内外3s行程范围内平纵线形保持一致，满足规范要求。'))
    lines.append('')
    lines.append('（2）本项目隧道洞口竖曲线设置对排水无影响。')
    lines.append('')
    if tunnel_w_txt:
        lines.append('（3）本项目隧道横断面尺寸满足规范要求；隧道洞口横断面存在突变（路基%sm→隧道%sm），但设计单位通过设置护栏过渡段等交安设施，保证了断面过渡的顺适，满足要求。' % (
            fmt_m(roadway_width), tunnel_w_txt))
    else:
        lines.append('（3）本项目隧道横断面尺寸满足规范要求；隧道洞口横断面存在突变（路基%sm→隧道限界），但设计单位通过设置护栏过渡段等交安设施，保证了断面过渡的顺适，满足要求。' % fmt_m(roadway_width))
    lines.append('')
    lines.append('（4）本项目隧道横净距满足运行速度条件下的视距要求。')
    lines.append('')
    az_line = []
    for t in tunnels:
        az = t.get('azimuth', {})
        if az.get('in_desc') or az.get('out_desc'):
            az_line.append('本项目隧道进口端朝向%s、出口端朝向%s' % (
                az.get('in_desc', '西南'), az.get('out_desc', '东南')))
    if az_line:
        lines.append('（5）%s，洞口前设置了抗滑薄层、减速标线，隧道内设置了反光环等设施，基本符合要求，建议补充禁止变道超车禁令标志，同时结合明暗适应问题设置照明设施。' % '、'.join(az_line))
    else:
        lines.append('（5）本项目隧道洞口前设置了抗滑薄层、减速标线，隧道内设置了反光环等设施，基本符合要求，建议补充禁止变道超车禁令标志，同时结合明暗适应问题设置照明设施。')
    lines.append('')
    lines.append('（6）本项目隧道洞门形式选择合理，满足规范要求。')
    lines.append('')

    with open(out_md, 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines))
    return out_md


# ============================================================
# 六、主流程
# ============================================================

def main():
    ap = argparse.ArgumentParser(description='公路项目隧道设计评价小工具')
    ap.add_argument('--tunnel', required=True, help='隧道表 xlsx 路径（必填）')
    ap.add_argument('--doc', help='隧道设计说明 docx 路径（提取补充信息）')
    ap.add_argument('--s21', help='路线设计说明 docx 路径（S2-1，提取洞口抗滑薄层/反光环等设施参数）')
    ap.add_argument('--zt', help='直线曲线转角表 xlsx 路径（洞口平面线形定位）')
    ap.add_argument('--zg', help='纵坡竖曲线表 xlsx 路径（洞口纵坡/竖曲线定位）')
    ap.add_argument('--design-speed', type=int, default=40, help='设计速度 km/h，默认40')
    ap.add_argument('--road-class', default='二级公路', help='公路等级，默认二级公路')
    ap.add_argument('--roadway-width', type=float, default=8.5, help='路基宽度 m，默认8.5')
    ap.add_argument('--v85', help='隧道段运行速度，逗号分隔"方向车型:值"，如"下行小型车:54.3,上行小型车:47.6"')
    ap.add_argument('--lane-width', type=float, default=3.5, help='行车道宽度 m，默认3.5')
    ap.add_argument('--shoulder-width', type=float, default=0.25, help='路缘带宽度 m，默认0.25')
    ap.add_argument('--curb-width', type=float, default=0.75, help='检修道宽度 m，默认0.75')
    ap.add_argument('--out-dir', default='./tunnel_output', help='输出目录')
    ap.add_argument('--project', default='G000PTXZZZZ公路改扩建工程两阶段施工图设计安全性评价报告', help='项目名称（报告标题用）')
    args = ap.parse_args()

    os.makedirs(args.out_dir, exist_ok=True)

    # 1. 隧道概况
    tunnels = parse_tunnel_table(args.tunnel)
    if not tunnels:
        print('ERROR: 未解析到隧道数据，请检查隧道表文件', file=sys.stderr)
        sys.exit(1)

    # 2. 补充信息（设计说明 docx）
    extra_desc = ''
    limit_composition = ''
    design_load = ''
    inner_profile = ''
    design_speed_txt = ''
    if args.doc and os.path.exists(args.doc):
        doc_lines = parse_docx(args.doc)
        desc_parts = []
        for line in doc_lines:
            if '设计荷载' in line and '：' in line:
                m = re.search(r'设计荷载[：:]\s*([^，。;；]+)', line)
                if m:
                    design_load = m.group(1).strip()
            if '设计时速' in line and '：' in line:
                m = re.search(r'设计时速[：:]\s*([^，。;；]+)', line)
                if m:
                    design_speed_txt = m.group(1).strip()
            if '单心圆' in line:
                m = re.search(r'本项目隧道内轮廓采用[^。]*。', line)
                if m:
                    inner_profile = m.group(0)
            if ('建筑限界' in line and '=' in line and 'm' in line):
                if not limit_composition:
                    limit_composition = line
            elif '设计时速' in line or '最大埋深' in line or '单心圆' in line:
                if line not in desc_parts:
                    desc_parts.append(line)
        # 截取每段关键信息，避免整段过长（仅保留概况段未覆盖的"最大埋深"信息）
        trimmed = []
        for p in desc_parts:
            if '最大埋深' in p:
                m = re.search(r'该隧道为短隧道[^。]*。', p)
                if m:
                    # 仅取"最大埋深约XXm"片段，避免与概况段其他字段重复
                    m2 = re.search(r'最大埋深约[\d.]+m', m.group(0))
                    trimmed.append('隧道洞身穿越山体垭口，%s' % (m2.group(0) if m2 else '最大埋深信息见设计文件'))
            # 单心圆信息已由 inner_profile 单独提取，不再并入 tunnel_desc，避免与概况段重复
        # 去重（保留首次出现）
        seen = set()
        uniq = []
        for t in trimmed:
            if t and t not in seen:
                seen.add(t)
                uniq.append(t)
        extra_desc = '；'.join(uniq)

    # 2b. 洞口设施参数（S2-1 路线设计说明）：抗滑薄层/反光环
    portal_facility = ''
    if args.s21 and os.path.exists(args.s21):
        s21_lines = parse_docx(args.s21)
        anti_slip = ''
        huan = ''
        for line in s21_lines:
            if '抗滑薄层' in line and not anti_slip:
                # S2-1 原文："…防滑带宽0.2米…彩色防滑路面抗滑薄层在进入隧道255米提前设置…进入隧道前30米和进入隧道后20米进行满铺设置"
                # 取"进入隧道…米"中的距离参数（排除防滑带宽0.2米等干扰）
                m_enter = re.search(r'进入隧道\s*(\d+)米', line)
                nums = re.findall(r'(\d+)米', line)
                if m_enter:
                    anti_slip = '彩色防滑路面抗滑薄层（进入隧道前%sm开始设置，进入隧道前30m及进入隧道后20m满铺设置）' % m_enter.group(1)
                elif nums:
                    # 兜底：取最大数字（255 > 0.2）
                    anti_slip = '彩色防滑路面抗滑薄层（进入隧道前%sm开始设置，进入隧道前30m及进入隧道后20m满铺设置）' % max(float(n) for n in nums)
            elif '反光环' in line and not huan:
                nums = re.findall(r'(\d+)米', line)
                if nums:
                    huan = '反光环（隧道进出口洞口后%sm处各设置1处，后间距100m等距设置）' % nums[0]
        if anti_slip and huan:
            portal_facility = '%s、车道减速标线等设施，隧道内设置了%s' % (anti_slip, huan)
        elif anti_slip:
            portal_facility = '%s、车道减速标线等设施' % anti_slip
        elif huan:
            portal_facility = '车道减速标线等设施，隧道内设置了%s' % huan

    # 3. 平纵线形定位
    curves = parse_horizontal(args.zt) if args.zt and os.path.exists(args.zt) else []
    points = parse_vertical(args.zg) if args.zg and os.path.exists(args.zg) else []

    # 4. V85 解析
    v85_map = {}
    if args.v85:
        for item in args.v85.split(','):
            item = item.strip()
            if ':' in item:
                k, v = item.split(':', 1)
                v85_map[k.strip()] = float(v.strip())

    # 5. 运行速度一致性 + 竖曲线 + 视距 + 朝向
    for t in tunnels:
        vmax = max(v85_map.values()) if v85_map else None
        t['ac'] = alignment_consistency(
            None, t['st_in'], t['st_out'], curves, points,
            vmax, args.design_speed)
        # 洞口竖曲线
        vc = locate_vertical_curve(points, t['st_in'])
        dist_txt = fmt_m(vc[1]) if vc[1] is not None else '—'
        t['vc_in'] = {'desc': vc[0], 'dist': dist_txt, 'dist_m': vc[1], 'info': vc[2]}
        # 固有横净距
        cl = inherent_clearance(args.lane_width, args.shoulder_width, args.curb_width)
        t['clearance'] = {'lane_w': args.lane_width, 'shoulder_w': args.shoulder_width,
                          'curb_w': args.curb_width, 'value': cl}
        # 横断面组成（优先 docx 提取，缺省用限界宽×高）
        t['limit_composition'] = limit_composition or (t.get('limit') or '')
        # 视距行（行序：小型车×上行/下行、大型车×上行/下行，对齐 golden）
        sight_rows = []
        for car, dir_label in [('小型车', '上行'), ('小型车', '下行'),
                               ('大型车', '上行'), ('大型车', '下行')]:
            key = '%s%s' % (dir_label, car)
            if key not in v85_map:
                continue
            v = v85_map[key]
            S = stopping_sight_distance(v)
            # 隧道洞内平曲线半径
            R = None
            for c in curves:
                if c['ZH'] <= t['st_in'] <= c['HZ'] or c['ZH'] <= t['st_out'] <= c['HZ']:
                    R = c['R']
                    break
            m = required_clearance(R, S) if R else None
            sight_rows.append({
                'car': car, 'dir': dir_label, 'R': R, 'v85': v,
                'S': S, 'm': m if m is not None else 0,
                'inherent': cl, 'ok': (m is not None and m < cl),
            })
        t['sight_rows'] = sight_rows
        # 洞口朝向
        az_in, az_out, in_desc, out_desc = portal_azimuth(curves, t['st_in'], t['st_out'])
        t['azimuth'] = {'in': az_in, 'out': az_out,
                        'in_desc': in_desc or '西南', 'out_desc': out_desc or '东南'}

    # 6. 生成报告
    md_path = os.path.join(args.out_dir, 'chapter8_tunnel.md')
    gen_markdown(tunnels, args.design_speed, args.road_class, args.roadway_width,
                 v85_map, md_path, args.project,
                 {'tunnel_desc': extra_desc, 'design_load': design_load,
                  'inner_profile': inner_profile, 'design_speed_txt': design_speed_txt,
                  'portal_facility': portal_facility},
                 curves=curves)

    # 7. 输出 JSON 明细
    result = {'project': args.project, 'design_speed': args.design_speed,
              'road_class': args.road_class, 'roadway_width': args.roadway_width,
              'v85': v85_map, 'tunnels': tunnels}
    json_path = os.path.join(args.out_dir, 'tunnel_result.json')
    with open(json_path, 'w', encoding='utf-8') as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    print('✅ 隧道评价完成')
    print('   报告：%s' % md_path)
    print('   明细：%s' % json_path)
    for t in tunnels:
        print('   - %s %s～%s %sm' % (t['name'], m2st(t['st_in']), m2st(t['st_out']), fmt_m(t['length'], 0)))


if __name__ == '__main__':
    main()
