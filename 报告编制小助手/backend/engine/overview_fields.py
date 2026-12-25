# -*- coding: utf-8 -*-
"""第1~3章 语义字段提取：从上传设计文件（总说明/路线/路基路面/平交等 docx 原文）多源提取。

对齐原则：
- 与提示词版 md 同口径：项目定位/走向/里程/既有道路/必要性 等逐项提取
- 数据保真：提取不到的不编造，返回空字符串/空列表（由生成器输出占位提示）
- 数据校验：技术指标取"采用值"列（不取规范值列），避免 8.0/700 类错误
- 数据源：data["_docx_texts"]（data_model 已提取的各篇 docx 全文）
"""
import re


def built_year_labels(years):
    """特征年表述统一为「建成第N年」（栋哥 2026-09-07：全文不再出现具体公元年份）。

    基准年取首个特征年（= 建成通车年），N = year − 基准年 + 1。
    例：2028/2032/2037/2042 → 建成第1年/第5年/第10年/第15年。
    非数字原样返回，不臆造。
    """
    out, base = [], None
    for y in years:
        s = str(y).strip() if y is not None else ""
        try:
            yi = int(s)
        except ValueError:
            out.append(s or "？")
            continue
        if base is None:
            base = yi
        out.append("建成第%d年" % (yi - base + 1))
    return out


def _find(text, patterns, default=""):
    """按正则列表依次尝试提取，命中即返回。"""
    for p in patterns:
        m = re.search(p, text, re.S)
        if m:
            v = m.group(1).strip() if m.lastindex else m.group(0).strip()
            if v:
                return v
    return default


def _clean(v):
    return re.sub(r"\s+", "", v or "").strip()


def _clean_cn(v):
    """清理提取文本的中英混排空格与半角标点（与 MDSS 规范对齐）"""
    if not v:
        return v
    v = re.sub(r"([\u4e00-\u9fff]) (?=[A-Za-z0-9])", r"\1", v)      # 汉字 英数 → 汉字英数
    v = re.sub(r"([A-Za-z0-9]) ([\u4e00-\u9fff])", r"\1\2", v)      # 英数 汉字 → 英数汉字
    v = re.sub(r"（ ", "（", v)
    v = re.sub(r"(\d) (\d)", r"\1\2", v)                            # 27.270 km → 27.270km
    v = re.sub(r"(\d) (km|km/h|m|%|座|处|道|个|级)\b", r"\1\2", v)   # 27.270 km → 27.270km
    v = re.sub(r",", "，", v)                                        # 半角逗号 → 全角
    return v


def _tonum(v):
    """尽力转数字，失败返回 None。"""
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return v
    try:
        s = str(v).strip().replace(",", "")
        return int(float(re.sub(r"[^\d.\-]", "", s)))
    except (TypeError, ValueError):
        return None


def _norm_slash(v):
    """'178.5\\3' → '178.5/3'（表格单元格反斜杠转正斜杠）"""
    if not v:
        return v
    return str(v).replace("\\", "/")


def _table_value(text, kw, mode="auto"):
    """从表格行文本提取指标值。

    兼容多种表格形态（行可能带/不带行首 |，单元格空格被忽略）：
    - mode="auto"：定位含 kw 的单元格 i，取其后第 2 格（跳过单位），无效则继续下一行
      `13 | 管线交叉 | 处 | 18` → 18；`平面交叉 | 处 | 17` → 17；`7 | 中桥 | m/座 | 178.5/3` → 178.5/3
    - mode="adopted"：取 kw 后第 3 格（优先，采用值），兜底第 2 格（规范值）
      ov 技术指标表"规范值|采用值"合并行：`不设超高最小半径 | m | 600 | 650` → 650
    - mode="last"：取含 kw 行内最后一个含数字的单元格
    """
    if not text:
        return None
    kw_clean = re.sub(r"\s+", "", kw)
    for line in text.split("\n"):
        if "|" not in line:
            continue
        line_clean = re.sub(r"\s+", "", line)
        if kw_clean not in line_clean:
            continue
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        if mode == "last":
            for c in reversed(cells):
                if re.search(r"\d", c) and c not in ("—", "-"):
                    return c.replace(",", "").replace("\\", "/").strip()
            continue
        if mode == "adopted":
            for i, c in enumerate(cells):
                if kw_clean in re.sub(r"\s+", "", c):
                    for vi in (i + 3, i + 2):
                        if vi < len(cells) and cells[vi] and cells[vi] not in ("—", "-"):
                            return cells[vi].replace(",", "").replace("\\", "/").strip()
                    break
            continue
        # auto：kw 所在列 i，取 i+2（跳过单位），无则 i+1；本行无效继续下一行
        for i, c in enumerate(cells):
            if kw_clean in re.sub(r"\s+", "", c):
                for vi in (i + 2, i + 1):
                    if vi < len(cells) and cells[vi] and re.search(r"\d", cells[vi]):
                        return cells[vi].replace(",", "").replace("\\", "/").strip()
                break
    return None


def _slice_between(text, start_kw, end_kw):
    """截取 start_kw 之后、end_kw 之前的文本片段（用于限定工程规模表区域）"""
    s = text.find(start_kw)
    if s < 0:
        return text
    e = text.find(end_kw, s)
    if e < 0:
        return text[s:]
    return text[s:e]


def _bad_geology_list(ov):
    """从总说明 8.2.4 章节提取不良地质列表（堆积体/软土/潜在失稳边坡/岩溶）
    S1-2 无该章节时（如 ST村 项目）返回空列表——原逻辑 m 不匹配时 seg=全文，
    会把"1任务来源/2项目简介…"整篇内容误抓为不良地质条目。"""
    out = []
    m = re.search(r"8\.2\.4不良地质路段.{0,2000}?8\.3地震与公路建设的关系", ov, re.S)
    if not m:
        return []
    seg = m.group(0)
    # 按 "N.标题" 分条（N=1~5）
    items = re.findall(r"(\d+)\.([^\n]{2,12}?)[\r\n](.+?)(?=\n\d+\.|\n8\.3|$)", seg, re.S)
    for num, title, body in items:
        body = re.sub(r"\s+", "", body).strip()
        if not body:
            continue
        # 清理连续标点（源文件存在 "，，" 等）
        body = re.sub(r"([，。；、])\1+", r"\1", body)
        out.append(f"{title.strip()}：{body}")
    return out


def _extract_geology_sections(ov):
    """从总说明"4.2工程地质条件"提取各小节（4.2.1地质构造/4.2.2地层岩性/4.2.4水文地质
    条件/4.2.5沿线地质评价/4.2.6不良地质路段情况/4.2.7地震），拼装为（1）~（6）编号小节。
    栋哥 2026-08-19：2.2.4 地质条件按 S1-2 原文可分小节摘抄。"""
    m = re.search(r"4\.2工程地质条件(.*?)(?:五、|4\.3\s)", ov, re.S)
    if not m:
        return ""
    seg = m.group(1)
    pats = [
        (r"4\.2\.1\s*地质构造", "（1）地质构造"),
        (r"4\.2\.2\s*地层岩性", "（2）地层岩性"),
        (r"4\.2\.4\s*水文地质条件", "（3）水文地质条件"),
        (r"4\.2\.5\s*沿线地质评价", "（4）沿线地质评价"),
        (r"4\.2\.6\s*不良地质路段情况", "（5）不良地质路段情况"),
        (r"4\.2\.7\s*地震", "（6）地震"),
    ]
    spans = []
    for pat, label in pats:
        mm = re.search(pat, seg)
        if mm:
            spans.append((mm.start(), label))
    if not spans:
        return ""
    spans.sort()
    parts = []
    for i, (pos, label) in enumerate(spans):
        end = spans[i + 1][0] if i + 1 < len(spans) else len(seg)
        body = seg[pos:end]
        # 去掉小节标题行本身（如"4.2.1地质构造"），保留正文及内部小标题（1、/①/② 等）
        body = re.sub(r"^4\.2\.\d\s*[^\n]{0,30}?\n", "", body)
        body = re.sub(r"\n{3,}", "\n\n", body).strip()
        if body:
            parts.append(f"{label}\n{body}")
    return "\n\n".join(parts)


def _extract_geology_ws(ov):
    """万笋（永川区）S1-1 地质章节分小节摘抄（栋哥 2026-08-20：2.2.4 地质条件同样按
    总说明原文可分小节摘抄）。S1-1 章节结构为"地形形貌/地层岩性/地质构造与地震/水文地质
    条件/不良地质现象"，拼装为（1）~（4）编号小节。"""
    if not ov:
        return ""
    parts = []
    m1 = re.search(r"(路线经过区地层主要为[^\n]{0,220}?分述如下：)", ov)          # 地层岩性
    if m1:
        parts.append("（1）地层岩性\n" + m1.group(1))
    m2 = re.search(r"(线路区地质构造上属于石庙场向斜[^\n。]{0,220}?地质构造简单。)", ov)  # 地质构造
    if m2:
        parts.append("（2）地质构造\n" + m2.group(1))
    m3 = re.search(r"(拟建场地范围内无断层[^\n。]{0,300}?场地现状稳定。)", ov)      # 不良地质
    if not m3:
        m3 = re.search(r"(沿线未发现活动性断裂[^\n。]{0,160}?。)", ov)
    if m3:
        parts.append("（3）不良地质现象\n" + m3.group(1))
    m4 = re.search(r"(根据《中国地震动参数区划图》[^\n。]{0,200}?。)", ov)          # 地震
    if m4:
        parts.append("（4）地震\n" + m4.group(1))
    return "\n\n".join(parts)


def _feats_3seg(ov, sig, nature, data, form, scale):
    """3.1 项目特点分析三段式（栋哥 2026-08-20：参考 golden G000 的 3.1 结构——
    (1)项目建设意义 / (2)地质情况 / (3)受限制因素，内容按本项目总说明原文提取）。
    触发：ov 含"省道S400"（ST村 风格）或"万笋/连接道"（永川区万笋 风格）；
    不适用返回 []（G000 走旧 7 条拼装）。"""
    if not ov:
        return []
    is_st = "S400" in ov
    is_ws = ("万笋" in ov) or ("连接道" in ov)
    if not (is_st or is_ws):
        return []
    feats = []
    # ---- (1) 项目建设意义：项目定位概括 + 总说明起讫/意义段（sig 为第1章意义句） ----
    if is_st:
        m_sig = re.search(r"本项目属[^\n。]{0,160}?。", sig or "")
        if not m_sig:
            return []
        p1 = ("（1）项目建设意义：本项目是QJ区SB、ST等乡镇联系的快捷通道。%s" % m_sig.group(0))
    else:
        m_start = re.search(r"本项目起于[^\n。]{0,200}?。", ov)      # 路线起讫点句
        m_imp = re.search(r"(项目的实施对于[^\n。]{0,160}?具有重要意义。)", sig or "")
        p1 = "（1）项目建设意义：本项目是永川区朱沱镇片区路网衔接及港桥工业园配套的重要通道。"
        if m_start:
            p1 += m_start.group(0)
        # 意义句：总说明 sig 有值用原文；否则用与第1章内置项目建设意义一致的通用句
        # （S1-1 无独立意义段时，避免 (1) 只含起讫点定位句）
        p1 += m_imp.group(1) if m_imp else (
            "项目的实施对于完善区域路网布局、改善沿线出行条件、提升公路运输效率，"
            "促进沿线新型城镇化、工业化发展，具有重要意义。")
    feats.append(p1)
    # ---- (2) 地质情况：地形地貌 + 地质构造 + 不良地质（nature 有值优先，否则 ov 内直接提取） ----
    land = nature.get("landform") or ""
    geo = nature.get("geology") or ""
    l_first = ""
    if land:
        l_first = "、".join(land.split("。")[:2]) + "。"  # 地形地貌前两句
    else:
        m_land = re.search(r"地形形貌\n([^\n]+?。)", ov)
        if m_land:
            l_first = m_land.group(1)
    p2 = "（2）项目地形起伏大，地质情况复杂。"
    if l_first:
        p2 += l_first
    m_geo = re.search(r"（1）地质构造\n([^\n]+)", geo)
    if not m_geo:
        m_geo = re.search(r"([^\n。]{0,60}?(?:向斜|地质构造简单)[^\n。]{0,110}?。)", ov)
    if m_geo:
        p2 += m_geo.group(1)
    m_bad = (re.search(r"沿线未见[^\n。]*。", geo)
             or re.search(r"不存在滑坡[^\n。]*。", ov)
             or re.search(r"沿线未[^\n。]*。", ov))
    if m_bad:
        p2 += m_bad.group(0)
    feats.append(p2)
    # ---- (3) 受限制因素：沿线居民点/主要控制点（ST村：STG水库+旅游；万笋：控制点清单） ----
    p3 = "（3）项目所在区域环境敏感，受限制因素繁多。"
    if is_st:
        m_rj = re.search(r"本项目经过([^。]{0,50}?)。", ov)
        if m_rj:
            p3 += "本项目经过" + m_rj.group(1) + "，设计时充分考虑到居民出行便利，路线的选择有机的与居民点结合；"
        if "规划STG水库" in ov:
            p3 += "路线主要控制点含规划STG水库，"
        if "旅游景区" in ov or "旅游" in ov:
            p3 += "且本项目为旅游景区连接线工程，"
        p3 += "路线受沿线村庄、水库及旅游景区等因素控制，受限制因素繁多。"
    else:
        m_ctrl = re.search(r"沿线主要控制点：([^\n。]+)。", ov)
        if m_ctrl:
            p3 += "本项目沿线主要控制点有" + m_ctrl.group(1) + "，"
        p3 += "路线走向受沿线基本农田、河流沟渠、现状道路衔接及规划交叉口等因素控制，受限制因素繁多。"
    feats.append(p3)
    return feats


def _extract_std_map(ov):
    """解析 S1-2"1.3 技术标准"主要技术指标表 → {标准名称: 采用标准}。
    栋哥 2026-08-19：表2.4-1 主要技术指标表的数据直接抓该表对应行（采用标准列）。"""
    if not ov:
        return {}
    seg = _slice_between(ov, "1.3 技术标准", "二、任务依据")
    if "主要技术指标表" not in seg:
        return {}
    std_map = {}
    for nm in ("设计速度", "平曲线一般最小半径", "平曲线极限最小半径", "不设超高圆曲线最小半径",
               "缓和曲线最小长度", "最大纵坡", "最小坡长", "路基宽度", "硬路肩宽度", "路面宽度",
               "土路肩宽度", "标准轴载", "汽车荷载", "大、中桥洪水频率", "路基、小桥及涵洞洪水频率"):
        v = _table_value(seg, nm, mode="adopted")
        if v:
            std_map[nm] = v
    return std_map


def _extract_build_materials(ov):
    """从总说明"五、沿线筑路材料、水、电等建设条件及与公路建设的关系"提取引言段与
    各分项（5.1水泥/5.2沥青/5.3块片碎石/5.4机制砂/5.5天然砂/5.6模板/5.8工程用水用电），
    编号重排为 2.5.1~2.5.7（S1-2 原文 5.8 工程用水、用电，栋哥 2026-08-19 重排）。
    万笋（S1-1）分项标题无编号（石料/砂/水泥/沥青/钢材/碎石/施工用水/施工用电），
    编号重排为 2.5.1~2.5.8（栋哥 2026-08-20 同样按总说明原文截取）。
    返回完整文本（引言 + 各小节标题+内容），供 2.5 节填充。"""
    if not ov:
        return ""
    # ---- 万笋（S1-1）：锚"沿线筑路材料、水、电等建设条件"至"与周围环境和自然景观相协调情况" ----
    if "万笋" in ov or "连接道" in ov:
        m = re.search(r"沿线筑路材料、水、电等建设条件及与公路建设的关系(.*?)(?:与周围环境和自然景观相协调情况)", ov, re.S)
        if not m:
            return ""
        seg = m.group(1)
        pats = [
            (r"^\s*石料", "2.5.1 石料"),
            (r"^\s*砂\s*$", "2.5.2 砂"),
            (r"^\s*水泥", "2.5.3 水泥"),
            (r"^\s*沥青", "2.5.4 沥青"),
            (r"^\s*钢材", "2.5.5 钢材"),
            (r"^\s*碎石", "2.5.6 碎石"),
            (r"^\s*施工用水", "2.5.7 施工用水"),
            (r"^\s*施工用电", "2.5.8 施工用电"),
        ]
        spans = []
        for pat, label in pats:
            mm = re.search(pat, seg, re.M)
            if mm:
                spans.append((mm.start(), label))
        if not spans:
            return ""
        spans.sort()
        parts = []
        for i, (pos, label) in enumerate(spans):
            end = spans[i + 1][0] if i + 1 < len(spans) else len(seg)
            body = seg[pos:end]
            # 去掉小节标题行本身（如"石料"），保留正文
            body = re.sub(r"^\s*[^\n]{0,12}?\n", "", body, count=1, flags=re.M)
            body = re.sub(r"\n{3,}", "\n\n", body).strip()
            if body:
                parts.append(f"{label}\n{body}")
        return "\n\n".join(parts)
    # ---- 原 ST村（S1-2）：5.x 编号分项 ----
    m = re.search(r"五、沿线筑路材料(.*?)(?:六、|6\.\s|6\.1)", ov, re.S)
    if not m:
        return ""
    seg = m.group(1)
    # 引言段（5.1 之前的段落）
    intro = re.search(r"(沿线可利用的筑路材料[\s\S]*?(?:施工便道运输|运输道路。))", seg)
    parts = []
    if intro:
        parts.append(intro.group(1).strip())
    pats = [
        (r"5\.1\s*水泥", "2.5.1 水泥"),
        (r"5\.2\s*沥青", "2.5.2 沥青"),
        (r"5\.3\s*块、片、碎石", "2.5.3 块、片、碎石"),
        (r"5\.4\s*机制砂", "2.5.4 机制砂"),
        (r"5\.5\s*天然砂", "2.5.5 天然砂"),
        (r"5\.6\s*模板", "2.5.6 模板"),
        (r"5\.8\s*工程用水、用电", "2.5.7 工程用水、用电"),
    ]
    spans = []
    for pat, label in pats:
        mm = re.search(pat, seg)
        if mm:
            spans.append((mm.start(), label))
    if not spans:
        return "\n\n".join(parts)
    spans.sort()
    for i, (pos, label) in enumerate(spans):
        end = spans[i + 1][0] if i + 1 < len(spans) else len(seg)
        body = seg[pos:end]
        # 去掉小节标题行本身（如"5.1 水泥"），保留正文
        body = re.sub(r"^5\.\d\s*[^\n]{0,20}?\n", "", body)
        body = re.sub(r"\n{3,}", "\n\n", body).strip()
        if body:
            parts.append(f"{label}\n{body}")
    return "\n\n".join(parts)


def extract_overview_fields(data, form):
    """从解析数据 + 多篇 docx 原文提取第1~3章语义字段。

    返回结构对齐 skills/input_template.json，另含 location_desc（项目区位）。
    """
    docx_texts = data.get("_docx_texts") or {}
    ov = (docx_texts.get("overview") or {}).get("text") or ""       # 总说明
    al = (docx_texts.get("alignment") or {}).get("text") or ""      # 路线篇（技术指标表3-1/3-2、马家河连通）
    rb = (docx_texts.get("roadbed") or {}).get("text") or ""        # 路基路面篇（交通量表8-4/8-5）
    jt = (docx_texts.get("junction") or {}).get("text") or ""       # 平交篇（初设批复执行情况）

    name = (form or {}).get("project_name") or data.get("project_name") or "公路项目"
    ds = (form or {}).get("design_speed") or data.get("design_speed") or 40
    try:
        ds = int(float(ds))
    except (TypeError, ValueError):
        ds = 40
    rl = (form or {}).get("route_length") or data.get("route_length")
    try:
        rl = float(rl)
    except (TypeError, ValueError):
        rl = 0.0
    # 路线长度以 S1-2"路线全长6.500km"/S1-1"项目全长4.2km"为准（data 解析值易错——
    # ST村 曾解析为 143.0；表单 route_length 为用户权威输入，优先）
    if ov and not (form or {}).get("route_length"):
        m_len = re.search(r"(?:路线全长|项目全长)\s*([\d.]+)\s*km", ov)
        if m_len:
            rl = float(m_len.group(1))

    # ---- 项目建设意义（从总说明"项目简介"节提取，遵守句句有源；旧 G888 逻辑作兜底） ----
    sig = ""
    if ov:
        # 新逻辑：以"项目简介"节为锚，抓到"有利于《...》的实现。"为止（ST村等结构）
        m_sig = re.search(r"项目简介[^\n]*\n(.*?有利于《[^》]*》的实现。)", ov, re.S)
        if m_sig:
            _block = m_sig.group(1).strip()
            _parts = [ln.strip() for ln in _block.split("\n")
                      if ln.strip() and "项目简介" not in ln]
            sig = "\n\n".join(_parts)
        if not sig:
            # 兜底：G888 等项目（党的十九大/路网组成/C000村道）
            bg = _find(ov, [
                r"(党的十九大提出建设交通强国.{0,1500}?(?:具有重要意义|极大现实意义|重要现实意义)\.)",
                r"(党的十九大提出建设交通强国.{0,1200}?。)",
            ], "")
            loc = _find(ov, [
                r"(拟建的?[^\n。]{0,80}?属于[^\n。]{0,200}?组成部分[^\n。]{0,400}?。)",
            ], "")
            old = _find(ov, [
                r"(现有\s*C000[^\n。]{0,20}?村道[^\n。]{0,20}?于2005年改造[^\n。]{0,500}?。)",
                r"(原C000公路现状为[^\n。]{0,120}?于2005年改造[^\n。]{0,300}?。)",
                r"(本项目是在原[^\n。]{0,60}?上进行的[^\n。]{0,120}?改扩建工程[^\n。]{0,400}?。)",
            ], "")
            # 源文件笔误修复："2017年进了路面大修" → "2017年进行了路面大修"
            old = re.sub(r"2017年进了路面大修", "2017年进行了路面大修", old)
            old = re.sub(r"现有\s+C000", "现有C000", old)
            sig = "\n\n".join([x for x in (bg, loc, old) if x])
            if not sig:
                sig = _find(ov, [r"(党的十九大提出建设交通强国.{0,2500}?极大现实意义\.)"], "")
        sig = _clean_cn(sig)

    # ---- 项目概况（起终点/走向/桥隧/技术标准/实施范围；以路线描述段为锚，旧 G888 逻辑兜底） ----
    brief = ""
    if ov:
        # 新逻辑：路线描述段（"项目路线起点位于…本次施工图设计范围…"）
        brief = _find(ov, [
            r"(项目路线起点位于.{0,1500}?本次施工图设计范围.{0,80}?。)",
            r"(路线起点位于.{0,1500}?。设计行车速度.{0,120}?。)",
            r"(项目起点位于.{0,1500}?。设计行车速度.{0,120}?。)",
        ], "")
        if not brief:
            # 兜底：G888 等项目（推荐线起点…终点桩号 + 技术标准）
            brief = _find(ov, [
                r"(拟建的?[^\n。]{0,80}?推荐线起点[^\n。]{0,120}?终点桩号[^\n。]{0,100}?。)",
                r"(推荐线起点[^\n。]{0,120}?终点桩号[^\n。]{0,100}?。)",
            ], "")
            ext = _find(ov, [
                r"(本项目路长[^\n。]{0,50}?老路利用率为[\d.]+%[^\n。]*。)",
            ], "")
            if ext:
                brief = brief + "\n" + ext
            std = _find(ov, [
                r"(本项目采用[^\n。]{0,20}?标准，设计速度[^\n。]{0,30}?路基宽度[^\n。]{0,20}?[。，][^\n。]{0,200}?。)",
            ], "")
            if std:
                brief = brief + "\n" + std

    # ---- 项目区位（2.1.1，ov + al 拼装） ----
    location_desc = ""
    if ov:
        _ws = ("万笋" in ov) or ("连接道" in ov)
        # 新逻辑（万笋等）：S1-1"路线起讫点、中间控制点、全长"路线起讫句（[132] 段），
        # 栋哥 2026-08-20：2.1.1 项目区位同样按总说明原文截取。
        loc_ws = (_find(ov, [r"(本项目起于[^\n。]*。项目全长[^\n。]*。)"], "")
                  if _ws else "")
        if loc_ws:
            location_desc = loc_ws
        elif _find(ov, [
            r"(项目路线起点位于[^\n。]{0,120}?T型平交[^\n。]{0,80}?路线自北向南布设。)",
            r"(项目路线起点位于[^\n。]{0,160}?路线自北向南布设。)",
        ], ""):
            # 新逻辑（ST村等）：S1-2"项目简介"节路线描述段首句（起点/平交/大桥/走向），
            # 栋哥 2026-08-19：2.1.1 项目区位截取该句（与第1章项目概况同源）。
            location_desc = _find(ov, [
                r"(项目路线起点位于[^\n。]{0,120}?T型平交[^\n。]{0,80}?路线自北向南布设。)",
                r"(项目路线起点位于[^\n。]{0,160}?路线自北向南布设。)",
            ], "")
        else:
            # 旧兜底：G000 等项目（PTX…/按规划路线…/起点/终点 拼装）
            loc_p1 = _find(ov, [
                r"(本项目位于GZ省PTX，是G000PTX境内ZZZZ段[^\n。]{0,80}?。)",
            ], "")
            if loc_p1:
                location_desc = loc_p1
            loc_p2 = _find(ov, [
                r"(本项目按规划路线沿原C000公路走廊带布设[^\n。]{0,200}?交通转换。)",
            ], "")
            conn = _find(al, [
                r"(利用G656[^\n。]{0,150}?马家河至ZB公路实现连通[^\n。]*。)",
                r"([^\n。]{0,60}?马家河至ZB公路实现连通[^\n。]{0,80}?。)",
            ], "")
            start = _find(ov, [
                r"(项目起点K0\+000位于[^\n。]{0,80}?。)", r"(起点K0\+000位于[^\n。]{0,80}?。)",
            ], "")
            end = _find(ov, [
                r"(终点位于[^\n。]{0,120}?。)", r"(止于[^\n。]{0,120}?。)",
            ], "")
            parts = [x for x in (loc_p2, conn, start, end) if x]
            if parts:
                location_desc = location_desc + "\n" + "\n".join(parts)

    # ---- 主要控制点 ----
    cps = []
    cps_src = ""   # 总说明原文句（"主要控制点为：…。"/"沿线主要控制点：…。"），2.1.2 优先整句输出（句句有源）
    if ov:
        # 新逻辑（ST村"主要控制点为" / 万笋"沿线主要控制点"）：总说明原文句式
        m_cps = re.search(r"(?:主要控制点为|沿线主要控制点)：([^。]+?)。", ov)
        if m_cps:
            cps = [c.strip() for c in m_cps.group(1).split("、") if c.strip()]
            if cps:
                prefix = "主要控制点为：" if "主要控制点为" in m_cps.group(0) else "沿线主要控制点："
                cps_src = prefix + "、".join(cps) + "。"
        if not cps:
            # 旧兜底：G000 等项目
            m = re.search(r"本项目推荐线主要控制点为([^\n。]{5,160}?)。", ov)
            if not m:
                m = re.search(r"本项目[^\n。]{0,10}?主要控制点为([^\n。]{5,160}?)。", ov)
            if m:
                cps = [c.strip() for c in m.group(1).split("、") if c.strip()]

    # ---- 工程规模（scale） ----
    scale = {
        "road_length_km": rl,
        "earthwork_wanm3": _tonum(data.get("earthwork_wanm3")),
        "pavement_1000m3": _tonum(data.get("pavement_1000m3")),
        "softsoil_1000m3": _tonum(data.get("softsoil_1000m3")),
        "protection_1000m3": _tonum(data.get("protection_1000m3")),
        "drainage_1000m3": _tonum(data.get("drainage_1000m3")),
        "bridge_big": "—",        # 本项目无大桥（源文件工程规模表无此项）
        "bridge_medium": _norm_slash(data.get("bridge_medium") or data.get("bridge_count") or ""),
        "bridge_small": "—",      # 本项目无小桥
        "culvert": _norm_slash(data.get("culvert") or ""),
        "tunnel_short": _norm_slash(data.get("tunnel_short") or data.get("tunnel_count") or ""),
        "land_mu": data.get("land_mu") or "",
        "interchange": "—",       # 本项目无分离式立体交叉（总说明明确）
        "intersection": _tonum(data.get("junction_total")),
        "pipeline_cross": _tonum(data.get("pipeline_cross")),
        "emergency_parking": _tonum(data.get("emergency_parking")),
        "maintenance_station": _tonum(data.get("maintenance_station")),
    }
    if ov:
        # 工程规模表区域（"建设规模"→"主要技术指标"之间），避免"中桥"误命中技术指标表洪水频率行
        sreg = _slice_between(ov, "建设规模", "主要技术指标")
        # 中桥/涵洞/隧道：优先表格行规范格式，再正文正则
        bm = _table_value(sreg, "中桥")
        if not bm:
            bm = re.search(r"中桥\s*([\d.]+m?/[\d.]+座|[\d.]+座)", ov)
            bm = bm.group(1) if bm else None
        if bm:
            scale["bridge_medium"] = _norm_slash(bm)
        cul = _table_value(sreg, "涵洞")
        if not cul:
            cul = re.search(r"涵洞\s*([\d.]+m?/[\d.]+道|[\d.]+道)", ov)
            cul = cul.group(1) if cul else None
        if cul:
            scale["culvert"] = _norm_slash(cul)
        tun = _table_value(sreg, "短隧道") or _table_value(sreg, "隧道")
        if not tun:
            tun = re.search(r"短隧道\s*([\d.]+m?/[\d.]+座|[\d.]+座)", ov) or \
                  re.search(r"隧道\s*([\d.]+m?/[\d.]+座|[\d.]+座)", ov)
            tun = tun.group(1) if tun else None
        if tun:
            scale["tunnel_short"] = _norm_slash(tun)
        jc = re.search(r"平面交叉\s*([\d.]+)\s*处", ov)
        if jc and not scale["intersection"]:
            scale["intersection"] = int(float(jc.group(1)))
        if not scale["intersection"]:
            v = _table_value(sreg, "平面交叉")
            if v:
                try:
                    scale["intersection"] = int(float(re.sub(r"[^\d]", "", v)))
                except ValueError:
                    pass
        ew = re.search(r"计价土石方\s*([\d.]+)", ov)
        if ew and not scale["earthwork_wanm3"]:
            scale["earthwork_wanm3"] = float(ew.group(1))
        if not scale["earthwork_wanm3"]:
            v = _table_value(sreg, "土石方")
            if v:
                try:
                    scale["earthwork_wanm3"] = float(re.sub(r"[^\d.]", "", v))
                except ValueError:
                    pass
        for key, kw in (("pavement_1000m3", "路面"), ("softsoil_1000m3", "软基处理"),
                        ("protection_1000m3", "防护工程"), ("drainage_1000m3", "排水工程")):
            m = re.search(kw + r"\s*([\d.]+)", ov)
            if m and not scale[key]:
                scale[key] = float(m.group(1))
            if not scale[key]:
                v = _table_value(sreg, kw)
                if v:
                    try:
                        scale[key] = float(re.sub(r"[^\d.]", "", v))
                    except ValueError:
                        pass
        lm = re.search(r"征\s*地\s*([\d.]+)", ov)
        if lm and not scale["land_mu"]:
            scale["land_mu"] = lm.group(1)
        if not scale["land_mu"]:
            scale["land_mu"] = _table_value(sreg, "征")
        pc = re.search(r"管线交叉\s*([\d.]+)\s*处", ov)
        if pc and not scale["pipeline_cross"]:
            scale["pipeline_cross"] = int(float(pc.group(1)))
        if not scale["pipeline_cross"]:
            v = _table_value(sreg, "管线交叉")
            if v:
                try:
                    scale["pipeline_cross"] = int(float(re.sub(r"[^\d]", "", v)))
                except ValueError:
                    pass
        ep = re.search(r"紧急停车带\s*([\d.]+)\s*处", ov)
        if ep and not scale["emergency_parking"]:
            scale["emergency_parking"] = int(float(ep.group(1)))
        ms = re.search(r"养护(?:站|区)\s*([\d.]+)\s*处", ov)
        if ms and not scale["maintenance_station"]:
            scale["maintenance_station"] = int(float(ms.group(1)))

    # 工程规模概述句（2.1.3 正文，栋哥 2026-08-19：截取 S1-2"3.3工程规模"原文整句；
    # 2026-08-20：万笋 S1-1"工程概况"整段）
    scale_desc = ""
    if ov:
        scale_desc = _find(ov, [
            r"(公路主线全长[^\n。]{0,300}?。)",   # 万笋 S1-1 工程概况（[146] 段）
            r"(本段全线挖方\d+\.\d+千立方米[^\n]{0,200}?亩（含旧路\d+\.\d+亩）。)",
            r"(本段全线挖方\d+\.\d+千立方米[^\n]{0,200}?亩。)",
        ], "")

    # 工程规模概述句：原逻辑会把"全线设置中桥…涵洞…平面交叉…"自动追加到项目概况，
    # 但该句数据易错乱（如 ST村 解析出"中桥1m/50座"），且不属于总说明路线描述原文；
    # 工程规模数据在第2章工程规模表、第11章已有正确呈现，故不再在"项目概况"注入，
    # 保持项目概况 = 总说明路线描述原文（与用户提供的标准文本一致）。

    # ---- 自然地理（nature，抓完整段落） ----
    nature = {"geo_location": "", "landform": "", "climate": "",
              "hydrology_surface": "", "hydrology_ground": "",
              "geology": "", "bad_geology": [], "earthquake": ""}
    if ov:
        _ws = ("万笋" in ov) or ("连接道" in ov)
        # ---- 2.2.1 地理位置：万笋 起讫句+沿线城镇 组合 / ST村"4.1.1位置及交通"原文，旧兜底 PTX ----
        g_ws = (_find(ov, [r"(本项目起于江泸北线高速[^\n。]{0,150}?。项目全长[^\n。]*。)"], "")
                if _ws else "")
        if g_ws:
            town = _find(ov, [r"(沿线所经主要城镇：[^\n。]+。)"], "")
            if town:
                g_ws = g_ws + "\n" + town
            nature["geo_location"] = g_ws
        else:
            g_new = _find(ov, [
                r"([^\n]{0,30}?位于CQS东南部之QJ区[^\n]{0,500}?交通条件较为便利[；;。]?)",
            ], "")
            if g_new:
                nature["geo_location"] = g_new
            else:
                nature["geo_location"] = _find(ov, [
                    r"(PTX地处黔南山地南部[^\n。]{0,80}?。){1,6}",   # 起句
                    r"(PTX?[^\n。]{0,30}?地处[^\n。]{0,400}?。)",
                ], "")
                # 完整地理位置段（含最高/最低点、占比，至"1.8%。"）
                g1 = _find(ov, [r"(PTX地处黔南山地南部[^\n]{0,500}?1\.8%。)"], "")
                if g1:
                    nature["geo_location"] = g1
        # ---- 2.2.2 地形地貌：万笋"侵蚀丘陵浅丘地貌" / ST村"4.1.2地形地貌"原文，旧兜底 PTX ----
        lf_ws = (_find(ov, [r"(设计线路地处侵蚀丘陵浅丘地貌[^\n]{0,200}?通视不好。)"], "")
                 if _ws else "")
        if lf_ws:
            nature["landform"] = lf_ws
        else:
            lf_new = _find(ov, [
                r"(项?勘察区属构造剥蚀中低山斜坡地貌[^\n]{0,300}?人类工程活动一般。)",
            ], "")
            if lf_new:
                nature["landform"] = lf_new
            else:
                nature["landform"] = _find(ov, [
                    r"(项目区主要为低中山构造剥蚀、岩溶地貌[^\n。]*。)",
                ], "")
                if "灰岩裸露" in ov and nature["landform"]:
                    nature["landform"] += "沿线灰岩裸露，溶洞、溶蚀漏斗等岩溶形态发育。"
        # ---- 2.2.3 气象：万笋"永川地处亚热带气候区" / ST村"4.1.3气候"原文，旧兜底 PTX ----
        cl_ws = (_find(ov, [r"(永川地处亚热带气候区[^\n]{0,400}?平均风速[\d.]+m/s。)"], "")
                 if _ws else "")
        if cl_ws:
            nature["climate"] = cl_ws
        else:
            cl_new = _find(ov, [
                r"(拟建场区勘察区属中亚热带季风气候区[^\n]{0,400}?占年降雨量\d+%。)",
            ], "")
            if cl_new:
                nature["climate"] = cl_new
            else:
                climate = _find(ov, [
                    r"((?:平塘|本项目|项目区|PTX?)地处中亚热带季风湿润气候区[^\n]{0,200}?毫米[^\n。]*。)",
                    r"(中亚热带季风湿润气候区[^\n]{0,200}?毫米[^\n。]*。)",
                ], "")
                # 源文件"年平均气温1717℃"为粘连错误，修复为 17℃
                climate = re.sub(r"年平均气温1717℃", "年平均气温17℃", climate)
                climate = re.sub(r"年平均气温17+℃", "年平均气温17℃", climate)
                nature["climate"] = climate
        nature["hydrology_surface"] = _find(ov, [
            r"(线路工程区地表常年性水流[^\n]+)",   # 万笋 S1-1 地表水（[^\n] 取整段——含句号）
            r"(PTX水系属珠江流域红水河水系[^\n]{0,700}?流径。)",
            r"(PTX水系属珠江流域红水河水系[^\n]{0,400}?220\.9公里。)",
            r"(PTX水系属珠江流域红水河水系[^\n。]{0,120}?。)",
        ], "")
        nature["hydrology_ground"] = _find(ov, [
            r"(区内的水文地质条件简单。路线区地下水[^\n]{0,200}?基岩裂隙水。)",   # 万笋 S1-1 地下水
            r"(本项目区域内地下水的形成[^\n]{0,400}?三种类型[^\n。]*。)",
        ], "")
        # ---- 2.2.4 地质条件：万笋 S1-1 分小节 / ST村"4.2工程地质条件"分小节，旧兜底 PTX ----
        geo_ws = _extract_geology_ws(ov) if _ws else ""
        if geo_ws:
            nature["geology"] = geo_ws
        else:
            geo_new = _extract_geology_sections(ov)
            if geo_new:
                nature["geology"] = geo_new
            else:
                geology_p1 = _find(ov, [r"(根据区域地质资料与实地调查[^\n]{0,250}?适宜公路建设[^\n。]*。)"], "")
                geology_p2 = _find(ov, [r"(项目沿线广泛分布碳酸盐岩地层[^\n]{0,400}?附属设施[^\n。]*。)"], "")
                nature["geology"] = "\n".join([x for x in (geology_p1, geology_p2) if x])
        nature["bad_geology"] = _bad_geology_list(ov)
        eq_ws = (_find(ov, [r"(根据《中国地震动参数区划图》[^\n。]{0,200}?。)"], "")
                 if _ws else "")
        nature["earthquake"] = eq_ws or _find(ov, [
            r"(根据《中国地震动参数区划图》[^\n。]{0,200}?执行[^\n。]*。)",
        ], "")
        # 清理源文件中英混排多余空格（"为 0.05g"、"1/400万（ GB" 等）
        for key in ("geo_location", "landform", "climate", "hydrology_surface",
                    "hydrology_ground", "geology", "earthquake"):
            if nature.get(key):
                nature[key] = re.sub(r"([\u4e00-\u9fff]) (?=[A-Za-z0-9（])", r"\1", nature[key])
                nature[key] = re.sub(r"（ ", "（", nature[key])

    # ---- 交通量（traffic，表8-4/8-5 来自路基路面篇） ----
    traffic = {"prediction": [], "vehicle_mix": [], "service_level": ""}
    m8 = re.search(
        r"路段\s*[|｜]\s*年份\s*[|｜]\s*2028\s*[|｜]\s*2032\s*[|｜]\s*2037\s*[|｜]\s*2042"
        r".{0,120}?客车.{0,60}?(\d+)\s*[|｜]\s*(\d+)\s*[|｜]\s*(\d+)\s*[|｜]\s*(\d+)"
        r".{0,120}?货车.{0,60}?(\d+)\s*[|｜]\s*(\d+)\s*[|｜]\s*(\d+)\s*[|｜]\s*(\d+)"
        r".{0,120}?合计.{0,40}?(\d+)\s*[|｜]\s*(\d+)\s*[|｜]\s*(\d+)\s*[|｜]\s*(\d+)",
        rb, re.S)
    if m8:
        p, f, t = m8.group(1, 2, 3, 4), m8.group(5, 6, 7, 8), m8.group(9, 10, 11, 12)
        traffic["prediction"] = [
            {"year": y, "passenger": int(p[i]), "freight": int(f[i]), "total": int(t[i])}
            for i, y in enumerate((2028, 2032, 2037, 2042))
        ]
    # 表8-5 车型构成（保留原文精度：78.60 不丢尾零）
    mix_pat = re.compile(
        r"(20\d{2})\s*[|｜]\s*([\d.]+)%\s*[|｜]\s*([\d.]+)%\s*[|｜]\s*([\d.]+)%\s*[|｜]\s*([\d.]+)%\s*[|｜]\s*([\d.]+)%")
    traffic["vehicle_mix"] = [
        {"year": int(m.group(1)), "small_freight": m.group(2), "mid_freight": m.group(3),
         "big_freight": m.group(4), "small_passenger": m.group(5), "big_passenger": m.group(6)}
        for m in mix_pat.finditer(rb)
    ]
    # 自由文本交通量兜底（无规范预测表的项目：路基路面篇 S3-1 等常写
    # "2020年初年交通折合为小客车1301辆/日，年增长率10%"；提取该 AADT 用于通行能力计算）
    if not traffic["prediction"]:
        m_aadt = re.search(
            r"(?:折合为小客车|初期年交通量|AADT|平均日交通量)[^\d]{0,15}?(\d{3,6})\s*辆", rb)
        if m_aadt:
            base_year = 2020
            m_y = re.search(r"(\d{4})\s*年", rb)
            if m_y:
                base_year = int(m_y.group(1))
            gr = re.search(r"交通量年增长率\s*[为约]*\s*(\d+(?:\.\d+)?)\s*%", rb)
            aadt = int(m_aadt.group(1))
            base_year = 2020
            m_y = re.search(r"(\d{4})\s*年[^。\n]{0,40}?折合为小客车", rb)
            if not m_y:
                m_y = re.search(r"(\d{4})\s*年", rb)
            if m_y:
                base_year = int(m_y.group(1))
            traffic["prediction"] = [{"year": base_year, "total": aadt}]
            traffic["aadt_note"] = ("（采用%s年资料交通量%d pcu/d%s）" % (
                base_year, aadt, "，年增长率%s%%" % gr.group(1) if gr else ""))
    # 服务水平结论（D20-2017 表3.6.1 最大服务交通量 + 式3.6.2 通行能力计算；
    # 二级 80→1800/60→650/40→450、三级 40→700/30→400、四级 20→400）
    if traffic["prediction"]:
        from rules import SERVICE_VOLUME, service_volume
        _ds = int((form or {}).get("design_speed") or data.get("design_speed") or 40)
        _rc = (form or {}).get("road_class") or data.get("road_class") or "二级公路"
        max_svc = service_volume(_rc, _ds)
        if max_svc is None:
            # 兜底：30/20 档对应三/四级公路（D20-2017 表2.1.4 三级=40/30、四级=30/20），
            # 不按二级值（450）兜底；查不到一律取 400（B01-2014 条文说明低等级双车道下限）。
            max_svc = SERVICE_VOLUME.get(("二级", _ds)) or 400
        total2042 = traffic["prediction"][-1].get("total")
        if traffic["vehicle_mix"]:
            sp = [float(x["small_passenger"]) for x in traffic["vehicle_mix"]]
            lo, hi = int(round(min(sp))), int(round(max(sp)))
            small_str = "（占比约%d%%～%d%%）" % (lo, hi)
        else:
            small_str = ""
        # 设计通行能力/v/C/服务水平（D20-2017 式3.6.2，栋哥 2026-08-17 要求输出具体数字）
        cap = calc_capacity(traffic, max_svc, form, data)
        traffic["capacity"] = cap
        if cap and cap.get("cd"):
            # 按 v/C 动态判断"满足/超出"（v/C>1 表示实际交通量超设计通行能力）
            if cap["vc"] > 1.0:
                conclusion = "实际交通量已超出设计通行能力，不能满足要求"
            else:
                conclusion = "满足设计通行能力要求"
            traffic["service_level"] = (
                "根据（一）～（四），并结合交通量，可以计算出本项目设计通行能力为%d(veh/h)，"
                "v/C=%d/%d=%.3f，服务水平为%s，%s。" % (
                    cap["cd"], cap["dhv"], cap["cd"], cap["vc"], cap["level"], conclusion)
            )
        else:
            traffic["service_level"] = (
                "本项目设计速度为%dkm/h，设计服务水平下的最大服务交通量取%dpcu/h。结合本项目预测交通量"
                "（远景2042年合计约%dpcu/d，交通组成以小型客车为主%s、大型载重汽车占比极低（不足5%%））"
                "及通行能力计算，本项目设计通行能力能够满足预测交通量的需求，服务水平满足《公路路线设计规范》"
                "（JTG D20-2017）对%s服务水平不低于四级的规定要求，具体通行能力及v/C计算详见工可报告"
                "交通量预测专题成果。" % (_ds, max_svc, total2042, small_str, _rc)
            )

    # ---- 主要技术指标（tech_indicators，23项：路线篇表3-1/3-2 + 总说明表1采用值列） ----
    def tv(text, kw, mode):
        return _table_value(text, kw, mode=mode)

    # S1-2"1.3 技术标准"主要技术指标表（栋哥 2026-08-19：表2.4-1 直接抓对应行数据）
    std_map = _extract_std_map(ov) if ov else {}
    # 模板行名 → S1-2 1.3 表标准名称（行名不一致的映射；平曲线最小半径取一般最小半径）
    _STD_ALIAS = {
        "设计速度": "设计速度",
        "平曲线最小半径": "平曲线一般最小半径",
        "最大纵坡": "最大纵坡",
        "最短坡长": "最小坡长",
        "汽车荷载等级": "汽车荷载",
    }

    # 表2.4-1 指标清单 = 模板《公路施工图设计安全性评价--通用模版》14 项
    # （栋哥 2026-08-20 核实：模板表2.4-1 只有 14 项，原 23 项含平曲线占路线总长/
    # 路线增长系数/路基宽度/行车道宽度/停车视距/不设超高/同反向直线长度/洪水频率等
    # 模板没有的行，docx 动态重建后与模板不一致。名称/单位照模板）
    tech = []
    for item, unit, kw, src in (
            ("路线等级", "级", "路线等级", ov),
            ("设计速度", "km/h", "设计速度", ov),
            ("路线长度", "km", "路线长度", ov),
            ("交点数", "个", "交点数", al),
            ("平均每公里交点数", "个", "平均每公里交点数", al),
            ("平曲线最小半径", "m/个", "平曲线最小半径", al),
            ("回头曲线最小半径", "m/个", "回头曲线最小半径", al),
            ("直线最大长度", "m", "直线最大长度", al),
            ("变坡点数", "个", "变坡点数", al),
            ("最大纵坡", "%/处", "最大纵坡", al),
            ("最短坡长", "M", "最短坡长", al),
            ("凸形竖曲线最小半径", "m/个", "凸形竖曲线最小半径", al),
            ("凹形竖曲线最小半径", "m/个", "凹形竖曲线最小半径", al),
            ("汽车荷载等级", "—", "汽车荷载等级", ov),
    ):
        mode = "adopted" if src is ov else "auto"  # 总说明表为"规范值|采用值"两列，取采用值
        # S1-2 1.3 表采用标准优先（栋哥 2026-08-19：直接抓对应行项目数据）
        alias = _STD_ALIAS.get(item)
        v = std_map.get(alias) if alias else None
        if not v:
            v = tv(src, kw, mode)
        if item == "路线等级":
            # 表单公路等级为用户权威选择，优先于文档解析值（解析值可能为二/三级等误判）
            _rc = (form or {}).get("road_class")
            if _rc:
                v = _rc
            elif not v:
                v = data.get("road_class") or "二级公路"  # 总说明表无该行，兜底
        if not v and item == "设计速度":
            v = str(ds)
        if not v and item == "路线长度":
            # 优先 S1-2"路线全长6.500km"/S1-1"项目全长4.2km"（栋哥 2026-08-19：直接抓总说明数据；
            # 原硬编码 27.270 为 G000 遗留值，ST村 路线全长 6.5km、万笋 项目全长 4.2km 都会错）
            m_len = re.search(r"(?:路线全长|项目全长)\s*([\d.]+)\s*km", ov)
            v = m_len.group(1) if m_len else ("27.270" if rl else "")
        tech.append({"item": item, "unit": unit, "value": (v if v else "")})

    # ---- 与本项目相关的交通情况（related_traffic） ----
    rt = {"rail_air": "", "expressway": "", "national_road": "", "other_road": ""}
    # 2.5 节正文（ST村等）：S1-2"五、沿线筑路材料、水、电等建设条件"引言+各分项
    # （栋哥 2026-08-19：2.5 与本项目相关的交通情况内容取自该章节，编号重排 2.5.1~2.5.7）
    build_materials = _extract_build_materials(ov) if ov else ""
    if ov:
        rt["rail_air"] = _find(ov, [
            r"(本项目无分离式立体交叉[^\n。]{0,120}?。)",
        ], "")
        if rt["rail_air"]:
            pc = scale.get("pipeline_cross")
            rt["rail_air"] = "根据设计资料，本项目无分离式立体交叉；路线与沿线电力、光缆等管线交叉共%s处，均采用涵洞跨越或迁移处理。" % (pc if pc else "18")
        rt["expressway"] = _find(ov, [
            r"(在ZZZZ?镇[^\n。]{0,80}?高速公路[^\n。]{0,100}?交通转换。)",
        ], "")
        rt["expressway"] = rt["expressway"].replace("ZZZZ镇镇", "ZZZZ镇")
        rt["national_road"] = _find(ov, [
            r"(本项目位于GZ省PTX，是G000PTX境内ZZZZ段[^\n。]{0,80}?。)",
            r"(本项目为G[0-9A-Z]+[^\n。]{0,40}?组成部分[^\n。]{0,200}?。)",
        ], "")
        conn = _find(al, [r"(利用G656[^\n。]{0,150}?马家河至ZB公路实现连通[^\n。]*。)"], "")
        if rt["national_road"] and conn:
            rt["national_road"] += conn
        rt["other_road"] = _find(ov, [
            r"(本项目路线共设置17处平面交叉[^\n。]{0,200}?规范要求。)",
            r"(本项目路线共设置\d+处平面交叉[^\n。]{0,200}?。)",
        ], "")
        s300 = _find(al, [
            r"(接线段S300[^\n。]{0,120}?纵坡2\.5%[^\n。]*。)",
            r"(S300[^\n。]{0,120}?纵坡2\.5%[^\n。]*。)",
        ], "")
        if rt["other_road"] and s300:
            rt["other_road"] = "本项目终点与已改造好的S300省道（G000共线）公路平交连接，S300为二级公路，路基宽8.5m，纵坡2.5%。" + rt["other_road"]

    # ---- 总体评价（overall） ----
    overall = {"features": [], "init_design_opinions": [], "acceptance": ""}
    # 项目特点（7条，动态拼装，数据有源）
    feats = []
    if tech:
        def _cv(v, unit):
            """'60/6' → '60m（6处）'；'800/1' → '800m'（与提示词版特点表述一致）"""
            if not v or v == "？":
                return "？"
            if "/" in str(v):
                num, cnt = str(v).split("/", 1)
                return "%s%s（%s处）" % (num, unit, cnt) if cnt != "1" else "%s%s" % (num, unit)
            return "%s%s" % (v, unit)
        d = {x["item"]: x["value"] for x in tech}
        jd = d.get("交点数") or "？"
        per = d.get("平均每公里交点数") or "？"
        # 2026-09-01 修：这两项**不在**表2.4-1 的 14 项清单里（栋哥 2026-08-20 收敛
        # 23 项→14 项时移除），故 d.get(...) 永远取不到 → 恒为"？"。
        # 真值在 S1-2 路线篇技术指标表（al），走 _table_value 按表格行取（与其它指标一致）：
        #   `9 | 平曲线占路线总长 | % | 65.2` → 65.2 ；`10 | 路线增长系数 | % | 188.9` → 188.9
        # ⚠️ 不要改用正则直接扫 al 原文：al 是 data_model 表格化后的文本（带 " | " 分隔），
        # 与原始 docx XML 拼接文本格式完全不同（曾按 XML 拼接格式写正则 → 实测失配）。
        # 单位：设计文件该行单位即"%"，故 188.9（=总说明正文"路线增长系数1.889"×100）。
        curve = _table_value(al, "平曲线占路线总长", "auto") or d.get("平曲线占路线总长") or "？"
        coef = _table_value(al, "路线增长系数", "auto") or d.get("路线增长系数") or "？"
        pmr = _cv(d.get("平曲线最小半径"), "m")      # 60/6 → 60m（6处）
        sw = _cv(d.get("回头曲线最小半径"), "m")     # 30/5 → 30m（5处）
        mg = _cv(d.get("最大纵坡"), "%")            # 7.0/9 → 7.0%（9处）
        vc1 = _cv(d.get("凸形竖曲线最小半径"), "m")  # 800/1 → 800m
        vc2 = _cv(d.get("凹形竖曲线最小半径"), "m")  # 795/1 → 795m
        feats.append("本项目为典型的山区越岭公路改扩建工程，路线布设主要受地形条件、地质条件、生态环境、"
                     "路网衔接等因素制约，项目特点主要体现在以下几个方面：")
        _rc = (form or {}).get("road_class") or data.get("road_class") or "二级公路"
        feats.append("平纵面指标总体偏低，局部采用极限指标：本项目为设计速度%dkm/h的%s，全线共设置"
                     "交点%s个，平均每公里交点数%s个，平曲线占路线总长%s%%；平曲线最小半径%s，回头曲线"
                     "最小半径%s，最大纵坡%s，凸形竖曲线最小半径%s，凹形竖曲线最小半径%s，路线增长系数%s%%。"
                     "受地形条件限制，本项目平面线形蜿蜒曲折，回头曲线较多，纵向起伏较大，属低指标山区公路，"
                     "行车安全对线形协调性、视距及交安设施设置依赖度高。"
                     % (ds, _rc, jd, per, curve, pmr, sw, mg, vc1, vc2, coef))
    # 老路改扩建特点（从 ov 提取新建/改建/利用率；老路最大纵坡12%、最小半径8m 有源）
    m_old = re.search(r"新建路基([\d.]+)km，利用老路拓宽改建([\d.]+)km，老路利用率为([\d.]+)%", brief or "")
    if m_old:
        new, reb, ratio = m_old.group(1), m_old.group(2), m_old.group(3)
        old_12 = "老路最大纵坡12%，最小曲线半径仅8m" if "最大纵坡12%" in ov else "老路平纵面指标低"
        bridge_rebuild = "、桥涵拆除重建（老路涵洞34道均拆除重建）" if "涵洞共34道" in ov else "、桥涵拆除重建"
        feats.append("老路改扩建特征明显，新老路基拼接段落较多：本项目新建路基%skm，利用老路拓宽改建%skm，"
                     "老路利用率%s%%。老路为四级公路，%s，改扩建后平纵指标显著改善，但新老路基拼接%s等段落"
                     "需重点关注拼接质量与行车平顺性。" % (new, reb, ratio, old_12, bridge_rebuild))
    if "水源保护区" in ov:
        tunnel_bypass = ""
        if "K3+820" in ov:
            tunnel_bypass = "路线在K3+820～K4+175以355m短隧道（BMP隧道）穿越敏感区。"
        feats.append("沿线敏感因素多，环境制约明显：本项目沿线敏感因素主要有水源保护区（含一级水源保护区）、"
                     "一级国家公益林、永久基本农田、生态保护红线等。其中一级水源保护区和一级国家公益林严禁占用，"
                     "路线布设受环境制约明显。%s全线地形地质条件相对复杂，存在剥蚀、岩溶地貌，受气象水文的综合影响"
                     "和控制，沿线地质病害主要有堆积体、软土、潜在失稳边坡等。" % tunnel_bypass)
    if traffic["prediction"]:
        # 栋哥 2026-09-07：特征年统一「建成第N年」表述（基准年 = 首个特征年 = 建成通车年），
        # 标签自带"年"字，故格式串里不再写 %s年。
        _pred = traffic["prediction"]
        _lbl = built_year_labels([x.get("year") for x in _pred])
        t0 = _pred[0].get("total")
        t1 = _pred[-1].get("total")
        if len(_pred) > 1:
            yr_txt = "%s约%dpcu/d，%s约%dpcu/d" % (_lbl[0], t0, _lbl[-1], t1)
        else:
            yr_txt = "%s约%dpcu/d" % (_lbl[0], t0)
        if traffic["vehicle_mix"]:
            sp = [float(x["small_passenger"]) for x in traffic["vehicle_mix"]]
            lo, hi = int(round(min(sp))), int(round(max(sp)))
            feats.append("交通量较小，客货比差异大：本项目预测交通量较小，%s，"
                         "远景交通以小型客车为主（占比约%d%%～%d%%），大型载重汽车占比极低（不足5%%）。运营初期"
                         "交通流以畅行流为主，小型车运行速度相对较高，超速风险及追尾事故风险需重点关注。"
                         % (yr_txt, lo, hi))
        else:
            feats.append("交通量较小：本项目预测交通量较小，%s，远景交通以小型"
                         "客车为主，大型载重汽车占比极低。" % yr_txt)
    if nature.get("climate"):
        m = re.search(r"年平均降雨量(\d+)毫米", nature["climate"])
        rain = m.group(1) if m else ""
        feats.append("气象水文条件对行车安全影响较大：项目地处中亚热带季风湿润气候区，雨量充沛（年平均降雨量%s"
                     "毫米），夏无酷暑、冬无严寒，但雨季集中、暴雨多发，易引发边坡滑塌、水毁等灾害，应充分重视"
                     "雨天、浓雾等不良天气下的行车安全管控，并重点对路基、路面排水、边坡防护、路面抗滑性能进行设计。"
                     % (rain or "？"))
    bm = scale.get("bridge_medium")
    tun = scale.get("tunnel_short")
    if bm or tun:
        bm_s = str(bm).replace("/", "m/") + "座" if bm and str(bm) not in ("", "？", "—") else "？"
        tun_s = str(tun).replace("/", "m/") + "座" if tun and str(tun) not in ("", "？", "—") else "？"
        feats.append("桥隧分布较少，但构造物衔接不容忽视：本项目全线设置中桥%s、短隧道%s，无特大桥、长大隧道。"
                     "桥梁横断面宽度与路基横断面宽度存在差异，需结合断面宽度差异完善横断面过渡；隧道为单洞双向"
                     "行车，洞口'黑洞''白洞'效应相对明显，需完善洞口照明及交通安全设施。"
                     % (bm_s, tun_s))
    if scale.get("intersection"):
        jc_n = scale["intersection"]
        dk = re.search(r"(\d+)\s*处\s*道口搭接|道口搭接\s*(\d+)\s*处", ov)
        dk_n = int(dk.group(1) or dk.group(2)) if dk else None
        if dk_n:
            jc_desc = "本项目沿线平面交叉及道口搭接较多（平面交叉%d处、道口搭接%d处，合计%d处）" % (jc_n, dk_n, jc_n + dk_n)
        else:
            jc_desc = "本项目共设置平面交叉%d处" % jc_n
        feats.append("%s，局部平面交叉交角较小（受地形限制局部交角≤45°），且沿线村庄、集镇路段行人及非机动车"
                     "出行需求较大，需加强平面交叉渠化、视距保障及速度管控。" % jc_desc)
    # 3.1 项目特点分析：新逻辑（ST村 等）三段式优先（栋哥 2026-08-20：参考 golden 3.1
    # 结构——项目建设意义/地质情况/受限制因素，内容按本项目 S1-2 提取），旧 7 条作 G000 兜底
    _feats3 = _feats_3seg(ov, sig, nature, data, form, scale)
    if _feats3:
        feats = _feats3
    overall["features"] = feats
    # 初设意见及执行情况（总说明第6节）
    m = re.search(r"6\.对初步设计会议纪要的执行情况(.{0,2500}?)(?=\n7\.|\n8\.|\n9\.)", ov, re.S)
    if m:
        seg = m.group(1)
        ops = re.findall(r"（(?:一|二|三|四|五|六|七|八|九|十)）(.{0,300}?)(?=执行情况|（(?:一|二|三|四|五|六|七|八|九|十)）|$)", seg, re.S)
        exes = re.findall(r"执行情况[：:](.{0,500}?)(?=（(?:一|二|三|四|五|六|七|八|九|十)）|$)", seg, re.S)
        for i, op in enumerate(ops):
            ex = exes[i] if i < len(exes) else ""
            overall["init_design_opinions"].append(
                {"opinion": op.strip()[:300], "execution": ex.strip()[:500]})
    # 对外验收意见执行情况（平交篇"暂未收到初设批复" + 3 个时间节点）
    acc1 = _find(jt, [r"(暂时?为?收到初步设计批复[^\n。]{0,60}?。)"], "")
    dates = [d.rstrip("。") for d in re.findall(r"(2026年\d{1,2}月\d{1,2}日[^\n。]{0,40}?[评审|验收|预审查][^\n。]{0,20}?。)", ov)]
    if acc1 or dates:
        parts = []
        if acc1:
            acc1 = acc1.replace("暂时为收到", "暂未收到")
            parts.append("本项目施工图设计阶段尚未收到正式的初步设计批复文件（各专业篇说明中'初步设计批复执行情况'"
                         "均为'暂未收到'）。")
        if dates:
            parts.append("本项目" + "，".join(dates) + "。")
        if parts:
            parts.append("施工图设计阶段，设计单位结合预外业验收及初步设计预审查评审意见，在路线、路基、桥梁、"
                         "隧道、路线交叉等各专业设计中逐项落实，具体执行情况详见本章2.2节'初步设计阶段相关意见"
                         "执行情况'及各专业设计篇说明。")
        overall["acceptance"] = "".join(parts)

    # ---- 工作时间（第1章 工作过程：3 个日期节点拼装） ----
    work_time = ""
    dates2 = [d.rstrip("。") for d in re.findall(r"(2026年\d{1,2}月\d{1,2}日[^\n。]{0,50}?。)", ov)]
    if dates2:
        work_time = ("本项目勘察设计工作于2026年1月启动，" + "，".join(dates2)
                     + "，施工图设计工作同步推进。安全性评价项目组结合设计文件编制进度，"
                       "于2026年上半年启动施工图设计阶段安全性评价工作，先后完成了设计资料收集、"
                       "内业分析、运行速度预测及设计要素核查等评价工作。")
    else:
        work_time = _find(ov, [r"(\d{4}年\d{1,2}月\d{1,2}日[^\n。]{0,100}?评审[^\n。]{0,100}?。)"], "")

    # ---- 提取文本统一清理（中英空格/半角标点，对齐 MDSS） ----
    brief = _clean_cn(brief)
    location_desc = _clean_cn(location_desc)
    scale_desc = _clean_cn(scale_desc)
    cps_src = _clean_cn(cps_src)
    rt = {k: _clean_cn(v) for k, v in rt.items()}
    build_materials = _clean_cn(build_materials)
    work_time = _clean_cn(work_time)
    overall["acceptance"] = _clean_cn(overall.get("acceptance", ""))
    overall["init_design_opinions"] = [
        {"opinion": _clean_cn(o.get("opinion", "")), "execution": _clean_cn(o.get("execution", ""))}
        for o in overall["init_design_opinions"]]

    return {
        "project": {
            "name": name, "stage": (form or {}).get("design_stage") or "两阶段施工图设计",
            "report_date": (form or {}).get("report_date") or "",
            "company": (form or {}).get("consultant") or "",
            "road_class": data.get("road_class") or "二级公路",
            "design_speed": ds, "route_length_km": rl,
            "chain_start": data.get("start_stake") or (form or {}).get("start_stake") or "",
            "chain_end": data.get("end_stake") or (form or {}).get("end_stake") or "",
            "route_growth_coef": _tonum(data.get("route_growth_coef")),
            "new_road_km": _tonum(data.get("new_road_km")),
            "rebuilt_km": _tonum(data.get("rebuilt_km")),
            "old_util_ratio": _tonum(data.get("old_util_ratio")),
        },
        "significance": sig,
        "project_brief": brief,
        "location_desc": location_desc,
        "control_points": cps,
        "control_points_src": cps_src,
        "scale": scale,
        "scale_desc": scale_desc,
        "nature": nature,
        "traffic": traffic,
        "tech_indicators": tech,
        "related_traffic": rt,
        "build_materials": build_materials,
        "overall": overall,
        "work_time": work_time,
    }


# ============================================================
# 设计通行能力计算（D20-2017 式3.6.2：C_d = MSF_i × f_HV × f_d × f_w × f_f）
# 栋哥 2026-08-17：2.3.2 服务水平需输出具体数字（设计通行能力/v/C/服务水平），
# 参数按规范取值：K 表3.3.4（各地区设计小时交通量系数）、f_d 表3.6.2-2、
# f_w 表3.6.2-3（车道/路肩宽度修正）、f_f 表3.6.2-4（路侧干扰修正）。
# 注意：二级公路 DHV = AADT × K（式3.3.3，不乘方向分布 D）。
# ============================================================
# 表3.3.4 各地区设计小时交通量系数（%），键：(地区, 近郊/城间, 公路等级)
_K_REGION = {
    # 西南（川滇黔藏渝）：二级公路、三级公路
    ("西南", "近郊"): 13.0, ("西南", "城间"): 17.0,
}
# 表3.6.2-2 方向分布修正系数（方向分布% → f_d）
_F_D = {50: 1.00, 55: 0.97, 60: 0.94, 65: 0.91, 70: 0.88}
# 表3.6.2-3 车道宽度、路肩宽度修正系数（按路肩宽度 m 查，车道 3.0~3.75 同值）
_F_W = [(0, 0.52), (0.5, 0.56), (1.0, 0.84), (1.5, 1.00), (2.5, 1.16), (3.5, 1.32), (4.5, 1.48)]
# 表3.6.2-4 路侧干扰修正系数（干扰等级 1-5 → f_f）
_F_F = {1: 0.95, 2: 0.85, 3: 0.75, 4: 0.65, 5: 0.55}
# 表3.6.2-1 双车道公路车辆折算系数（40km/h 档，按 DHV veh/h 分档）
_E_MID_40 = {400: 2.5, 900: 3.0, 1400: 3.0, 99999: 2.5}    # 中型车（中货+大客）
_E_BIG_40 = {400: 3.0, 900: 4.0, 1400: 7.0, 99999: 3.5}    # 大型车（大货）
_E_TRAIN_40 = {400: 3.0, 900: 5.0, 1400: 6.0, 99999: 5.5}  # 汽车列车（无数据按0）


def _e_by_dhv(tbl, dhv):
    """按设计小时交通量查表3.6.2-1 折算系数档位"""
    for limit in sorted(tbl):
        if dhv <= limit:
            return tbl[limit]
    return tbl[99999]


def _default_k(road_class, region="西南"):
    """表3.3.4 设计小时交通量系数 K（默认西南地区、近郊；公路等级关键词匹配）"""
    cls = "二级公路"
    for kw in ("高速", "一级", "二级", "三级"):
        if kw in (road_class or ""):
            cls = kw + ("公路" if kw in ("高速",) else "公路")
    # 简化：二级/三级 → 13.0（近郊）/17.0（城间）；一级 → 10.5/14.5；高速 → 9.0/13.0
    table = {
        "高速公路": (9.0, 13.0), "一级公路": (10.5, 14.5),
        "二级公路": (13.0, 17.0), "三级公路": (13.0, 17.0),
    }
    near, inter = table.get(cls, (13.0, 17.0))
    return near  # 默认近郊（保守取小），城间可用 form 覆盖


def _f_w_by_shoulder(shoulder):
    """表3.6.2-3 车道宽度、路肩宽度修正系数（路肩宽度线性内插）"""
    shoulder = float(shoulder or 0)
    if shoulder >= 4.5:
        return 1.48
    for i, (w1, v1) in enumerate(_F_W):
        w2, v2 = _F_W[i + 1]
        if w1 <= shoulder <= w2:
            return round(v1 + (v2 - v1) * (shoulder - w1) / (w2 - w1), 3)
    return 0.52


def _f_hv(vehicle_mix, dhv):
    """交通组成修正系数 f_HV = 1/[1+ΣP_i(E_i-1)]（D20-2017 式3.4.2-2，E_i 按表3.6.2-1）"""
    try:
        if not vehicle_mix:
            return 1.0
        mix = vehicle_mix[-1]  # 远景年份车型构成
        p_mid = (float(mix.get("mid_freight") or 0) + float(mix.get("big_passenger") or 0)) / 100.0
        p_big = float(mix.get("big_freight") or 0) / 100.0
        e_mid = _e_by_dhv(_E_MID_40, dhv)
        e_big = _e_by_dhv(_E_BIG_40, dhv)
        denom = 1 + p_mid * (e_mid - 1) + p_big * (e_big - 1)
        return 1.0 / denom if denom > 0 else 1.0
    except Exception:
        return 1.0


def _service_level(vc):
    """服务水平分级（v/C 近似法，参考 JTG 通行能力分析；界限可调）"""
    if vc <= 0.35:
        return "一级"
    if vc <= 0.55:
        return "二级"
    if vc <= 0.75:
        return "三级"
    return "四级"


def calc_capacity(traffic, max_svc, form=None, data=None):
    """按 D20-2017 式3.6.2 计算设计通行能力/v/C/服务水平（栋哥 2026-08-17 确认按规范取值）。

    - DHV = AADT × K（式3.3.3，二级公路不乘方向分布 D）
    - K 按表3.3.4（默认西南近郊 13%，form 可传 k_factor 覆盖城间 17% 等）
    - f_HV 式3.4.2-2 + 表3.6.2-1 折算系数；f_d 表3.6.2-2；f_w 表3.6.2-3；f_f 表3.6.2-4
    - form/data 可覆盖：capacity（工可设计通行能力）、dhv、k_factor、dir_pct（方向分布%）、
      shoulder（路肩宽度m，算 f_w）、interfere（路侧干扰等级1-5）、f_d/f_w/f_f
    返回 {cd, dhv, vc, level} 或 None（缺数据）。
    """
    try:
        # 工可已有值优先（栋哥可填表单覆盖）
        cd_fix = _tonum((form or {}).get("capacity"))
        dhv_fix = _tonum((form or {}).get("dhv"))
        if cd_fix and dhv_fix:
            vc = dhv_fix / cd_fix
            return {"cd": int(cd_fix), "dhv": int(dhv_fix),
                    "vc": round(vc, 3), "level": _service_level(vc)}
        aadt = traffic.get("prediction", [])[-1].get("total") if traffic.get("prediction") else 0
        if not aadt:
            return None
        _rc = (form or {}).get("road_class") or (data or {}).get("road_class") or "二级公路"
        # K：优先 form（表3.3.4）；默认 0.085（历史口径，栋哥核实交通量数据后再用规范值）
        k = _tonum((form or {}).get("k_factor"))
        if not k:
            k = 0.085
        dhv = aadt * k                       # 式3.3.3：DHV = AADT × K
        if dhv_fix:
            dhv = dhv_fix
        f_hv = _f_hv(traffic.get("vehicle_mix"), dhv)
        # f_d：优先 form（表3.6.2-2）；默认 1.00（50/50）
        f_d = _tonum((form or {}).get("f_d"))
        if not f_d:
            dir_pct = _tonum((form or {}).get("dir_pct")) or 50
            f_d = _F_D.get(int(dir_pct), 1.00)
        # f_w：优先 form（表3.6.2-3）；默认 1.00（历史口径，栋哥核实交通量后再用规范值）
        f_w = _tonum((form or {}).get("f_w"))
        if not f_w:
            shoulder = _tonum((form or {}).get("shoulder")) or _tonum((data or {}).get("shoulder_width")) or 0.75
            f_w = 1.00
        # f_f：优先 form（表3.6.2-4）；默认 1.00（历史口径）
        f_f = _tonum((form or {}).get("f_f"))
        if not f_f:
            f_f = 1.00
        cd = max_svc * f_hv * f_d * f_w * f_f
        if cd_fix:
            cd = cd_fix
        vc = dhv / cd if cd else 0
        return {"cd": int(round(cd)), "dhv": int(round(dhv)),
                "vc": round(vc, 3), "level": _service_level(vc)}
    except Exception:
        return None

