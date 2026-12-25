# -*- coding: utf-8 -*-
"""Word 报告生成：md → docx，样式对齐通用模板

格式约定（对齐模板渲染效果）：
- 章标题（## ）：黑体 16pt 加粗，段前 24pt 段后 12pt
- 节标题（### ）：黑体 14pt 加粗
- 条标题（#### ）：黑体 13pt 加粗
- 目标题（#####）：黑体 12pt 加粗
- 正文：宋体 12pt（小四），首行缩进 2 字符（24pt），行距 1.5 倍，两端对齐
- 表格：Table Grid 边框，宋体 10.5pt（五号），表头加粗居中
- 封面：报告名称居中（二号黑体）
"""
import os
import re
import io
import shutil
import copy

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION, WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


def _set_font(run, cn_font="宋体", en_font="Times New Roman", size=12, bold=False, color=None):
    run.font.name = en_font
    run.font.size = Pt(size)
    run.font.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = rPr.makeelement(qn("w:rFonts"), {})
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), en_font)
    rFonts.set(qn("w:hAnsi"), en_font)
    rFonts.set(qn("w:eastAsia"), cn_font)
    if color:
        run.font.color.rgb = RGBColor(*color)


def _add_para(doc, text, style=None, align=None, indent_chars=0, size=12,
              cn_font="宋体", bold=False, space_before=0, space_after=0,
              line_spacing=1.5, color=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    if align:
        pf.alignment = align
    if indent_chars:
        # 首行缩进 N 字符（1 字符 ≈ 字号 pt）
        pf.first_line_indent = Pt(size * indent_chars)
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    if line_spacing:
        pf.line_spacing = line_spacing
    _add_runs(p, text, cn_font, size, bold, color)
    return p


def _md_inline_plain(text):
    """去行内格式标记只留文字（**粗体**/*斜体*/<u>下划线</u>）。
    用于不承载 run 级格式的出口（模板填充纯文本段、表格单元格等）——宁 plain 不漏标记。"""
    t = re.sub(r"\*\*(.+?)\*\*", r"\1", text)
    t = re.sub(r"\*([^*\n]+)\*", r"\1", t)
    t = re.sub(r"<u>(.*?)</u>", r"\1", t, flags=re.S)
    return t


_INLINE_SPLIT_RE = re.compile(r"(\*\*[^*]+\*\*|`[^`]+`|\*[^*\n]+\*|<u>.*?</u>)")


def _add_runs(p, text, cn_font="宋体", size=12, bold=False, color=None, _i=False, _u=False):
    """解析 **加粗**、*斜体*、<u>下划线</u> 与 `行内码` 标记（2026-12-03 扩展后两种，
    配合前端「选择正文」B/I/U 写回）。递归处理，允许组合（如斜体内含下划线）时
    标记也不外泄；仅命中的 run 显式写 bold/italic/underline，同 FR-加粗-1 按需写入。"""
    for seg in _INLINE_SPLIT_RE.split(text):
        if not seg:
            continue
        if seg.startswith("**") and seg.endswith("**"):
            _add_runs(p, seg[2:-2], cn_font, size, True, color, _i, _u)
        elif seg.startswith("`") and seg.endswith("`"):
            r = p.add_run(seg[1:-1])
            _set_font(r, cn_font, "Times New Roman", size, bold, color)
            if _i:
                r.font.italic = True
            if _u:
                r.font.underline = True
        elif seg.startswith("<u>") and seg.endswith("</u>"):
            _add_runs(p, seg[3:-4], cn_font, size, bold, color, _i, True)
        elif len(seg) > 2 and seg.startswith("*") and seg.endswith("*"):
            _add_runs(p, seg[1:-1], cn_font, size, bold, color, True, _u)
        else:
            r = p.add_run(seg)
            _set_font(r, cn_font, "Times New Roman", size, bold, color)
            if _i:
                r.font.italic = True
            if _u:
                r.font.underline = True
    return p


def _parse_md_table(block):
    """解析 md 表格块 → [[cell,...],...]"""
    rows = []
    for line in block:
        line = line.strip()
        if not line.startswith("|"):
            continue
        # 先保护转义竖线 \|（单元格内字面竖线，如 |Δv85|），拆分后再还原，
        # 否则会被误拆为多列（曾导致表4.1-5 渲染 7 列）
        body = line.strip("|").replace(r"\|", "\x00")
        cells = [c.strip().replace("\x00", "|") for c in body.split("|")]
        # 跳过分隔行 |---|
        if all(re.fullmatch(r":?-{2,}:?", c) for c in cells if c):
            continue
        rows.append([_md_inline_plain(c) for c in cells])
    return rows


def _add_table(doc, rows):
    """添加表格。

    注意：python-docx 的 add_table(rows=N) 一次性构建大表格（如 214 行 V85
    计算表，N×M 个单元格的 XML 树）在本机 lxml 下会 C 层崩溃（无 traceback 的
    静默退出）；改用 add_table(1行)+add_row() 逐行构建则稳定。完整数据全量输出。
    """
    ncols = max(len(r) for r in rows) if rows else 0
    if ncols == 0:
        return
    table = doc.add_table(rows=1, cols=ncols)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, row in enumerate(rows):
        if i > 0:
            table.add_row()
        for j in range(ncols):
            cell = table.cell(i, j)
            cell.text = ""
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            is_header = (i == 0)
            if is_header:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            text = row[j] if j < len(row) else ""
            r = p.add_run(text)
            _set_font(r, "宋体", "Times New Roman", 10.5, is_header)


def _heading(doc, text, level):
    specs = {1: (16, 24, 12), 2: (14, 18, 6), 3: (13, 12, 4), 4: (12, 8, 4), 5: (12, 6, 2)}
    size, before, after = specs.get(level, (12, 6, 2))
    p = doc.add_paragraph()
    try:
        p.style = doc.styles["Heading %d" % min(level, 9)]
    except KeyError:
        pass
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = 1.5
    r = p.add_run(text)
    _set_font(r, "黑体", "Times New Roman", size, True)
    return p


def markdown_to_docx(md_text, out_path, project_title="", cover_stage=""):
    """将 md 文本转换为 docx 并保存"""
    doc = Document()
    # 页面设置 A4
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.54)
    sec.bottom_margin = Cm(2.54)
    sec.left_margin = Cm(2.8)
    sec.right_margin = Cm(2.6)
    # 默认样式
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(12)
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

    lines = md_text.split("\n")
    i = 0
    in_table = False
    table_buf = []
    while i < len(lines):
        line = lines[i].rstrip()

        # 表格块
        if line.strip().startswith("|"):
            in_table = True
            table_buf.append(line)
            i += 1
            continue
        if in_table:
            rows = _parse_md_table(table_buf)
            if rows:
                _add_table(doc, rows)
            in_table = False
            table_buf = []
            continue

        s = line.strip()
        if not s:
            i += 1
            continue

        # 封面标题（首个 # 行）
        if s.startswith("# "):
            _heading(doc, s[2:].strip(), 1)
        elif s.startswith("## "):
            _heading(doc, s[3:].strip(), 2)
        elif s.startswith("### "):
            _heading(doc, s[4:].strip(), 3)
        elif s.startswith("#### "):
            _heading(doc, s[5:].strip(), 4)
        elif s.startswith("##### "):
            _heading(doc, s[6:].strip(), 5)
        elif s.startswith("> "):
            _add_para(doc, s[2:].strip(), size=10.5, space_after=4, color=(0x59, 0x59, 0x59))
        elif s.startswith("---") or s.startswith("***"):
            pass  # 分隔线
        elif s.startswith("- "):
            _add_para(doc, "• " + s[2:].strip(), indent_chars=2, size=12, space_after=3)
        elif re.match(r"^\d+\.\s", s):
            _add_para(doc, s, indent_chars=2, size=12, space_after=3)
        elif s.startswith("**") and s.endswith("**") and len(s) > 4 and "随文附图" in s:
            # 图表标题
            _add_para(doc, s.strip("*"), align=WD_ALIGN_PARAGRAPH.CENTER, size=10.5, bold=True, space_before=6, space_after=6)
        else:
            _add_para(doc, s, indent_chars=2, size=12, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=0)
        i += 1

    # 收尾表格
    if in_table and table_buf:
        rows = _parse_md_table(table_buf)
        if rows:
            _add_table(doc, rows)

    doc.save(out_path)
    return out_path


# ============================================================
# 模板基底生成（template_to_docx）
# 以 .docx 模板为基底：保留封面/页眉页脚/全部样式/页面设置，
# 删除正文占位骨架，按 12 章 md 重建正文（章→Heading 1 自动编号等）。
# 移植自 _tmp/merge_report/build_docx_v2.py（已验证）。
# ============================================================

def _tpl_parse_md(path):
    """解析单个分章 md → blocks: (type, payload)
    type: heading(level,text)/para/table/table_title/image_title/quote/formula"""
    with open(path, encoding="utf-8") as f:
        lines = f.read().splitlines()
    blocks = []
    i, n = 0, len(lines)
    while i < n:
        raw = lines[i]
        line = raw.strip()
        if line == "" or line == "---":
            i += 1
            continue
        m = re.match(r"^(#{2,6})\s+(.*)$", line)
        if m:
            level = len(m.group(1))
            text = re.sub(r"^\d+(\.\d+)*\s+", "", m.group(2).strip())
            # 【格式规则 FR-编号-2】标题文本去「（一）（二）」中文数字前缀：
            # 「内容（一）」样式自带自动编号 numId=2（(%1) chineseCounting），
            # md 文本若自带"（一）"前缀会与自动编号双重显示，必须剥离。
            # 同时用 content 标志记录（剥离后无法再用 startswith("（") 判断）。
            content = bool(re.match(r"^（[一二三四五六七八九十]+）", text))
            text = re.sub(r"^（[一二三四五六七八九十]+）\s*", "", text)
            blocks.append(("heading", (level, text, content)))
            i += 1
            continue
        if line.startswith("|"):
            tbl = []
            while i < n and lines[i].strip().startswith("|"):
                tbl.append(lines[i].strip())
                i += 1
            blocks.append(("table", tbl))
            continue
        if line.startswith("$$"):
            content = line[2:]
            if content.endswith("$$"):
                content = content[:-2]
            blocks.append(("formula", content.strip()))
            i += 1
            continue
        if line.startswith("**") and line.endswith("**") and len(line) < 90:
            inner = line[2:-2].strip()
            if re.match(r"^表\d", inner):
                # 【格式规则 FR-编号-3】表格标题去「表X.Y-Z」文本前缀：
                # 「表格标题」样式自带自动编号 numId=1 lvl5（"表%1.%2-%6"），
                # 保留文本前缀会双重编号（如"表2.1-1 表2.1-2 推荐线…"）。
                inner = re.sub(r"^表\d+(\.\d+)*-\d+\s*", "", inner)
                blocks.append(("table_title", inner))
                i += 1
                continue
            if re.match(r"^图\d", inner):
                # 【格式规则 FR-编号-4】图片标题去「图X.Y-Z」文本前缀（同表格标题，
                # 「图片标题」样式自动编号 numId=1 lvl4 "图%1.%2-%5 "）。
                inner = re.sub(r"^图\d+(\.\d+)*-\d+\s*", "", inner)
                blocks.append(("image_title", inner))
                i += 1
                continue
        if line.startswith(">"):
            blocks.append(("quote", re.sub(r"^>\s*", "", line).strip()))
            i += 1
            continue
        blocks.append(("para", raw.strip()))
        i += 1
    return blocks


def _tpl_clean_para(text):
    t = re.sub(r"^\d+\.\s+", "", text.strip())
    t = re.sub(r"^[-*]\s+", "", t)
    t = _md_inline_plain(t)  # 2026-12-03：原仅去 **，现同步去单 * 与 <u>（宁 plain 不漏标记）
    return re.sub(r"\s+", " ", t).strip()


def _tpl_parse_table(rows):
    data = []
    for r in rows:
        # 保护转义竖线 \|（单元格内字面竖线），拆分后还原（同 _parse_md_table）
        body = r.strip().strip("|").replace(r"\|", "\x00")
        cells = [c.strip().replace("\x00", "|") for c in body.split("|")]
        if all(re.match(r"^:?-{2,}:?$", c) for c in cells if c != ""):
            continue
        data.append([_md_inline_plain(c) for c in cells])
    return data


def _tpl_set_cell_text(cell, text, bold=False, align=None, size=10.5):
    cell.text = ""
    p = cell.paragraphs[0]
    if align:
        p.alignment = align
    run = p.add_run(text)
    # 【格式规则 FR-字体-1】不写 run 级 ascii/hAnsi 西文字体：模板 Normal 样式
    # rFonts ascii/hAnsi/cs 均为宋体（中英文同体），run 级强写 Times New Roman
    # 会导致西文/数字变体，破坏模板中西文同体约定。字号/加粗仍显式控制。
    run.font.size = Pt(size)
    run.font.bold = bold
    tcPr = cell._tc.get_or_add_tcPr()
    vAlign = OxmlElement("w:vAlign")
    vAlign.set(qn("w:val"), "center")
    tcPr.append(vAlign)


def _tpl_set_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement("w:" + edge)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "auto")
        borders.append(el)
    tblPr.append(borders)


def _cn_date(iso_text):
    """'2026年8月10日' → '二〇二六年八月十日'；'2026年7月' → '二〇二六年七月'；非该格式原样返回"""
    s = str(iso_text or "").strip()
    m = re.match(r"(\d{4})[年\-/](\d{1,2})(?:[月\-/](\d{1,2})日?)?", s)
    if not m:
        return s
    y, mo = int(m.group(1)), int(m.group(2))
    d = int(m.group(3)) if m.group(3) else None
    cn = "〇一二三四五六七八九"

    def num4(n):
        return "".join(cn[int(c)] for c in str(n))

    def small(n):
        if n == 0:
            return "〇"
        if n < 10:
            return cn[n]
        tens, ones = divmod(n, 10)
        t = "十" if tens == 1 else cn[tens] + "十"
        if ones:
            t += cn[ones]
        return t

    base = "%s年%s月" % (num4(y), small(mo))
    if d is not None:
        base += "%s日" % small(d)
    return base


def template_to_docx(md_files, out_path, tpl_path, project_name="", consultant="",
                     report_date="", design_stage="", project_no=""):
    """以 .docx 模板为基底生成报告。

    md_files: 按章节顺序的分章 md 文件路径列表（第1~12章）
    tpl_path: 模板 .docx 路径
    project_name/consultant: 项目名称/咨询单位，自动代入模板封面与页眉页脚
      （替换模板中的占位 token，如 G000PTXZZZZ / AAAAAAAAA；token 不存在时跳过）
    模板损坏/结构异常时抛出异常（调用方回退从零构建）。
    """
    shutil.copy(tpl_path, out_path)
    doc = Document(out_path)
    body = doc.element.body
    children = list(body)

    # 0. 项目信息代入：检测模板占位 token（项目名/单位/日期/项目号），
    #    替换封面、页眉页脚、正文残留。
    #    注意三个坑：①段落 w:t 常跨多 run（需段落级合并替换）
    #    ②PAGE 页码域内的 w:t 不能被合并（否则破坏域结构）
    #    ③封面文本框(txbxContent)中的 w:t 需单独处理（项目号）
    FLD = qn("w:fldChar")
    TXBX = qn("w:txbxContent")

    def _iter_paragraphs():
        for el in body.iter(qn("w:p")):
            yield el
        for sec in doc.sections:
            for hf in (sec.header, sec.footer):
                if hf is not None:
                    for el in hf._element.iter(qn("w:p")):
                        yield el

    def _in_txbx(t_el):
        p = t_el.getparent()
        while p is not None:
            if p.tag == TXBX:
                return True
            p = p.getparent()
        return False

    def _para_wts(p_el):
        """段落内非域、非文本框的 w:t（即段落正文 run）"""
        ts, in_field = [], False
        for el in p_el.iter():
            if el.tag == FLD:
                if el.get(qn("w:fldCharType")) == "begin":
                    in_field = True
                elif el.get(qn("w:fldCharType")) == "end":
                    in_field = False
            elif el.tag == qn("w:t") and not in_field and not _in_txbx(el):
                ts.append(el)
        return ts

    def _smart_replace(full, old, new):
        """替换 old→new，并去除 new 尾部与原文后缀的重叠（如 AAAAAAAAA+有限公司）"""
        idx = full.find(old)
        if idx < 0:
            return full
        prefix, suffix = full[:idx], full[idx + len(old):]
        overlap = 0
        for k in range(min(len(new), len(suffix)), 0, -1):
            if new[-k:] == suffix[:k]:
                overlap = k
                break
        return prefix + new + suffix[overlap:]

    def _sub(old, new):
        """段落级替换：合并段落正文 w:t，整体替换后写回首 run（跳过页码域/文本框）。
        去重用对象本身而非 id()：lxml 遍历中前序元素释放后内存地址被复用，
        id() 去重会漏掉后续段落。"""
        if not old or not new:
            return
        seen = set()
        for el in _iter_paragraphs():
            if el in seen:
                continue  # 共享页眉/页脚 part 被多节遍历，只处理一次
            seen.add(el)
            ts = _para_wts(el)
            if not ts:
                continue
            full = "".join(t.text or "" for t in ts)
            if old in full:
                replaced = _smart_replace(full, old, new)
                ts[0].text = replaced
                for t in ts[1:]:
                    t.text = ""

    def _first_para_el():
        for el in body.iterchildren():
            if el.tag == qn("w:p"):
                ts = _para_wts(el)
                if ts and any((t.text or "").strip() for t in ts):
                    return el, ts
        return None, None

    all_text = "".join(t.text or "" for t in body.iter(qn("w:t")))
    for sec in doc.sections:
        for hf in (sec.header, sec.footer):
            if hf is not None:
                all_text += "".join(t.text or "" for t in hf._element.iter(qn("w:t")))
    # 占位 token 检测：优先旧模板脱敏格式，回退常见新模板占位（如 XXX工程 / XXX公司 / XX年X月）
    m_name = (re.search(r"[A-Z]\d{2,4}[A-Z]{3,}", all_text) or
              re.search(r"[X×]{2,}工程", all_text))
    m_comp = (re.search(r"A{5,}", all_text) or
              re.search(r"[X×]{2,}公司", all_text))
    m_date = (re.search(r"二〇[〇一二三四五六七八九]{1,3}年[〇一二三四五六七八九]{1,2}月", all_text) or
              re.search(r"[X×]{1,2}年[X×]{1,2}月", all_text))
    m_stage = re.search(r"[X×]{2,}阶段", all_text)          # XX阶段（封面副标题）

    # 项目号：封面第一段中项目名前的数字串（如 260309）
    m_no = None
    if m_name:
        p_el0, _ = _first_para_el()
        if p_el0 is not None:
            full0 = "".join(t.text or "" for t in p_el0.iter(qn("w:t")))
            mm = re.search(r"\d{4,}" + re.escape(m_name.group(0)), full0)
            if mm:
                m_no = mm.group(0)[:-len(m_name.group(0))]

    if project_name and m_name:
        _sub(m_name.group(0), project_name)
    if consultant and m_comp:
        _sub(m_comp.group(0), consultant)
    if report_date and m_date:
        _sub(m_date.group(0), _cn_date(report_date))
    if design_stage and m_stage:
        _sub(m_stage.group(0), design_stage)
    # 项目号 → 提示文字"项目号"（封面第一段，含右上角文本框）；
    # 传入真实 project_no 时用其替换，否则保留"项目号"提示
    if m_no:
        p_el0, ts0 = _first_para_el()
        for tbx in body.iter(TXBX):
            # 判断该文本框是否嵌套在封面主标题 P0 内部：主标题内的项目号应清除，
            # 右上角独立项目号文本框才替换为真实 project_no / "项目号"提示。
            a = tbx.getparent()
            inside_p0 = False
            while a is not None:
                if a is p_el0:
                    inside_p0 = True
                    break
                a = a.getparent()
            if inside_p0:
                # 主标题行内嵌的项目号文本框（封面右上角项目号）：
                # 替换为真实 project_no / "项目号"提示，连续数字 run 合并为单个值。
                prev_was_num = False
                for t in tbx.iter(qn("w:t")):
                    if t.text and re.search(r"\d{4,}", t.text):
                        if prev_was_num:
                            t.text = re.sub(r"\d{4,}", "", t.text or "")
                        else:
                            new_val = project_no if project_no else "项目号"
                            t.text = re.sub(r"\d{4,}", new_val, t.text or "")
                            prev_was_num = True
                    else:
                        prev_was_num = False
                continue
            prev_was_num = False
            for t in tbx.iter(qn("w:t")):
                if t.text and re.search(r"\d{4,}", t.text):
                    if prev_was_num:
                        t.text = re.sub(r"\d{4,}", "", t.text or "")
                    else:
                        new_val = project_no if project_no else "项目号"
                        t.text = re.sub(r"\d{4,}", new_val, t.text or "")
                        prev_was_num = True
                else:
                    prev_was_num = False
        if p_el0 is not None and ts0:
            full0 = "".join(t.text or "" for t in ts0)
            if re.search(r"\d{4,}", full0):
                ts0[0].text = re.sub(r"\d{4,}", "", full0)
                for t in ts0[1:]:
                    t.text = ""

    # 1.4 模板正文页眉页脚引用探测：找第一个“default 引用且目标 part 非空”的
    #     header/footer（模板中正文节为 rId20/rId21，指向 header7/footer7.xml）。
    #     修复：原实现硬编码 rId14/rId17（模板封面节引用的空 part header4/footer5.xml），
    #     导致正文节页眉页脚空白（栋哥反馈“生成报告无页眉页脚”）。
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    part = doc.part

    def _nonempty_ref(sectprs, ref_tag):
        for sp in sectprs:
            for ref in sp.findall(qn(ref_tag)):
                if ref.get(qn("w:type")) != "default":
                    continue
                rid = ref.get(qn("r:id"))
                try:
                    tp = part.rels[rid].target_part
                except KeyError:
                    continue
                txt = "".join(t.text or "" for t in tp._element.iter(qn("w:t")))
                if txt.strip():
                    return rid
        return None

    _sectprs_all = list(body.iter(qn("w:sectPr")))
    hdr_rid = _nonempty_ref(_sectprs_all, "w:headerReference")
    ftr_rid = _nonempty_ref(_sectprs_all, "w:footerReference")

    # 1. 删除模板正文占位骨架（从 Heading1"概述"到 body 末尾 sectPr 前）
    start_el = None
    for el in children:
        if el.tag == qn("w:p"):
            pPr = el.find(qn("w:pPr"))
            if pPr is not None:
                ps = pPr.find(qn("w:pStyle"))
                if ps is not None and ps.get(qn("w:val")) == "1":
                    texts = el.findall(".//" + qn("w:t"))
                    if texts and texts[0].text and "概述" in texts[0].text:
                        start_el = el
                        break
    if start_el is None:
        raise RuntimeError('模板中未找到正文起始标题"概述"')
    end_sect = body.find(qn("w:sectPr"))
    to_remove = []
    started = False
    for el in children:
        if el is start_el:
            started = True
        if started:
            if el is end_sect:
                break
            to_remove.append(el)
    for el in to_remove:
        body.remove(el)

    # 2. 正文节：保留已有页眉页脚引用；缺失时用探测到的模板正文节引用补上
    sect = body.find(qn("w:sectPr"))
    has_header = any(r.get(qn("w:type")) == "default"
                     for r in sect.findall(qn("w:headerReference")))
    has_footer = any(r.get(qn("w:type")) == "default"
                     for r in sect.findall(qn("w:footerReference")))
    if not has_header and hdr_rid and part.rels[hdr_rid].reltype == RT.HEADER:
        hr = OxmlElement("w:headerReference")
        hr.set(qn("w:type"), "default")
        hr.set(qn("r:id"), hdr_rid)
        sect.insert(0, hr)
    if not has_footer and ftr_rid and part.rels[ftr_rid].reltype == RT.FOOTER:
        fr = OxmlElement("w:footerReference")
        fr.set(qn("w:type"), "default")
        fr.set(qn("r:id"), ftr_rid)
        sect.insert(0 if not has_header else 1, fr)

    # 3. 正文节强制 A4 纵向。
    #    模板 body 级 sectPr 可能为"第12章附件横向节"（如通用模版），
    #    删骨架后若不重置，第1~11章正文会继承横向方向（栋哥反馈的纸张方向异常）。
    pgSz = sect.find(qn("w:pgSz"))
    if pgSz is not None:
        pgSz.set(qn("w:w"), "11906")   # A4 纵向宽 (twips)
        pgSz.set(qn("w:h"), "16838")   # A4 纵向高 (twips)
        if pgSz.get(qn("w:orient")):
            del pgSz.attrib[qn("w:orient")]
    pgMar = sect.find(qn("w:pgMar"))
    if pgMar is not None:
        for attr, val in (("top", "1417"), ("right", "1701"), ("bottom", "1417"),
                          ("left", "1701"), ("header", "851"), ("footer", "992"), ("gutter", "0")):
            pgMar.set(qn("w:" + attr), val)

    # 4. 解析全部章节 md
    blocks = []
    for path in md_files:
        if not os.path.exists(path):
            raise RuntimeError("缺少章节文件: %s" % path)
        blocks.extend(_tpl_parse_md(path))

    def add_para(text, style_name=None, align=None, bold=False, italic=False,
                 first_line_indent=None, font_size=None, keep_next=False,
                 page_break_before=False, first_line_chars=None, num_id=None):
        p = doc.add_paragraph()
        if style_name:
            try:
                p.style = doc.styles[style_name]
            except KeyError:
                pass
        if align is not None:
            p.alignment = align
        if first_line_indent is not None:
            p.paragraph_format.first_line_indent = first_line_indent
        if first_line_chars is not None:
            # 【格式规则 FR-缩进-1】按字符数写首行缩进（模板正文 firstLineChars=200
            # firstLine=480，即 2 字符×12pt）：固定 Pt 值会因字号缩放产生偏差，
            # firstLineChars 由 Word 按当前字号自动换算，与模板一致。
            pPr = p._p.get_or_add_pPr()
            ind = pPr.find(qn("w:ind"))
            if ind is None:
                ind = OxmlElement("w:ind")
                pPr.append(ind)
            ind.set(qn("w:firstLineChars"), str(first_line_chars))
            # firstLine 为备用值（Word 优先用 firstLineChars 按字号换算）：
            # 2 字符 × 12pt × 20twips/pt = 480 twips（first_line_chars 以 100=1 字符计）
            ind.set(qn("w:firstLine"), str(int(first_line_chars * 2.4)))
        if keep_next:
            p.paragraph_format.keep_with_next = True
        if page_break_before:
            p.paragraph_format.page_break_before = True
        run = p.add_run(text)
        # 【格式规则 FR-加粗-1】仅当显式需要加粗/斜体时才写 run 级属性：
        # run.font.bold = False 会写入 <w:b w:val="0"/> 覆盖样式加粗（曾导致
        # Heading 1~4 章/节/条标题全部丢失加粗）。默认不写 → 完全继承样式。
        if bold is True:
            run.font.bold = True
        if italic is True:
            run.font.italic = True
        if font_size:
            run.font.size = Pt(font_size)
        # 【格式规则 FR-字体-2】不写 run 级 ascii/hAnsi 西文字体（同 FR-字体-1，
        # 模板正文/标题中西文均为宋体，run 级强写 Times New Roman 会破坏西文同体）。
        if num_id is not None:
            # 【格式规则 FR-编号-5】「内容（一）」段落显式 numPr 指向本章独立
            # numId：模板用多个 numId 指向同一 abstractNum 实现"每章从（一）重新
            # 计数"，若全文档共用样式 numId=2 会导致编号跨章连续增长。
            pPr = p._p.get_or_add_pPr()
            numPr = OxmlElement("w:numPr")
            ilvl = OxmlElement("w:ilvl")
            ilvl.set(qn("w:val"), "0")
            numIdEl = OxmlElement("w:numId")
            numIdEl.set(qn("w:val"), str(num_id))
            numPr.append(ilvl)
            numPr.append(numIdEl)
            spacing = pPr.find(qn("w:spacing"))
            if spacing is not None:
                spacing.addprevious(numPr)
            else:
                pPr.append(numPr)
        return p

    def _content_abstract_id(doc_):
        """返回「内容（一）」样式 numPr 指向的 abstractNumId（模板中为 11）"""
        try:
            st = doc_.styles["内容（一）"]
            numPr = st.element.find(qn("w:pPr") + "/" + qn("w:numPr"))
            if numPr is None:
                return None
            nid = numPr.find(qn("w:numId"))
            if nid is None:
                return None
            try:
                numbering = doc_.part.numbering_part.element
            except Exception:
                return None
            for num in numbering.findall(qn("w:num")):
                if num.get(qn("w:numId")) == nid.get(qn("w:val")):
                    an = num.find(qn("w:abstractNumId"))
                    return an.get(qn("w:val")) if an is not None else None
        except Exception:
            return None
        return None

    def _new_num_id(doc_, abstract_id):
        """在 numbering.xml 追加一个新 num 指向 abstract_id，返回新 numId。
        每个 num 实例独立计数 → 可实现编号按章/节重新开始。"""
        if abstract_id is None:
            return None
        try:
            numbering = doc_.part.numbering_part.element
            nums = numbering.findall(qn("w:num"))
            new_id = max((int(n.get(qn("w:numId")) or 0) for n in nums), default=0) + 1
            num = OxmlElement("w:num")
            num.set(qn("w:numId"), str(new_id))
            an = OxmlElement("w:abstractNumId")
            an.set(qn("w:val"), str(abstract_id))
            num.append(an)
            numbering.append(num)
            return new_id
        except Exception:
            return None

    def _make_cell(p, text, bold=False, center=False):
        """构建单元格内段落 XML：p → r → rPr(字号/加粗) → t"""
        r = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        # 字号 21 半磅 = 10.5pt（五号）；加粗仅表头/合并行
        sz = OxmlElement("w:sz")
        sz.set(qn("w:val"), "21")
        szCs = OxmlElement("w:szCs")
        szCs.set(qn("w:val"), "21")
        rPr.append(sz)
        rPr.append(szCs)
        if bold:
            b = OxmlElement("w:b")
            bCs = OxmlElement("w:bCs")
            rPr.append(b)
            rPr.append(bCs)
        r.append(rPr)
        t = OxmlElement("w:t")
        t.text = text or ""
        t.set(qn("xml:space"), "preserve")
        r.append(t)
        pPr = OxmlElement("w:pPr")
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:before"), "20")
        sp.set(qn("w:after"), "20")
        pPr.append(sp)
        if center:
            jc = OxmlElement("w:jc")
            jc.set(qn("w:val"), "center")
            pPr.append(jc)
        p.append(pPr)
        p.append(r)
        return p

    def add_table(data):
        """一次性构建表格 XML 树后整体 append（替代逐行 add_row）：
        大表（如第12章 214×12 V85 计算表）经 python-docx 的 add_table/add_row
        逐行挂树会在本机 lxml 下偶发 C 层崩溃（无 traceback 静默退出）；先在
        Python 堆内完整构建 <w:tbl> 元素树、最后一次性挂入 body，规避中间态
        树操作，稳定性显著提升。"""
        if not data:
            return
        n_cols = max(len(r) for r in data)
        tbl = OxmlElement("w:tbl")
        tblPr = OxmlElement("w:tblPr")
        # 【格式规则 FR-表格-1】套用模板「Table Grid」表格样式（styleId=af1，
        # 自带全边框 single sz=4），保留 tblStyle 与模板机制一致。
        ts = OxmlElement("w:tblStyle")
        ts.set(qn("w:val"), "af1")
        tblPr.append(ts)
        # 【格式规则 FR-表格-4】表格宽度随窗口/内容自动调整 + 全边框：
        # tblW=auto（Word 按窗口与内容自动缩放）、tblLayout=autofit
        # （列宽按文字内容自适应，不做固定列宽）。表格水平居中。
        tblW = OxmlElement("w:tblW")
        tblW.set(qn("w:type"), "auto")
        tblW.set(qn("w:w"), "0")
        tblPr.append(tblW)
        jc = OxmlElement("w:jc")
        jc.set(qn("w:val"), "center")
        tblPr.append(jc)
        layout = OxmlElement("w:tblLayout")
        layout.set(qn("w:type"), "autofit")
        tblPr.append(layout)
        # 【格式规则 FR-表格-4】全边框：六边 single sz=4（与模板 af1 样式
        # 边框一致），保证表格完整框线。
        borders = OxmlElement("w:tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            el = OxmlElement("w:" + edge)
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), "4")
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), "auto")
            borders.append(el)
        tblPr.append(borders)
        tbl.append(tblPr)
        # 【格式规则 FR-表格-4】tblGrid 按内容估算列宽（autofit 下 Word 会
        # 按实际文字宽度自适应微调）：每列宽 ≈ 该列最长单元格字符数 × 220
        # twips（五号汉字约 210~240 twips），下限 600、上限 4000。
        tblGrid = OxmlElement("w:tblGrid")
        for ci in range(n_cols):
            max_len = 1
            for row in data:
                if ci < len(row):
                    max_len = max(max_len, len(str(row[ci] or "")))
            w_twips = max(600, min(max_len * 220, 4000))
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(w_twips))
            tblGrid.append(gc)
        tbl.append(tblGrid)
        for ri, row in enumerate(data):
            tr = OxmlElement("w:tr")
            non_empty = [c for c in row if c != ""]
            if len(non_empty) == 1 and n_cols > 1:
                # 合并行（如表格分隔标题行）：gridSpan 跨全部列，居中加粗
                tc = OxmlElement("w:tc")
                tcPr = OxmlElement("w:tcPr")
                gs = OxmlElement("w:gridSpan")
                gs.set(qn("w:val"), str(n_cols))
                va = OxmlElement("w:vAlign")
                va.set(qn("w:val"), "center")
                tcPr.append(gs)
                tcPr.append(va)
                tc.append(tcPr)
                p = OxmlElement("w:p")
                _make_cell(p, row[0], bold=True, center=True)
                tc.append(p)
                tr.append(tc)
            else:
                for ci in range(n_cols):
                    tc = OxmlElement("w:tc")
                    tcPr = OxmlElement("w:tcPr")
                    va = OxmlElement("w:vAlign")
                    va.set(qn("w:val"), "center")
                    tcPr.append(va)
                    tc.append(tcPr)
                    p = OxmlElement("w:p")
                    text = row[ci] if ci < len(row) else ""
                    _make_cell(p, text, bold=(ri == 0))
                    tc.append(p)
                    tr.append(tc)
            tbl.append(tr)
        # 【格式规则 FR-表格-3】表格必须插入 body 级 sectPr 之前：
        # body.append(tbl) 会把表格追加到 sectPr 之后（OOXML 要求 sectPr 为 body
        # 最后一个元素），Word 会忽略/异常显示其后的全部表格（曾致 59 个表格
        # 全部"消失"）。python-docx 的 add_paragraph 内部自动插到 sectPr 前，
        # 手动构建的 tbl 必须同样处理。
        body = doc.element.body
        sectPr = body.find(qn("w:sectPr"))
        if sectPr is not None:
            sectPr.addprevious(tbl)
        else:
            body.append(tbl)

    # 4. 重建正文
    in_ch12 = False
    n_head1 = 0
    # 【格式规则 FR-编号-5】每章独立「内容（一）」编号：章切换时创建新 numId
    # 指向「内容（一）」样式的 abstractNum（模板用多 numId 实现每章从（一）重计）。
    content_abstract_id = _content_abstract_id(doc)
    cur_ch_num = _new_num_id(doc, content_abstract_id) if content_abstract_id else None

    for typ, payload in blocks:
        if typ == "heading":
            level, text, content = payload
            if level == 2:
                if text.startswith("12") or text.startswith("附表"):
                    # 第12章：插入横向节（由分节符分页，不需 pageBreakBefore）
                    sec = doc.add_section(WD_SECTION.NEW_PAGE)
                    sec.orientation = WD_ORIENT.LANDSCAPE
                    w, h = sec.page_width, sec.page_height
                    sec.page_width, sec.page_height = h, w
                    sec.top_margin = Cm(2.54)
                    sec.bottom_margin = Cm(2.54)
                    sec.left_margin = Cm(3.0)
                    sec.right_margin = Cm(3.0)
                    in_ch12 = True
                    add_para(text, style_name="Heading 1", keep_next=True)
                    n_head1 += 1
                    continue
                # 【格式规则 FR-分节-1】章标题：每章独立节（对齐模板 26 节结构）。
                # 第1章已在正文节（body 级 sectPr），第2~11章章标题前插入
                # NEW_PAGE 分节符，由分节符分页（不再用 pageBreakBefore）。
                if n_head1 > 0:
                    doc.add_section(WD_SECTION.NEW_PAGE)
                    if content_abstract_id:
                        cur_ch_num = _new_num_id(doc, content_abstract_id)
                add_para(text, style_name="Heading 1", keep_next=True)
                n_head1 += 1
            elif level == 3:
                add_para(text, style_name=("内容（一）" if content else "Heading 2"),
                         keep_next=not content, num_id=(cur_ch_num if content else None))
            elif level == 4:
                add_para(text, style_name=("内容（一）" if content else "Heading 3"),
                         keep_next=not content, num_id=(cur_ch_num if content else None))
            elif level == 5:
                add_para(text, style_name=("内容（一）" if content else "Heading 4"),
                         keep_next=not content, num_id=(cur_ch_num if content else None))
            else:
                add_para(text, style_name="内容（一）", num_id=cur_ch_num)
            continue
        if typ == "table_title":
            add_para(payload, style_name="表格标题", align=WD_ALIGN_PARAGRAPH.CENTER,
                     keep_next=True)
            continue
        if typ == "image_title":
            add_para(payload, style_name="图片标题", align=WD_ALIGN_PARAGRAPH.CENTER)
            continue
        if typ == "quote":
            add_para(payload, style_name="Body Text", italic=True)
            continue
        if typ == "formula":
            add_para(payload, style_name="Body Text", align=WD_ALIGN_PARAGRAPH.CENTER)
            continue
        if typ == "table":
            add_table(_tpl_parse_table(payload))
            continue
        if typ == "para":
            t = _tpl_clean_para(payload)
            if not t:
                continue
            if re.match(r"^（式\d", t):
                add_para(t, style_name="Body Text", align=WD_ALIGN_PARAGRAPH.CENTER)
                continue
            if t.startswith("注："):
                add_para(t, align=WD_ALIGN_PARAGRAPH.LEFT, font_size=9)
                continue
            # 【格式规则 FR-缩进-2】正文段落：2 字符首行缩进（对齐模板 firstLineChars=200）
            add_para(t, style_name="Normal", first_line_chars=200, font_size=12)
            continue

    doc.save(out_path)
    return out_path


# ============================================================
# 模板填空法合成（template_fill_docx）
# 栋哥方案（2026-08-12）：保留模板正文骨架（规范性文字/表格/标题原样），
# 仅将红色标记位置（【请填写X】提示段落、表格内 ？单元格）替换为 md 个性化内容。
# 决策：D1-A 语义映射（红字段落所在节标题 → md 同名节）、D2-A 模板框架为准、
# D3-A 动态行数表保留表头+数据行套样式重建。
# template_to_docx（骨架删除重建法）保留作为异常回退。
# ============================================================
_FILL_RED_COLORS = ("FF0000", "EE0000", "C00000", "E00000", "F00000", "ED1C24")


def _is_red_run(r_el):
    rPr = r_el.find(qn("w:rPr"))
    if rPr is None:
        return False
    col = rPr.find(qn("w:color"))
    if col is None:
        return False
    return (col.get(qn("w:val")) or "").upper() in _FILL_RED_COLORS


def _para_red_text(p_el):
    out = []
    for r in p_el.iter(qn("w:r")):
        if _is_red_run(r):
            out.append("".join(t.text or "" for t in r.iter(qn("w:t"))))
    return "".join(out)


def _para_text(p_el):
    return "".join(t.text or "" for t in p_el.iter(qn("w:t")))


def _red_rpr_in(el):
    """取 el 范围内红色 run 的「主体样式」rPr 深拷贝，作为填充文字的字形基准。

    通用版：el 可以是段落 w:p、单元格 w:tc、整张表 w:tbl 等任意容器。
    递归遍历时跳过 w:pPr 子树——段落标记 rPr 里也可能带 color，
    若不排除会把"段落标记红"误当成"正文红"（2026-09-01 踩过，导致 206 处全误判）。

    背景（2026-09-01 栋哥要求）：模板红字并非单一格式——提示框【】常用 FF0000，
    提示语与示例正文多为 EE0000，两者常混排在同一段落（如模板 P195/P246/P253）。
    若硬编码 FF0000，会把本该 EE0000 的正文改成 FF0000。

    判据：按颜色分组汇总字符数，取总字符数最多的那一色为主体样式
    （【】仅 1~2 字，累计必被正文压过）。同色内取最长 run 的 rPr 作字形样本。
    注意不能改用"单个最长 run"——模板 P253 中 FF0000 的"请填写…核查情况，"（21 字）
    长于任何单个 EE0000 run，但 EE0000 才是正文主体（累计 85 字）。
    返回 None 表示该范围无红色 run（此时由调用方决定回退行为）。
    """
    stat = {}  # 颜色 -> [累计字符数, 单 run 最大字符数, rPr 样本]

    def scan(node):
        for c in node:
            if c.tag == qn("w:pPr"):
                continue
            if c.tag == qn("w:r"):
                if _is_red_run(c):
                    rPr = c.find(qn("w:rPr"))
                    col = (rPr.find(qn("w:color")).get(qn("w:val")) or "").upper()
                    n = sum(len(t.text or "") for t in c.iter(qn("w:t")))
                    cur = stat.get(col)
                    if cur is None:
                        stat[col] = [n, n, copy.deepcopy(rPr)]
                    else:
                        cur[0] += n
                        if n > cur[1]:
                            cur[1] = n
                            cur[2] = copy.deepcopy(rPr)
            else:
                scan(c)

    scan(el)
    if not stat:
        return None
    col = max(stat.items(), key=lambda kv: (kv[1][0], kv[1][1]))[0]
    return stat[col][2]


def _replace_para_content(p_el, new_text, keep_red=True):
    """保留段落 pPr（样式/缩进/对齐），重建 run 写入 new_text。

    keep_red=True（默认，2026-09-01 起）：填充文字沿用模板原红字样式——
    直接继承模板该段「字符数最多的红色 run」的 rPr（颜色值/字号/字形/加粗全保留），
    仅在模板段无红色 run 时才回退构造 FF0000 加粗。
    此前实现为硬编码 FF0000+加粗，导致：①EE0000 正文被改成 FF0000；
    ②keep_red=False 的调用点把填充文字写成黑字——均与「保持模板红字」要求相悖。

    多段文本（\\n 分隔）以 w:br 换行写入同一段落——w:t 内直接放 \\n 会被 Word
    当作空格/忽略，必须用显式换行符才能正常分段显示。"""
    src_rPr = _red_rpr_in(p_el)  # 必须在清空 run 之前取样
    for child in list(p_el):
        if child.tag != qn("w:pPr"):
            p_el.remove(child)
    segments = (new_text or "").split("\n")
    r = OxmlElement("w:r")
    if keep_red and src_rPr is not None:
        rPr = src_rPr
    else:
        rPr = OxmlElement("w:rPr")
        rF = OxmlElement("w:rFonts")
        rF.set(qn("w:hint"), "eastAsia")
        rPr.append(rF)
        if keep_red:
            # 模板段无红色 run（理论上不会走到）：回退标准红字样式
            col = OxmlElement("w:color")
            col.set(qn("w:val"), "FF0000")
            b = OxmlElement("w:b")
            rPr.append(col)
            rPr.append(b)
    r.append(rPr)
    for i, seg in enumerate(segments):
        if i > 0:
            br = OxmlElement("w:br")
            r.append(br)
        if seg:
            t = OxmlElement("w:t")
            t.text = seg
            t.set(qn("xml:space"), "preserve")
            r.append(t)
    p_el.append(r)


def _parse_md_sections(md_files):
    """解析 12 章 md → [{no, title, sections:{节标题:内容}, tables:[{title, rows}]}]
    节标题取 ###~######（章下各级节/条），内容为该标题下至下一同级标题前的段落。"""
    chapters = []
    for path in md_files:
        with open(path, encoding="utf-8") as f:
            text = f.read()
        m = re.match(r"^##\s*(?:(\d+)\s*)?(.+)$", text, re.M)
        no = int(m.group(1)) if (m and m.group(1)) else None
        ch_title = m.group(2).strip() if m else os.path.basename(path)
        sections = {}
        # 2026-09-07：同名子节（如第5章小型车/大型车下都有「（一）固有横净距」）此前
        # 后者直接覆盖前者 → 前一个同名节的 md 内容在合成层永久丢失，表现为模板提示词
        # 【请填写…】原样残留。改为对第 2 次及以后出现的同名节追加 __2/__3 后缀，
        # _FILL_MAP_PARA 可显式指定取第几个同名节。唯一名不受影响（向后兼容）。
        _dup = {}
        cur_title, cur_buf = None, []
        def flush():
            if cur_title:
                clean = []
                for l in cur_buf:
                    ls = l.strip()
                    if (ls.startswith("|") or ls.startswith("**表") or ls.startswith("**图")
                            or ls.startswith("注：") or ls.startswith("注:")
                            or ls.startswith("【图") or ls.startswith("【表")
                            or "随文附图" in ls):
                        # "随文附图"为 md 预览图注占位说明（如"（项目区位图，随文附图）"），
                        # docx 由模板图注承载，填充时过滤避免正文段尾出现图注文字。
                        # 2026-09-01 追加 【图】/【表】：第8章 md 的图注写作
                        # 「【图8.4-1 隧道建筑限界图】」（方括号），此前只认 `**图` 开头
                        # → 未过滤 → 图注串进正文（"…如下图所示：【图8.4-1 …】经核查…"）。
                        # 两种写法都要拦：技能层输出 `**图X**`，部分章节用 `【图X】`。
                        continue
                    clean.append(_md_inline_plain(l).rstrip())
                key = cur_title
                if key in sections:
                    _dup[key] = _dup.get(key, 1) + 1
                    key = "%s__%d" % (cur_title, _dup[key])
                sections[key] = "\n".join(clean).strip()
                # 2026-12-01 md 标题编号兼容：分章 md 的节标题现带「N.N(.N).」编号前缀，
                # 而 _FILL_MAP/_FILL_MAP_PARA 的键仍是裸标题文本（如「（一）线形条件」）。
                # 为带编号标题补注册剥编号别名（同内容），裸标题匹配继续命中；
                # 原样键优先，别名不覆盖已有键。
                _bare = re.sub(r"^\d+(?:\.\d+)*\.?\s*", "", key).strip()
                if _bare and _bare != key and _bare not in sections:
                    sections[_bare] = sections[key]
        for ln in text.split("\n"):
            hm = re.match(r"^(#{3,6})\s+(.*)$", ln.strip())
            if hm:
                flush()
                cur_title = hm.group(2).strip()
                cur_buf = []
            elif cur_title:
                cur_buf.append(ln)
        flush()
        tables = []
        lines = text.split("\n")
        i = 0
        # 第一阶段：扫所有 **表X.X-X** 标记的表
        marked_lines = set()
        while i < len(lines):
            s = lines[i].strip()
            if s.startswith("**表") and not s.startswith("**图"):
                title = s.strip("*").strip()
                j = i + 1
                rows = []
                while j < len(lines):
                    ls = lines[j].strip()
                    if ls.startswith("|"):
                        rows.append(ls)
                    elif ls == "" and not rows:
                        pass
                    else:
                        break
                    j += 1
                parsed = _parse_md_table(rows)
                if parsed:
                    tables.append({"title": title, "rows": parsed})
                for k in range(i, j):
                    marked_lines.add(k)
                i = j
            else:
                i += 1
        # 第二阶段：扫无标题的 | 表（栋哥 2026-08-13 反馈：第7章桥梁表无**表X.X-X** 标记）
        #   用前一段非表段落前 25 字作为标题
        i = 0
        while i < len(lines):
            if i in marked_lines or not lines[i].lstrip().startswith("|"):
                i += 1
                continue
            # 找表起始：向上找最近的非空段落
            title = None
            for k in range(i - 1, -1, -1):
                if k in marked_lines:
                    break
                pk = lines[k].strip()
                if pk and not pk.startswith("|") and not pk.startswith("**表"):
                    title = pk[:25]
                    break
            if not title:
                title = f"表{len(tables) + 1}"
            # 收集行
            j = i
            rows = []
            while j < len(lines):
                ls = lines[j].strip()
                if ls.startswith("|"):
                    rows.append(ls)
                elif ls == "" and not rows:
                    pass
                else:
                    break
                j += 1
            parsed = _parse_md_table(rows)
            if parsed:
                tables.append({"title": title, "rows": parsed})
            i = j
        chapters.append({"no": no, "title": ch_title, "sections": sections, "tables": tables})
    return chapters


def _find_chapter(chapters, title):
    for ch in chapters:
        if ch["title"] and (title in ch["title"] or ch["title"] in title):
            return ch
    return None


def _semantic_match(ch, hint):
    """红字提示语义 → md 章内最相关节内容。
    按提示关键词（起终点/路线走向/建设里程/必要性…）在节标题+内容中打分，
    命中最高分节；无匹配返回 None（保留红字，宁缺勿错）。"""
    kws = [k for k in re.split(r"[，。、；：\s]", hint) if 2 <= len(k) <= 14]
    stop = {"请填写", "请概述", "请补充", "请提供", "项目", "并说明", "以及", "及其",
            "主要", "有关", "进行", "应重点"}
    kws = [k for k in kws if k not in stop and not k.startswith(("请", "并"))]
    if not kws:
        return None
    best, best_score = None, 0
    for title, content in ch["sections"].items():
        if not content or len(content) < 5:
            continue
        hay = title + " " + content[:400]
        score = sum(len(k) for k in kws if k in hay)
        if score > best_score:
            best, best_score = content, score
    return best if best_score >= 6 else None


# 红字提示 → md 节标题 显式映射表（D1-A 语义映射；红字提示包含关键词 → 目标节）
_FILL_MAP = [
    ("概述", "路网中的定位", "项目建设意义"),
    ("概述", "必要性", "项目建设意义"),
    ("概述", "起止时间", "工作时间"),
    ("建设项目概况", "起终点", "项目区位"),
    ("建设项目概况", "控制点", "主要控制点"),
    ("建设项目概况", "建设规模", "主要工程规模"),
    ("建设项目概况", "地理位置", "地理位置"),
    ("建设项目概况", "地形地貌", "地形地貌"),
    ("建设项目概况", "气候", "气象"),
    ("建设项目概况", "地表水", "地表水"),
    ("建设项目概况", "地质构造", "地质条件"),
    ("建设项目概况", "交通量调查", "交通量"),
    ("建设项目概况", "铁路、航空", "沿线筑路材料及水电等建设条件"),
    ("建设项目概况", "铁路、航空", "（一）铁路、航空"),
    ("总体评价", "项目特点", "项目特点分析"),
    ("总体评价", "初步设计阶段", "初步设计阶段相关意见执行情况"),
    ("总体评价", "对外验收", "对外验收意见的执行情况"),
    # 2026-09-01 修复：删 _FILL_MAP("路线","长直线","长直线") 整节映射，
    # 改用 _FILL_MAP_PARA 段落级精确映射（见上方 5.1.1 节两条）。
    # 原因：节级映射会让模板表前 P243 和表后 P246 两个红字段都拿到 md 节整段内容，
    # 经核查…+本项目设计速度…用 w:br 拼进同段 → 视觉上"前 1 段 + 后 1 段"重复。
    # 2026-09-07 修复（栋哥核查 5.1.2）：删下面两条节级映射，改用 _FILL_MAP_PARA 段落级
    # 精确映射（见 5.1.2 平曲线半径两条）。
    #   ① ("路线","平曲线设计按设计速度核查","（一）按设计速度核查")
    #      → 填进模板 idx271 的是 md 该节**整节**（idx0 引出句 + idx1/2 数据 + idx3 结论），
    #        其中 idx0「根据《公路路线设计规范》（JTG D20—2017），圆曲线最小半径值应符合
    #        下表所示的取值。」与模板 idx267 已有黑字引出句重复 → 报告里凭空多一段。
    #   ② ("路线","平曲线半径","（二）按运行速度核查")
    #      → 同理，模板 idx285 被填入整节（idx0 结论 + idx1 详细桩号罗列 + idx2 建议），
    #        既与 idx288/289 两段重复，又违反该提示词明文要求「不必详细罗列…桩号信息」。
    # 2026-09-07 修复（栋哥核查 5.2 视距节）：删下面四条节级映射，改用 _FILL_MAP_PARA
    # 段落级精确映射（见 _FILL_MAP_PARA "5.2 视距核查"区 8 条）。原因同 5.1.1/5.1.2：
    #   ① 节级映射把 md 整节（表前结论+表后建议）同时塞进模板表前/表后两个红字段 →
    #      表前表后同文重复（小型车/会车/超车均中招）。
    #   ② ("路线","大型车停车视距","（四）停车视距核查") 的 md 节名配错——「（四）停车
    #      视距核查」是**小型车**下的节（大型车真节为「（二）停车视距核查」），导致大型车
    #      表前/表后被填成小型车整节内容。
    #   ("路线", "小型车停车视距", "（三）停车视距")      ← 已删：该节内容（公式引出）与
    #   ("路线", "大型车停车视距", "（四）停车视距核查")  ←   模板固有黑字重复，本不该填
    #   ("路线", "会车视距", "（二）会车视距核查")        ← 已删
    #   ("路线", "超车视距", "（二）超车视距核查")        ← 已删
    ("路侧", "填挖方", "路侧安全净区"),
    ("路侧", "护栏设置", "净空区内的护栏设置"),
    ("桥梁", "速度协调性", "速度协调性评价"),
    ("桥梁", "线形设计", "线形设计"),
    ("桥梁", "横断面", "桥梁横断面设计"),
    ("桥梁", "护栏", "桥梁护栏"),
    ("隧道", "线形一致性", "线形一致性"),
    ("隧道", "洞口竖曲线", "洞口竖曲线"),
    ("隧道", "横断面尺寸", "横断面尺寸"),
    ("隧道", "衔接过渡", "隧道横断面衔接过渡"),
    ("隧道", "隧道视距", "隧道视距"),
    ("隧道", "洞口朝向", "洞口朝向"),
    ("隧道", "洞门形式", "洞门形式"),
    # ---- 2026-09-01 体检补充：第 7~10 章此前严重缺映射（第 9/10 章一条都没有），
    # 导致 7 处【请填写…】提示词原封不动留在正文。md 数据齐全，纯缺显式映射。
    # 共同特征：【】内无标点分隔（如「（桥梁名称、起讫桩号、跨径组合、桥梁全长）」），
    # _semantic_match 按 [，。、；：\s] 切分后整串 >14 字被长度过滤 → kws 为空 →
    # 返回 None。已验证：单给 _semantic_match 补分隔符救不了（打分仍 <6 阈值），
    # 只能走显式映射。
    ("桥梁", "桥梁概况", "桥梁概况"),
    # 第10章三个四级子节（md 用 #### （一）/（二）/（三）），模板各一条提示段
    ("交通工程", "线形总体情况", "（一）线形条件"),
    ("交通工程", "特征年交通量", "（二）交通量及交通组成"),
    ("交通工程", "运行速度分析结论", "（三）运行速度"),
]

# 提示型红字段落 → md 指定节的**指定段落**（段落级；4 元组）
# 背景（2026-08-28 P1）：第4章 4.2/4.3/4.4 有多条提示段落在同一 md 节内，
# 若按节粒度填充会被填成同一整节内容（4 条提示重复相同 4 段文字）。
# 故对这类"一节多提示"场景按段落序号精确取值。
# 格式：(章关键词, 提示关键词, 节标题, 段落序号)  段落序号越界则跳过（宁缺勿错）
#
# ⚠️ 顺序敏感：按列表顺序取首个 `hint_kw in hint` 命中项，故"提示文字自身包含
# 别的规则关键词"的规则必须排在前面，否则会被截胡。两处已知交叉：
#   · 4.4「根据运行速度预测结果…下行方向小型车保持在？km/h…」含"下行方向小型车"
#     → 必须排在 4.2「下行方向小型车」之前，否则被误填为下行方向结论段。
#   · 4.3「对表4.3-1 …本项目上行/下行方向小/大型车运行速度与设计速度协调性不良…」
#     含"运行速度与设计速度协调性不良" → 必须排在 4.4 该规则之前。
_FILL_MAP_PARA = [
    # ---- 5.1.1 直线长度（表5.1-1 表前+表后两段，模板两个红字段各自精确取一段）----
    # 2026-09-01 修复：原 _FILL_MAP("路线","长直线","长直线") 整节映射会让模板表前 P243
    # 和表后 P246 两个红字段各自被填入 md"长直线"节整节内容（经核查…+本项目设计速度…
    # 用 w:br 拼进同一段），渲染出来就是"前 1 段 + 后 1 段"重复两段。改为 PARA 精确
    # 分段：表前取节段 0、表后取节段 1。hint_kw 选用两边互不交叉的子串防误配。
    # ⚠️ keep_red 一律 True（2026-09-01 栋哥明确要求）：所有填充文字必须保持模板
    # 定义的红字样式，颜色值/字号/字形与模板原红字完全一致，不得转黑或改用其他色。
    # 曾在此设 False（把评价结论写成黑字正文），已按上述要求全部改回。
    ("路线", "长直线情况，核查结论", "长直线", ("全线共计", 0), True),
    ("路线", "直线长度不宜大于", "长直线", ("直线长度不宜大于", 1), True),
    # ---- 5.1.1 直线长度（表5.1-2/5.1-3 表后评价总结段，模板提示词"总结文字可参考"）----
    # 2026-09-14：ch5 结论句改为「同向曲线间**夹短直线**有N处不满足要求，反向曲线间**夹短直线**有M处…」
    #   （规则：曲线间直线长度计算不含直线长度为0的交点），原锚点
    #   "不满足要求，反向曲线间直线长度有"（含"直线长度"）已不再命中 → 同步收紧为
    #   "处不满足要求，反向曲线间"（两个分支句式均含；节内引句因写作
    #   "…不满足240m（6Vd）的要求，反向曲线间…"故不会误命中）。
    ("路线", "总结文字可参考", "短直线",
     ("处不满足要求，反向曲线间", "不满足要求，反向曲线间直线长度有",
      "短直线长度满足规范要求",
      "曲线间直线长度按规范要求执行", 1), True),
    # ---- 5.1.2 平曲线半径（2026-09-07 栋哥核查：模板多出一段引出句 → 改段落级映射）----
    # 模板 idx271「【请填写本项目平曲线设计按设计速度核查情况…】」→ md「（一）按设计速度核查」
    #   节内结论句（与提示词示例逐字对应）。
    #   ⚠ idx0 是引出句「根据《公路路线设计规范》（JTG D20—2017），圆曲线最小半径值应符合
    #   下表所示的取值。」——模板 idx267 已有同义黑字引出句，故不可取 0，也不可走节级。
    # md 侧（一）节段落序（增删段落须同步核对）：
    #   idx0 引出句 / [表5.1-4 + 两条"注：" 均被 _parse_md_sections 过滤]
    #   idx1 平曲线最小半径 / idx2 回头曲线最小半径 / idx3 经核查…均满足规范要求
    # 2026-09-08 改锚定取段（栋哥核查"修改是否同步到网页端"时发现）：
    #   固定 idx3 会**跨项目漂移**——村道改扩建项目无回头曲线，该节只有 3 段，
    #   结论句落在 idx2，idx3 越界 → 模板提示词【请填写…】原样残留（实测 25 处残留之一）。
    #   锚点用"经核查"：本节内仅结论句含之，引出句与半径描述句均不含，两项目均已验。
    #   （其余条目暂保留 int 序号，待逐条验证后再批量迁移为锚定。）
    ("路线", "平曲线设计按设计速度核查", "（一）按设计速度核查", "经核查", True),
    # 模板 idx285「【请填写本项目平曲线半径核查情况，但不必详细罗列…桩号信息…】」
    #   → md「（二）按运行速度核查」节内 idx0（"…核查结果见下表："收尾，不含桩号）。
    #   ⚠ 不可取 idx1/idx2 —— idx1 是表后「分布特征+原因」、idx2 是建议段，
    #     填进表前会与下方 idx288/idx289 重复（2026-09-07 实测踩过）。
    # md 侧（二）节段落序：idx0 核查结论 / idx1 分布特征+原因 / idx2 建议
    ("路线", "平曲线半径核查情况", "（二）按运行速度核查", ("设计超高按", 0), True),
    # 模板 idx743「【请总结平曲线半径不满足运行速度要求路段的分布特征及主要原因…】」（表5.1-6 表后段）
    #   → md「（二）按运行速度核查」节表后「分布特征+原因」句（2026-09-09 修 N2/P1）。
    #   此前该模板段**无映射、也无源**，村道等 0 处不满足的项目提示词整段残留（产物 idx1768）。
    #   根因在技能层：ch5 只有 `if bad_r:` 分支输出该句，0 处不满足时整段不输出。
    #   已同步在 ch5 补 else 分支（句式照模板示例「除回头曲线外共有？条…」）。
    #   锚点候选链：新 else 分支句首「除回头曲线外共有」；有不满路段时走原分支（句含
    #   「主要是由于这些路段」）。⚠ 不可取 idx/「经核查」——节内 idx0 已给表前段用过。
    ("路线", "分布特征及主要原因", "（二）按运行速度核查",
     ("除回头曲线外共有", "主要是由于这些路段"), True),
    # ---- 5.1.7 回头曲线线形 / 5.3.1 最大纵坡（2026-09-07 栋哥核查 5.1.2 时连带发现）----
    # 这两处模板提示段此前无任何显式映射，靠 _semantic_match 打分兜底；而 md「（一）按设计速度
    # 核查」节内高频出现"回头曲线""最小半径"等词 → 打分胜出，两个提示段都被填成该节**整节**
    # 内容（含引出句），表现为：回头曲线技术指标表后、最大纵坡节后各多出一段平曲线半径的话。
    # 改显式段落级映射，各取本节结论句。
    # md 侧段落序（已逐段核对）：
    #   （二）回头曲线线形：idx0 规范条文 / [表5.1-13、表5.1-14 过滤] / idx1 经核查…视距良好
    #   （二）最大纵坡：[表5.3-1 过滤] / idx0 经核查，最大纵坡7.0%… / idx1 最短坡长
    ("路线", "回头曲线技术指标的核查情况", "（二）回头曲线线形", ("经核查", 1), True),
    ("路线", "最大纵坡指标核查情况", "（二）最大纵坡", ("最大纵坡为", 0), True),
    # ---- 5.1.7 回头曲线间距（2026-09-08 补：全篇最后 1 处残留占位）----
    # 模板 idx342「平面设计中采用回头曲线的核查情况」此前无显式映射、语义兜底也未命中。
    # md「（一）回头曲线间距」：idx0 规范条文（与模板 idx341 黑字重复，不取）/ idx1 核查结论
    # （5 处回头曲线、间距 9395.9/687.1/590.5/14153.1m 均大于 200m，满足 40km/h 要求）。
    ("路线", "平面设计中采用回头曲线的核查情况", "（一）回头曲线间距", ("处回头曲线，其间距", 1), True),
    # ---- 5.2.1.1 / 5.2.1.2 固有横净距（2026-09-07 栋哥核查：模板两段提示词原样残留）----
    # 根因两层：① 第5章 md 中小型车与大型车子节**同名**「（一）固有横净距」，
    #   _parse_md_sections 用 dict 存节 → 大型车覆盖小型车 → 小型车两段无源可填；
    #   ② 模板 idx357「固有横净距计算原则」在 md 中原本**就没有对应段落**（技能层漏写），
    #   已在 ch5_route_eval.py 补写。
    # 本次：_parse_md_sections 对重名节加 __2 后缀 + 此处显式映射（不再靠 _semantic_match）。
    # md 侧段落序（ch5_route_eval 已补写计算原则段，增删须同步核对）：
    #   小型车「（一）固有横净距」      ：idx0 计算原则 / idx1 核查情况
    #   大型车「（一）固有横净距__2」   ：idx0 核查情况
    # ⚠ hint_kw 互不交叉：三条分别只出现在模板 idx357 / idx358 / idx389。
    ("路线", "固有横净距计算原则", "（一）固有横净距", ("固有横净距是指", 0), True),
    ("路线", "小型车固有横净距设计核查情况", "（一）固有横净距", ("小型车目高采用", 1), True),
    ("路线", "大型车固有横净距设计核查情况", "（一）固有横净距__2", ("大型车的视高取为", 0), True),
    # ---- 5.2 视距核查（2026-09-07 栋哥整改：表前=核查结论与总体情况；表后=成因+改善+管控）----
    # 对应上方已删除的 4 条节级映射。8 条 hint_kw 互不交叉（小型车/大型车/会车/超车 × 表前/表后）。
    # md 侧段落序（ch5_route_eval，过滤表格行后的非空段；增删须同步核对）：
    #   小型车「（四）停车视距核查」：idx0 核查方式说明 / idx1 表前结论 / idx2 表后统计+建议
    #   大型车「（二）停车视距核查」：idx0 表前结论 / idx1 表后结论+建议
    #   会车  「（二）会车视距核查」：idx0 表前结论 / idx1 表后成因+建议
    #   超车  「（二）超车视距核查」：idx0 表前结论 / idx1 表后成因+建议
    # ⚠ 模板 idx408/424 提示词原文即带"小型车"字样（「小型车会车视距核查情况」），照抄作 hint。
    ("路线", "小型车停车视距核查情况", "（四）停车视距核查", ("参与小型车停车视距核查", 1), True),
    ("路线", "小型车停车视距不足路段的原因", "（四）停车视距核查", ("由上表可知", 2), True),
    ("路线", "大型车停车视距核查情况", "（二）停车视距核查", ("参与大型车停车视距核查", 0), True),
    ("路线", "大型车停车视距不足路段的原因", "（二）停车视距核查", ("由上表可知", 1), True),
    ("路线", "会车视距核查情况", "（二）会车视距核查", ("参与会车视距核查", 0), True),
    ("路线", "会车视距核查结论、视距障碍物处置", "（二）会车视距核查", ("由上表可知", 1), True),
    ("路线", "超车视距核查情况", "（二）超车视距核查", ("参与超车视距核查", 0), True),
    ("路线", "超车视距核查结论、视距障碍物处置", "（二）超车视距核查", ("由上表可知", 1), True),
    # ---- 5.2.4 竖曲线视距（2026-09-07 栋哥核查 5.2 时连带发现）----
    # 模板 idx439/449 此前走 INLINE 逐"？"填充：数字填进去了，但【请填写…】提示词本身
    # 不会被剥掉 → 正文里留着整段提示词（"半填充"）。改段落级整段替换即可连提示词一起替掉。
    # md 侧段落序：凸/凹形节各为 idx0 计算公式说明 / idx1 核查结论 → 取 1。
    # ⚠ 不碰 5.3.2「竖曲线指标核查情况」（idx470，4 个"？"），该段仍走 INLINE。
    #   （2026-09-08 更新：idx470 已改走下方 _FILL_MAP_PARA 整段替换，INLINE 2305 不再命中）
    ("路线", "凸形竖曲线指标核查情况", "（一）凸形竖曲线停车视距", ("凸形竖曲线最小半径为", 1), True),
    ("路线", "凹形竖曲线指标核查情况", "（二）凹形竖曲线停车视距", ("凹形竖曲线最小半径为", 1), True),
    # ---- 5.3.2 竖曲线指标 / 5.3.4 连续长下坡 / 5.4.1 横断面设计 / 5.4.2(二)隧道洞口
    # （2026-09-08 栋哥要求补写 4 处残留占位；idx514 为连带——它此前被 _semantic_match
    #   兜底填成 md「（二）隧道洞口」idx0+idx1 拼接，与图前段 idx511 本应分工的口径相悖，
    #   显式映射后：idx511=指标句（引出隧道建筑限界图）、idx514=过渡核查结论）。
    # ⚠ hint 交叉陷阱：idx511 hint「…本项目隧道横断面设计情况…」**包含**「横断面设计情况」
    #   子串，故 idx494 条目必须用更严的「本项目横断面设计情况」（idx511 文本中
    #   "本项目"与"横断面"之间隔"隧道"，不构成该连续子串），防 idx494 条目截胡 idx511 段。
    # 竖曲线指标段（idx470）：ch5 已把半径/长度两段合并为一段（见 ch5 2026-09-08 注释），
    #   取「竖曲线」节 idx1。
    ("路线", "本项目竖曲线指标核查情况", "竖曲线", ("竖曲线最小长度为", 1), True),
    ("路线", "连续下坡指标核查情况", "连续长下坡路段", ("平均纵坡均不大于", 1), True),
    ("路线", "本项目横断面设计情况", "横断面设置", ("路基宽度为", 1), True),
    # 5.4.1 图后段（模板 idx498）此前被 _semantic_match 兜底填成「横断面设置」整节
    # （idx0~3 拼接），与图前段 idx494 重复；模板参考句即 md idx3，显式映射压掉兜底。
    ("路线", "横断面设计核查情况", "横断面设置", ("车道宽度、路肩宽度等指标", 3), True),
    ("路线", "隧道横断面设计情况", "（二）隧道洞口", ("横断面指标为", 0), True),
    ("路线", "隧道横断面过渡设计核查情况", "（二）隧道洞口", ("路基段断面宽度为", 1), True),
    # ---- 5.4.2(三) 桥头（2026-09-08 栋哥定稿，方案B填空法）----
    # 图前 idx518=横断面组成骨架（md「（三）桥头」idx0，数值位"？"占位，无数值跨项目安全）；
    # 图后 idx521=过渡核查结论（同节 idx1，无数值可复用）。
    # 数值填充走两步链：本映射整段替换剥【请填写】壳 → _fill_inline_red_runs 按短语
    # 「本项目桥梁横断面组成为：？m护栏+…」命中替换后的段（子串匹配），values 取自
    # _extract_md_facts（从当前项目第7章桥说明动态抓取），取不到保留"？"红字待确认。
    # 执行顺序保证：_fill_red_paras（本表）先于 _fill_inline_red_runs（main 3497 行）。
    # ⚠ hint 交叉已核：「桥梁横断面设计情况」非 idx521 子串（中间隔"过渡"），
    #   「隧道横断面设计情况」不命中 idx518（桥/隧字头不同），互不截胡。
    ("路线", "桥梁横断面设计情况", "（三）桥头", ("桥梁横断面组成为", 0), True),
    ("路线", "桥梁横断面过渡设计核查情况", "（三）桥头", ("桥梁段宽度与路基段宽度存在差异", 1), True),
    # ---- 5.1.6 平曲线半径（表5.1-6 表后分析段 + 建议段）----
    # 模板 P290「分析性文字可参考」→ md「（二）按运行速度核查」第 1 段；
    # 模板 P291「建议文字可参考」→ 同节第 2 段。两者提示词互不交叉，顺序无关。
    # ⚠ 2026-09-07 栋哥核查：表后段曾被填成 15 处不满足路段**逐条桩号明细**（1030 字），
    #   与表5.1-6 逐行内容重复，且与表前「不必详细罗列桩号信息」的模板口径相悖。
    #   根因在技能层 ch5_route_eval.py（bad_desc 逐条拼接），已在技能层改为
    #   「分类概括（回头/一般各多少处及其半径、运行速度区间）+ 主要分布区段 + 原因」，
    #   docx 侧映射不变（仍取 idx1）。此处不改代码，仅留痕。
    ("路线", "分析性文字可参考", "（二）按运行速度核查", ("其中回头曲线路段", 1), True),
    ("路线", "建议文字可参考", "（二）按运行速度核查", ("建议有条件时宜增加平曲线半径", 2), True),
    # ---- 5.1.4 缓和曲线 / 5.1.4(续) S形曲线（2026-09-02 补：ch5 md 重写后这两节
    # 文案变化，原 _semantic_match 打分 <6 阈值漏配，导致模板提示段【请填写…】残留未替换。
    # 显式段落级映射，取各节结论句；keep_red=True 保持模板红字样式）。
    # ⚠️ para_idx 随 md 节内段落序变化（已逐段核对）：
    #   缓和曲线节：idx0 定义 / idx1 规范表前导 / [表5.1-7 过滤] / idx2 结论
    #     → 取 2。
    #   （一）S形曲线节：idx0 "…S形曲线应满足：" / idx1 "相邻回旋线参数宜相等…"
    #     / idx2 "两圆曲线半径之比…" / idx3 "经核查…均满足规范要求" → 取 3（结论句）。
    #   md 节内增删段落须同步核对。
    ("路线", "缓和曲线长度核查情况", "缓和曲线", ("设有缓和曲线的交点", 2), True),
    ("路线", "S形曲线核查情况", "（一）S形曲线", ("径相衔接（直线长度为0）的反向圆", 3), True),
    # ---- S型/卵型小结占位段（第5章小结 + 第11章路线节，2026-09-04 整改）----
    # 模板两处「本项目全线存在？处S型曲线，均？；全线存在？处卵型曲线，其中有？处？」
    # 是红字示例句（无"请"/【】，原不在 _fill_red_paras 判定范围），走 INLINE_PATTERNS
    # 逐"？"填充。其"均"字是模板固定文字，与 2026-09-04 新口径（S形 45=36满足+9超推荐值）
    # 语义冲突——"均满足规范要求"不再成立，且 md 句式变化后 facts["s_curve"] 提取失配，
    # 两段渲染成「存在？处S型曲线」（宁缺勿错兜底）。
    # → 建段落级整段替换：填 md 侧"曲线衔接"独立句（口径完整）。⚠ 两条必须排在上方
    #   「S形曲线核查情况」条目之后：第5章 5.1.4 提示段 hint 同时含"S形曲线核查情况"与
    #   "S型曲线"，按列表序先命中前者；本章小结/第11章两段 hint 只含"S型曲线"。
    # md 侧 para_idx（增删小结/结论条目须同步核对）：
    #   第5章 本章小结：idx0 导语 / idx1 平面 / idx2 曲线衔接（本次新增）/ idx3 视距…
    #   第11章 路线：idx0 无长直线 / idx1 平曲线半径 / idx2 缓和曲线 / idx3 S形+卵形
    ("路线", "S型曲线", "本章小结", ("曲线衔接：", 2), True),
    ("评价结论与建议", "S型曲线", "路线", ("径相衔接的反向圆曲线纳入S形曲线要素核查", 3), True),
    # ---- 5.1.5 小转角提示段（2026-09-04 栋哥核查整改）----
    # 模板「经检查，本项目全线共存在？处小偏角，经过计算，其平曲线长度与角度比值均？」
    # 红黑混排段：原 INLINE 只填"7/满足规范要求"，无法携带分档说明（JD113 按地形受限
    # 采用最小值70m）。改整段替换取 md 小转角节 idx1 分档结论句。
    # md 侧小转角节：idx0 规范条文 / idx1 核查结论分档句 / idx2 表5.1-10 标题…
    ("路线", "小偏角", "小转角", ("经检查，本项目全线", 1), False),
    # ---- 4.4 本章小结（含"下行方向小型车"字样，须先于 4.2 匹配）----
    ("运行速度协调性评价", "根据运行速度预测结果", "本章小结", ("根据运行速度预测结果", 0)),
    ("运行速度协调性评价", "上行/下行方向存在", "本章小结", ("上行方向存在", 1)),
    # ---- 4.3（"对表4.3-1"含"运行速度与设计速度协调性不良"，须先于 4.4）----
    ("运行速度协调性评价", "对表4.3-1", "运行速度与设计速度协调性", ("由上表可知", 3)),
    ("运行速度协调性评价", "运行速度与设计速度协调性不良", "本章小结", ("建议在全线做好限速策略", 2)),
    ("运行速度协调性评价", "请填写运行速度与设计速度协调性评价结论",
     "运行速度与设计速度协调性", ("本项目设计速度", 1)),
    # ---- 4.2 方向×车型四条 ----
    ("运行速度协调性评价", "上行方向小型车", "（一）上行方向运行速度协调性评价", ("上行方向小型车大部分路段", 1)),
    ("运行速度协调性评价", "上行方向大型车", "（一）上行方向运行速度协调性评价", ("上行方向大型车存在", 2)),
    ("运行速度协调性评价", "下行方向小型车", "（二）下行方向运行速度协调性评价", ("下行方向小型车大部分路段", 1)),
    ("运行速度协调性评价", "下行方向大型车", "（二）下行方向运行速度协调性评价", ("下行方向大型车存在", 2)),
    # ---- 2026-09-01 体检补充（第 8/9 章"一节多提示"，须段落级精确取值）----
    # 隧道「横断面尺寸」节模板有两个红字段：#593 指标值（图前）、#596 核查结论（图后）。
    # #596 原走 _FILL_MAP 节级映射（"横断面尺寸"），填了整节 4 段 → 与前面的"拟定"句
    # 重复，且 md 图注【图8.4-1…】串进正文。改为段落级各取一段：
    #   #593 → idx1「本项目BMP隧道横断面指标为：9m=…如下图所示：」
    #   #596 → idx2「经核查，本项目隧道横断面尺寸满足规范要求。」
    # ⚠️ idx2（不是 3）：本节第 3 段原是 md 图注「【图8.4-1 隧道建筑限界图】」，
    # 本次同步给 _parse_md_sections 加了【图】过滤，过滤后序号整体前移一位。
    # 改过滤规则或改 md 图注写法时，这里的序号必须重新核对。
    ("隧道", "横断面尺寸的核查依据", "横断面尺寸", ("经核查，本项目隧道横断面尺寸", 2)),
    ("隧道", "横断面指标", "横断面尺寸", ("隧道横断面指标为", 1)),
    ("隧道", "固有横净距计算", "隧道视距", ("左侧能提供的固有横净距", 1)),
    # 平面交叉「间距核查结论」在模板「本章小结」节（不在「位置及间距」节！），
    # 取 md 第9章 本章小结 idx0（"…共有1处相邻平面交叉间距…小于300m，不满足规范…"）
    ("平面交叉", "平面交叉间距核查结论", "本章小结", ("相邻平面交叉间距", 0)),
]


def _md_para(ch, sec_title, para_idx):
    """取 md 指定节的第 para_idx 个非空段落（越界返回 None，宁缺勿错）。

    para_idx 支持 4 种形态（2026-09-08 扩展）：
      · int        —— 按序号取段（原有行为，保持向后兼容）；
      · str        —— **锚定取段**：返回节内第一个包含该子串的段落，未命中返回 None；
      · list/tuple —— **候选链**：按序尝试每个候选（str 走锚定、int 走序号），
                      首个命中即返回；全部落空返回 None。**推荐写法 `(锚点, 原idx)`**
                      —— 锚点保证跨项目不漂移，原 idx 兜底保证不比改之前更差。

    为什么需要锚定：不同项目 md 段落数不同（有/无回头曲线、有/无桥梁/隧道等），
    硬编码序号会**跨项目漂移**——同一提示段在 A 项目取到结论句、在 B 项目取到引出句
    或越界为空。实测：第5章「（一）按设计速度核查」节，测试项目0907 结论句在 idx3、
    村道改扩建项目在 idx2（少一段"回头曲线最小半径"），固定 idx3 在后者失效，
    模板【请填写…】原样残留。锚定让映射与段落位置解耦。
    """
    content = ""
    for t, c in (ch.get("sections") or {}).items():
        if t == sec_title:
            content = c or ""
            break
    # 去掉 md bullet 前缀（"- "/"• "）——docx 正文段不应带 markdown 列表符
    # （2026-09-04：第5章小结"曲线衔接"条目为 bullet 行，经 _FILL_MAP_PARA 整段替换时须剥离）
    paras = [re.sub(r"^[-•]\s+", "", x.strip()) for x in content.split("\n") if x.strip()]
    if isinstance(para_idx, str):
        return _anchor_hit(paras, para_idx)
    if isinstance(para_idx, (list, tuple)):
        for _cand in para_idx:
            if isinstance(_cand, str):
                _got = _anchor_hit(paras, _cand)
                if _got is not None:
                    return _got
            elif isinstance(_cand, int):
                if 0 <= _cand < len(paras):
                    return paras[_cand]
        return None
    return paras[para_idx] if 0 <= para_idx < len(paras) else None


def _anchor_hit(paras, anchor):
    """在段落列表中按子串锚定取首个命中段（未命中返回 None）。"""
    for _x in paras:
        if anchor in _x:
            return _x
    return None


def _fill_red_paras(body, chapters):
    """红色提示段落（【请填写/请概述…】）→ 映射表/语义匹配 md 节 → 替换段落内容。
    保留段落样式/缩进（模板格式 100% 保留）；匹配不到保留红字（宁缺勿错）。"""
    cur_ch = None
    for p in body.iter(qn("w:p")):
        pPr = p.find(qn("w:pPr"))
        style = None
        if pPr is not None:
            ps = pPr.find(qn("w:pStyle"))
            if ps is not None:
                style = ps.get(qn("w:val"))
        txt = _para_text(p)
        if style == "1" and txt.strip():
            cur_ch = _find_chapter(chapters, txt.strip())
            continue
        red = _para_red_text(p)
        if not red or not cur_ch:
            continue
        # 提示型红字段判定：①含"请" ②【】包裹 ③含"评价文字可参考/总结文字可参考"
        # ③为第4章 4.2/4.3 提示段在模板未加【】时仍可识别（全模板仅该章 5 条命中，无误伤）
        # ④"S型曲线"（2026-09-04）：第5章小结/第11章路线节的红黑混排示例句
        #   「本项目全线存在？处S型曲线，均？…」——红字仅"？"占位 run，"S型曲线"在黑字里，
        #   须用整段文本判定；配合 _FILL_MAP_PARA 两条整段替换。
        #   第5章 5.1.4 提示段虽也含"S型曲线"，但先被"S形曲线核查情况"条目命中截胡。
        # ⑤"小偏角"（2026-09-04 栋哥核查）：第5章 5.1.5 提示段「共存在？处小偏角，
        #   …均？」同为红黑混排，整段替换以携带 JD113"采用最小值70m"分档说明。
        if ("请" not in red and not red.startswith("【")
                and "评价文字可参考" not in red and "总结文字可参考" not in red
                and "S型曲线" not in red and "S型曲线" not in txt
                and "小偏角" not in red and "小偏角" not in txt):
            continue
        hint = re.sub(r"[【】]", "", red)
        # ④ 的 hint 补全：红黑混排段的红字文本只有"？"占位，hint_kw（"S型曲线"）在黑字里，
        # 映射匹配须基于整段文本（2026-09-04）
        if "S型曲线" in txt:
            hint = hint + txt
        if "小偏角" in txt:
            hint = hint + txt
        hit = None
        mapped = False
        ch_title = cur_ch["title"] or ""
        # ① 段落级显式映射：一节多提示场景，取 md 指定节的指定段落，
        #    避免同一节的多条提示被填成同一整节内容而重复
        for _entry in _FILL_MAP_PARA:
            if len(_entry) == 5:
                ch_kw, hint_kw, sec_title, para_idx, _keep = _entry
            else:
                ch_kw, hint_kw, sec_title, para_idx, _keep = _entry + (True,)
            if ch_kw in ch_title and hint_kw in hint:
                mapped = True
                hit = _md_para(cur_ch, sec_title, para_idx)
                break
        # ② 节级显式映射
        if not hit and not mapped:
            for ch_kw, hint_kw, sec_title in _FILL_MAP:
                if ch_kw in ch_title and hint_kw in hint:
                    mapped = True
                    for t, content in cur_ch["sections"].items():
                        if t == sec_title and len(content) > 5:
                            hit = content
                            break
                    if hit:
                        break
        # mapped=True 表示 _FILL_MAP 已显式映射该红字段（即使对应 md 节内容不足）——
        # 此时不再 fallback 到 _semantic_match，防止跨节误配
        # （如第2章"水文"红字段命中"地表水"映射但内容占位时，避免被地质内容填充）
        if not hit and not mapped:
            hit = _semantic_match(cur_ch, hint)
        if hit:
            # 第1章「评价背景」：模板仅一个红字占位段（路网定位/必要性提示），
            # 无「项目概况」独立占位段 → 将路线描述段（sections["项目概况"]）并入，
            # 与「项目建设意义」合并填充，保证用户建议的两节内容完整呈现在 docx。
            if "概述" in ch_title and "路网中的定位" in hint:
                extra = (cur_ch["sections"].get("项目概况") or "").strip()
                if extra:
                    # 防御模板固定段重复：md 中「项目概况」节尾部常带 STAGE_ANNOUNCE
                    # （"本次安全性评价的阶段为…"），模板骨架已自带该段，填充时剔除。
                    idx = extra.find("本次安全性评价的阶段为")
                    if idx > 5:
                        extra = extra[:idx].strip()
                if len(extra) > 5 and extra not in hit:
                    hit = hit.rstrip() + "\n\n" + extra
            # 第2章「水文」：模板仅一个红字占位段（地表水/地下水合并），md 拆为
            # "地表水/地下水"两小节 → 命中"地表水"时并入"地下水"节（万笋等有地下水数据）。
            if "建设项目概况" in ch_title and "地表水" in hint:
                extra_gw = (cur_ch["sections"].get("地下水") or "").strip()
                if len(extra_gw) > 5 and extra_gw not in hit:
                    hit = hit.rstrip() + "\n" + extra_gw
            # 填充的个性化内容保留红色（区分规范性文字；keep_red=True 与原红字提示一致）
            _replace_para_content(p, hit, keep_red=_keep)


# ============================================================
# 无数据兜底：结构性缺失 → "不适用"；数据缺失 → "待补充"
# （2026-09-08 栋哥要求：一次性消灭"无桥/无隧项目"的【请填写】残留）
# ============================================================
# 背景：村道改扩建项目（f21dcc）未上传 S5-1 桥隧说明与桥梁/隧道表，
#   skills_runner 已按"无桥梁/无隧道"输出占位章节（第7章 36 字节），
#   但模板第7/8章及第5章桥隧相关提示段仍留【请填写…】原样进正式报告 —— 24 处残留中
#   18 处属此类。此前靠加映射条"逐条救火"，换项目又复发；现改为**结构性兜底**：
#   检测到本项目无桥梁/无隧道 → 该章全部落空提示段统一填"本节不开展评价"。
_NA_TEXT = {
    "bridge": "经核查，本项目全线无桥梁工程，本节不开展评价。",
    "tunnel": "经核查，本项目全线无隧道工程，本节不开展评价。",
    "hairpin": "经核查，本项目全线无回头曲线，本节不开展评价。",
}
# 章标题含这些词 → 整章判定归属（第7/8章「评价依据/存在问题」类提示段不带桥隧字面，
#   只能靠章标题识别；实测 f21dcc 第7章 6 处、第8章 10 处均由此命中）
_CH_NA_KEY = (("桥梁", "bridge"), ("隧道", "tunnel"))
# 提示文本含这些词 → 判定归属（用于第5章「（二）隧道洞口」「（三）桥头」等跨章提示段）
_HINT_NA_KEY = (
    ("桥梁", "bridge"), ("桥头", "bridge"), ("桥面", "bridge"),
    ("桥台", "bridge"), ("桥墩", "bridge"), ("跨径", "bridge"),
    ("隧道", "tunnel"), ("洞口", "tunnel"), ("洞门", "tunnel"),
    ("检修道", "tunnel"), ("洞内", "tunnel"),
    ("回头曲线", "hairpin"),
)


def _detect_struct_absence(md_files):
    """从分章 md 检测本项目是否缺桥梁/隧道/回头曲线。

    数据源：skills_runner 在无结构物时生成的占位章节
    （第7章「经核查，本项目全线无桥梁工程，本章不开展桥梁安全性评价。」）。
    返回 {"bridge": True/False/None, ...}；None = 未能判定（不兜底，保持红字）。
    """
    out = {"bridge": None, "tunnel": None, "hairpin": None}
    pat = {"bridge": r"无桥梁工程|全线无桥梁|不开展桥梁",
           "tunnel": r"无隧道工程|全线无隧道|不开展隧道",
           "hairpin": r"无回头曲线|不含回头曲线|未设回头曲线|未设置回头曲线"}
    for f in md_files or []:
        bn = os.path.basename(str(f)) or ""
        key = None
        if re.match(r"第7章|_ch7", bn):
            key = "bridge"
        elif re.match(r"第8章|_ch8", bn):
            key = "tunnel"
        elif re.match(r"第5章|_ch5", bn):
            key = "hairpin"
        if not key:
            continue
        try:
            s = io.open(str(f), encoding="utf-8", errors="ignore").read()
        except OSError:
            continue
        # 已有判定为"存在"时不回退（避免 _ch7_tmp.md / 第7章_桥梁.md 双副本内容不一致误判）
        if out[key] is True:
            continue
        out[key] = not bool(re.search(pat[key], s))
    return out


def _todo_text(hint):
    """数据缺失兜底文案：保留提示词的核心对象，显式标注"待补充"。"""
    h = re.sub(r"[【】]", "", hint or "")
    h = re.sub(r"^\s*请填写", "", h)
    h = re.split(r"[，,（(。；;：:]", h)[0]
    for junk in ("建议文字可参考", "核查结论文字可参考", "总结文字可参考",
                 "评价文字可参考", "文字可参考"):
        h = h.replace(junk, "")
    h = h.strip()
    if h.startswith("本项目"):
        h = h[len("本项目"):].strip()
    if not h or len(h) > 60:
        h = "该项"
    return "本项目%s现阶段资料暂缺，待补充。" % h


def _fill_na_fallback(body, chapters, struct):
    """兜底：_fill_red_paras 全部映射落空、仍残留【请填写】的段落 → 按分支填写。

    分支优先序：结构性缺失（桥/隧/回头曲线，"不适用"） > 数据缺失（"待补充"）。
    保持红字样式（keep_red=True），与其余填充段一致、便于栋哥肉眼复核。
    返回 [(段序号, 分支, 原文前 40 字), ...] 供日志排查（防掩盖真实映射 bug）。
    """
    done = []
    cur_ch = None
    for i, p in enumerate(body.iter(qn("w:p"))):
        pPr = p.find(qn("w:pPr"))
        style = None
        if pPr is not None:
            ps = pPr.find(qn("w:pStyle"))
            if ps is not None:
                style = ps.get(qn("w:val"))
        txt = _para_text(p)
        if style == "1" and txt.strip():
            cur_ch = _find_chapter(chapters, txt.strip())
            continue
        if "请填写" not in txt:
            continue
        ch_title = (cur_ch or {}).get("title") or ""
        key = None
        for kw, k in _CH_NA_KEY:
            if kw in ch_title:
                key = k
                break
        if key is None:
            for kw, k in _HINT_NA_KEY:
                if kw in txt:
                    key = k
                    break
        if key and struct.get(key) is False:
            new = _NA_TEXT[key]
            branch = "不适用/" + key
        else:
            new = _todo_text(txt)
            branch = "待补充"
        _replace_para_content(p, new, keep_red=True)
        done.append((i, branch, txt.strip()[:40]))
    return done


def _is_md_header_row(row):
    """判断 md 表格行是否为"表头行"。

    判据（2026-08-31 修正）：
      · 全 ？/?/空白 → 数据行（占位）而非表头（2026-08-20 修复，第11章汇总表场景）
      · 含"纯数值 / 百分数 / 桩号"单元格（650、36.5、8%、K0+354.781）→ 数据行
      · 其余（列名文本，即便内嵌数字）→ 表头行

    修正前 bug：原判据"含任何数字即数据行"会把列名「运行速度V85（km/h）」（含 85）
    误判为数据行 → md_hdr_n=0 → 模板表头行被删、md 表头被当作首行数据填入、后续
    按位置顺序截断 → 表5.1-6 平曲线半径核查表丢失「计算半径（m）」列。
    """
    joined = "".join(str(x) for x in row)
    stripped = joined.replace("？", "").replace("?", "").strip()
    if stripped == "":
        return False
    for c in row:
        s = str(c).strip()
        if not s:
            continue
        if re.fullmatch(r"[-+]?\d+(\.\d+)?%?", s):   # 纯数值 / 百分数 → 数据行
            return False
        if re.match(r"^[Kk]?\d+\+\d", s):            # 桩号（K0+354.781）→ 数据行
            return False
    return True


def _is_group_row(row):
    """方向分组行：首列非空文字（如"上行方向"）且不含数字、其余列全空 → True。

    表5.1-6 平曲线半径核查表按上/下行分组展示，而模板表头无「方向」列，
    故用分组行区分方向（栋哥 2026-08-31 确认）。
    """
    if not row:
        return False
    head = str(row[0]).strip()
    if not head or any(ch.isdigit() for ch in head):
        return False
    return all(str(x).strip() == "" for x in row[1:])


def _build_group_row(ref_tcs, text, n_cols):
    """构建方向分组行：单格跨列合并（gridSpan=n_cols）居中，继承表头首格 tcPr。"""
    tr = OxmlElement("w:tr")
    tc = OxmlElement("w:tc")
    tcPr = None
    if ref_tcs:
        hdr_tcPr = ref_tcs[0].find(qn("w:tcPr"))
        if hdr_tcPr is not None:
            tcPr = copy.deepcopy(hdr_tcPr)
            for tag in ("w:vMerge", "w:gridSpan"):
                e = tcPr.find(qn(tag))
                if e is not None:
                    tcPr.remove(e)
    if tcPr is None:
        tcPr = OxmlElement("w:tcPr")
    gs = OxmlElement("w:gridSpan")
    gs.set(qn("w:val"), str(max(n_cols, 1)))
    tcPr.append(gs)
    if tcPr.find(qn("w:vAlign")) is None:
        va = OxmlElement("w:vAlign")
        va.set(qn("w:val"), "center")
        tcPr.insert(0, va)
    tc.append(tcPr)
    p = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    ps = OxmlElement("w:pStyle")
    ps.set(qn("w:val"), "af5")
    pPr.append(ps)
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    pPr.append(jc)
    p.append(pPr)
    r = OxmlElement("w:r")
    # 分组行文字同为填充内容，沿用表头红字样式（栋哥 2026-09-01：填充文字保持模板红字）
    src_rPr = None
    for _tc in (ref_tcs or []):
        src_rPr = _red_rpr_in(_tc)
        if src_rPr is not None:
            break
    if src_rPr is not None:
        r.append(src_rPr)
    t = OxmlElement("w:t")
    t.text = str(text)
    t.set(qn("xml:space"), "preserve")
    r.append(t)
    p.append(r)
    tc.append(p)
    tr.append(tc)
    return tr


def _tbl_data_rows(tbl_el):
    """提取模板表单元格文本矩阵 [[...]]"""
    rows = []
    for tr in tbl_el.findall(qn("w:tr")):
        row = []
        for tc in tr.findall(qn("w:tc")):
            row.append(_para_text(tc))
        if row:
            rows.append(row)
    return rows


def _redden_runs(el, red_rpr):
    """把 el（w:tr 行 / w:tc 单元格）内所有 run 的 rPr 整替换为表内红字主体样式。

    背景（栋哥 2026-09-01）：模板表格的空白占位单元格 run 通常不带 w:color，
    填空法把计算数据（如第12章 V85 表 212 行）填进去后数据保持黑字，与模板
    红字占位风格不一致，人工核对时难以分辨哪些是程序生成的、哪些是模板自带的
    规范条文值。

    与下方动态重建分支（新建 run 直接 rPr=copy.deepcopy(tbl_red_rpr)）保持
    同一口径，故此处整替换 rPr 而非只改 w:color —— 保证颜色、字号、字形
    三者都与模板原有红字一致（红字铁律）。

    red_rpr 为 None（表内无红字）时回退标准红字 FF0000 加粗，
    与动态重建分支的兜底口径一致。
    """
    if red_rpr is None:
        red_rpr = OxmlElement("w:rPr")
        _col = OxmlElement("w:color")
        _col.set(qn("w:val"), "FF0000")
        red_rpr.append(_col)
        red_rpr.append(OxmlElement("w:b"))
    for r in el.iter(qn("w:r")):
        for old in r.findall(qn("w:rPr")):
            r.remove(old)
        r.insert(0, copy.deepcopy(red_rpr))


def _set_cell_text(tc_el, text, red=False, red_rpr=None):
    """替换单元格文本：保留原段落/run 格式（pStyle/字号/对齐），只改文本。
    red=True 时新 run 加红色（预留，默认继承单元格原格式）。

    red_rpr 不为 None 时，若该单元格原本是「空白占位格」（无任何可见文本），
    填入生成数据后整格套用表内红字主体样式——模板空白占位格的 run 不带
    w:color，直接填会保持黑字（栋哥 2026-09-01 要求填充文字一律红字）。
    已有文字的单元格（模板固定红字/固定黑字）不受影响，避免误伤模板原文。
    """
    ts = list(tc_el.iter(qn("w:t")))
    if ts:
        was_blank = not any((t.text or "").strip() for t in ts)
        ts[0].text = text or ""
        for t in ts[1:]:
            t.text = ""
        if red_rpr is not None and was_blank and (text or "").strip():
            _redden_runs(tc_el, red_rpr)
        return
    for child in list(tc_el):
        if child.tag != qn("w:tcPr"):
            tc_el.remove(child)
    p = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    ps = OxmlElement("w:pStyle")
    ps.set(qn("w:val"), "af5")
    pPr.append(ps)
    p.append(pPr)
    r = OxmlElement("w:r")
    # 模板空白占位格有两种写法，都必须标红：
    #   ① 有 w:r/w:t 但文本为空   → 走上面的 if ts 分支（was_blank 判定）
    #   ② 只有空 w:p、连 w:r 都没有 → 走本分支（如「预测运行速度与设计速度协调性」
    #      表 r1~r4 的数据格，实测无 w:r/w:t）
    # 若漏掉②，填充的数据会因 rPr 为空而保持黑字（2026-09-01）。
    if red_rpr is not None:
        r.append(copy.deepcopy(red_rpr))
    elif red:
        rPr = OxmlElement("w:rPr")
        col = OxmlElement("w:color")
        col.set(qn("w:val"), "FF0000")
        rPr.append(col)
        r.append(rPr)
    t = OxmlElement("w:t")
    t.text = text or ""
    t.set(qn("xml:space"), "preserve")
    r.append(t)
    p.append(r)
    tc_el.append(p)


def _norm_tbl_title(s):
    """表格标题归一化：去表号前缀 + 去词尾（一览表/核查表/…）+ 去括号说明。"""
    s = re.sub(r"^表\d+(\.\d+)?-\d+\s*", "", (s or "").strip()).strip()
    s = re.sub(r"(核查一览表|检查一览表|一览表|核查表|检查表|统计表|汇总表|"
               r"如下表所示\。?|情况如下\。?|所示\。?|"
               r"设置一览表|线形情况表|护栏等级表|护栏高度表|表)$", "", s)
    s = re.sub(r"[（(【].*?[）)】]", "", s)
    return s.strip()


def _tbl_titles_match(tpl_title, md_title):
    """模板表格标题 ↔ md 表格标题 模糊匹配。
    匹配规则：①精确/包含 ②共同关键词 ≥4字（排除"桥梁/工程"等泛词误配）。"""
    n1, n2 = _norm_tbl_title(tpl_title), _norm_tbl_title(md_title)
    if not n1 or not n2:
        return False
    # ① 精确包含
    if n1 in n2 or n2 in n1:
        return True
    # ② 共同关键词 ≥4 字（避免"桥梁/工程/一览"等 2-3 字泛词误配）
    for k in {n1[i:i+4] for i in range(len(n1)-3)}:
        if k and k in n2 and not k.isdigit():
            return True
    for k in {n2[i:i+4] for i in range(len(n2)-3)}:
        if k and k in n1 and not k.isdigit():
            return True
    return False


def _tbl_col_map(tpl_header, md_header):
    """模板表头列名 → md 表头列 的列映射。
    策略：①显式别名表（模板列名 → md 列名）②完全相等/包含 ③关键词+位置接近。
    背景：模板与 md 表头列名/列数常不同（如"交点序号" vs "交点编号"、"备注" vs "核查结论"），
    纯子串匹配会把"序号"这类泛化短词误配为高相似。"""
    def col_key(s):
        # 2026-08-21 修复：原 re.sub 还会去掉 "宽度|长度" 这两个中文量纲词，
        # 导致表头列名"长度"被吃成空串、md 列"长度（m）"也被吃成空串，
        # 后续 `km in kt` 又会被空字符串短路（空 in 任意 = True），
        # → 表8.1-1 隧道一览表"起点桩号"列串到 md "长度（m）"=355、"长度"列取空。
        # 修正：只去括号内的单位字符 + 末尾裸 m/％/%；保留"长度"作为列名用于匹配。
        s = re.sub(r"[（(【].*?[）)】]", "", s)
        # 去掉纯数字+单位尾巴，如 "(m)"/"(km)" 已经先被上面剥掉，再清理零散残留
        s = re.sub(r"[mM％%]", "", s)
        # 2026-09-02 修：模板表头常含**软换行**（如 S形/卵形表的"交点\n序号"），
        # 不归一就与 md 的"交点序号"不等 → 别名①落空 → ② 宽松包含把 md 的
        # "序号"列（值=行号）误配给"交点序号"列。此处只吃换行/制表符，
        # **保留空格**（"起  讫  桩  号"那条别名仍依赖空格形态）。
        s = re.sub(r"[\r\n\t]", "", s)
        return s.strip()
    KEYWORDS = ["桩号", "结论", "备注", "半径", "速度", "坡度", "长度", "宽度",
                "高度", "里程", "面积", "时间", "数量", "编号", "交点", "方向",
                "车型", "设计速度", "运行速度"]
    ALIAS = [
        # 2026-08-21 修复：模板表8.1-1"起  讫  桩  号"（含空格）vs md"起讫桩号"
        # ②子串匹配因空格不等失败；③关键词"桩号"因含空格也匹配不到。
        # 加显式别名精确映射。
        ("起  讫  桩  号", "起讫桩号"),
        # 2026-09-02 修：S形（表5.1-8）/卵形（表5.1-9）段落表模板列名是"交点\n序号"，
        # md 列名同为"交点序号"。原表只有 ("交点序号","交点编号") 一条，别名命中后
        # 在 md 里找不到"交点编号"列 → target=None → 退回②宽松包含 → 被 md 的
        # "序号"列（值=行号 1/2/3）截胡。补同名词条并**置于前**（ALIAS 顺序遍历取首个）。
        ("交点序号", "交点序号"),
        ("交点序号", "交点编号"), ("交点编号", "交点编号"),
        ("交点桩号", "起点桩号"), ("起点桩号", "起点桩号"), ("终点桩号", "终点桩号"),
        # 2026-08-21 修复：模板"起点桩号ZH"/"终点桩号HZ"含"桩号"子串，
        # 原 ② 子串匹配会把 tpl "起点桩号ZH" 错配到 md "桩号" 列（ci=1），
        # 导致表5.1-1 直线长度一览表 c1/c2/c3 全部映射到 md c1 同一列。
        # 显式别名优先于子串匹配。
        ("起点桩号ZH", "起点桩号ZH"), ("终点桩号HZ", "终点桩号HZ"),
        ("备注", "核查结论"), ("说明", "核查结论"), ("结论", "核查结论"),
        ("半径R", "半径"), ("R", "半径"), ("半径", "半径"),
        ("回旋线参数A", "回旋线参数A"), ("A", "回旋线参数A"),
    ]
    mapping = {}
    for ci, tcol in enumerate(tpl_header):
        kt = col_key(tcol)
        target = None
        # ① 别名精确（模板列名完全等于别名键 → 映射到 md 对应别名列）
        ali_target = None
        for t_ali, m_ali in ALIAS:
            if kt and t_ali and kt == t_ali:
                ali_target = m_ali
                break
        if ali_target:
            # 2026-08-21 修复：原条件 `km == ali_target or (ali_target in km or km in ali_target)`
            # 会被短 md 列名 substring 匹配长 ali_target（如 md "桩号" in ali "起点桩号ZH" = True → target=1 错位）。
            # 改为严格相等或 md 以 ali_target 开头（"起点桩号ZH" 自身才匹配）。
            for mi, mcol in enumerate(md_header):
                km = col_key(mcol)
                if km == ali_target or km.startswith(ali_target):
                    target = mi
                    break
        # ② 完全相等/包含
        if target is None:
            for mi, mcol in enumerate(md_header):
                km = col_key(mcol)
                if kt and (kt == km or kt in km or km in kt):
                    target = mi
                    break
        # ③ 关键词 + 位置接近（仅当有共同关键词才接受；纯位置分不兜底，
        #    防止"理论加宽值"这类 md 无对应列被同位置 md 列错填）
        if target is None:
            best, bs = None, 0
            for mi, mcol in enumerate(md_header):
                km = col_key(mcol)
                kw_score = sum(15 for kw in KEYWORDS if kw in kt and kw in km)
                if kw_score == 0:
                    continue
                score = kw_score + max(0, 6 - abs(mi - ci))
                if score > bs:
                    best, bs = mi, score
            target = best
        mapping[ci] = target  # None = 模板列在 md 中无对应 → 重建时该列留空
    # 兜底：模板末尾备注/结论列 → md 末列（若仍未命中含"结论"的列）
    if md_header and tpl_header:
        last_tpl = len(tpl_header) - 1
        if any(k in tpl_header[last_tpl] for k in ("备注", "结论", "说明")):
            mapping[last_tpl] = len(md_header) - 1
    return mapping


# 通用模板规范性表格判断（栋哥 2026-08-13 原则）：
# 「标题与内容均为黑色字体的表格 = 模板自带规范条文值表」，应原样保留、不填充、不改格式。
# 判据：无红色标记（红色？/红字 = 待填项目数据位置）且 行数 > 1（模板已含完整规范值）。
# 反之（含红色标记，或仅表头 1 行待填数据）→ 数据表，需从 md 填充。


def _tbl_has_red(tbl):
    """表格内是否含红色 run（红色标记 = 需要填充的项目数据占位）。"""
    for r in tbl.iter(qn("w:r")):
        if _is_red_run(r):
            return True
    return False


def _is_normative_table(tbl):
    """判断模板表是否规范条文值表：无红色标记 且 行数 > 1。"""
    trs = tbl.findall(qn("w:tr"))
    return len(trs) > 1 and not _tbl_has_red(tbl)


# ---- 车型维度（第4章 4.2） ----
# 模板按「方向×车型」拆 4 张表（上行/下行 × 小型车/大型车，各 6 列、不含车型列）；
# md 只生成 2 张表（上行/下行，7 列、含「车型」列）。
# 2026-08-28 修复：模板标题比 md 标题多出"小型车/大型车"，①归一化相等 ②互相包含 均失败，
# 走 ③4-gram 兜底时被"运行速度"泛词误配到「表4.1-2 初始运行速度（km/h）」，
# 导致 4 张"不良路段"表被灌入 4.1 的 V0 数据。
_VEHICLE_WORDS = ("小型车", "大型车")


def _split_vehicle(title):
    """模板标题剥离车型词：'上行方向小型车相邻路段…' → ('上行方向相邻路段…', '小型车')。
    标题不含车型词时返回 (title, None)。"""
    for w in _VEHICLE_WORDS:
        if w in (title or ""):
            return title.replace(w, ""), w
    return title, None


def _filter_rows_by_vehicle(md_tbl, vehicle):
    """md 表按「车型」列筛选数据行（保留表头行），返回新 dict；表头无车型列则原样返回。"""
    rows = md_tbl.get("rows") or []
    if not rows:
        return md_tbl
    vi = None
    for i, c in enumerate(rows[0]):
        if "车型" in str(c):
            vi = i
            break
    if vi is None:
        return md_tbl
    out = [rows[0]]
    for r in rows[1:]:
        if vi < len(r) and str(r[vi]).strip() == vehicle:
            out.append(r)
    return {"title": md_tbl.get("title"), "rows": out}


def _find_md_table(chapters, tbl_title):
    """模板表标题 → md 同名表（三阶段优先匹配，避免泛词误配）。
    ①归一化后标题完全相等（去表号+去词尾，最可靠：
      "会车视距核查表"→"表5.2-4 会车视距核查表"、"卵形曲线段落一览表"→"表5.1-9 卵形曲线段落核查一览表"）
    ②原始标题互相包含 ③共同关键词 ≥4 字兜底（防止"回头曲线技术指标"误配"主要技术指标表"）。"""
    t_n = _norm_tbl_title(tbl_title)
    if not t_n:
        return None
    # ① 归一化后标题完全相等
    for ch in chapters:
        for t in ch["tables"]:
            m_n = _norm_tbl_title(t["title"])
            if m_n and m_n == t_n:
                return t
    # ② 原始标题互相包含
    for ch in chapters:
        for t in ch["tables"]:
            if t["title"] and (tbl_title in t["title"] or t["title"] in tbl_title):
                return t
    # ②-b 车型维度：模板标题含"小型车/大型车"而 md 用「车型」列区分时，
    # 剥离车型词后再按归一化标题精确匹配（①因模板标题多出车型词而失败）。
    # 仅当模板标题含车型词时生效，不影响其余表格的既有匹配结果。
    stripped, veh = _split_vehicle(tbl_title)
    if veh:
        s_n = _norm_tbl_title(stripped)
        if s_n:
            for ch in chapters:
                for t in ch["tables"]:
                    if _norm_tbl_title(t["title"]) == s_n:
                        return t
    # ③ 共同关键词兜底
    for ch in chapters:
        for t in ch["tables"]:
            if _tbl_titles_match(tbl_title, t["title"]):
                return t
    return None


def _fill_tables(body, chapters):
    """模板表格（含红色 ？单元格）→ md 同名表格数据填充。
    - 行数一致：逐单元格替换（保留模板单元格格式）
    - 行数不一致（动态表）：保留表头行，数据行重建（继承表格样式）
    返回：规范表元素集合（供 _normalize_tables/_fix_gridspan_consistency 跳过）。
    注意：用元素集合（lxml __hash__/__eq__ 基于 C 节点指针，树修改后仍稳定），
    不能用 id()（lxml 在树修改后重建 Python 包装对象，id 会变）。"""
    normative_elems = set()
    tbl_title = None
    for el in list(body):
        if el.tag == qn("w:p"):
            pPr = el.find(qn("w:pPr"))
            style = None
            if pPr is not None:
                ps = pPr.find(qn("w:pStyle"))
                if ps is not None:
                    style = ps.get(qn("w:val"))
            if style == "a1":
                tbl_title = _para_text(el).strip()
            elif _para_red_text(el):
                # 非 a1 的红色段落（原【请填写…】提示段，_fill_red_paras 填充后仍为红色）：
                # 其后跟的是"项目照片/示意"表（含照片+红字说明），非独立数据表，
                # 置 None 避免误沿用上一个 a1 标题而被动态重建删除照片（栋哥 2026-08-13）。
                tbl_title = None
        elif el.tag == qn("w:tbl"):
            if not tbl_title:
                continue
            # 规范性条文值表（无红色标记 + 多行规范值）：保留模板规范内容，不参与 md 填充
            if _is_normative_table(el):
                normative_elems.add(el)
                continue
            # 表格红字基准样式：新建数据行/分组行的文字须沿用本表模板红字的
            # 颜色值/字号/字形（栋哥 2026-09-01 要求填充文字一律保持模板红字）。
            # 必须在改写本表之前取样，否则取到的是已被清空/重建的内容。
            tbl_red_rpr = _red_rpr_in(el)
            md_tbl = _find_md_table(chapters, tbl_title)
            # 车型维度：模板按车型拆表、md 用「车型」列 → 先按车型筛行再填充
            veh = _split_vehicle(tbl_title)[1]
            if md_tbl and veh:
                md_tbl = _filter_rows_by_vehicle(md_tbl, veh)
            if not md_tbl or not md_tbl["rows"]:
                # 未匹配 md 的模板表：清空红字单元格（删除示例占位，保持表格结构）
                for tr in el.findall(qn("w:tr")):
                    for tc in tr.findall(qn("w:tc")):
                        for r_el in tc.iter(qn("w:r")):
                            rPr = r_el.find(qn("w:rPr"))
                            if rPr is not None:
                                col = rPr.find(qn("w:color"))
                                if col is not None and (col.get(qn("w:val")) or "").upper() in _FILL_RED_COLORS:
                                    for t in r_el.iter(qn("w:t")):
                                        t.text = ""
                continue
            tpl_rows = _tbl_data_rows(el)
            trs = el.findall(qn("w:tr"))
            # 【填空法 2026-08-20】表12.1-2/3 类模板（表头 r0 跨列 + r1 12tc 子表头
            # + r2 一行空占位，md 行数 > 模板预留行数）：保留模板所有行结构（r0/r1 表头 +
            # r2 第 1 个数据行填入 md 行1），剩余 md 行复制 r2 结构（tcW/gridSpan 等）补
            # 充。完全用"填空法"，不重建网格/不重置表头 gridSpan。栋哥 2026-08-20 反馈：
            # 当前"动态重建"导致表头列数错乱（"运行速度/相邻路段差/速度梯度"gridSpan 丢失）。
            if trs:
                # 【栋哥 2026-08-20 修复】填空法只对**真正多层表头**生效（r0 跨列 + r1
                # 子表头）——单层表头（r0 表头 + r1+ 数据行）走"逐行填"或"动态重建"分支。
                # 修复前 bug：表 1.1-2（单层 r0+r1-r7）走填空法把 r0-r6 当表头保留，r7 当首个
                # 数据行再 append 5 行 → 渲染 14 行（模板 8 + 重建 6）有重复。
                def _is_multi_row_header(trs):
                    """检测模板是否多层表头：r0 至少 1 tc gridSpan>=2"""
                    if not trs: return False
                    for tc in trs[0].findall(qn("w:tc")):
                        tcPr = tc.find(qn("w:tcPr"))
                        if tcPr is None: continue
                        g = tcPr.find(qn("w:gridSpan"))
                        if g is not None and int(g.get(qn("w:val")) or 1) >= 2:
                            return True
                    return False
                if _is_multi_row_header(trs):
                    # 表头行数 = 模板中 gridSpan 跨列累计到子表头为止的行数 + 1（双层表头）
                    # 实际以 tr 数 - 1 计算可用数据起始行（最后一组表头不能动）
                    header_end = len(trs)  # 全部视为表头？—— 改为：保留至少最后 1 行做首个数据填
                    # 简化：模板 tr 数 - 1 行视为"已有数据行"（r2 占位 → 第 1 个空数据行）
                    # 真实策略：把 trs[-1] 当首个数据行填 md row 0；trs[:-1] 全部视为表头保留
                    # 若 md 行数 ≤ len(trs)-1 → 原逐行填逻辑
                    # 若 md 行数 >  len(trs)-1 → trs[-1] 填 md[0]，剩余 md 行复制 trs[-1] tr 结构
                    if header_end >= 2:
                        n_data_tpl_new = 1   # trs[-1] 当首个数据行
                        n_data_md_new = max(0, len(md_tbl["rows"]) - (header_end - 1))  # 多层表头时只有最后 1 行是数据
                        # md 多层表头识别：连续"表头特征"行数（表头=无数字且非全？占位；
                        # 数据行含数字或全？占位——2026-08-20 修复：全？行不再被误判为表头）
                        md_hdr_n_fb = 0
                        for row in md_tbl["rows"]:
                            if _is_md_header_row(row):
                                md_hdr_n_fb += 1
                            else:
                                break
                    md_data_new = md_tbl["rows"][md_hdr_n_fb:]
                    # 把 trs[-1] 当第一个数据行：清空内容 + 填入 md_data[0]
                    first_data_tr = trs[-1]
                    first_data_tcs = first_data_tr.findall(qn("w:tc"))
                    for ci, tc in enumerate(first_data_tcs):
                        if ci < len(md_data_new[0]):
                            _set_cell_text(tc, str(md_data_new[0][ci]))
                    # 首个数据行也是 md 生成内容，与后续新建行同一口径统一标红，
                    # 否则出现"第1格红、其余格黑"的半红行（栋哥 2026-09-01）
                    _redden_runs(first_data_tr, tbl_red_rpr)
                    # 剩余 md 行（如果 > 1）：复制 trs[-1] 整行结构 append
                    # 注意：不能在此 import copy（函数内 import 会遮蔽模块级 copy，
                    # 导致下方 1603 行 copy.deepcopy 抛 UnboundLocalError，填空法整体失败
                    # 回退重建法——万笋 2026-08-20 表格格式全乱的根因）
                    if len(md_data_new) > 1:
                        template_tr = first_data_tr
                        for md_row in md_data_new[1:]:
                            new_tr = copy.deepcopy(template_tr)
                            tcs = new_tr.findall(qn("w:tc"))
                            for ci, tc in enumerate(tcs):
                                if ci < len(md_row):
                                    _set_cell_text(tc, str(md_row[ci]))
                            # 新建数据行统一标红（栋哥 2026-09-01）：deepcopy 会连
                            # 模板空单元格的残缺 rPr 一起继承（无 w:color → 黑字），
                            # 必须在填完文本后整行套用表内红字主体样式
                            _redden_runs(new_tr, tbl_red_rpr)
                            el.append(new_tr)
                    # 修复表头：trs[:-1]（含 r0 跨列表头 + r1 子表头）原样保留
                    continue
            n_data_tpl = len(tpl_rows) - 1 if tpl_rows else 0
            n_data_md = len(md_tbl["rows"]) - 1 if len(md_tbl["rows"]) > 1 else 0
            if n_data_tpl == n_data_md and tpl_rows:
                for ri in range(1, len(trs)):
                    tcs = trs[ri].findall(qn("w:tc"))
                    md_row = md_tbl["rows"][ri] if ri < len(md_tbl["rows"]) else []
                    # 模板行单元格数 ≠ md 行值数：跳过该行，保留模板原内容
                    # （如回头曲线技术指标表头行：模板 40 跨 2 列=4 格 vs md 5 值，逐格填会错位）
                    if len(tcs) != len(md_row):
                        continue
                    for ci, tc in enumerate(tcs):
                        if ci < len(md_row):
                            # 传入 tbl_red_rpr：模板空白占位格填入数据后统一标红；
                            # 模板已有文字的格（固定红字/固定黑字）不受影响
                            _set_cell_text(tc, str(md_row[ci]), red_rpr=tbl_red_rpr)
            else:
                trs = el.findall(qn("w:tr"))
                md_rows = md_tbl["rows"]
                # md 表头行数：连续"表头特征"行（表12.1-2/3 双层表头 r0 跨列 + r1 子表头；
                # 数据行含桩号/数值）。表头特征=无数字且非全？占位——2026-08-20 修复：
                # 原逻辑按"连续无数字行"统计，把全？占位数据行（如第11章汇总表）误判为表头，
                # 导致 md_data 为空、动态重建零行、模板表不填充。
                md_hdr_n = 0
                for row in md_rows:
                    if _is_group_row(row):
                        break          # 分组行既非表头也非数据，停止表头行统计
                    if _is_md_header_row(row):
                        md_hdr_n += 1
                    else:
                        break
                md_data = md_rows[md_hdr_n:]
                # 模板保留表头行数 = md 表头行数（栋哥模板表头结构与 md 一致）
                keep_n = min(md_hdr_n, len(trs))
                for tr in trs[keep_n:]:
                    el.remove(tr)
                header_trs = trs[:keep_n]
                ref_tr = header_trs[-1] if header_trs else (trs[0] if trs else None)
                ref_tcs = ref_tr.findall(qn("w:tc")) if ref_tr is not None else []
                # 列数 = 模板表头展开列数（表12.1-2/3 多层表头 r1 12tc = gridSpan 展开 12 列；
                # 单层表头如"下行方向相邻路段运行速度协调性不良路段"模板 6 列 vs md 7 列含"车型"，
                # 用 md 列数会产生多余列（备注重复）——栋哥 2026-08-20）
                n_cols = len(ref_tcs) if ref_tcs else (len(md_data[0]) if md_data else 1)
                # 列映射：单层表头保留原 col_map（列名不同时对齐）；
                # 多层表头（表12.1-2/3）md 数据行列序 = 模板 gridSpan 展开列序，纯顺序映射
                col_map = {}
                if keep_n == 1:
                    header_tr = header_trs[0] if header_trs else None
                    header_tcs = header_tr.findall(qn("w:tc")) if header_tr is not None else []
                    tpl_header = ["".join(x.text or "" for x in tc.iter(qn("w:t"))).strip()
                                  for tc in header_tcs]
                    md_header = md_rows[0] if md_rows else []
                    col_map = _tbl_col_map(tpl_header, md_header)
                for md_row in md_data:
                    # 方向分组行（如"上行方向"）：生成跨列合并行，不再跳过
                    # （栋哥 2026-08-31：表5.1-6 需保留上/下行方向分组）
                    if _is_group_row(md_row):
                        el.append(_build_group_row(ref_tcs, md_row[0], n_cols))
                        continue
                    tr = OxmlElement("w:tr")
                    for ci in range(n_cols):
                        tc = OxmlElement("w:tc")
                        # 复制表头对应列 tcPr（含 tcBorders 边框/tcW 列宽），保证表格线完整
                        # （栋哥 2026-08-13：视距核查表等动态表边框是单元格级 tcBorders，重建行必须继承）
                        tcPr = None
                        if ci < len(ref_tcs):
                            hdr_tcPr = ref_tcs[ci].find(qn("w:tcPr"))
                            if hdr_tcPr is not None:
                                tcPr = copy.deepcopy(hdr_tcPr)
                                for tag in ("w:vMerge", "w:gridSpan"):
                                    e = tcPr.find(qn(tag))
                                    if e is not None:
                                        tcPr.remove(e)
                        if tcPr is None:
                            tcPr = OxmlElement("w:tcPr")
                        if tcPr.find(qn("w:vAlign")) is None:
                            va = OxmlElement("w:vAlign")
                            va.set(qn("w:val"), "center")
                            tcPr.insert(0, va)
                        tc.append(tcPr)
                        p = OxmlElement("w:p")
                        pPr = OxmlElement("w:pPr")
                        ps = OxmlElement("w:pStyle")
                        ps.set(qn("w:val"), "af5")
                        pPr.append(ps)
                        p.append(pPr)
                        r = OxmlElement("w:r")
                        # 填充文字沿用本表模板红字样式（栋哥 2026-09-01）；
                        # 表内无红字时回退标准红字，避免数据行变黑字
                        if tbl_red_rpr is not None:
                            r.append(copy.deepcopy(tbl_red_rpr))
                        else:
                            _rPr = OxmlElement("w:rPr")
                            _col = OxmlElement("w:color")
                            _col.set(qn("w:val"), "FF0000")
                            _rPr.append(_col)
                            _rPr.append(OxmlElement("w:b"))
                            r.append(_rPr)
                        t = OxmlElement("w:t")
                        src = col_map.get(ci, ci)
                        t.text = str(md_row[src]) if src is not None and src < len(md_row) else ""
                        t.set(qn("xml:space"), "preserve")
                        r.append(t)
                        p.append(r)
                        tc.append(p)
                        tr.append(tc)
                    el.append(tr)
                # 【修复 2026-08-20】动态重建 tblGrid：模板原 tblGrid 列数=物理列数
                # （如表12.1-2 只有 8 个 gridCol），但 gridSpan=2 的格子实际占 2 列 →
                # Word 渲染时数据行 12 个 tc 网格列不够、自动重算引发"竖排换行/文本溢出
                # 上一行"。按 ref_tcs 展开列数 + 数据列最大字符数等宽估算重建 tblGrid。
                # 栋哥 2026-08-20 反馈：表12.1-2/3 表格错位（"运行速度（km/h）"切两行）。
                # 注：lxml 不支持嵌套命名空间路径，qn("w:tcPr/w:gridSpan") 不可用，
                # 改为手动 find tcPr 再 find gridSpan（栋哥 2026-08-20）
                def _gs(tc):
                    tcPr = tc.find(qn("w:tcPr"))
                    if tcPr is None:
                        return 1
                    g = tcPr.find(qn("w:gridSpan"))
                    return int(g.get(qn("w:val"))) if g is not None else 1
                ref_grid_cols = sum(_gs(tc) for tc in ref_tcs) if ref_tcs else len(ref_tcs)
                # tblGrid 总宽 9000 twips（≈ 6.25 英寸，标准 A4 页面文本区）
                total_w = 9000
                widths = []
                for ci in range(ref_grid_cols):
                    max_len = 1
                    for md_row in md_data:
                        if ci < len(md_row):
                            v = str(md_row[ci] or "")
                            if v.strip():
                                max_len = max(max_len, len(v))
                    w = max(600, min(max_len * 220, int(total_w / max(ref_grid_cols, 1) * 1.5)))
                    widths.append(w)
                # 等比缩放到 total_w
                if sum(widths) != total_w:
                    ratio = total_w / sum(widths)
                    widths = [max(400, int(w * ratio)) for w in widths]
                    diff = total_w - sum(widths)
                    widths[-1] += diff
                tblGrid = el.find(qn("w:tblGrid"))
                if tblGrid is not None:
                    for gc in tblGrid.findall(qn("w:gridCol")):
                        tblGrid.remove(gc)
                else:
                    tblGrid = OxmlElement("w:tblGrid")
                    tblPr_el = el.find(qn("w:tblPr"))
                    if tblPr_el is not None:
                        tblPr_el.addnext(tblGrid)
                    else:
                        el.insert(0, tblGrid)
                for w in widths:
                    gc = OxmlElement("w:gridCol")
                    gc.set(qn("w:w"), str(w))
                    tblGrid.append(gc)
    return normative_elems


def _fill_inline_red_runs(body, md_files=None, road_class=""):
    """段内嵌入的红字 ？run 替换（栋哥 2026-08-12 反馈：第4章运行速度评价等段中？）。

    修复（2026-08-19）：原 INLINE_PATTERNS 中大量硬编码 G888 项目（Vd=40）数值
    （"本项目设计速度为40km/h"、"41处不满足240m（6Vd）"、"≥240m"、回头曲线/平曲线/竖曲线/
    平面交叉/交通量等具体数字），导致非 G888 项目 docx 正文与 md 不一致。
    现改为：匹配到 G888 数值的模式，优先用 `_extract_md_facts` 从 md 提取的真实数值覆盖；
    提取不到时保留原值（宁缺勿错，不产生错误数字）。
    """
    # 栋哥 2026-09-07：2.3「服务水平」小节已删除，模板亦无「本项目设计通行能力为…」段，
    # 原 cap_values 提取与注入整体移除（曾为死代码：模板无对应段落，从未命中）。
    facts = _extract_md_facts(md_files, road_class=road_class)
    INLINE_PATTERNS = [
        # ============ 第4章 运行速度协调性评价 ============
        ("本项目采用设计速度", ["40", "二"]),
        ("上行方向小型车运行速度基本保持在", ["30", "64", "15", "45"]),
        ("上行方向小型车的运行速度差值的绝对值均为|Δv85|", ["20", "15"]),
        ("上行方向存在？处大型车运行速度差值的绝对值|Δv85|≥", ["6", "20", "15"]),
        ("上行方向存在？处小型车运行速度协调性不良的路段", ["13"]),
        ("下行方向小型车运行速度基本保持在", ["30", "65", "25", "50"]),
        ("下行方向小型车的运行速度差值的绝对值均为|Δv85|", ["20", "15"]),
        ("下行方向大型车的运行速度差值的绝对值均为|Δv85|", ["20", "15"]),
        ("根据运行速度预测结果，本项目上行方向车辆运行速度较为离散",
         ["30", "64", "15", "45", "30", "65", "25", "50"]),

        # ============ 第5章 路线 ============
        # 5.1.1 直线长度
        ("本项目设计速度为？km/h，可知同向曲线间", ["40", "240", "80"]),
        ("由表5.1-2、？可知，本项目同向曲线间直线长度有？处？，反向曲线间直线长度有？处？；但是按照",
         ["表5.1-2", "41", "不满足240m（6Vd）", "51", "不满足80m（2Vd）", "满足规范要求"]),
        ("本项目全线？长直线路段", ["无"]),
        ("本项目有？处同向曲线间直线长度、？处反向曲线间直线长度？，根据",
         ["41", "51", "不满足规范要求", "满足规范要求"]),
        # 回头曲线弯道内侧（桩号范围由 md 动态提取，见 facts["switchback_segs"]）
        # 兜底改全"？"：原硬编码"回头曲线路段"未剥尾部"段"字，接模板黑字"段、"后
        # 叠成"回头曲线路段段"（2026-09-02 修）。模板坑位本项目为 5 处（回头曲线 5 处）。
        ("本项目回头曲线，其前后线形连续、均匀，其两端均设有过渡性曲线。但由于",
         ["？", "？", "？", "？", "？"]),
        # 平曲线半径（小结版，无"经核查"前缀）
        ("但上行方向有？处，下行方向有？处平曲线半径不满足运行速度条件下最小平曲线要求",
         ["6", "9"]),
        # 5.1.2 平曲线半径
        ("经核查，本项目上行方向共有？处、下行方向共有？处平曲线半径不满足", ["6", "9"]),
        ("经核查，本项目上行方向有", ["6", "9"]),
        ("经核查，本项目推荐线的缓和曲线长度最小值为", ["35.0"]),
        # 2026-09-01：以下三条的 G888 硬编码数值（37/16/7）改为"？"占位——
        # 本表是**无 md 时的兜底**，把 G888 的数字填进别的项目属编造（栋哥明令禁止）。
        # 有 md 时会被下方 facts 动态 _set 覆盖，故此改动不影响正常路径。
        # 另：模板"？"前已有"均"字，值不能再带"均"（否则「均均满足规范要求」）。
        ("经核查，本项目全线存在？处S型曲线，均？。", ["？", "满足规范要求"]),
        ("经核查，本项目全线存在？处卵型曲线", ["？", "？", "不满足规范要求", "？"]),
        ("经检查，本项目全线共存在？处小偏角，经过计算", ["？", "满足规范要求"]),
        ("经核查，本项目最短平曲线长度为", ["70.2", "111"]),
        # 5.1.5 回头曲线
        ("本项目全线共设置", ["5", "9395.9", "687.1", "590.5", "14153.1", "40"]),
        ("本项目全线回头曲线均采用", ["30", "均满足规范要求"]),
        # 5.2 视距核查兜底（2026-09-07 整改：数值一律"？"占位——此前填的 1/6、48/63
        # 等为历史项目硬编码，md 缺失时会把别的项目的处数填进本项目属编造；
        # 有 md 时由 facts 动态 _set 覆盖真实值，表前/表后段另由 _FILL_MAP_PARA 整段替换）
        ("上行方向共有？处曲线路段小型车停车视距存在不足，下行方向共有？处曲线路段小型车停车视距存在不足",
         ["？", "？"]),
        ("上行方向共有？处曲线路段大型车停车视距存在不足，下行方向共有？处曲线路段大型车停车视距存在不足",
         ["？", "？"]),
        ("上行方向共有？处曲线路段会车视距存在不足，下行方向共有？处曲线路段会车视距存在不足",
         ["？", "？"]),
        ("上行方向共有？处圆曲线路段超车视距存在不足，下行方向共有？处圆曲线路段超车视距存在不足",
         ["？", "？"]),
        ("本项目本项目上行方向共有？处曲线路段小型车停车视距存在不足",
         ["？", "？", "？", "？", "？"]),
        # 会车/超车视距建议句（？min）
        ("至少在？min的行车距离内提供一次超车机会", ["3"]),
        # 5.2 固有横净距：2026-09-07 起改由 _FILL_MAP_PARA 段落级整段替换（数据不再硬编码，
        # 随 ch5 技能层输出走）。以下三条硬编码 values 已删除（曾因"？"数与 values 数不等
        # 而静默失效，导致模板 idx357/358 提示词原样残留）：
        #   ("本项目综合拟定挖方边坡坡度取", ["1", "0.5"])
        #   ("本项目中，小型车目高采用", ["1.2", "1", "0.5", …])
        #   ("对大型车视距而言，大型车的视高取为", ["2.0", "1", "0.5", …])
        # 5.3 纵断面
        ("经核查，本项目凸形竖曲线最小半径为", ["800.0", "795.606", "34.6", "均满足规范要求"]),
        ("经核查，本项目凸形竖曲线最小半径为？m，大于计算所得", ["800.0"]),
        ("经核查，本项目凹型形竖曲线最小半径为？m，大于计算所得", ["795.606"]),
        ("经核查，本项目最小纵坡为？%，满足排水需求", ["0.3"]),
        ("经核查，本项目最大纵坡为", ["7.0", "均满足规范要求"]),
        ("经核查，本项目上行方向连续上坡路段可以划分为", ["2", "2", "2", "2"]),
        ("经核查，本项目下行方向为连续下坡路段，根据表5.3-3", ["均满足规范要求"]),
        # 5.4 横断面
        ("本项目设计速度为？km/h，路基宽度为", ["40", "8.5", "0.75", "3.5", "3.5", "0.75"]),
        ("本项目存在？种横断面过渡", ["3"]),
        ("经核查，本项目紧急停车带宽度为", ["3.5", "40", "70"]),
        ("本项目隧道横断面指标为：", ["9", "0.75", "0.25", "3.5", "3.5", "0.25", "0.75"]),
        ("本项目路基段断面宽度为？m，两者之间存在差异", ["8.5"]),
        ("经核查，本项目在隧道洞口，设置了护栏过渡段", ["满足要求"]),
        # 2026-09-08 方案B填空法恢复（曾于同日随方案A整段替换误删）：桥头 idx518 走
        # 「_FILL_MAP_PARA 整段替换剥壳落"？骨架" → 本 INLINE 后置填值」两步链。
        # 兜底硬编码（GX 0.5/8.0/9.0）按 2026-09-07 视距处数同款范式改"？"占位——
        # 无 md 时把本项目数值填进别的项目属编造；有 md 时被下方 _set 动态覆盖。
        ("本项目桥梁横断面组成为：？m护栏+？m车行道+？m护栏=？m", ["？", "？", "？", "？"]),
        ("经核查，本项目桥梁段宽度与路基段宽度存在差异", ["满足要求"]),
        ("经核查，本项目车道宽度、路肩宽度等指标", ["均满足规范要求"]),

        # ============ 第5章小结 ============
        ("本项目缓和曲线长度、平曲线长度", ["均满足规范要求"]),
        # 同 2065 行注释：G888 数字（37/16/7）→ "？"；模板"？"前已有"均"字，值去"均"
        ("本项目全线存在？处S型曲线，均？；全线存在？处卵型曲线",
         ["？", "满足规范要求", "？", "？", "不满足规范要求"]),
        ("本项目全线共存在？处小偏角，平曲线长度与角度比值均", ["？", "满足规范要求"]),
        ("本项目回头曲线的间距、线形等", ["均满足规范要求"]),
        ("为车辆预测运行速度水平为？路段", ["较高"]),
        ("本项目全线凸形竖曲线、凹形竖曲线停车视距", ["均满足规范要求"]),
        # 模板句「…竖曲线长度均？。」——"均"字模板已有，值去"均"
        ("本项目最小纵坡、最大纵坡、竖曲线半径、竖曲线长度均", ["满足规范要求"]),
        # 栋哥 2026-09-07：原「本项目服务水平为？级，因此…无需设置爬坡车道」——2.3 已删除
        # 服务水平小节，该值无出处；改为按运行速度/纵坡论证（JTG D20-2017 表8.4.1 容许最低速度）。
        # 段落红字"？"由 2 个（服务水平级 + 平均纵坡）减为 1 个，values 必须同步是单值。
        ("本项目连续上坡路段大型车运行速度未降低至《公路路线设计规范》（JTG D20—2017）表8.4.1规定的容许最低速度以下，"
         "因此根据规范要求，无需设置爬坡车道；本项目连续下坡路段的平均纵坡",
         ["均满足规范要求"]),
        ("本项目紧急停车带交安设施设置情况为？、完善；桥头、隧道洞口横断面的过渡顺畅",
         ["较完善", "均满足规范要求"]),
        ("本项目车道宽度、路肩宽度等指标", ["均满足规范要求"]),

    # 栋哥 2026-09-07：原「本项目设计通行能力为？，v/C=？，服务水平为？，满足要求」兜底映射
    # 与其动态注入块一并删除——模板无该段落（从未命中），且 2.3 服务水平小节已整体移除。

    # ============ 第9章 平面交叉 ============
        # 2026-09-01：G888 硬编码（52/524/10/649）→ 全"？"兜底。
        # 尤其第 5 位原为"基本满足要求"——**评价词填在数字位**（该位语义是
        # "不满足最小间距的处数"），渲染成「共有基本满足要求处间距不满足」。
        ("本项目全线（左右侧）共设置？处平面交叉，平均间距？m；若除开？处机耕道",
         ["？", "？", "？", "？", "？"]),
        ("①本项目受地形限制，局部平面交叉交角≤？°，建议有条件时优化交叉口线形设计，若确实存在困难时，应做好渠化设计，确保视距良好；②本项目平面交叉的岔数、交叉形式等？；③本项目渠化设计？",
         ["45", "满足规范要求", "合理"]),
        ("本项目平面交叉中，主要交叉口采用无优先交叉交通管理方式",
         ["合理"]),

        # ============ 第10章 交通工程及沿线设施 ============
        ("经核查，本项目已根据项目的等级标准，全线设置了较为完善的交通标志系统",
         ["基本满足要求"]),
        ("①交通标志平面图中，建议调整交通标志版面配色，确保版面样式、颜色",
         ["符合规范要求"]),
        ("经核查，本项目交通标线设置情况为", ["较为齐全", "基本符合规范要求"]),
        ("①？、？位置交叉口，核查被交道路左转半径", ["各平面交叉口", "各平面交叉口"]),
        ("②标准路段标线设计图中，核查标线？mm的说法", ["1.5"]),
        ("经核查，本项目路侧护栏形式和防护等级选取", ["基本符合规范要求"]),
        ("①本项目土路肩宽度为？cm，护栏大样图中所给设置护栏所需宽度为？cm",
         ["75", "50"]),
        ("经核查，本项目其他交安设施设置基本齐全，设施设置内容、材料选型等",
         ["合理"]),

        # ============ 第11章 评价结论与建议 ============
        ("但本项目运行速度水平为？，在运行速度条件下部分指标评价结果为",
         ["较高", "部分不满足规范要求"]),
        ("本项目整体运行速度水平为", ["较高"]),
        # G000 静态值模式已删除（2026-08-20）：原 ("存在？处回头曲线（平曲线半径为？m），局部平面线形采用极限值",
        # ["5","30","60","7.0"]) 会误匹配**第3章项目特点分析**同句式红字段，把 G000 数据
        # （5处回头曲线/30m/60m/7.0%）填进新项目（万笋）docx。改由 _extract_md_facts 的
        # switchback_n/回头曲线半径/最大纵坡动态填充；提取不到保留"？"（宁缺勿错）。
        ("上行方向存在？处小型车运行速度协调性？的路段，为加速路段",
         ["13", "不良", "良好"]),
        ("上行方向和下行方向所有车型运行速度与设计速度协调性", ["不良"]),
        ("本项目上下行方向桥梁与引线路段的运行速度协调性", ["良好"]),
        ("本项目桥梁引线段线形设计", ["合理"]),
        ("本项目桥头位置横断面过渡顺适", ["满足要求"]),
        ("本项目桥梁护栏等级", ["满足规范要求"]),
        ("本项目隧道横断面尺寸？；隧道洞口横断面存在突变", ["满足规范要求", "满足要求"]),
        ("本项目隧道均呈东西走向", ["基本满足要求"]),
        ("本项目隧道洞门形式选择合理", ["满足要求"]),
        # ?1 语义是"不满足最小间距的处数"（本项目 1 处），不是平面交叉总数；
        # G888 硬编码 52 会填成「共有52处平面交叉间距基本满足要求」，与事实相反。
        ("本项目共有？处平面交叉间距", ["？", "基本满足要求"]),
        ("本项目平面交叉的岔数、交叉形式、渠化设计？；本项目局部平面交叉交角≤",
         ["合理", "45"]),
        ("本项目平面交叉交通管理方式", ["合理"]),
        ("本项目交通标志设计？，建议：①交通标志平面图中",
         ["基本满足要求", "符合规范要求"]),
        ("本项目交通标线设计？，建议：①", ["基本满足要求", "各平面交叉口", "各平面交叉口", "1.5"]),
        ("本项目路侧护栏设计？，建议：①本项目土路肩宽度为",
         ["基本符合规范要求", "75", "50"]),
        ("本项目其他交安设施设计基本齐全", ["合理"]),
        ("本项目全线线形总体情况为？，主要设计指标的采用、沿线设施的布设、安全设施的设置等符合性为？",
         ["良好", "基本符合"]),
        # 注：回头曲线模式的动态值写在下方 `if facts:` 块内（_set 定义在 2233 行，
        # 列表字面量构造期间尚不存在，曾误插此处 → UnboundLocalError → 填空法整体
        # 异常 → 回退重建法 → 全篇红字丢失，2026-09-01 修）。
        # 栋哥 2026-09-07：模板第11章该句已删去「，服务水平为？」分句（2.3 服务水平小节整体
        #   移除，不留残留引用），phrase 与取值列表同步去掉末位。G888 数字（7310/73）改"？"兜底。
        ("本项目特征年交通量约为？pcu/d，整体交通量为？，运行交通量中主要以？为主，占比约？%",
         ["？", "较小", "小型客车", "？"]),
        ("本项目大部分路段会车视距存在不足，建议设计单位绘制视距包络图",
         ["3"]),
        # 兜底（无 md 时）：四个数字位全留"？"，避免 G888 数值跨项目误填
        ("存在？处回头曲线（平曲线半径为？m），局部平面线形采用极限值（平曲线半径为？m）",
         ["？", "？", "？", "？"]),
    ]
    # 动态替换（2026-08-19）：G888 硬编码数值模式 → 用 md 提取的真实值覆盖（Vd 相关动态计算）
    if facts:
        _ds = facts.get("design_speed") or 40
        _6vd, _2vd = _ds * 6, _ds * 2

        def _set(phrase, values):
            for _i, (_p, _v) in enumerate(INLINE_PATTERNS):
                if _p == phrase:
                    INLINE_PATTERNS[_i] = (phrase, values)
                    return True
            return False

        _f1 = facts.get  # 简写：key → 值或 None
        # 模板占位符为「？级公路」，而 road_class 取值为完整「二级公路」，
        # 填「？」时须剥离「级公路」后缀，仅留等级汉字（如「二」），
        # 否则成品出现「二级公路级公路」/「二级级公路」串字（P2）。
        # 注意：仅此处填「？级公路」占位符须剥离；第11章「%s不低于四级」(2072行)
        # 仍需完整 road_class（如「二级公路不低于四级」），故不可全局改 road_class。
        _set("本项目采用设计速度",
             [str(_ds), (facts.get("road_class") or "二").replace("级公路", "") or "二"])
        _set("本项目设计速度为？km/h，可知同向曲线间",
             [str(_ds), str(_6vd), str(_2vd)])
        _set("本项目设计速度为？km/h，路基宽度为",
             [str(_ds), facts.get("roadway_width") or "8.5",
              "0.75", "3.5", "3.5", "0.75"])
        _set("由表5.1-2、？可知，本项目同向曲线间直线长度有？处？，反向曲线间直线长度有？处？；但是按照",
             ["表5.1-2",
              str(facts.get("same_short") or "？"),
              "不满足%dm（6Vd）" % _6vd,
              str(facts.get("rev_short") or "？"),
              "不满足%dm（2Vd）" % _2vd,
              "满足规范要求"])
        _set("本项目有？处同向曲线间直线长度、？处反向曲线间直线长度？，根据",
             [str(facts.get("same_short") or "？"),
              str(facts.get("rev_short") or "？"),
              "不满足规范要求", "满足规范要求"])
        # 数值 → 字符串。**不能用 `v or "？"`**：v=0 是 falsy，会被吞成"？"，
        # 例如本项目「若除开0处机耕道」的 0 曾显示成"？"（2026-09-01 修）。
        def _s(v):
            return str(v) if v is not None else "？"

        _set("本项目全线共设置",
             [str(facts.get("switchback_n") or "0")] +
             (facts.get("switchback_gaps") or ["—"] * 4)[:4] +
             [str(_ds)])
        _set("经核查，本项目最短平曲线长度为",
             [facts.get("min_curve_len") or "？",
              str(facts.get("curve_len_between") or "？")])
        _set("经核查，本项目推荐线的缓和曲线长度最小值为",
             [facts.get("min_spiral") or "？"])
        _set("经核查，本项目最大纵坡为",
             [facts.get("max_grade") or "？", "均满足规范要求"])
        _set("经核查，本项目凸形竖曲线最小半径为",
             [facts.get("convex_radius") or "？",
              facts.get("concave_radius") or "？",
              "34.6", "均满足规范要求"])
        _set("经核查，本项目上行方向共有？处、下行方向共有？处平曲线半径不满足",
             [str(facts.get("up_bad_r")) if facts.get("up_bad_r") is not None else "？",
              str(facts.get("down_bad_r")) if facts.get("down_bad_r") is not None else "？"])
        _set("经核查，本项目上行方向有",
             [str(facts.get("up_bad_r")) if facts.get("up_bad_r") is not None else "？",
              str(facts.get("down_bad_r")) if facts.get("down_bad_r") is not None else "？"])
        _set("但上行方向有？处，下行方向有？处平曲线半径不满足运行速度条件下最小平曲线要求",
             [str(facts.get("up_bad_r")) if facts.get("up_bad_r") is not None else "？",
              str(facts.get("down_bad_r")) if facts.get("down_bad_r") is not None else "？"])
        # 两条模板句均为「…比值均？。」——"均"字模板已有，值不能再带"均"
        _set("经检查，本项目全线共存在？处小偏角，经过计算",
             [str(facts.get("small_angle") or "？"), "满足规范要求"])
        _set("本项目全线共存在？处小偏角，平曲线长度与角度比值均",
             [str(facts.get("small_angle") or "？"), "满足规范要求"])
        _set("上行方向共有？处曲线路段小型车停车视距存在不足，下行方向共有？处曲线路段小型车停车视距存在不足",
             [str(facts.get("sight_sm_up")) if facts.get("sight_sm_up") is not None else "？",
              str(facts.get("sight_sm_dn")) if facts.get("sight_sm_dn") is not None else "？"])
        _set("上行方向共有？处曲线路段大型车停车视距存在不足，下行方向共有？处曲线路段大型车停车视距存在不足",
             [str(facts.get("sight_lg_up")) if facts.get("sight_lg_up") is not None else "？",
              str(facts.get("sight_lg_dn")) if facts.get("sight_lg_dn") is not None else "？"])
        # 5.2 视距小结句（第5章小结/第11章红黑混排段，5 个"？"：小型车上/下、大型车上/下、
        # 速度水平描述词）。2026-09-07 整改：INLINE 兜底硬编码（1/6/0/0/"较高"）已改"？"，
        # 此处按 ch5 md 动态喂真实处数（与表5.2-1/5.2-2 同口径）；第5值为模板固定描述词。
        _set("本项目本项目上行方向共有？处曲线路段小型车停车视距存在不足",
             [str(facts.get("sight_sm_up")) if facts.get("sight_sm_up") is not None else "？",
              str(facts.get("sight_sm_dn")) if facts.get("sight_sm_dn") is not None else "？",
              str(facts.get("sight_lg_up")) if facts.get("sight_lg_up") is not None else "？",
              str(facts.get("sight_lg_dn")) if facts.get("sight_lg_dn") is not None else "？",
              "较高"])
        _set("上行方向共有？处曲线路段会车视距存在不足，下行方向共有？处曲线路段会车视距存在不足",
             [str(facts.get("sight_meet_up")) if facts.get("sight_meet_up") is not None else "？",
              str(facts.get("sight_meet_dn")) if facts.get("sight_meet_dn") is not None else "？"])
        _set("上行方向共有？处圆曲线路段超车视距存在不足，下行方向共有？处圆曲线路段超车视距存在不足",
             [str(facts.get("sight_over_up")) if facts.get("sight_over_up") is not None else "？",
              str(facts.get("sight_over_dn")) if facts.get("sight_over_dn") is not None else "？"])
        # 模板句：「共设置？处平面交叉，平均间距？m；若除开？处机耕道，则平均间距为？m；
        # 平面交叉中，共有？处间距不满足上表的要求」——5 个？依次是
        # 处数 / 平均间距 / 机耕道处数 / 除开后平均间距 / **不满足处数**。
        # 2026-09-01 修正：原第 4、5 位是 G888 硬编码 "649" 和 "基本满足要求"——
        # 649 与本项目 md 的 524m 对不上；"基本满足要求"是**评价词却填在数字位**，
        # 渲染成「共有基本满足要求处间距不满足上表的要求」，语无伦次。
        _set("本项目全线（左右侧）共设置？处平面交叉，平均间距？m；若除开？处机耕道",
             [_s(facts.get("junction_n")),
              facts.get("junction_dist") or "？",
              _s(facts.get("junction_farm")),
              facts.get("junction_dist") or "？",
              _s(facts.get("junction_short_n"))])
        # 模板句（第11章）：「本项目共有？处平面交叉间距？，大部分为等外道路机耕道…」
        # ?1 是**不满足间距的处数**（本项目 1 处），不是平面交叉总数（52 处）。
        _set("本项目共有？处平面交叉间距",
             [_s(facts.get("junction_short_n")), "基本满足要求"])
        # 栋哥 2026-09-07：末位「服务水平为？」已随模板一并删除
        _set("本项目特征年交通量约为？pcu/d，整体交通量为？，运行交通量中主要以？为主，占比约？%",
             [facts.get("traffic_volume") or "？", "较小", "小型客车", "73"])
        # 模板句为「…存在？处S型曲线，均？…」——"均"字模板已有，
        # 值不能再带"均"，否则渲染成「均均满足规范要求」（2026-09-01 修）。
        # ⚠️ phrase 必须带"经核查，"前缀、与 INLINE_PATTERNS 里的条目**逐字相等**，
        # 否则 _set 静默失配 → 继续用 G888 硬编码 37（本项目 md 无 S 型曲线数据）。
        _set("经核查，本项目全线存在？处S型曲线，均？。",
             [str(facts.get("s_curve") or "？"), "满足规范要求"])
        # 模板句（4 个"？"）：「存在？处卵型曲线，其中有？处？。针对？段落，建议…」
        # ?1=卵形总数 25  ?2=**不满足**处数 10（2026-09-01 修：原填 o_curve 总数，
        #    会渲染成"有25处不满足"，与 md"15处满足、10处不满足"矛盾）
        # ?3=结论  ?4=针对段落
        #   （2026-09-02 修：原注释判"md 无明确段落名"故硬编码"？"，但 md 第5章
        #    （二）卵形曲线段已明确写「针对不满足规范要求段落，建议尽量调整优化线形…」，
        #    故改为该表述——取自 md 原文，非编造）
        # ⚠️ phrase 必须**逐字等于**静态条目的 phrase（含"经核查，"前缀）——_set 用
        # `_p == phrase` 判等（2227 行），前缀不一致则静默失配、继续走静态兜底的全"？"
        # （2026-09-01 修：原缺"经核查，"前缀，导致此条从未生效）
        _set("经核查，本项目全线存在？处卵型曲线",
             [str(facts.get("o_curve") or "？"),
              str(facts.get("o_curve_bad") or "？"), "不满足规范要求",
              "不满足规范要求"])
        # 同 2284 行注释：模板"？"前已有"均"字，值不能再带"均"
        # 模板句（5 个"？"）：「存在？处S型曲线，均？；全线存在？处卵型曲线，其中有？处？。」
        # ?4 同 2328 行注释：应为**不满足**处数（10），非总数（25）
        _set("本项目全线存在？处S型曲线，均？；全线存在？处卵型曲线",
             [str(facts.get("s_curve") or "？"), "满足规范要求",
              str(facts.get("o_curve") or "？"),
              str(facts.get("o_curve_bad") or "？"), "不满足规范要求"])
        # ---- 第4章 V85 区间 / 不良路段处数（G888 硬编码 → md 真实值）----
        if facts.get("v85_42_up"):
            _set("上行方向小型车运行速度基本保持在", facts["v85_42_up"])
        if facts.get("v85_42_dn"):
            _set("下行方向小型车运行速度基本保持在", facts["v85_42_dn"])
        if facts.get("v85_44"):
            _set("根据运行速度预测结果，本项目上行方向车辆运行速度较为离散", facts["v85_44"])
        _b = facts.get
        if _b("bad_up_l") is not None:
            _set("上行方向存在？处大型车运行速度差值的绝对值|Δv85|≥",
                 [str(_b("bad_up_l")), "20", "15"])
        if _b("bad_up_s") is not None:
            _set("上行方向存在？处小型车运行速度协调性不良的路段", [str(_b("bad_up_s"))])
        if _b("bad_dn_l") is not None:
            _set("下行方向存在？处大型车运行速度差值的绝对值|Δv85|≥",
                 [str(_b("bad_dn_l")), "20", "15"])
        if _b("bad_dn_s") is not None:
            _set("下行方向存在？处小型车运行速度协调性不良的路段", [str(_b("bad_dn_s"))])
        if _b("bad_up_s") is not None:
            _set("上行方向存在？处小型车运行速度协调性？的路段，为加速路段",
                 [str(_b("bad_up_s")), "不良", "良好"])
        # ---- 第7/8章 桥隧横断面（无桥/无隧填"？"保留红字，不填 G888）----
        _set("本项目隧道横断面指标为：",
             facts.get("tunnel_section") or ["？"] * 7)
        # 2026-09-08 方案B填空法恢复：数值由 _extract_md_facts 从当前项目第7章桥说明
        # 动态抓取（跨项目安全）；取不到时 ["？"]*4 保留红字占位（待数据确认，不编造）。
        _set("本项目桥梁横断面组成为：？m护栏+？m车行道+？m护栏=？m",
             facts.get("bridge_section") or ["？"] * 4)
        _set("经核查，本项目紧急停车带宽度为",
             facts.get("emergency_bay") or ["？", "？", "？"])
        if facts.get("roadway_width"):
            _set("本项目路基段断面宽度为？m", [facts["roadway_width"]])
        # ---- 第11章 回头曲线 / 极限指标（4 个"？"）----
        # 原 G000 静态值版本（2026-08-20 删）会把 G888 的 5处/30m/60m/7.0% 填进别的
        # 项目，故当时整条删除；现改由 _extract_md_facts 动态提取，数据取自当前项目
        # md，不再有跨项目污染，取不到一律"？"（禁止编造）。
        # 处数优先用第11章自身口径 switchback_n_ch11——本项目 md 内部矛盾：
        # 第5章写"0处回头曲线"，第3/10/11章均写"5处（最小半径30m）"，各章按各章口径填。
        # ⚠ 0-falsy 坑（2026-09-09 修）：原写 `facts.get("switchback_n") or "？"`，
        #   无回头曲线的项目 switchback_n=0 → 被判 falsy → 填"？"，产物即
        #   「存在？处回头曲线」（村道项目实测）。0 是**真值**，必须照填。
        _sw_n = facts.get("switchback_n_ch11")
        if _sw_n is None:
            _sw_n = facts.get("switchback_n")
        _set("存在？处回头曲线（平曲线半径为？m），局部平面线形采用极限值（平曲线半径为？m）",
             [str(_sw_n) if _sw_n is not None else "？",
              str(facts.get("switchback_radius") or "？"),
              str(facts.get("limit_curve_r") or "？"),
              str(facts.get("max_grade") or "？")])
    # ---- 第5章回头曲线段落（5 红坑）：动态填 ZH～HZ 桩号区间 ----
    # 模板该句含 5 个红"？"坑（栋哥 2026-09-02 将模板 4 坑扩为 5 坑，对应 5 处回头曲线），
    # 拼模板黑字"段、"后即「K0+…～K0+…段」；md 产出 5 段则精确填，否则按 5 坑对齐
    # （缺的留"？"）——务必保证 len(values)==模板红坑数，否则 line 2470 的 len 校验不通过、
    # 整段红字不替换，比语病更糟。
    _segs = facts.get("switchback_segs") or []
    if _segs:
        _segs5 = (list(_segs) + ["？"] * 5)[:5]
        _set("本项目回头曲线，其前后线形连续、均匀，其两端均设有过渡性曲线。但由于", _segs5)
    cnt_total = 0
    QM = "？?"  # 全角/半角问号兼容（模板"？"占位可能为半角 U+003F，曾致不匹配）
    for p in body.iter(qn("w:p")):
        # 匹配含问号占位的红色 run（含与文字同 run 的情况，如模板核查红字段
        # "经核查，本项目上行方向共有？处…"——曾因只匹配独立"？"run 且全角判断
        # 导致视距核查红字段"？处"未替换（ST村 2026-08-20））
        red_q_runs = [r for r in p.iter(qn("w:r"))
                      if _is_red_run(r)
                      and any(q in "".join(t.text or "" for t in r.iter(qn("w:t"))) for q in QM)]
        if not red_q_runs:
            continue
        q_count = sum(sum(t.text.count(q) for q in QM)
                      for r in red_q_runs for t in r.iter(qn("w:t")) if t.text)
        ptext = "".join(t.text or "" for t in p.iter(qn("w:t"))).replace("?", "？")
        for phrase, values in INLINE_PATTERNS:
            if phrase in ptext and len(values) == q_count:
                # [N1-DEBUG] 定位「存在7.9处回头曲线」类错配：记录每次命中的 phrase/values/坑数
                if os.environ.get("DOCXGEN_INLINE_DEBUG"):
                    print("[inline-hit] q=%d phrase=%.40s values=%s | ptext=%.60s"
                          % (q_count, phrase, values, ptext), flush=True)
                vi = 0
                for r in red_q_runs:
                    for t in r.iter(qn("w:t")):
                        if t.text and vi < len(values):
                            # 2026-09-08 修：原逻辑每 w:t 只替换 1 个"？"（break 跳出），
                            # 模板固有段"？"分散多 run 时无碍，但 _FILL_MAP_PARA 整段替换
                            # 后的"？骨架"段（如桥头 idx518）为单 run 多"？"，只填第一个
                            # 余下残留。改为同 t 内连续替换。
                            #
                            # 2026-09-09 修（N1/P0）：上面"连续替换"的退出条件写成
                            #   「该 t 无"？"即停」，但**当 values 自身含"？"占位时，
                            #   填完 t.text 仍是"？"，循环不退出 → 后续 values 被全部
                            #   灌进同一个 run**，前一个值被后一个覆盖，最后一个值留在
                            #   第 1 个坑位。实测村道项目：values=['？','？','？','7.9']
                            #   → 第 1 个红 run 连填 4 次 → 产物「存在7.9处回头曲线」
                            #   （最大纵坡 7.9% 错填进回头曲线处数位）。
                            # 正解：以**替换前**该 t 内的"？"个数为上限，填够就换下一个 t。
                            #   桥头 idx518（单 run 多"？"）n_q>1 仍可连填，行为不变。
                            n_q = sum((t.text or "").count(q) for q in QM)
                            _n = 0
                            while vi < len(values) and _n < n_q:
                                _hit = False
                                for q in QM:
                                    if q in t.text:
                                        t.text = t.text.replace(q, str(values[vi]), 1)
                                        vi += 1
                                        _n += 1
                                        _hit = True
                                        break
                                if not _hit:
                                    break
                cnt_total += vi
                break
    # ---- 第5章 紧急停车带「经核查…」结论段（2026-09-02 栋哥定夺：补评价结论）----
    # 模板该节只有「参数段→图→图题」，结论无处落；按同章横断面节范式补在图题之后。
    if facts.get("emergency_bay_conclusion"):
        _insert_para_after_caption(body, "紧急停车带大样图",
                                   facts["emergency_bay_conclusion"])
    return cnt_total


def _insert_para_after_caption(body, caption_text, text, ref_startswith="经核查"):
    """在图题段之后插入一段红字结论，返回是否插入成功（幂等）。

    背景（2026-09-02 栋哥定夺「填真实值 + 补评价结论」）：模板第5章「紧急停车带」节
    结构为「参数段(3个？)→图→图题」，没有承接核查结论的段落；而同章「横断面设置」节
    为「参数段→图→图题→经核查，本项目车道宽度…？。」，是模板自身的既有范式。
    故此处按同一范式，在图题之后补一段。

    样式源：模板中首个以 ref_startswith 开头且含红字的段落，deepcopy 其 w:p 后
    清 run 再写入文本——pPr（样式/缩进/对齐）与 rPr（颜色/字号/字形/加粗）全部继承
    模板，满足「红字铁律」。注意必须在清空 run 之前取样 rPr：清空后 _red_rpr_in
    取不到红色 run 会回退构造 FF0000，等于篡改模板颜色。

    幂等：图题后一段若已是同文案则不重复插入（重复合成不会叠加段落）。
    """
    caption_el = None
    ref_el = None
    for p in body.iter(qn("w:p")):
        ptxt = _para_text(p).strip()
        if caption_el is None and ptxt == caption_text:
            caption_el = p
        if ref_el is None and ptxt.startswith(ref_startswith) and _para_red_text(p):
            ref_el = p
        if caption_el is not None and ref_el is not None:
            break
    if caption_el is None or ref_el is None:
        return False
    nxt = caption_el.getnext()
    if nxt is not None and nxt.tag == qn("w:p") and _para_text(nxt).strip() == text.strip():
        return False
    src_rPr = _red_rpr_in(ref_el)  # 必须在清空 run 之前取样
    new_p = copy.deepcopy(ref_el)
    for child in list(new_p):
        if child.tag != qn("w:pPr"):
            new_p.remove(child)
    r = OxmlElement("w:r")
    if src_rPr is not None:
        r.append(copy.deepcopy(src_rPr))
    t = OxmlElement("w:t")
    t.text = text
    t.set(qn("xml:space"), "preserve")
    r.append(t)
    new_p.append(r)
    caption_el.addnext(new_p)
    return True


def _purge_g000_db52(body):
    """清理模板自带的 G000（贵州平塘）语境残留（栋哥 2026-08-20 确认清理）：
    - 删除含"拟合老路"的 RED 示例句（直线长度核查/小结/第11章小结——md 已提供
      "曲线间直线长度按规范要求执行"新句）
    - 删除设计依据列表中《山区普通公路改扩建工程技术规范》（DB52/T 1609-2021）行
    - 护栏等级选取依据句：删除 DB52 引用，保留 JTG D81-2017
    说明：通用模板按 G000（贵州）项目制作，ST村/万笋 等重庆项目不适用贵州 DB52 规范。
    只处理 body 直接子级段落（不进入 w:tbl，防破坏表格结构）。"""
    removed = 0
    for p in list(body):
        if p.tag != qn("w:p"):
            continue
        full = "".join(t.text or "" for t in p.iter(qn("w:t"))).strip()
        if not full:
            continue
        if "拟合老路" in full:
            p.getparent().remove(p)
            removed += 1
            continue
        if "DB52" in full or "1609" in full:
            if "按照现行" in full:
                # 护栏等级选取依据：保留 JTG D81-2017，删除 DB52 引用。
                # 子串可能跨多个 run（w:t 拆分），按段落全文重写到首个 w:t，其余清空
                # （保留首个 run 的格式属性）。
                new_txt = re.sub(r"及《[^》]*》（DB52/T ?1609[-—]2021）", "", full)
                ts = list(p.iter(qn("w:t")))
                if ts:
                    ts[0].text = new_txt
                    for t in ts[1:]:
                        t.text = ""
                removed += 1
            else:
                # 设计依据列表行等：删除
                p.getparent().remove(p)
                removed += 1
    return removed


def _extract_md_facts(md_files, road_class=""):
    """从 md 提取报告关键数值（设计速度/短直线处数/回头曲线/平曲线/竖曲线/平面交叉/交通量等）。

    修复（2026-08-19）：_fill_inline_red_runs 的 INLINE_PATTERNS 曾硬编码 G888 项目（Vd=40）
    数值（"本项目设计速度为40km/h"、"41处不满足240m"、"≥240m"等），此处改为从 md 提取真实值。
    返回 dict（key 见代码）；提取不到返回 None（对应模式保留原值）。
    """
    if not md_files:
        return None
    def _pick(no):
        """按文件名"第X章_标题.md"取章文本"""
        for md_file in md_files:
            if re.search(r"第%d章" % no, os.path.basename(md_file)):
                try:
                    return open(md_file, encoding="utf-8").read()
                except Exception:
                    return None
        return None
    ch2 = _pick(2)
    ch4 = _pick(4)
    ch5 = _pick(5)
    ch7 = _pick(7)
    ch8 = _pick(8)
    ch9 = _pick(9)
    # 2026-09-01 新增：特征年交通量在第2章常缺失，需回退到第10/11章提取
    ch10 = _pick(10)
    ch11 = _pick(11)

    def _f(regex, text, group=1, default=None):
        m = re.search(regex, text or "")
        try:
            return m.group(group) if m else default
        except (IndexError, AttributeError):
            return default

    facts = {}
    # 设计速度：第5章"本项目设计速度为30km/h"（取第一个，无空格格式）
    m_ds = re.search(r"本项目(?:采用)?设计速度(?:为)?\s*(\d+)\s*km/h", ch5 or "")
    if m_ds:
        facts["design_speed"] = int(m_ds.group(1))
    else:
        m_ds = re.search(r"设计速度(?:为)?\s*(\d+)\s*km/h", ch5 or "")
        if m_ds:
            facts["design_speed"] = int(m_ds.group(1))
    # 公路等级：表单（用户权威选择）优先；否则从第5章"设计速度...的X级公路"提取
    if road_class:
        facts["road_class"] = road_class
    else:
        m_rc = re.search(r"本项目(?:采用)?设计速度(?:\d+km/h)?的([一二三四]级公路)(?:技术标准)?", ch5 or "")
        if m_rc:
            facts["road_class"] = m_rc.group(1)
    # 同向/反向短直线处数（2026-09-14：ch5 句式已改为"夹短直线"，兼容旧的"直线长度"写法；
    # 口径 = 夹短直线，已剔除直线长度为0的径相衔接交点）
    m_s = re.search(r"同向曲线间(?:夹短直线|直线长度)有(\d+)处不满足", ch5 or "")
    if m_s:
        facts["same_short"] = int(m_s.group(1))
    m_r = re.search(r"反向曲线间(?:夹短直线|直线长度)有(\d+)处不满足", ch5 or "")
    if m_r:
        facts["rev_short"] = int(m_r.group(1))
    # 回头曲线
    m_h = re.search(r"全线共设置(\d+)处回头曲线", ch5 or "")
    if m_h:
        facts["switchback_n"] = int(m_h.group(1))
    elif re.search(r"本项目全线无回头曲线", ch5 or ""):
        facts["switchback_n"] = 0
    m_hd = re.search(r"其间距分别为([\d.]+m(?:、[\d.]+m)*)", ch5 or "")
    if m_hd:
        # 模板占位符已含单位（"其间距分别为？m、？m…"），故此处必须剥掉提取值自带的
        # m，否则拼成 "9395.9mm"（2026-09-01 修：曲线集补全后回头曲线有数据才暴露，
        # 此前 switchback_n=0 时该位填 "—"，问题被掩盖）。
        facts["switchback_gaps"] = [x.strip().rstrip("mM")
                                    for x in m_hd.group(1).split("、")]
    # 最短平曲线长度 + 处数
    m_lc = re.search(r"最短平曲线长度为([\d.]+)m", ch5 or "")
    if m_lc:
        facts["min_curve_len"] = m_lc.group(1)
    m_lc_n = re.search(r"共有(\d+)处平曲线长度满足规范规定的最小值要求", ch5 or "")
    if m_lc_n:
        facts["curve_len_between"] = int(m_lc_n.group(1))
    # 缓和曲线最小长度
    m_sp = re.search(r"缓和曲线长度最小值为([\d.]+)m", ch5 or "")
    if m_sp:
        facts["min_spiral"] = m_sp.group(1)
    # 最大纵坡
    m_g = re.search(r"最大纵坡为([\d.]+)%", ch5 or "")
    if m_g:
        facts["max_grade"] = m_g.group(1)
    # 竖曲线最小半径
    m_cv = re.search(r"凸形竖曲线最小半径为([\d.]+)m", ch5 or "")
    if m_cv:
        facts["convex_radius"] = m_cv.group(1)
    m_av = re.search(r"凹(?:型|形)竖曲线最小半径为([\d.]+)m", ch5 or "")
    if m_av:
        facts["concave_radius"] = m_av.group(1)
    # 上行/下行平曲线半径不满足处数（运行速度核查）
    m_br = (re.search(r"上行方向共有(\d+)处、下行方向共有(\d+)处平曲线半径不满足", ch5 or "")
            or re.search(r"上行方向有(\d+)处、下行方向有(\d+)处平曲线半径不满足", ch5 or ""))
    if m_br:
        facts["up_bad_r"] = int(m_br.group(1))
        facts["down_bad_r"] = int(m_br.group(2))
    # 小偏角/S型/卵形
    m_sa = re.search(r"共存在(\d+)处小偏角", ch5 or "")
    if m_sa:
        facts["small_angle"] = int(m_sa.group(1))
    elif re.search(r"本项目全线无小偏角", ch5 or ""):
        facts["small_angle"] = 0
    # ⚠️ 2026-09-01 修：旧正则 r"存在(\d+)处S型曲线"/r"存在(\d+)处卵型曲线" 双重错误——
    # ① 用字错：md 技能层输出的是「S形/卵**形**」，模板才是「S型/卵**型**」，二者不通；
    # ② 句式错：md 根本没有"存在X处S型曲线"这句，真值藏在结论句里。
    # → facts 恒缺 → 退到 INLINE_PATTERNS 静态兜底（只填"满足/不满足规范要求"，处数留？）。
    # md 真句式（ch5_route_eval.py 1103/1127 行渲染）：
    #   「全线共存在32处反向曲线间直线长度不足（＜80m）的路段」→ S形 32
    #   「全线共存在25处同向曲线间直线长度不足（＜240m）的路段」→ 卵形 25
    #   「其中15处满足规范要求，10处不满足规范要求」→ 卵形不满足 10
    # 注：S形 32 ≠ 表5.1-3 的 41（反向曲线间直线长度不满足 2Vd 的行数）——
    # 技能层按 golden 口径排除了转角≥130° 的回头/大转角衔接（ch5_route_eval.py:306-308），
    # 32 是"纳入S形组合统计"的处数，**不是 bug**，勿对齐成 41。
    # 2026-09-04 整改：ch5 md 句式已改为「纳入S形曲线要素核查的共N处，其中M处满足
    # 规范要求；K处两圆曲线半径之比R1/R2超出规范推荐值范围…」（分述口径）。
    # 模板句「存在？处S型曲线，均？」的"均"字在 K>0 时语义不成立 → 宁缺勿错：
    #   K>0 时**不设** facts["s_curve"]（_set 走"？"兜底，由 _FILL_MAP_PARA 整段替换出正确口径）；
    #   K=0（均满足）或旧句式时正常设 s_curve，_set 渲染「存在N处S型曲线，均满足规范要求」。
    m_sy2 = re.search(r"纳入S形曲线要素核查的共(\d+)处，其中(\d+)处满足规范要求；(\d+)处", ch5 or "")
    if m_sy2:
        facts["s_curve_ok"] = int(m_sy2.group(2))
        facts["s_curve_bad"] = int(m_sy2.group(3))
    else:
        m_sy0 = re.search(r"纳入S形曲线要素核查的共(\d+)处，经按S形曲线要素核查", ch5 or "")
        if m_sy0:
            facts["s_curve"] = int(m_sy0.group(1))
        else:
            m_sy = re.search(r"全线共存在(\d+)处反向曲线间直线长度不足", ch5 or "")
            if m_sy:
                facts["s_curve"] = int(m_sy.group(1))
    # 卵形总数（2026-09-04 二次整改后新句式：径相衔接（直线长度为0）的同向圆曲线共N处）
    m_ov = (re.search(r"全线共存在(\d+)处同向曲线间直线长度不足", ch5 or "")
            or re.search(r"径相衔接（直线长度为0）的同向圆曲线共(\d+)处", ch5 or ""))
    if m_ov:
        facts["o_curve"] = int(m_ov.group(1))
    m_ovb = re.search(r"其中(\d+)处满足规范要求，(\d+)处不满足规范要求", ch5 or "")
    if m_ovb:
        facts["o_curve_ok"] = int(m_ovb.group(1))
        facts["o_curve_bad"] = int(m_ovb.group(2))
    # 视距不足处数（兼容两种句式：
    # ①md ST村"上行方向有X处、下行方向有X处曲线路段…存在不足"（顿号在"处"后）
    # ②G000"上行方向共有X处曲线路段…存在不足，下行方向共有X处曲线路段…存在不足"）
    m_vs1 = (re.search(r"上行方向有(\d+)处、下行方向有(\d+)处曲线路段小型车停车视距存在不足", ch5 or "")
             or re.search(r"上行方向共有(\d+)处曲线路段小型车停车视距存在不足，下行方向共有(\d+)处曲线路段小型车停车视距存在不足", ch5 or ""))
    if m_vs1:
        facts["sight_sm_up"], facts["sight_sm_dn"] = int(m_vs1.group(1)), int(m_vs1.group(2))
    m_vl1 = (re.search(r"上行方向有(\d+)处、下行方向有(\d+)处曲线路段大型车停车视距存在不足", ch5 or "")
             or re.search(r"上行方向共有(\d+)处曲线路段大型车停车视距存在不足，下行方向共有(\d+)处曲线路段大型车停车视距存在不足", ch5 or ""))
    if m_vl1:
        facts["sight_lg_up"], facts["sight_lg_dn"] = int(m_vl1.group(1)), int(m_vl1.group(2))
    m_vm = (re.search(r"上行方向有(\d+)处、下行方向有(\d+)处曲线路段会车视距存在不足", ch5 or "")
            or re.search(r"上行方向共有(\d+)处曲线路段会车视距存在不足，下行方向共有(\d+)处曲线路段会车视距存在不足", ch5 or ""))
    if m_vm:
        facts["sight_meet_up"], facts["sight_meet_dn"] = int(m_vm.group(1)), int(m_vm.group(2))
    m_vo = (re.search(r"上行方向有(\d+)处、下行方向有(\d+)处曲线路段超车视距存在不足", ch5 or "")
            or re.search(r"上行方向共有(\d+)处圆曲线路段超车视距存在不足，下行方向共有(\d+)处圆曲线路段超车视距存在不足", ch5 or ""))
    if m_vo:
        facts["sight_over_up"], facts["sight_over_dn"] = int(m_vo.group(1)), int(m_vo.group(2))
    # 路基宽度
    m_rw = re.search(r"路基宽度(?:为|：)?\s*([\d.]+)\s*m", ch5 or "")
    if m_rw:
        facts["roadway_width"] = m_rw.group(1)
    # 平面交叉（第9章）
    # 2026-09-01 修正：原正则 `共设置(\d+)处平面交叉` / `平均间距([\d.]+)m` 在本项目
    # md 上均匹配不到——原文是「共设置平面交叉**及道口搭接**52处」「平均间距**约**524m」
    # （"共设置"与数字之间夹了限定语、"平均间距"与数字之间夹了"约"）→ 两个字段取不到
    # → 模板"？"被填成"？"（视觉上就是没填）。放宽为可选限定词/可选"约为"。
    m_jn = (re.search(r"共设置(\d+)处平面交叉", ch9 or "")
            or re.search(r"共设置平面交叉及道口搭接(\d+)处", ch9 or ""))
    if m_jn:
        facts["junction_n"] = int(m_jn.group(1))
    m_jd = re.search(r"平均间距(?:约|为)?\s*([\d.]+)\s*m", ch9 or "")
    if m_jd:
        facts["junction_dist"] = m_jd.group(1)
    m_jf = re.search(r"除开(\d+)处机耕道", ch9 or "")
    if m_jf:
        facts["junction_farm"] = int(m_jf.group(1))
    # 不满足最小间距的平面交叉处数（第9章"本章小结"：共有1处相邻平面交叉间距…小于300m）
    # 供第9/11章「共有？处平面交叉间距…」「共有？处间距不满足上表的要求」填空——
    # 此前这两处填的是 G888 硬编码"基本满足要求"（评价词填进了数字位，语无伦次）。
    m_jsn = re.search(r"共有(\d+)处相邻平面交叉间距", ch9 or "")
    if m_jsn:
        facts["junction_short_n"] = int(m_jsn.group(1))
    # 特征年交通量：第2章常无此数据，依次回退第10章（交通工程）、第11章（评价结论）。
    # 原只查 ch2 且正则 `约(\d+)\s*pcu/d` 不兼容"约为7310pcu/d"（"约"后紧跟"为"）。
    for _src in (ch2, ch10, ch11):
        m_tv = re.search(r"约(?:为)?\s*(\d+)\s*pcu/d", _src or "")
        if m_tv:
            facts["traffic_volume"] = m_tv.group(1)
            break
    # ---- 第4章 V85 运行速度区间（4.2/4.3/4.4，替换 G888 硬编码）----
    m42u = re.search(
        r"上行方向小型车运行速度基本保持在(\d+)km/h～(\d+)km/h之间，大型车运行速度基本保持在(\d+)km/h～(\d+)km/h之间",
        ch4 or "")
    if m42u:
        facts["v85_42_up"] = [m42u.group(i) for i in range(1, 5)]
    m42d = re.search(
        r"下行方向小型车运行速度基本保持在(\d+)km/h～(\d+)km/h之间，大型车运行速度基本保持在(\d+)km/h～(\d+)km/h之间",
        ch4 or "")
    if m42d:
        facts["v85_42_dn"] = [m42d.group(i) for i in range(1, 5)]
    m44 = re.search(
        r"根据运行速度预测结果，本项目上行方向车辆运行速度较为离散，小型车保持在(\d+)km/h～(\d+)km/h之间，大型车保持在(\d+)km/h～(\d+)km/h之间；"
        r"下行方向小型车保持在(\d+)km/h～(\d+)km/h之间，大型车保持在(\d+)km/h～(\d+)km/h之间",
        ch4 or "")
    if m44:
        facts["v85_44"] = [m44.group(i) for i in range(1, 9)]
    # ---- 第4章 运行速度协调性不良路段处数（无不良 → 0）----
    def _bad_n(direction, car):
        pat = direction + "方向" + car + r"[^。]*?存在(\d+)处"
        m = re.search(pat, ch4 or "")
        if m:
            return int(m.group(1))
        if re.search(direction + "方向" + car + r"[^。]*不存在不良路段", ch4 or ""):
            return 0
        return None
    for dk, car in (("up", "小型车"), ("up", "大型车"), ("dn", "小型车"), ("dn", "大型车")):
        dir_cn = "上行" if dk.startswith("up") else "下行"
        v = _bad_n(dir_cn, car)
        if v is not None:
            facts["bad_%s_%s" % (dk, "s" if car == "小型车" else "l")] = v
    # ---- 第7/8章 桥隧横断面指标（无桥/无隧时不提取，调用方填"？"保留红字）----
    # 2026-09-01 放宽：原正则按 G888 md 的**字面写法**写死，md 措辞稍变就失配：
    #   · 隧道：原要求「本项目隧道横断面指标为」，而 md 是「本项目**BMP**隧道横断面
    #     指标为」（中间夹隧道名）→ 前缀不匹配。（桥梁抓取 2026-09-08 随方案B恢复，见下）
    # 改为抓关键锚点（护栏宽 / 净宽 / 总宽；隧道名可选）。
    # 2026-09-08 方案B填空法恢复桥梁抓取（曾随方案A误删）：数值从当前项目第7章 md
    # 动态提取，喂给 INLINE 短语「本项目桥梁横断面组成为：？m护栏+…」。
    m_bs = re.search(r"本项目桥梁横断面组成为[：:]?\s*([\d.]+)m[（(][^）)]*[）)]\s*\+车行道", ch7 or "")
    m_bs2 = re.search(r"为净[（(]([\d.]+)[）)]m[^，。]*=([\d.]+)m", ch7 or "")
    if m_bs and m_bs2:
        # 模板占位「？m护栏+？m车行道+？m护栏=？m」→ 护栏 / 车行道净宽 / 护栏 / 总宽
        facts["bridge_section"] = [m_bs.group(1), m_bs2.group(1),
                                   m_bs.group(1), m_bs2.group(2)]
    m_ts = re.search(r"隧道横断面指标为[：:]?([\d.]+m=[\d.]+m（检修道）\+[\d.]+m（路缘带）\+[\d.]+m（行车道）\+[\d.]+m（行车道）\+[\d.]+m（路缘带）\+[\d.]+m（检修道）)", ch8 or "")
    if m_ts:
        facts["tunnel_section"] = re.findall(r"[\d.]+", m_ts.group(1))
    # ---- 第11章 回头曲线/极限指标（模板 4 个"？"：处数 / 回头曲线半径 / 极限平曲线半径 / 极限纵坡）
    # 注：2026-08-20 曾删掉该模式（G888 静态值跨项目误填），现改动态提取后重新启用。
    m_sr = re.search(r"回头曲线(?:最小)?半径\s*([\d.]+)\s*m", (ch11 or "") + (ch5 or ""))
    if m_sr:
        facts["switchback_radius"] = m_sr.group(1)
    m_lcr = re.search(r"平曲线最小半径\s*([\d.]+)\s*m", (ch11 or "") + (ch5 or ""))
    if m_lcr:
        facts["limit_curve_r"] = m_lcr.group(1)
    # 回头曲线处数**按第11章自身口径**取（"回头曲线最小半径30m（5处）"）。
    # ⚠️ 不能复用 switchback_n（那个从 ch5 取）——本项目 md 存在内部矛盾：
    # 第5章写"全线共设置0处回头曲线"，而第3/10/11章均写"5处（最小半径30m）"。
    # 第11章这句就用第11章的数，第5章那句仍用第5章的数，忠实反映 md 原文，
    # 矛盾本身交给技能层/人工核对（见 2026-09-01 体检报告）。
    m_sn11 = re.search(r"回头曲线(?:最小)?半径\s*[\d.]+\s*m\s*[（(](\d+)处[）)]", ch11 or "")
    if m_sn11:
        facts["switchback_n_ch11"] = int(m_sn11.group(1))
    m_eb = re.search(r"紧急停车带宽度为([\d.]+)m，有效长度为([\d.]+)m，渐变段长度为([\d.]+)m", ch5 or "")
    if m_eb:
        facts["emergency_bay"] = [m_eb.group(1), m_eb.group(2), m_eb.group(3)]
    # 紧急停车带核查结论（2026-09-02 栋哥定夺）：模板该节无承接段落，由
    # _insert_para_after_caption 在图题后补一段，故需把结论整句取出。
    # 取「经核查，本项目为二级公路…」同段落剩余部分（md 段落内不换行）；
    # 无尺寸数据时技能层输出的是"以施工图设计图纸为准"兜底句，同样接得住。
    m_ebc = (re.search(r"经核查，本项目为二级公路[^\n]*", ch5 or "")
             or re.search(r"本项目紧急停车带的具体宽度[^\n]*", ch5 or ""))
    if m_ebc:
        facts["emergency_bay_conclusion"] = m_ebc.group(0).strip()
    # 回头曲线路段范围（ZH～HZ）——供第5章「但由于？段、？段…弯道内侧为挖方路段」
    # 五个红坑动态填具体桩号区间（2026-09-02 栋哥定夺：原填泛化「回头曲线路段」接模板
    # 黑字「段、」后叠成「回头曲线路段段」语病，改填真实桩号范围）。从 ch5 md 的
    # 「但由于…弯道内侧」句提取；md 由 ch5_route_eval 输出（ht_segs，照曲线链序）。
    if ch5:
        _sb_line = ""
        for _ln in ch5.splitlines():
            if "但由于" in _ln and "弯道内侧" in _ln:
                _sb_line = _ln
                break
        if _sb_line:
            _segs = re.findall(r"K\d+\+\d+(?:\.\d+)?[～~]K\d+\+\d+(?:\.\d+)?", _sb_line)
            if _segs:
                facts["switchback_segs"] = _segs
    return facts


# 栋哥 2026-09-07 删除：_extract_capacity_values()（从 md「（四）服务水平」段提取
# 设计通行能力/v/C/服务水平数字）。2.3 服务水平小节整体移除，模板亦无对应段落，
# 该函数与 INLINE_PATTERNS 中的注入块一并作废（原为从未命中的死代码）。


def _fill_images(doc, md_files):
    """替换模板里运行速度分布图占位图为 md 引用的实际 PNG（栋哥 2026-08-13）。
    模板 4 张红色「运行速度分布图」占位：3 张有占位图（替换 blip rId），
    1 张（下行方向大型车）无占位图（复制前一张占位段落结构新增）。"""
    # 1. 解析 md 里的运行速度分布图图片引用 {图题: 绝对 png 路径}
    img_map = {}
    for md_file in md_files:
        try:
            text = open(md_file, encoding="utf-8").read()
        except Exception:
            continue
        for m in re.finditer(r"!\[([^\]]*)\]\(([^)]+)\)", text):
            alt, rel = m.group(1), m.group(2)
            if "运行速度分布图" not in alt:
                continue
            abs_path = rel if os.path.isabs(rel) else os.path.join(os.path.dirname(md_file), rel)
            if os.path.exists(abs_path):
                img_map[alt] = abs_path
    if not img_map:
        return 0

    def _match_alt(tpl_title):
        for alt in img_map:
            if tpl_title and tpl_title in alt:
                return alt
        return None

    def _set_ext_size(drawing, pw, ph, target_w=7920000):
        # 第12章附件为横向节（可用宽约 23.7cm）；模板占位图 33cm 超宽，统一缩到 22cm 宽
        ratio = ph / pw
        target_h = int(target_w * ratio)
        for ext in drawing.findall(".//" + qn("wp:extent")):
            if ext.get("cx") is not None:
                ext.set("cx", str(target_w))
                ext.set("cy", str(target_h))
        for ext in drawing.findall(".//" + qn("a:ext")):
            if ext.get("cx") is not None:
                ext.set("cx", str(target_w))
                ext.set("cy", str(target_h))

    body = doc.element.body
    paras = [el for el in list(body) if el.tag == qn("w:p")]
    replaced = 0
    last_img_para = None  # 上一个含占位图的段落（供无占位图的新增复制）
    used_targets = set()  # 已填入图片的占位段落，避免相邻图题重复命中
    for i, el in enumerate(paras):
        pPr = el.find(qn("w:pPr"))
        st = None
        if pPr is not None:
            ps = pPr.find(qn("w:pStyle"))
            if ps is not None:
                st = ps.get(qn("w:val"))
        txt = "".join(t.text or "" for t in el.iter(qn("w:t"))).strip()
        if st == "af5" and el.findall(".//" + qn("a:blip")):
            last_img_para = el
            continue
        if st != "a0" or "运行速度分布图" not in txt:
            continue
        alt = _match_alt(txt)
        if not alt:
            continue
        png_path = img_map[alt]
        # 模板排版为「图在上、图题在下」（a0 图题前紧邻 af5 占位图段落），
        # 故优先向前找未使用的占位图；兼容「图题在前、图在后」则回退向后找
        target = None
        for j in range(i - 1, max(-1, i - 4), -1):
            if paras[j] not in used_targets and paras[j].findall(".//" + qn("a:blip")):
                target = paras[j]
                break
        if target is None:
            for j in range(i + 1, min(len(paras), i + 4)):
                if paras[j] not in used_targets and paras[j].findall(".//" + qn("a:blip")):
                    target = paras[j]
                    break
        if target is not None:
            used_targets.add(target)
            blip = target.findall(".//" + qn("a:blip"))[0]
            rId, image = doc.part.get_or_add_image(png_path)
            blip.set(qn("r:embed"), rId)
            drawing = target.find(".//" + qn("w:drawing"))
            if drawing is not None:
                _set_ext_size(drawing, image.px_width, image.px_height)
        elif last_img_para is not None:
            new_p = copy.deepcopy(last_img_para)
            blip = new_p.findall(".//" + qn("a:blip"))[0]
            rId, image = doc.part.get_or_add_image(png_path)
            blip.set(qn("r:embed"), rId)
            drawing = new_p.find(".//" + qn("w:drawing"))
            if drawing is not None:
                _set_ext_size(drawing, image.px_width, image.px_height)
            el.addnext(new_p)
        replaced += 1
    return replaced


def _adjust_service_level_conclusion(body):
    """按 v/C 动态替换模板 2.3.2（四）服务水平段落末尾的"满足要求"判断（栋哥 2026-08-19）。
    模板 177 行走硬编码"满足要求"，v/C>1 时应改为"超出设计通行能力"等。

    ⚠ 栋哥 2026-09-07：2.3「服务水平」小节已整体删除，通用模板亦无「设计通行能力为…v/C…」
    段落 → 本函数当前恒为 no-op（返回 0）。保留仅为向后兼容（旧模板/其它项目若含该段落仍可生效）。"""
    import re as _re
    cnt = 0
    for p in body.iter(qn("w:p")):
        ptext = "".join(t.text or "" for t in p.iter(qn("w:t")))
        if "设计通行能力为" not in ptext or "v/C" not in ptext:
            continue
        m = _re.search(r"v/C=[\d.]+/[\d.]+=([\d.]+)", ptext)
        if not m:
            continue
        try:
            vc = float(m.group(1))
        except (TypeError, ValueError):
            continue
        if vc <= 1.0:
            new_judge = "满足要求"
        else:
            new_judge = "实际交通量已超出设计通行能力，不能满足要求"
        replaced = False
        for t in p.iter(qn("w:t")):
            if t.text and "满足要求" in t.text:
                t.text = t.text.replace("满足要求", new_judge)
                replaced = True
                break
        if replaced:
            cnt += 1
    return cnt


def _fill_design_speed_text(doc, design_speed):
    """按设计速度动态替换模板里写死的竖曲线停车视距叙述（栋哥 2026-08-13）。
    模板第5章「凸形竖曲线停车视距/凹形竖曲线停车视距」两段写死"40km/h/40m/402m/445m"，
    按 Vd 动态计算停车视距 S 与竖曲线最小半径 R（式5.2-3 凸形、式5.2-4 凹形）。"""
    import math
    ds = int(design_speed) if str(design_speed).replace(".", "").isdigit() else 40
    S = {80: 110, 60: 75, 40: 40}.get(ds, 40)
    h1, h2 = 1.2, 0.1
    R_convex = int(round(S ** 2 / (2 * (math.sqrt(h1) + math.sqrt(h2)) ** 2)))
    R_concave = int(round(S ** 2 / (2 * (0.75 + S * math.tan(math.radians(1.5))))))
    body = doc.element.body
    cnt = 0
    for p in body.iter(qn("w:p")):
        txt = "".join(t.text or "" for t in p.iter(qn("w:t")))
        if "本项目设计速度" not in txt or "停车视距" not in txt:
            continue
        if "式5.2-3" in txt:
            R = R_convex
        elif "式5.2-4" in txt:
            R = R_concave
        else:
            continue
        new_txt = re.sub(r"设计速度为\d+km/h", "设计速度为%dkm/h" % ds, txt)
        new_txt = re.sub(r"停车视距为\d+m", "停车视距为%dm" % S, new_txt)
        new_txt = re.sub(r"计算出=\d+m", "计算出=%dm" % R, new_txt)
        if new_txt == txt:
            continue
        ts = [t for t in p.iter(qn("w:t"))]
        if ts:
            ts[0].text = new_txt
            for t in ts[1:]:
                t.text = ""
        cnt += 1
    return cnt


def _normalize_tables(doc, available_width=8500, skip_tbls=None):
    """修正数据表列宽与页面可用宽度匹配（栋哥 2026-08-13 反馈列被裁切/列宽不自适应）。
    模板 tblW=pct(50%) + grid 绝对缇数总和 8500+ → 表格超页面宽度 → Word 渲染时裁切末列。
    解决：
      ①按比例缩放 grid 各列宽到 available_width（保证不超页面）
      ②tblW 改为 pct/5000（占满页面宽度 100%）
      ③tblLayout 改为 autofit（列宽根据内容/窗口自动调整，栋哥 2026-08-13 反馈表 4.2-1/5.2-x/7.1-1/8.2-x/8.5-1/8.6-1/9.1-1 等约 10 张表列宽未自适应）
    skip_tbls：规范条文值表（模板原样保留，不改格式）跳过。"""
    body = doc.element.body
    skip_tbls = skip_tbls or set()
    fixed = 0
    for tbl in body.iter(qn("w:tbl")):
        if tbl in skip_tbls:
            continue
        tblPr = tbl.find(qn("w:tblPr"))
        grid = tbl.find(qn("w:tblGrid"))
        if tblPr is None or grid is None:
            continue
        cols = grid.findall(qn("w:gridCol"))
        if not cols:
            continue
        total = sum(int(c.get(qn("w:w")) or 0) for c in cols)
        if total <= 0:
            continue
        # ① 统一缩放到 available_width（保证表格不超页面；模板 grid 总宽 8500+ 缇而 50%tblW 仅 4828 缇会触发裁切）
        ratio = available_width / total
        for c in cols:
            old = int(c.get(qn("w:w")) or 0)
            c.set(qn("w:w"), str(int(old * ratio)))
        # ② tblW 改为 pct/5000（占满页面 100% 宽度，与可用宽度匹配）
        tblW = tblPr.find(qn("w:tblW"))
        if tblW is None:
            tblW = OxmlElement("w:tblW")
            tblPr.insert(0, tblW)
        tblW.set(qn("w:type"), "pct")
        tblW.set(qn("w:w"), "5000")
        # ③ tblLayout 改为 autofit（列宽根据内容/窗口自动调整）
        tblLayout = tblPr.find(qn("w:tblLayout"))
        if tblLayout is None:
            tblLayout = OxmlElement("w:tblLayout")
            tblPr.append(tblLayout)
        tblLayout.set(qn("w:type"), "autofit")
        fixed += 1
    return fixed


def _fix_gridspan_consistency(doc, skip_tbls=None):
    """统一数据表各列的 gridSpan（栋哥 2026-08-13 反馈数据表设计速度跨列错位）。
    表内同一逻辑列的所有 tc 必须用一致的 gridSpan。取每"逻辑列"位置的 gridSpan 众数。
    skip_tbls：规范条文值表（含 vMerge/gridSpan 合并结构，模板原样保留）跳过。

    【栋哥 2026-08-20 修复】改为**按行分别统计 majority**：r0 表头行 r1 子表头行
    gridSpan 设计不同（r0 可跨列如"桩号范围 gs=2"、r1 子表头每 tc gs=1），
    跨行 majority 会错误把 r1 子表头改成 gs=2。"""
    body = doc.element.body
    skip_tbls = skip_tbls or set()
    fixed = 0
    for tbl in body.iter(qn("w:tbl")):
        if tbl in skip_tbls:
            continue
        trs = tbl.findall(qn("w:tr"))
        if len(trs) < 2:
            # 单层表，按全表 majority
            col_counts = {}
            for tr in trs:
                ci = 0
                for tc in tr.findall(qn("w:tc")):
                    tcPr = tc.find(qn("w:tcPr"))
                    vm = tcPr.find(qn("w:vMerge")) if tcPr is not None else None
                    is_continue = vm is not None and (vm.get(qn("w:val")) or "continue") == "continue"
                    gs = 1
                    if tcPr is not None and not is_continue:
                        gs_el = tcPr.find(qn("w:gridSpan"))
                        if gs_el is not None:
                            gs = int(gs_el.get(qn("w:val")) or 1)
                    if not is_continue:
                        col_counts.setdefault(ci, {})
                        col_counts[ci][gs] = col_counts[ci].get(gs, 0) + 1
                        ci += gs
            row_majority = {ci: max(counts, key=lambda k: (counts[k], k)) for ci, counts in col_counts.items()}
            majority_per_row = [row_majority]
        else:
            # 多层表头：按行分别统计
            majority_per_row = []
            for tr in trs:
                col_counts = {}
                ci = 0
                for tc in tr.findall(qn("w:tc")):
                    tcPr = tc.find(qn("w:tcPr"))
                    vm = tcPr.find(qn("w:vMerge")) if tcPr is not None else None
                    is_continue = vm is not None and (vm.get(qn("w:val")) or "continue") == "continue"
                    gs = 1
                    if tcPr is not None and not is_continue:
                        gs_el = tcPr.find(qn("w:gridSpan"))
                        if gs_el is not None:
                            gs = int(gs_el.get(qn("w:val")) or 1)
                    if not is_continue:
                        col_counts.setdefault(ci, {})
                        col_counts[ci][gs] = col_counts[ci].get(gs, 0) + 1
                        ci += gs
                # 行内 majority：取该行出现次数最多的 gridSpan（多数派），平局取 max
                majority_per_row.append({ci: max(counts, key=lambda k: (counts[k], k)) for ci, counts in col_counts.items()})
        # 应用：每行按其 own majority 修正
        for tr, majority in zip(trs, majority_per_row):
            ci = 0
            for tc in tr.findall(qn("w:tc")):
                tcPr = tc.find(qn("w:tcPr"))
                vm = tcPr.find(qn("w:vMerge")) if tcPr is not None else None
                is_continue = vm is not None and (vm.get(qn("w:val")) or "continue") == "continue"
                if is_continue:
                    # 删除 gridSpan（继承起始 tc 的 gridSpan）
                    gs_el = tcPr.find(qn("w:gridSpan")) if tcPr is not None else None
                    if gs_el is not None:
                        tcPr.remove(gs_el)
                        fixed += 1
                    continue
                gs = 1
                if tcPr is not None:
                    gs_el = tcPr.find(qn("w:gridSpan"))
                    if gs_el is not None:
                        gs = int(gs_el.get(qn("w:val")) or 1)
                # majority 是 {col_idx: gridSpan} dict；target 取 ci 位置的值
                if isinstance(majority, dict) and ci in majority:
                    target = majority[ci]
                else:
                    target = gs
                if gs != target:
                    if tcPr is None:
                        tcPr = OxmlElement("w:tcPr")
                        tc.insert(0, tcPr)
                    gs_el = tcPr.find(qn("w:gridSpan"))
                    if gs_el is None:
                        gs_el = OxmlElement("w:gridSpan")
                        tcPr.append(gs_el)
                    if target == 1:
                        tcPr.remove(gs_el)
                    else:
                        gs_el.set(qn("w:val"), str(target))
                    fixed += 1
                ci += target
    return fixed


def template_fill_docx(md_files, out_path, tpl_path, project_name="", consultant="",
                       report_date="", design_stage="", project_no="", design_speed="40",
                       road_class=""):
    """模板填空法合成 docx（栋哥 2026-08-12 方案，D1-A/D2-A/D3-A）。
    保留模板正文骨架，红色标记位置填充 md 个性化内容；封面/页眉 token 替换。"""
    shutil.copy(tpl_path, out_path)
    doc = Document(out_path)
    body = doc.element.body

    FLD = qn("w:fldChar")
    TXBX = qn("w:txbxContent")

    def _iter_paragraphs():
        for el in body.iter(qn("w:p")):
            yield el
        for sec in doc.sections:
            for hf in (sec.header, sec.footer):
                if hf is not None:
                    for el in hf._element.iter(qn("w:p")):
                        yield el

    def _in_txbx(t_el):
        p = t_el.getparent()
        while p is not None:
            if p.tag == TXBX:
                return True
            p = p.getparent()
        return False

    def _para_wts(p_el):
        ts, in_field = [], False
        for el in p_el.iter():
            if el.tag == FLD:
                if el.get(qn("w:fldCharType")) == "begin":
                    in_field = True
                elif el.get(qn("w:fldCharType")) == "end":
                    in_field = False
            elif el.tag == qn("w:t") and not in_field and not _in_txbx(el):
                ts.append(el)
        return ts

    def _smart_replace(full, old, new):
        idx = full.find(old)
        if idx < 0:
            return full
        prefix, suffix = full[:idx], full[idx + len(old):]
        overlap = 0
        for k in range(min(len(new), len(suffix)), 0, -1):
            if new[-k:] == suffix[:k]:
                overlap = k
                break
        return prefix + new + suffix[overlap:]

    def _sub(old, new):
        if not old or not new:
            return
        seen = set()
        for el in _iter_paragraphs():
            if el in seen:
                continue
            seen.add(el)
            ts = _para_wts(el)
            if not ts:
                continue
            full = "".join(t.text or "" for t in ts)
            if old in full:
                replaced = _smart_replace(full, old, new)
                ts[0].text = replaced
                for t in ts[1:]:
                    t.text = ""

    def _first_para_el():
        for el in body.iterchildren():
            if el.tag == qn("w:p"):
                ts = _para_wts(el)
                if ts and any((t.text or "").strip() for t in ts):
                    return el, ts
        return None, None

    all_text = "".join(t.text or "" for t in body.iter(qn("w:t")))
    for sec in doc.sections:
        for hf in (sec.header, sec.footer):
            if hf is not None:
                all_text += "".join(t.text or "" for t in hf._element.iter(qn("w:t")))
    m_name = (re.search(r"[A-Z]\d{2,4}[A-Z]{3,}", all_text) or
              re.search(r"[X×]{2,}工程", all_text))
    m_comp = (re.search(r"A{5,}", all_text) or
              re.search(r"[X×]{2,}公司", all_text))
    m_date = (re.search(r"二〇[〇一二三四五六七八九]{1,3}年[〇一二三四五六七八九]{1,2}月", all_text) or
              re.search(r"[X×]{1,2}年[X×]{1,2}月", all_text))
    m_stage = re.search(r"[X×]{2,}阶段", all_text)
    # 项目号检测：必须在 project_name 替换前（替换后占位符 XXX工程 消失，数字+占位符无法匹配）
    m_no = None
    if m_name:
        p_el0, _ = _first_para_el()
        if p_el0 is not None:
            full0 = "".join(t.text or "" for t in p_el0.iter(qn("w:t")))
            mm = re.search(r"\d{4,}" + re.escape(m_name.group(0)), full0)
            if mm:
                m_no = mm.group(0)[:-len(m_name.group(0))]
    if project_name and m_name:
        _sub(m_name.group(0), project_name)
    if consultant and m_comp:
        _sub(m_comp.group(0), consultant)
    if report_date and m_date:
        _sub(m_date.group(0), _cn_date(report_date))
    if design_stage and m_stage:
        _sub(m_stage.group(0), design_stage)
    # 项目号：封面右上角文本框替换为真实 project_no（或"项目号"提示），主标题数字清除
    if m_no:
        p_el0, ts0 = _first_para_el()
        for tbx in body.iter(TXBX):
            a = tbx.getparent()
            inside_p0 = False
            while a is not None:
                if a is p_el0:
                    inside_p0 = True
                    break
                a = a.getparent()
            if inside_p0:
                prev_was_num = False
                for t in tbx.iter(qn("w:t")):
                    if t.text and re.search(r"\d{4,}", t.text):
                        if prev_was_num:
                            t.text = re.sub(r"\d{4,}", "", t.text or "")
                        else:
                            new_val = project_no if project_no else "项目号"
                            t.text = re.sub(r"\d{4,}", new_val, t.text or "")
                            prev_was_num = True
                    else:
                        prev_was_num = False
                continue
            prev_was_num = False
            for t in tbx.iter(qn("w:t")):
                if t.text and re.search(r"\d{4,}", t.text):
                    if prev_was_num:
                        t.text = re.sub(r"\d{4,}", "", t.text or "")
                    else:
                        new_val = project_no if project_no else "项目号"
                        t.text = re.sub(r"\d{4,}", new_val, t.text or "")
                        prev_was_num = True
                else:
                    prev_was_num = False
        if p_el0 is not None and ts0:
            full0 = "".join(t.text or "" for t in ts0)
            if re.search(r"\d{4,}", full0):
                ts0[0].text = re.sub(r"\d{4,}", "", full0)
                for t in ts0[1:]:
                    t.text = ""

    chapters = _parse_md_sections(md_files)
    _fill_red_paras(body, chapters)
    # 无数据兜底（2026-09-08）：_fill_red_paras 全部映射落空、仍残留【请填写】的段 →
    #   结构性缺失（本项目无桥梁/无隧道/无回头曲线）填"本节不开展评价"，
    #   其余数据缺失填"…现阶段资料暂缺，待补充。"，避免提示词原样进正式报告。
    #   放在 _fill_red_paras 之后、_fill_tables 之前：只兜底段落提示段，
    #   不动表格填充与 INLINE 逐"？"填充（防覆盖已填入的数值）。
    try:
        _na = _fill_na_fallback(body, chapters, _detect_struct_absence(md_files))
        if _na:
            print("[na-fallback] 兜底 %d 处" % len(_na))
            for _i, _b, _t in _na:
                print("   [%d] %s | %s" % (_i, _b, _t))
    except Exception as _na_err:  # noqa: BLE001  兜底失败不得阻断出报告
        print("[na-fallback] 跳过（%s）" % _na_err)
    normative_elems = _fill_tables(body, chapters)
    _fill_inline_red_runs(body, md_files, road_class=road_class)
    # 改扩建（平纵面拟合老路）项目按《山区普通公路改扩建工程技术规范》保留"拟合老路/可不作要求"
    # 表述，不清理 G000 语境（模板最新版即采用该口径）；非改扩建项目仍清理。
    if "改扩建" not in (project_name or ""):
        _purge_g000_db52(body)
    _fill_images(doc, md_files)
    _fill_design_speed_text(doc, design_speed)
    _adjust_service_level_conclusion(body)
    _fix_gridspan_consistency(doc, skip_tbls=normative_elems)
    _normalize_tables(doc, skip_tbls=normative_elems)

    doc.save(out_path)
    return out_path
