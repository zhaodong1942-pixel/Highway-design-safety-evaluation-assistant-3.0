# -*- coding: utf-8 -*-
"""docx 解析：模板章节树提取 + 基础数据全文提取"""
import re

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph


def iter_block_items(doc):
    """按文档顺序遍历 body 元素（段落+表格混合）"""
    body = doc.element.body
    for child in body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, doc)
        elif child.tag == qn("w:tbl"):
            yield Table(child, doc)


def _style_name(p):
    try:
        return p.style.name if p.style else ""
    except Exception:
        return ""


def _heading_level(style_name):
    m = re.match(r"Heading\s*(\d)", style_name or "")
    if m:
        return int(m.group(1))
    if style_name and "标题" in style_name:
        m = re.match(r"标题\s*(\d)", style_name)
        if m:
            return int(m.group(1))
    return 0


def parse_template(path):
    """解析通用模板 docx，返回章节树。

    章节树结构：
    [
      {"level": 1, "title": "概述", "children": [
          {"level": 2, "title": "评价背景", "children": [
              {"level": 3, "title": "项目建设意义", "children": []},
              {"table_title": "推荐线建设规模及主要工程内容一览表"},
          ]},
          {"table_title": "主要技术指标表"},
      ]},
    ]
    表格/图片标题作为叶子节点平级挂在标题下。
    """
    doc = Document(path)
    root = []
    stack = []  # (level, node)
    for item in iter_block_items(doc):
        if isinstance(item, Paragraph):
            text = item.text.strip()
            style = _style_name(item)
            lvl = _heading_level(style)
            if lvl and text:
                node = {"level": lvl, "title": text, "children": []}
                # 找到父节点：最近 level 小于当前 level 的节点
                parent = root
                while stack and stack[-1][0] >= lvl:
                    stack.pop()
                if stack:
                    parent = stack[-1][1]["children"]
                parent.append(node)
                stack.append((lvl, node))
            elif text and ("表格标题" in style or "图" in style and text.startswith("图")):
                # 表格/图片标题占位（样式为表格标题/图片标题）
                parent = root
                while stack and stack[-1][0] >= 3:
                    stack.pop()
                if stack:
                    parent = stack[-1][1]["children"]
                parent.append({"placeholder": text})
            elif text.startswith("【请填写"):
                # 个性化文字填写占位：挂到当前小节（最近一个标题）下，带提示文字
                parent = root
                while stack and stack[-1][0] >= 4:
                    stack.pop()
                if stack:
                    parent = stack[-1][1]["children"]
                parent.append({"fill_prompt": text.strip("【】")})
        elif isinstance(item, Table):
            # 表格主体跟随最近的表格标题，这里仅记录存在表格
            pass
    return root


def extract_text(path, max_chars=None):
    """提取 docx 全文（段落+表格），返回 (text, paragraphs, tables)。

    text: 全部文本（段落按行，表格以制表符/竖线拼接）
    paragraphs: 段落文本列表（带样式）
    tables: 表格数据列表
    """
    doc = Document(path)
    paragraphs = []
    tables = []
    body_text = []
    for item in iter_block_items(doc):
        if isinstance(item, Paragraph):
            t = item.text.strip()
            if t:
                paragraphs.append({"style": _style_name(item), "text": t})
                body_text.append(t)
        else:  # Table
            rows = []
            for row in item.rows:
                cells = []
                for c in row.cells:
                    cells.append(c.text.replace("\n", " ").strip())
                rows.append(cells)
            tables.append(rows)
            for row in rows:
                body_text.append(" | ".join(row))
    text = "\n".join(body_text)
    if max_chars:
        text = text[:max_chars]
    return text, paragraphs, tables
