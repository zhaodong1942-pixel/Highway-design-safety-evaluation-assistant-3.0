# -*- coding: utf-8 -*-
"""PDF 解析：规范 PDF/释义手册全文提取（pypdf），供检索与规则引用"""
import os

from pypdf import PdfReader


def extract_pdf(path, out_txt=None, max_pages=None):
    """提取 PDF 全文。返回文本；若给定 out_txt 则同时写入文件。"""
    reader = PdfReader(path)
    pages = reader.pages
    if max_pages:
        pages = pages[:max_pages]
    parts = []
    for i, page in enumerate(pages):
        try:
            t = page.extract_text() or ""
        except Exception:
            t = ""
        parts.append(t)
    text = "\n".join(parts)
    if out_txt:
        os.makedirs(os.path.dirname(out_txt), exist_ok=True)
        with open(out_txt, "w", encoding="utf-8") as f:
            f.write(text)
    return text
