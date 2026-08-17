# -*- coding: utf-8 -*-
"""xlsx 解析：统一输出 rows 结构供引擎使用"""
import openpyxl


def parse_workbook(path, max_rows=5000):
    """解析 xlsx，返回 [{"sheet": 名称, "rows": [[...], ...]}, ...]

    rows 为原始单元格值列表（strip 后），空行保留以兼容既有列索引约定。
    """
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = []
    for ws in wb.worksheets:
        rows = []
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i >= max_rows:
                break
            rows.append([("" if v is None else str(v).strip()) for v in row])
        out.append({"sheet": ws.title, "rows": rows})
    wb.close()
    return out
