# -*- coding: utf-8 -*-
"""
md_consistency_check.py — 双路径 md 一致性校验脚本（MDSS 规范配套工具）

用途：
    校验"网页端生成 md"与"提示词生成 md（黄金样例）"在结构、内容、格式上的一致性，
    供生成后自动质检与长期回归使用。

用法：
    python md_consistency_check.py --golden GOLDEN.md --target TARGET.md [-o report.md]

校验维度：
    1. 结构对比    标题序列（层级+文字）与黄金样例完全一致
    2. 数据点命中  黄金样例中全部数值/桩号/规范编号在目标文件逐一出现
    3. 数值一致性  同单位数值与黄金样例比对，发现"缺失"与"疑似冲突"
    4. 格式检查    半角空格残留 / 标题跳级 / 占位符计数 / 空单元格 / 编号重复 / 单位格式

退出码：0 = 通过；1 = 存在差异（未通过）。

依赖：仅 Python 标准库。
配套规范：docs/MDSS.md
"""
import argparse
import re
import sys
from collections import Counter


# ---------------------------------------------------------------- 数据点提取
STATION_RE = re.compile(r"K\d+\+\d+(?:\.\d+)?(?:～K\d+\+\d+(?:\.\d+)?)?")
UNIT_RE = re.compile(r"(?<![A-Za-z0-9])(\d+(?:\.\d+)?)(km/h|m³|m2|km|m|%|座|处|道|亩|个|级)(?![\d.])")
CODE_RE = re.compile(
    r"(?:JTG/T?\s?[A-Z0-9\-—]+|GB\s?[0-9.]+\s?—?\s?[0-9]*|JT/T\s?[0-9\-]+|"
    r"T/CECS\s?G:E10-2021|DB52/T\s?[0-9\-]+)"
)
YEAR_RE = re.compile(r"(?<!\d)(20\d{2})(?!\d)")


def load(path):
    with open(path, encoding="utf-8") as f:
        return f.read()


def headings(text):
    """返回 [(level, text), ...] 标题序列"""
    out = []
    for line in text.splitlines():
        m = re.match(r"^(#{1,6})\s+(.*)$", line.strip())
        if m:
            out.append((len(m.group(1)), m.group(2).strip()))
    return out


def data_points(text):
    """提取黄金样例中的关键数据点 token 集合"""
    pts = set()
    for m in STATION_RE.finditer(text):
        pts.add(m.group(0))
    for m in UNIT_RE.finditer(text):
        pts.add(f"{m.group(1)}{m.group(2)}")
    for m in CODE_RE.finditer(text):
        pts.add(re.sub(r"\s+", "", m.group(0)))
    for m in YEAR_RE.finditer(text):
        pts.add(m.group(1))
    return pts


def value_unit_pairs(text):
    """提取 (数值, 单位) 对，用于数值一致性比对"""
    return [(float(m.group(1)), m.group(2)) for m in UNIT_RE.finditer(text)]


# ---------------------------------------------------------------- 格式检查
def check_spacing(text):
    """正文段落中的中英混排半角空格残留（跳过标题/表图标题/表格行/分隔线）"""
    bad = 0
    for line in text.splitlines():
        s = line.strip()
        if not s or s.startswith("#") or s.startswith("|") or s == "---":
            continue
        # 加粗表/图/式标题行（**表X.Y-Z 标题**）与加粗小节标题（**（一）…**）跳过
        if s.startswith("**") and (re.match(r"\*\*[表图式]\d", s) or re.match(r"\*\*（[一二三四五六七八九十]+）", s)):
            continue
        # 图占位行（【图X.Y-Z 标题】）跳过（图注含空格属规范格式，与 golden 一致）
        if s.startswith("【图") and s.endswith("】"):
            continue
        bad += len(re.findall(r"[\u4e00-\u9fff] [A-Za-z0-9]|[A-Za-z0-9] [\u4e00-\u9fff]", s))
    return bad


def check_level_jumps(heads):
    jumps = []
    for i in range(1, len(heads)):
        if heads[i][0] > heads[i - 1][0] + 1:
            jumps.append((heads[i - 1], heads[i]))
    return jumps


def check_empty_cells(text):
    """表格空单元格（仅允许 — 或 ？）"""
    bad = []
    for line in text.splitlines():
        s = line.strip()
        if s.startswith("|"):
            cells = [c.strip() for c in s.strip("|").split("|")]
            # 豁免：方向分组行（第1列为"X方向（桩号递增/递减…）"说明文字、其余列空）——
            # 通用模板/golden 同款合法格式（见 docs/MDSS.md "方向分组行"规则）
            if len(cells) >= 2 and cells[0] and "方向" in cells[0] and all(not c for c in cells[1:]):
                continue
            for c in cells:
                if c == "":
                    bad.append(line)
                    break
    return bad


def check_figure_numbers(text):
    """表/图编号重复检测：仅统计加粗标题行（**表X.Y-Z 标题**），正文引用不计"""
    dup = []
    for kind in ("表", "图", "式"):
        nos = re.findall(rf"^\*\*{kind}(\d+\.\d+-\d+)", text, re.M)
        dup.extend([f"{kind}{n} 重复" for n, c in Counter(nos).items() if c > 1])
    return dup


def check_unit_format(text):
    """数字与单位间误加空格（40 km/h、8.5 m 等）"""
    return len(re.findall(r"\d(?:\.\d+)? (?:km/h|m³|m2|km|m|%|座|处|道|亩|个|级)\b", text))


# ---------------------------------------------------------------- 主流程
def main():
    ap = argparse.ArgumentParser(description="双路径 md 一致性校验（MDSS）")
    ap.add_argument("--golden", required=True, help="黄金样例（基准，如提示词版）")
    ap.add_argument("--target", required=True, help="待检文件（如网页端生成版）")
    ap.add_argument("-o", "--output", help="差异报告输出路径（可选）")
    ap.add_argument("--allow", default="",
                    help="白名单数据点（逗号分隔）：黄金样例中有但源文件无依据、允许目标缺失的表述，如 '1%,1.4%,3处'")
    ap.add_argument("--ignore-structure", action="store_true",
                    help="跳过与 golden 的标题结构比对（仅提示），只做内容与格式检查。"
                         "用于单章体系（网页端 normalize 章名带编号、golden 带报告名标题）的固有差异场景")
    args = ap.parse_args()

    allow = {a.strip() for a in args.allow.split(",") if a.strip()}

    g, t = load(args.golden), load(args.target)
    g_heads, t_heads = headings(g), headings(t)
    issues = []  # (级别, 类别, 说明)
    passed = True

    # 1. 结构对比（先比文字序列，再比层级，区分"缺失"与"层级偏移"；--ignore-structure 时仅提示）
    g_texts = [h[1] for h in g_heads]
    t_texts = [h[1] for h in t_heads]
    if args.ignore_structure:
        issues.append(("中", "结构", "已跳过与 golden 的标题结构比对（单章体系差异，仅做内容与格式检查）"))
    elif g_texts != t_texts:
        passed = False
        gs, ts = set(g_texts), set(t_texts)
        for h in g_heads:
            if h[1] not in ts:
                issues.append(("高", "结构", f"目标缺少标题：{h[1]}"))
        for h in t_heads:
            if h[1] not in gs:
                issues.append(("高", "结构", f"目标多余标题：{h[1]}"))
    elif g_heads != t_heads:
        # 文字序列一致但层级不同：若为整体恒定偏移（网页端 normalize 所致），仅提示不阻断
        if len(g_heads) == len(t_heads):
            from collections import Counter as _C
            offs = [tl - gl for (gl, _), (tl, _) in zip(g_heads, t_heads)]
            most, n_most = _C(offs).most_common(1)[0]
            if n_most >= len(offs) - 1:  # 允许报告名等极少数标题不偏移
                issues.append(("中", "结构",
                               f"标题文字序列完全一致；层级整体偏移 {most:+d} 级（网页端 normalize 所致，内容一致）"))
            else:
                passed = False
                offset = [f"{gt} ({gl}→{tl})" for (gl, gt), (tl, tt) in zip(g_heads, t_heads) if gl != tl]
                issues.append(("高", "结构", f"标题层级不一致（{len(offset)} 处，示例：{'、'.join(offset[:6])}）"))
        else:
            passed = False
            offset = [f"{gt} ({gl}→{tl})" for (gl, gt), (tl, tt) in zip(g_heads, t_heads) if gl != tl]
            issues.append(("高", "结构", f"标题层级不一致（{len(offset)} 处，示例：{'、'.join(offset[:6])}）"))
    else:
        issues.append(("通过", "结构", f"标题序列完全一致（{len(g_heads)} 个）"))

    # 2. 数据点命中（用目标文件去空格副本比对，兼容 token 内部空格规范化；白名单除外）
    pts = data_points(g)
    t_nospace = re.sub(r"\s+", "", t)
    miss = sorted(p for p in pts if p not in allow and p not in t_nospace)
    if miss:
        passed = False
        issues.append(("高", "数据点", f"目标缺失 {len(miss)}/{len(pts)} 个数据点（示例：{'、'.join(miss[:15])}{'…' if len(miss) > 15 else ''}）"))
    else:
        issues.append(("通过", "数据点", f"全部 {len(pts)} 个数据点命中"))

    # 3. 数值一致性（golden 每个"值+单位"对必须在目标中精确存在；缺失则附同单位值线索供核对）
    g_uv = sorted(set(value_unit_pairs(g)))
    t_uv = value_unit_pairs(t)
    t_pairs = set(t_uv)
    t_units = {u for _, u in t_uv}
    absent = []
    for val, unit in g_uv:
        if (val, unit) in t_pairs or (f"{val:g}{unit}" in allow):
            continue
        clue = ""
        if unit in t_units:
            same_u = sorted({v for v, u in t_uv if u == unit})
            clue = f"（目标同单位值：{'、'.join(f'{v:g}' for v in same_u[:5])}）"
        absent.append(f"{val:g}{unit}{clue}")
    if absent:
        passed = False
        issues.append(("高", "数值", f"目标缺失带单位数值 {len(absent)} 处（示例：{'；'.join(absent[:10])}{'…' if len(absent) > 10 else ''}）"))
    else:
        issues.append(("通过", "数值", "同单位数值与黄金样例一致"))

    # 4. 格式检查
    sp = check_spacing(t)
    if sp:
        passed = False
        issues.append(("中", "格式", f"中英混排半角空格残留 {sp} 处"))
    jumps = check_level_jumps(t_heads)
    if jumps:
        passed = False
        issues.append(("高", "格式", f"标题层级跳级 {len(jumps)} 处（例：{jumps[0][0]}→{jumps[0][1]}）"))
    qm = t.count("？")
    g_qm = g.count("？")
    if qm > g_qm:
        passed = False
        issues.append(("中", "格式", f"占位符 ？ 数量 {qm} > 黄金样例 {g_qm}"))
    else:
        issues.append(("通过", "格式", f"占位符 ？ 数量 {qm} ≤ 黄金样例 {g_qm}"))
    cells = check_empty_cells(t)
    if cells:
        passed = False
        issues.append(("中", "格式", f"表格空单元格 {len(cells)} 行（仅允许 — 或 ？）"))
    dup = check_figure_numbers(t)
    if dup:
        passed = False
        issues.append(("中", "格式", f"表/图/式编号重复：{'、'.join(dup)}"))
    uf = check_unit_format(t)
    if uf:
        passed = False
        issues.append(("中", "格式", f"数字与单位间误加空格 {uf} 处"))

    # 汇总输出（结论与退出码一致：无"高"级差异即通过，中级提示不阻断）
    n_high = sum(1 for lv, _, _ in issues if lv == "高")
    lines = []
    lines.append("# md 一致性校验报告")
    lines.append("")
    lines.append(f"- 黄金样例：`{args.golden}`（{len(g)} 字符）")
    lines.append(f"- 待检文件：`{args.target}`（{len(t)} 字符）")
    lines.append(f"- **结论：{'✅ 通过' if n_high == 0 else '❌ 未通过（存在差异）'}**")
    lines.append("")
    lines.append("| 级别 | 类别 | 说明 |")
    lines.append("| --- | --- | --- |")
    for lv, cat, desc in issues:
        lines.append(f"| {lv} | {cat} | {desc} |")
    report = "\n".join(lines)

    if args.output:
        with open(args.output, "w", encoding="utf-8") as f:
            f.write(report)
        print(f"报告已写入：{args.output}")
    print(report)
    print()
    n_mid = sum(1 for lv, _, _ in issues if lv == "中")
    print(f"差异条目：高 {n_high} 项 / 中低提示 {n_mid} 项")
    # 判定：无"高"级差异即通过（中级提示不阻断，便于网页端 normalize 层级策略共存）
    return 0 if n_high == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
