"""只读项目体检规则。仅读取项目元数据和已保存章节，不触发解析或生成。"""
import hashlib
import os
import re
from collections import Counter, defaultdict

KINDS = {"consistency", "preflight", "caption"}
SENTINELS = ("MOCK-", "NOTABLE", "NOTOFLOW", "（待补充）", "【待填", "…待补")
STAKE = re.compile(r"K\s*(\d{1,3})\s*[+＋]\s*(\d{1,4})(?:\.(\d{1,3}))?", re.I)
STAKE_RANGE = re.compile(r"(?P<start>K\s*\d{1,3}\s*[+＋]\s*\d{1,4}(?:\.\d{1,3})?)\s*[~～—-]\s*(?P<end>K\s*\d{1,3}\s*[+＋]\s*\d{1,4}(?:\.\d{1,3})?)", re.I)
CAPTION = re.compile(r"^(?:\*\*?)?\s*(?P<kind>表|图)\s*(?P<chapter>\d+)\.(?P<section>\d+)\s*[-－—]\s*(?P<seq>\d+)(?P<tail>[^\n]*?)\s*(?:\*\*)?\s*$")
REF = re.compile(r"(?<![\w])(?P<kind>表|图)\s*(?P<chapter>\d+)\.(?P<section>\d+)\s*[-－—]\s*(?P<seq>\d+)(?![\w])")
IMAGE = re.compile(r"!\[([^\]]*)\]\(([^)]+)\)")
SPEC = re.compile(r"JTG\s*([A-Z])\s*([A-Z]?\d+)\s*[-－—]?\s*(\d{4})", re.I)
INDICATORS = (
    ("design_speed", "设计速度", re.compile(r"(?<!运行)(?<!V85)(?:设计速度|设计行车速度|设计车速)[^\n\d]{0,12}([-−]?\d+(?:\.\d+)?)\s*(km\s*/?\s*h|km/h)", re.I)),
    ("roadbed_width", "路基宽度", re.compile(r"(?:路基宽度|路基断面宽度)[^\n\d]{0,12}([-−]?\d+(?:\.\d+)?)\s*(m|米)(?![A-Za-z])", re.I)),
)


def _fingerprint(kind, no, line, rule):
    raw = "%s|%s|%s|%s" % (kind, no, line, rule)
    return hashlib.sha1(raw.encode("utf-8")).hexdigest()[:12]


def _issue(kind, severity, rule, no, line, message, snippet="", action="locate"):
    return {"kind": kind, "severity": severity, "rule": rule, "chapter_no": int(no),
            "line": int(line), "message": message, "snippet": snippet[:180], "action": action,
            "fingerprint": _fingerprint(kind, no, line, rule)}


def _read_chapters(meta):
    ready = meta.get("chapters_ready") or {}
    chapters = []
    for no in range(1, 13):
        entry = ready.get(str(no)) or {}
        path = entry.get("path") or ""
        text = None
        error = ""
        if entry.get("ok") and path:
            try:
                with open(path, encoding="utf-8") as f:
                    text = f.read().replace("\r\n", "\n").replace("\r", "\n")
            except (OSError, UnicodeError) as exc:
                error = str(exc)
        chapters.append({"no": no, "entry": entry, "path": path, "text": text,
                         "lines": text.split("\n") if text is not None else [], "error": error})
    return chapters


def _stake_value(value):
    m = STAKE.search(value)
    return int(m.group(1)) * 1000 + int(m.group(2)) + float("0." + m.group(3)) if m and m.group(3) else (
        int(m.group(1)) * 1000 + int(m.group(2)) if m else None)


def run_consistency(chapters, project_name=""):
    issues = []
    all_stakes = defaultdict(list)
    all_metrics = defaultdict(list)
    specs = defaultdict(list)
    names = defaultdict(list)
    for ch in chapters:
        if ch["text"] is None:
            continue
        no, lines = ch["no"], ch["lines"]
        for idx, raw in enumerate(lines, 1):
            line = raw.strip()
            if not line or line.startswith("|") or line.startswith("!["):
                continue
            for m in STAKE.finditer(line):
                literal = m.group(0)
                norm = re.sub(r"\s", "", literal).replace("＋", "+").upper()
                all_stakes[norm].append((no, idx, literal, line))
            for m in STAKE_RANGE.finditer(line):
                a, b = _stake_value(m.group("start")), _stake_value(m.group("end"))
                if a is not None and b is not None and a > b:
                    issues.append(_issue("consistency", "error", "stake_range_reverse", no, idx,
                                         "桩号区间起点大于终点，请核对区间顺序", line))
            for key, label, pattern in INDICATORS:
                for m in pattern.finditer(line):
                    all_metrics[key].append((no, idx, float(m.group(1)), m.group(2), label, line))
            for m in SPEC.finditer(line):
                norm = (m.group(1) + m.group(2) + "-" + m.group(3)).upper()
                specs[norm].append((no, idx, m.group(0), line))
            if project_name and len(project_name.strip()) >= 4 and project_name.strip() not in line:
                compact = re.sub(r"\s+", "", line)
                target = re.sub(r"\s+", "", project_name.strip())
                if target[:8] in compact and len(compact) < 240:
                    candidate = compact[max(0, compact.find(target[:8]) - 8):compact.find(target[:8]) + len(target) + 8]
                    names[candidate].append((no, idx, line))

    # Only report full/half width variants when the normalized stake is identical.
    raw_forms = defaultdict(lambda: defaultdict(list))
    for norm, occurrences in all_stakes.items():
        for occ in occurrences:
            raw_forms[norm][occ[2]].append(occ)
    for norm, forms in raw_forms.items():
        if len(forms) > 1:
            first = next(iter(forms.values()))[0]
            issues.append(_issue("consistency", "warning", "stake_style", first[0], first[1],
                                 "同一桩号写法不统一：" + " / ".join(forms.keys()), first[3]))

    # Conservative isolated near-variant: Damerau-free substitutions only and strong frequency ratio.
    norms = list(all_stakes)
    for i, a in enumerate(norms):
        for b in norms[i + 1:]:
            if len(a) != len(b) or len(a) < 5 or a[:1] != b[:1]:
                continue
            distance = sum(x != y for x, y in zip(a, b))
            ca, cb = len(all_stakes[a]), len(all_stakes[b])
            if distance == 1 and max(ca, cb) >= 5 * min(ca, cb) and min(ca, cb) == 1:
                rare = b if cb == 1 else a
                occ = all_stakes[rare][0]
                issues.append(_issue("consistency", "warning", "stake_variant", occ[0], occ[1],
                                     "桩号 %s 仅出现 1 次，与高频近似写法 %s 不同，请人工核对" %
                                     (occ[2], a if rare == b else b), occ[3]))

    for key, occurrences in all_metrics.items():
        values = defaultdict(list)
        for item in occurrences:
            values[(item[2], item[3].lower().replace(" ", ""))].append(item)
        if len(values) > 1:
            first = occurrences[0]
            detail = "；".join("第%d章 %s=%.3g%s" % (x[0], x[4], x[2], x[3]) for x in occurrences)
            issues.append(_issue("consistency", "error", "metric_conflict_" + key, first[0], first[1],
                                 "关键指标数值存在差异：" + detail, first[5]))

    for norm, occurrences in specs.items():
        forms = {re.sub(r"\s", "", x[2]).replace("－", "-").replace("—", "-").upper() for x in occurrences}
        if len(forms) > 1:
            first = occurrences[0]
            issues.append(_issue("consistency", "warning", "spec_style", first[0], first[1],
                                 "规范编号格式不统一：" + " / ".join(sorted({x[2] for x in occurrences})), first[3]))

    if project_name and len(names) >= 2:
        for candidate, occurrences in names.items():
            if len(occurrences) >= 2:
                no, line_no, raw = occurrences[0]
                issues.append(_issue("consistency", "warning", "project_name_variant", no, line_no,
                                     "项目名称疑似存在不同写法，请核对基准名称：" + project_name, raw))
                break
    return issues


def run_preflight(chapters, meta, stale):
    issues = []
    total_chars = 0
    for ch in chapters:
        no, entry, text = ch["no"], ch["entry"], ch["text"]
        if not entry.get("ok"):
            issues.append(_issue("preflight", "error", "chapter_missing", no, 0, "章节尚未生成"))
            continue
        if text is None:
            issues.append(_issue("preflight", "error", "chapter_unreadable", no, 0,
                                 "章节文件缺失或不可读：" + (ch["error"] or os.path.basename(ch["path"]))))
            continue
        total_chars += len(re.sub(r"\s", "", text))
        if stale:
            issues.append(_issue("preflight", "error", "chapters_stale", no, 0,
                                 "基础资料版本已变化，当前章节仍对应旧资料；请重新生成后再汇总"))
        nonempty = [(i, line.strip()) for i, line in enumerate(ch["lines"], 1) if line.strip()]
        if not nonempty or not nonempty[0][1].startswith("#"):
            issues.append(_issue("preflight", "error", "chapter_heading", no,
                                 nonempty[0][0] if nonempty else 0, "本章首个非空行缺少 Markdown 标题",
                                 nonempty[0][1] if nonempty else ""))
        for idx, line in enumerate(ch["lines"], 1):
            upper = line.upper()
            sentinel = next((s for s in SENTINELS if s.upper() in upper), None)
            if sentinel:
                issues.append(_issue("preflight", "warning", "placeholder_sentinel", no, idx,
                                     "正文含待补/占位标记「%s」，请确认交付前是否已处理" % sentinel, line))
            image = IMAGE.search(line)
            if image:
                target = image.group(2).strip()
                if re.match(r"^(?:https?:|data:|//)", target, re.I):
                    continue
                path = target if os.path.isabs(target) else os.path.join(os.path.dirname(ch["path"]), target)
                if not os.path.isfile(path):
                    issues.append(_issue("preflight", "warning", "image_missing", no, idx,
                                         "引用图片文件不存在：" + os.path.basename(target), line))
        in_fence = False
        table_cols = None
        table_start = 0
        for idx, line in enumerate(ch["lines"], 1):
            if re.match(r"^\s*```", line):
                in_fence = not in_fence
                continue
            if in_fence:
                continue
            if line.strip().startswith("|"):
                cols = len(line.strip().strip("|").split("|"))
                if table_cols is None:
                    table_cols, table_start = cols, idx
                elif cols != table_cols:
                    issues.append(_issue("preflight", "warning", "table_columns", no, idx,
                                         "Markdown 表格列数与同表首行不一致（首行第 %d 列，本行第 %d 列）" %
                                         (table_cols, cols), line))
                continue
            table_cols = None
        if in_fence:
            issues.append(_issue("preflight", "warning", "fence_unclosed", no, len(ch["lines"]),
                                 "Markdown 代码围栏未闭合"))
        if not any(line.strip() and not line.strip().startswith("#") and not line.strip().startswith("|")
                   and not re.fullmatch(r"[|\s:-]+", line.strip()) for line in ch["lines"]):
            issues.append(_issue("preflight", "warning", "chapter_empty", no, 0,
                                 "本章没有有效正文内容"))
        if not entry.get("skill"):
            issues.append(_issue("preflight", "info", "no_mdss", no, 0,
                                 "本章没有 MDSS 技能校验报告，建议人工复核"))
        if entry.get("edited"):
            issues.append(_issue("preflight", "info", "chapter_edited", no, 0,
                                 "本章包含人工编辑内容"))
    if chapters:
        issues.append(_issue("preflight", "info", "total_words", 0, 0,
                             "已保存章节合计约 %d 个非空白字符" % total_chars, action="none"))
    return issues


def _caption_parse(line):
    stripped = line.strip()
    if stripped.startswith("|"):
        return None
    m = CAPTION.match(stripped)
    if not m:
        return None
    if m.group("kind") == "表" and not m.group("tail").strip("* ：:.-"):
        return None
    return (m.group("kind"), int(m.group("chapter")), int(m.group("section")), int(m.group("seq")))


def run_caption(chapters):
    issues = []
    captions = defaultdict(list)
    labels = defaultdict(list)
    edits = []
    for ch in chapters:
        if ch["text"] is None:
            continue
        no = ch["no"]
        for idx, line in enumerate(ch["lines"], 1):
            parsed = _caption_parse(line)
            if parsed:
                kind, chap, section, seq = parsed
                key = (kind, chap, section, seq)
                captions[key].append((no, idx, line))
                labels[key].append((no, idx, line))
                if chap != no:
                    issues.append(_issue("caption", "error", "cap_wrong_ch", no, idx,
                                         "%s题注章号为第%d章，但实际位于第%d章" % (kind, chap, no), line))
                if kind == "图":
                    image = IMAGE.search(line)
                    if image:
                        file_match = re.search(r"图(\d+)\.(\d+)[-－](\d+)", os.path.basename(image.group(2)))
                        if file_match and tuple(map(int, file_match.groups())) != (chap, section, seq):
                            issues.append(_issue("caption", "error", "cap_file_mismatch", no, idx,
                                                 "图题注编号与图片文件名编号不一致，请人工核对；不自动重命名图片", line))
            # Treat Markdown image captions as captions even when their syntax has no trailing bold.
            image = IMAGE.search(line)
            if image:
                m = re.search(r"图(\d+)\.(\d+)[-－](\d+)", image.group(1))
                if m:
                    kind_key = ("图", int(m.group(1)), int(m.group(2)), int(m.group(3)))
                    if not captions[kind_key] or captions[kind_key][-1][0:2] != (no, idx):
                        captions[kind_key].append((no, idx, line))
                        labels[kind_key].append((no, idx, line))
                        if kind_key[1] != no:
                            issues.append(_issue("caption", "error", "cap_wrong_ch", no, idx,
                                                 "图题注章号与实际所在章节不一致", line))
    for key, occurrences in captions.items():
        if len(occurrences) > 1:
            no, idx, line = occurrences[1]
            issues.append(_issue("caption", "error", "cap_dup", no, idx,
                                 "题注编号重复：%s%d.%d-%d" % (key[0], key[1], key[2], key[3]), line))
    groups = defaultdict(list)
    for key, occurrences in captions.items():
        groups[key[:3]].append(key[3])
    for group, seqs in groups.items():
        distinct = sorted(set(seqs))
        if distinct and distinct != list(range(1, max(distinct) + 1)):
            missing = next((n for n in range(1, max(distinct) + 1) if n not in distinct), None)
            if missing is not None:
                first = captions[(group[0], group[1], group[2], distinct[0])][0]
                issues.append(_issue("caption", "warning", "cap_gap", first[0], first[1],
                                     "%s%d.%d 题注序号存在跳号（缺少 %d）" % (group[0], group[1], group[2], missing), first[2]))
        if group[0] == "表" and distinct and distinct != list(range(1, max(distinct) + 1)):
            seq_map = {old: new for new, old in enumerate(sorted(set(seqs)), 1)}
            for old, new in seq_map.items():
                if old != new:
                    old_label = "表%d.%d-%d" % (group[1], group[2], old)
                    new_label = "表%d.%d-%d" % (group[1], group[2], new)
                    for ch in chapters:
                        if ch["text"] is None:
                            continue
                        for idx, line in enumerate(ch["lines"], 1):
                            if old_label in line and not (line.strip().startswith("|") or IMAGE.search(line)):
                                edits.append({"chapter_no": ch["no"], "line": idx, "old": old_label,
                                              "new": new_label, "source": line})
    # Dangling references: ignore caption rows, markdown table rows and image paths.
    defined = set(captions)
    for ch in chapters:
        if ch["text"] is None:
            continue
        for idx, line in enumerate(ch["lines"], 1):
            if line.strip().startswith("|") or _caption_parse(line) or IMAGE.search(line):
                continue
            for m in REF.finditer(line):
                key = (m.group("kind"), int(m.group("chapter")), int(m.group("section")), int(m.group("seq")))
                if key not in defined:
                    issues.append(_issue("caption", "warning", "cap_dangle", ch["no"], idx,
                                         "正文引用%s%d.%d-%d，但全文未找到对应题注" % key, line))
    # Deduplicate identical line-level edits while preserving source text for stale validation.
    unique = {}
    for edit in edits:
        unique[(edit["chapter_no"], edit["line"], edit["old"], edit["new"])] = edit
    return issues, list(unique.values())


def check_project(meta, kinds=None):
    kinds = set(kinds or KINDS)
    chapters = _read_chapters(meta)
    stale = meta.get("chapters_version", -1) != meta.get("upload_version", 0)
    issues, edits = [], []
    if "consistency" in kinds:
        issues.extend(run_consistency(chapters, meta.get("project_name", "")))
    if "preflight" in kinds:
        issues.extend(run_preflight(chapters, meta, stale))
    if "caption" in kinds:
        caption_issues, edits = run_caption(chapters)
        issues.extend(caption_issues)
    order = {"error": 0, "warning": 1, "info": 2}
    issues.sort(key=lambda x: (order.get(x["severity"], 9), x["chapter_no"], x["line"], x["rule"]))
    counts = Counter(x["severity"] for x in issues)
    skipped = [ch["no"] for ch in chapters if (ch["entry"].get("ok") and ch["text"] is None)]
    return {"summary": {"counts": {key: counts.get(key, 0) for key in ("error", "warning", "info")},
                         "skipped": skipped, "stale": stale},
            "issues": issues, "caption_edits": edits}
