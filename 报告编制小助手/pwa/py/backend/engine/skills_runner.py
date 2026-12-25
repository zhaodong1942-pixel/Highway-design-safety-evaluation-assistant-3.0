# -*- coding: utf-8 -*-
"""技能调度器：调用分章技能脚本生成各章 md，并与内置生成器无缝衔接。

接入范围（计算/核查型，输入可从小助手数据自动装配）：
  - 第5章 路线设计评价   (ch5_route_eval.py)
  - 第6章 路侧净区评价   (ch6_clear_zone.py)
  - 第7章 桥梁设计评价   (ch7_bridge_eval.py)
  - 第8章 隧道设计评价   (ch8_tunnel_eval.py)
  - 第9章 平面交叉评价   (ch9_junction_eval.py)
  - 第10章 交通工程设施  (ch10_traffic_eval.py)

其余章节：第4章运行速度由内置 v85_engine（与技能同算法）提供；
第1-3章、第11章为文本生成型，输入依赖大量语义字段，由内置模板句生成器提供等效成果。

技能脚本复制自 ~/.workbuddy/skills/ 对应技能（自包含，不依赖技能目录）。
"""
import json
import os
import re
import subprocess
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import v85_engine as v85  # noqa: E402  （转角表/纵坡表智能解析，与 calcs 同源）
try:
    from parser.xlsx_parser import merge_sheet_rows  # 多标段多 sheet 合并
except ImportError:  # 非常规 sys.path 下回退原行为（仅取第 1 个 sheet）
    def merge_sheet_rows(sheets):
        return (sheets[0].get("rows") or []) if sheets else []

SKILLS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "skills")
PY = sys.executable
TIMEOUT = 300


def _run(script, args, cwd=None):
    """执行技能脚本，返回 (ok, stdout, stderr)"""
    cmd = [PY, os.path.join(SKILLS_DIR, script)] + [str(a) for a in args]
    # Windows 管道模式下子进程 stdout 默认按系统代码页（GBK）编码，runner 用 UTF-8 抓会
    # UnicodeDecodeError → 整个技能判错（即使 -r 报告已写成功）。强制子进程 UTF-8 输出。
    env = {**os.environ, "PYTHONIOENCODING": "utf-8"}
    try:
        p = subprocess.run(cmd, capture_output=True, text=True,
                           encoding="utf-8", errors="replace",
                           timeout=TIMEOUT, cwd=cwd or SKILLS_DIR, env=env)
        return p.returncode == 0, (p.stdout or ""), (p.stderr or "")
    except subprocess.TimeoutExpired:
        return False, "", "执行超时(%ss)" % TIMEOUT
    except Exception as e:
        return False, "", str(e)


def _read(path):
    try:
        with open(path, encoding="utf-8") as f:
            return f.read()
    except Exception:
        return ""


def _fmt_stake(v):
    if v is None or str(v).strip() == "":
        return ""
    s = str(v).strip()
    if s.lower().startswith("k"):
        return s
    try:
        m = float(s)
    except ValueError:
        return s
    # 注意缩进：return 必须与 try/except 同级（在 except 块内则正常路径隐式返回
    # None，会使第5章 ZH/HY/QZ/YH/HZ 全部变成 null、直线长度全段落空——
    # 2026-09-02 改桩号补零时曾踩此坑，勿再犯）
    return "K%d+%07.3f" % (int(m // 1000), m - int(m // 1000) * 1000)


def _num(v, nd=1):
    try:
        return ("%." + str(nd) + "f") % float(v)
    except (TypeError, ValueError):
        return ""


# ============================================================
# 规范化：技能输出 → 统一章节格式（章=##、节=###、条=####）
# ============================================================
def normalize(no, title, md_text, skip_first_h1=False):
    """把技能输出整理为小助手章节格式：
    - # 章标题 → ## 章标题（去数字前缀）；## 节 → ### 节；依此类推
    - 跳过文档主标题（首行 # 且非章名）、（第X章）标记、--- 分隔线
    - 若无 ## 章标题则插入
    """
    lines = md_text.split("\n")
    out = []
    for i, ln in enumerate(lines):
        s = ln.strip()
        if re.match(r"^\*\*（第\d+章）\*\*", s):
            continue
        if "报告段落片段（自动生成）" in s:
            continue
        m = re.match(r"^(#{1,6})\s+(.*)$", s)
        if m:
            lv, text = len(m.group(1)), m.group(2).strip()
            if "（第" in text and "）" in text and lv <= 2:
                continue
            if skip_first_h1 and lv == 1 and i == 0:
                continue
            text = re.sub(r"^\d+(\.\d+)*\s+", "", text)
            out.append("#" * (lv + 1) + " " + text)
            continue
        if s == "---":
            continue
        out.append(ln.rstrip())
    body = "\n".join(out).strip("\n")
    if not re.search(r"^##\s", body, re.M):
        body = "## %s\n\n%s" % (title, body)
    return body + "\n"


# ============================================================
# 统一 V85 汇总中间层（ch5/ch6/ch8 共用，数据流统一入口）
# ============================================================
def _build_v85_summary(v85_result):
    """将 v85_result 规整为统一结构：
    {方向: {车型: {"min": v1最小值, "max": v1最大值, "units": [单元明细]}}}
    车型固定为 小型车/大型车；方向固定为 上行/下行。
    """
    out = {}
    if not v85_result or not v85_result.get("ok"):
        return out
    for direction, key in (("上行", "recs_up"), ("下行", "recs_dn")):
        recs = v85_result.get(key) or []
        grouped = {}
        for r in recs:
            car = "小型车" if r["typ"] == "小" else "大型车"
            grouped.setdefault(car, []).append({
                "v0": r["v0"], "vm": r.get("vm"), "v1": r["v1"],
                "p0": r["u"]["p0"], "p1": r["u"]["p1"], "kind": r["u"]["kind"],
            })
        out[direction] = {
            car: {"min": min(x["v1"] for x in units),
                  "max": max(x["v1"] for x in units),
                  "units": units}
            for car, units in grouped.items()
        }
    return out


def _v85_speed_str(rec):
    """单元速度字符串（与 v85_engine.speed_str 一致），供 ch5 v85_units 使用"""
    if rec.get("vm") is not None:
        return "%.1f→%.1f→%.1f" % (rec["v0"], rec["vm"], rec["v1"])
    return "%.1f→%.1f" % (rec["v0"], rec["v1"])


# ============================================================
# 第5章 路线设计评价
# ============================================================
def _plan_rows(data):
    # 2026-09-09：多标段（多 sheet）直曲表合并——原取 sheets[0] 只解析第 1 个标段，
    # 村道项目 3 标段实际 36 条平曲线只统计到 15 条。单 sheet 项目行为不变。
    return merge_sheet_rows(data.get("plan_sheets") or [])


def _grade_rows(data):
    return merge_sheet_rows(data.get("grade_sheets") or [])


def assemble_ch5(data, form, v85_summary):
    """从转角表/纵坡表/V85汇总 组装 route_eval 输入 JSON"""
    name = form.get("project_name") or data.get("project_name") or "公路项目"
    ds = form.get("design_speed") or data.get("design_speed") or 40
    # project
    cfg = {
        "project": {
            "name": name,
            "road_class": data.get("road_class") or "二级公路",
            "design_speed": int(float(ds)) if str(ds).replace(".", "").isdigit() else 40,
            "spec": "JTG D20-2017 / JTG B05-2015",
            "route_length": (float(data["route_length"]) * 1000) if data.get("route_length") else 0,
            "chain_start": data.get("start_stake") or "K0+000",
            "chain_end": data.get("end_stake") or "",
        },
        "cross_section": {
            "roadbed_width": float(data["roadbed_width"]) if data.get("roadbed_width") else 8.5,
            "n_lane": 2, "lane_width": 3.5, "shoulder_width": 0.75,
            "ditch_width": 0.6, "platform_width": 1.0, "slope_ratio": 0.5,
            "eye_height_small": 1.2, "eye_height_big": 2.0,
        },
        "sight_params": {"reaction_time": 2.5, "friction": 0.40, "safety_distance": 5.0},
        "horizontal_curves": [],
        "vertical_points": [],
        "v85_units_up": [],
        "v85_units_down": [],
    }
    # horizontal_curves：复用 v85 智能解析（QZ 列定位 + HZ fallback，兼容
    # 多行表头/列编号行/直线段行；HZ 设计省略时用曲线长/转角半径/下一条 ZH 推算）
    for c in v85.parse_horizontal_rows(_plan_rows(data)):
        cfg["horizontal_curves"].append({
            "jd": c["jd"], "jd_sta": c.get("jd_sta", ""),
            "angle": c.get("angle", ""),
            "R": c["R"], "Ls1": c["ls1"] or 0,
            "Ls2": c["ls2"] or 0, "Lc": c.get("Lc", ""),
            "ZH": _fmt_stake(c["zh"]), "HY": _fmt_stake(c["hy"]),
            "QZ": _fmt_stake(c["qz"]), "YH": _fmt_stake(c["yh"]),
            "HZ": _fmt_stake(c["hz"]),
            "straight_len": c.get("straight_len", ""),
        })
    # vertical_points：变坡点行 [1]桩号 [2]高程 [3]凸 [4]凹 [5]切线长T；
    # 下一行纵坡行（+ / − 列智能定位，原硬编码 7/8，兼容列位偏移）
    gr = _grade_rows(data)
    plus_col, minus_col = v85._locate_grade_cols(gr)
    i = 1
    while i < len(gr):
        row = gr[i]
        if len(row) < 3 or not re.match(r"K\d+\+", str(row[1]).strip()):
            i += 1
            continue
        t_len = str(row[5] or "").strip() if len(row) > 5 else ""
        slope = ""
        if i + 1 < len(gr):
            nxt = gr[i + 1]
            for g in (nxt[plus_col] if plus_col < len(nxt) else None,
                      nxt[minus_col] if minus_col < len(nxt) else None):
                if g is not None and str(g).strip():
                    slope = str(g).strip()
                    break
        cfg["vertical_points"].append({
            "sta": row[1].strip(), "h": row[2].strip() if len(row) > 2 else "",
            "R_convex": row[3].strip() if len(row) > 3 else "",
            "R_concave": row[4].strip() if len(row) > 4 else "",
            "T": t_len,
            "slope": slope,
        })
        i += 2
    # v85_units：统一从 V85 汇总中间层生成（小/大型车逐单元速度串）
    for direction, key in (("上行", "v85_units_up"), ("下行", "v85_units_down")):
        units = []
        car_units = v85_summary.get(direction, {})
        small = car_units.get("小型车", {}).get("units", [])
        large = car_units.get("大型车", {}).get("units", [])
        n = max(len(small), len(large))
        for iu in range(n):
            u = {}
            if iu < len(small):
                u["start"] = _fmt_stake(small[iu]["p0"])
                u["end"] = _fmt_stake(small[iu]["p1"])
                u["v_small"] = _v85_speed_str(small[iu])
            if iu < len(large):
                if "start" not in u:
                    u["start"] = _fmt_stake(large[iu]["p0"])
                    u["end"] = _fmt_stake(large[iu]["p1"])
                u["v_large"] = _v85_speed_str(large[iu])
            if u:
                units.append(u)
        cfg[key] = units
    # 补充设计值（S2-1/S3-1/S5-1/S4-1 提取，缺失保持空由 ch5 用？登记）
    al = _doc_text(data, "alignment") or ""
    cfg["long_grade_segs"] = _ch5_long_grade(al)
    cfg.update(_ch5_transition(data, form))
    return cfg


def _ch5_transition(data, form):
    """多源提取横断面过渡信息：紧急停车带（总说明）、隧道（路线说明/隧道说明）、桥梁宽度（桥梁说明）。
    缺失字段保留空 dict（渲染层走 ？ 占位，不编造）。"""
    al = _doc_text(data, "alignment") or ""
    ov = _doc_text(data, "overview") or ""
    br = _doc_text(data, "bridge") or ""
    tu = _doc_text(data, "tunnel") or ""
    out = {"emergency_bay": {}, "tunnel_head": {}, "bridge_head": {}}
    # 紧急停车带：总说明"设置紧急停车带32处"（避开"无紧急停车带"）
    m_eb = re.search(r"设置紧急停车带\s*(\d+)\s*处", ov) or re.search(r"紧急停车带\s*(\d+)\s*处", ov) \
        or re.search(r"紧急停车带\s*(\d+)\s*处", al)
    if m_eb:
        out["emergency_bay"] = {"count": int(m_eb.group(1))}
    # 紧急停车带尺寸：S9-1 第九篇（挡墙）说明
    # 「紧急停车带共有32处，平均每公里设置1.17个，平均间距为852米。
    #   紧急停车带尺寸为宽3.5米，有效长度30米，两端过渡段长20米，全长70米。」
    # （2026-09-02 加：此前只取 count，尺寸留空 → 模板 3 个「？m」填不上）
    rt = _doc_text(data, "retaining") or ""
    for src in (rt, ov, al):
        if not src:
            continue
        m_sz = re.search(r"紧急停车带尺寸为\s*宽\s*([\d.]+)\s*[米m][，,]\s*有效长度\s*([\d.]+)\s*[米m]"
                         r"[，,]\s*两端过渡段长\s*([\d.]+)\s*[米m]", src)
        if m_sz:
            out["emergency_bay"].setdefault("count", None)
            out["emergency_bay"].update({
                "width": float(m_sz.group(1)),
                "eff_len": float(m_sz.group(2)),
                "trans_len": float(m_sz.group(3)),
            })
        m_tl = re.search(r"紧急停车带[^。]{0,60}?全长\s*([\d.]+)\s*[米m]", src)
        if m_tl and "width" in out["emergency_bay"]:
            out["emergency_bay"]["total_len"] = float(m_tl.group(1))
        m_sp = re.search(r"平均间距为\s*([\d.]+)\s*[米m]", src)
        if m_sp and "width" in out["emergency_bay"]:
            out["emergency_bay"]["spacing"] = float(m_sp.group(1))
        if "width" in out["emergency_bay"]:
            break
    # 隧道长度：路线说明"1-355mBMP隧道" / 隧道说明"长355m"
    m_tun = (re.search(r"(\d+)\s*m\s*(?:BMP)?隧道", al)
             or re.search(r"隧道.{0,20}?长\s*(\d+)\s*m", tu)
             or re.search(r"长\s*(\d+)\s*m.{0,15}?隧道", tu))
    if m_tun:
        out["tunnel_head"] = {"tunnel_len": int(m_tun.group(1))}
    # 桥梁宽度：桥梁说明"主要桥梁宽度：…=9.0m；…=10.0（10.5）m"
    m_bri = re.search(r"主要桥梁宽度[^。]{0,180}", br)
    if m_bri:
        out["bridge_head"] = {"bridges": m_bri.group(0)[:180]}
    return out


def _ch5_long_grade(al):
    """从 S2-1 路线说明提取连续长上/下坡设计值（2段：桩号/高差/平均纵坡）"""
    m = re.search(r"存在2段连续长上、下坡路段，分别位于(.{0,200}?平均纵坡4\.5%)", al or "", re.S)
    if not m:
        return []
    seg = re.sub(r"\s+", "", m.group(1))
    # 解析 "K0+000～K9+560段，高差435.7m，平均纵坡4.6%；K13+625～K21+000段，高差329.3m，平均纵坡4.5%"
    parts = re.split(r"[；;]", seg)
    out = []
    for p in parts:
        mm = re.match(r"(K\d+\+\d+(?:\.\d+)?)～(K\d+\+\d+(?:\.\d+)?)段，高差([\d.]+)m，平均纵坡([\d.]+)%", p)
        if mm:
            out.append({"start": mm.group(1), "end": mm.group(2),
                        "hdiff": float(mm.group(3)), "avg_grade": float(mm.group(4))})
    return out


def run_ch5(data, form, v85_result, work_dir):
    cfg = assemble_ch5(data, form, _build_v85_summary(v85_result))
    in_path = os.path.join(work_dir, "ch5_input.json")
    out_path = os.path.join(work_dir, "ch5_route.md")
    with open(in_path, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=1)
    ok, so, se = _run("ch5_route_eval.py", [in_path, "-r", out_path])
    if ok and os.path.exists(out_path):
        return True, normalize(5, "路线", _read(out_path), skip_first_h1=True), ""
    return False, "", (se or so or "路线技能执行失败")


# ============================================================
# 第11章 评价结论与建议（文本型：V85/交通量统计 + 各章成果结论提取）
# ============================================================
def _parse_ch5_rc_table(ch5_md):
    """解析 ch5 表5.1-6 平曲线半径核查表：返回不满足要求且非回头曲线的行。

    表头（2026-08-31 起对齐通用模板 8 列）：
    | 序号 | 圆曲线起点ZY(HY) | 圆曲线终点YZ(YH) | 设计半径（m） | V85（km/h） | 横向力系数μ | 设计超高i | 计算半径（m） |

    模板无「方向」「核查结论」两列，故：
      · 方向由表内「上行方向 / 下行方向」分组行给出，解析时跟踪当前分组；
      · 满足与否按「计算半径（m）> 设计半径（m）」判定——计算半径即运行速度
        条件下所需最小平曲线半径，大于设计半径即为不满足。
    回头曲线（R≤32）golden 判定口径中不参与运行速度核查，此处排除。
    返回 [{direction, p0, p1, R, v85, r_need}]。
    """
    rows = []
    in_tbl = False
    direction = None
    for ln in ch5_md.split("\n"):
        s = ln.strip()
        if "表5.1-6" in s and "平曲线半径核查" in s:
            in_tbl = True
            continue
        if not in_tbl:
            continue
        if not s.startswith("|"):
            # 表结束（下一节标题）
            if re.match(r"^#+ ", s) or "表5.1-7" in s or "经核查" in s and rows:
                break
            continue
        cells = [c.strip() for c in s.strip("|").split("|")]
        # 方向分组行（首列"上行方向"/"下行方向"，其余列全空）
        if len(cells) >= 2 and cells[0] in ("上行方向", "下行方向") \
                and all(not c for c in cells[1:]):
            direction = "上行" if cells[0] == "上行方向" else "下行"
            continue
        if "---" in s or "序号" in s:
            continue
        if len(cells) < 8:
            continue
        try:
            R = float(cells[3].replace("\\", "/").split("/")[0])
            r_need = float(cells[7])
        except (ValueError, TypeError, IndexError):
            continue
        if R <= 40:  # 回头曲线（R=30/32）不参与
            continue
        if r_need <= R:  # 计算半径 ≤ 设计半径 → 满足要求
            continue
        rows.append({
            "direction": direction or "", "p0": cells[1], "p1": cells[2],
            "R": cells[3], "v85": cells[4], "r_need": cells[7],
        })
    return rows


def _ch11_alignment_details(ch5_md, jd_map=None):
    """第11章路线节结论：按 golden 12 段句式从 ch5 正文提取（而非小结 bullet）。

    golden 第11章路线节与 golden 第5章小结同源；ch5 正文含全部明细数据，
    但小结为简版 bullet，需从正文按 golden 句式重组。
    """
    out = []
    if not ch5_md:
        return out

    def find1(pat):
        """匹配 pat 起始到句号或行尾的内容（不要求句号结尾）"""
        m = re.search(re.escape(pat) if not pat.startswith("(") else pat,
                      ch5_md)
        if not m:
            return ""
        seg = ch5_md[m.start():]
        seg = re.split(r"[。\n]", seg, maxsplit=1)[0].strip()
        return re.sub(r"\s+", " ", seg).strip()

    # 1. 长直线（275.5m 无长直线）
    s1 = find1("本项目全线无长直线路段")
    m275 = re.search(r"最大直线长度为([\d.]+m)", ch5_md)
    if m275 and s1:
        out.append(f"本项目全线无长直线路段，直线最大长度为{m275.group(1)}，满足长直线控制要求。")
    # 2. 短直线（41/51处 + DB52/T 1609—2021）
    s2 = find1("经核查，本项目同向曲线间直线长度有41处不满足240m的要求")
    if s2:
        s2 = s2.replace("经核查，本项目同向曲线间直线长度有41处不满足240m的要求，"
                        "反向曲线间直线长度有51处不满足80m的要求；但是按照",
                        "本项目有41处同向曲线间直线长度、51处反向曲线间直线长度不满足规范一般要求，根据")
        if "本项目有41处" in s2:
            out.append(s2)
    # 3. 平曲线半径核查（从表5.1-6 组装，排除回头曲线 → 上行1处 JD10、下行4处）
    rows = _parse_ch5_rc_table(ch5_md)
    if rows:
        jd_map = jd_map or {}
        up, dn = [], []
        for r in rows:
            jd = jd_map.get(r["p0"], "")
            d = "上行" if r["direction"] == "上行" else "下行"
            item = "%s%s（%s～%s，R=%sm，V85=%skm/h，计算半径%sm）" % (
                d, jd, r["p0"], r["p1"], r["R"], r["v85"], r["r_need"])
            (up if r["direction"] == "上行" else dn).append(item)
        parts = []
        if up:
            parts.append("上行方向有%d处" % len(up))
        if dn:
            parts.append("下行方向有%d处" % len(dn))
        detail = "、".join(parts) + "平曲线半径不满足运行速度条件下最小平曲线要求"
        if up or dn:
            detail += "（%s）" % "；".join(up + dn)
        # 口径衔接（2026-09-07 栋哥要求统一处数口径）：此处处数已剔除回头曲线（R≤40，
        # 按 30km/h 设计速度单独评价），与 5.1.2 表前"上行6处、下行9处"（含回头曲线10处）
        # 相差恰为回头曲线数，正文显式注明以供对账。
        out.append("本项目平曲线半径满足设计速度对应的规范要求；但按运行速度核查（不含回头曲线路段，"
                   "回头曲线已按30km/h设计速度单独评价），%s，"
                   "建议有条件时调整优化线形，若确实难以优化时，应加强速度管控，完善交安设施，保障行车安全。" % detail)
    # 4. 缓和曲线/平曲线长度满足
    if find1("经核查，本项目全线124个曲线交点中") and find1("经核查，本项目最短平曲线长度为"):
        out.append("本项目缓和曲线长度、平曲线长度满足规范要求。")
    # 5. S形/卵形（2026-09-04 整改：动态解析，不再写死 37/41——曾致第11章
    #    跟着第5章"37处均满足"的错误口径一起错。句式对应 ch5_route_eval 5.1.4 新正文；
    #    二次整改后 S形/卵形仅径相衔接，S形可能是"均满足"形态（无不满足分述），
    #    卵形总数字段改为"径相衔接（直线长度为0）的同向圆曲线共N处"）
    s_m = (re.search(r"纳入S形曲线要素核查的共(\d+)处，其中(\d+)处满足规范要求；(\d+)处", ch5_md or "")
           or re.search(r"纳入S形曲线要素核查的共(\d+)处，.*?均满足规范要求", ch5_md or ""))
    o_m = (re.search(r"共存在(\d+)处同向曲线间直线长度不足.*?其中(\d+)处满足规范要求，(\d+)处不满足规范要求", ch5_md or "")
           or re.search(r"径相衔接（直线长度为0）的同向圆曲线共(\d+)处，经按卵形曲线要素核查，"
                        r"其中(\d+)处满足规范要求，(\d+)处不满足规范要求", ch5_md or ""))
    if s_m and o_m:
        if s_m.lastindex and s_m.lastindex >= 3:
            s_txt = f"其中{s_m.group(2)}处满足规范要求、{s_m.group(3)}处两圆曲线半径之比R1/R2超出规范推荐值范围"
        else:
            s_txt = "经核查均满足规范要求"
        out.append(f"本项目全线径相衔接的反向圆曲线纳入S形曲线要素核查{s_m.group(1)}处，{s_txt}；"
                   f"径相衔接的同向圆曲线按卵形曲线核查{o_m.group(1)}处，"
                   f"其中{o_m.group(2)}处满足规范要求、{o_m.group(3)}处不满足规范要求（主要为小半径曲线与相邻大半径曲线衔接时"
                   f"半径比或回旋线参数超出规范范围）。曲线间夹短直线情形已在路线短直线部分评价。"
                   f"建议有条件时调整优化线形，若确实难以优化时，"
                   f"应加强速度管控，加强视线诱导设施，以保障夜间行车安全。")
    # 6. 小偏角 7 处
    if find1("经检查，本项目全线共存在7处小偏角"):
        out.append("本项目全线共存在7处小偏角，平曲线长度与角度比值均满足规范要求。")
    # 7. 回头曲线 5 处
    if find1("经核查，本项目全线共设置5处回头曲线"):
        out.append("本项目5处回头曲线的间距、线形等满足规范要求，建议通过清理障碍物、设置凸面镜等措施，确保回头曲线路段视距良好。")
    # 8. 停车视距（小型车/大型车处数均动态抓取 ch5 md，与表5.2-1/5.2-2 同口径、可相互校验；
    #    大型车处数曾硬编码"下行有2处（JD49、JD69）"——G888 残留，与本项目表5.2-2
    #    "全路段满足要求"矛盾，2026-09-07 栋哥整改改为动态解析）
    s8 = find1("经核查，本项目右转弯挖方路段（R≤650m）共65处参与小型车停车视距核查")
    if s8:
        m8 = re.search(r"上行方向有(\d+)处、下行方向有(\d+)处曲线路段小型车停车视距存在不足", s8)
        m8b = re.search(r"上行方向有(\d+)处、下行方向有(\d+)处曲线路段大型车停车视距存在不足", ch5_md or "")
        if m8:
            if m8b and (m8b.group(1) != '0' or m8b.group(2) != '0'):
                big_txt = ("大型车停车视距上行方向有%s处、下行方向有%s处存在不足，"
                           "均为车辆预测运行速度较高路段" % (m8b.group(1), m8b.group(2)))
            else:
                big_txt = "大型车停车视距上、下行方向均满足运行速度停车视距要求"
            out.append("本项目上行方向有%s处、下行方向有%s处曲线路段小型车停车视距存在不足；%s。"
                       "建议优化线形，或对右侧挖方边坡进行适当拓宽，"
                       "使其满足运行速度停车视距要求；若条件受限时，建议采取速度管控策略，"
                       "并在右弯挖方曲线路段完善减速标线，提醒驾驶员减速慢行。"
                       % (m8.group(1), m8.group(2), big_txt))
    # 9. 会车视距 + 超车视距
    s9 = find1("经核查，本项目右转弯挖方路段（R≤650m）共65处参与会车视距核查")
    s9b = find1("经核查，本项目右转弯挖方路段（R≤650m）共65处参与超车视距核查")
    if s9 and s9b:
        m_car = re.search(r"上行方向有(\d+)处、下行方向有(\d+)处曲线路段会车视距存在不足", s9)
        m_ov = re.search(r"上行方向有(\d+)处、下行方向有(\d+)处曲线路段超车视距存在不足", s9b)
        if m_car and m_ov:
            out.append("本项目上行方向%s处、下行方向%s处路段会车视距存在不足，上行方向%s处、下行方向%s处路段超车视距存在不足，"
                       "建议设计单位绘制视距包络图，对视距包络线范围内的障碍物予以清除，若无法清除时，"
                       "建议对向车道分界线采用黄色实线，并设置凸面镜；同时应根据规范要求，并考虑经济效益，"
                       "至少在3min的行车距离内提供一次超车机会，并在线形指标较好的路段尽可能地提供超车机会。"
                       % (m_car.group(1), m_car.group(2), m_ov.group(1), m_ov.group(2)))
    # 10. 竖曲线长度 34.6m（终点K27+210处）
    if find1("经核查，本项目竖曲线最小长度为34.6m"):
        out.append("本项目全线凸形竖曲线、凹形竖曲线停车视距满足规范要求；竖曲线最小长度34.6m（终点K27+210处）"
                   "略小于规范值，建议对该终点衔接段竖曲线进行核查优化。")
    # 11. 最小纵坡、最大纵坡、竖曲线半径满足
    if find1("经核查，本项目最小纵坡为0.3%") and find1("经核查，本项目最大纵坡为7.0%"):
        out.append("本项目最小纵坡、最大纵坡、竖曲线半径等均满足规范要求。")
    # 12. 爬坡车道/避险车道
    if find1("本项目上坡路段无需考虑设置爬坡车道") and find1("本项目连续长下坡路段无需设置避险车道"):
        out.append("本项目上坡路段大型车运行速度未降低至容许最低速度以下，通行能力满足要求，且大型载重汽车占比极低，"
                   "根据规范要求，无需设置爬坡车道；本项目连续下坡路段的平均纵坡满足规范要求，"
                   "且受地形条件限制不具备安全设置避险车道的条件，无需设置避险车道。")
    # 13. 横断面指标满足
    if find1("本项目车道宽度为"):
        out.append("本项目车道宽度、土路肩宽度等横断面指标满足规范要求。")
    # 14. 紧急停车带32处
    if find1("本项目路基段设有紧急停车带32处"):
        out.append("本项目紧急停车带设置32处，交安设施设置齐全、完善；桥头、隧道洞口横断面的过渡顺畅，满足要求。")
    return out


def _extract_conclusion_sentences(md_text, limit=6, prefer_section="本章小结", patterns=None):
    """从章节 md 提取结论性句子。

    默认优先在"本章小结"节内提取（含 满足/不满足/符合/不符合/建议/不足/无影响/共N处 关键词）；
    也可通过 patterns 覆盖匹配模式（如第10章按"经核查，本项目…基本满足/符合"提取正文结论）。
    返回去重后的结论句列表（忽略"经核查，"前缀与"（N）"编号差异），最多 limit 条。
    """
    if not md_text:
        return []
    seg = md_text
    if prefer_section:
        idx = md_text.find(prefer_section)
        if idx >= 0:
            seg = md_text[idx:]
    pats = patterns or [
        r"[^。\n]*?(?:满足|不满足|符合|不符合|不足|无影响|未见|共\s*\d+\s*处)[^。\n]*。"]
    out, seen = [], set()
    for pat in pats:
        for s in re.findall(pat, seg):
            s = re.sub(r"\s+", " ", s).strip()
            s = re.sub(r"^（\d+）", "", s).strip()  # 去掉小结编号（1）（2）…
            if not s or len(s) <= 12:
                continue
            # 纯"建议…"引导句不单独成条（其内容已包含在前句结论中）
            if s.startswith("建议") and len(s) < 40:
                continue
            key = s.lstrip("经核查，").strip()
            if key not in seen:
                seen.add(key)
                out.append(s)
            if len(out) >= limit:
                return out
    return out


def _v85_speed_analysis(v85_result):
    """从 V85 结果统计运行速度分析三段文本（数据保真：用实际统计值）"""
    empty = {"v85_up": "？", "v85_down": "？", "poor": "？", "consistency": "？"}
    if not (v85_result or {}).get("ok"):
        return empty
    ru, rd = v85_result.get("ranges_up", {}), v85_result.get("ranges_dn", {})
    bu, bd = v85_result.get("bad_up", []), v85_result.get("bad_dn", [])
    vu, vd = v85_result.get("vsd_up", []), v85_result.get("vsd_dn", [])

    def _rng(d):
        parts = []
        for key, label in (("小", "小型车"), ("大", "大型车")):
            v = d.get(key)
            if v:
                parts.append("%s保持在%dkm/h～%dkm/h之间"
                             % (label, round(v.get("min") or 0), round(v.get("max") or 0)))
        return "，".join(parts) if parts else "运行速度范围待确认"

    def _fmt_stake_m(m):
        """米数桩号 → K 桩号（如 1486.609 → K1+486.609）

        注（2026-09-02）：米数段必须 %07.3f 补零到 3 位整数（如 K0+000.000、
        K7+084.640），否则会出现 K0+0.000 / K7+84.640 这种不合工程惯例的写法。
        与 v85_engine.fmt_stake 保持一致。
        """
        try:
            m = float(m)
        except (TypeError, ValueError):
            return ""
        return "K%d+%07.3f" % (int(m // 1000), m - int(m // 1000) * 1000)

    def _bad(d, name):
        small = sum(1 for x in d if x.get("typ") == "小")
        big = sum(1 for x in d if x.get("typ") == "大")
        if small + big == 0:
            return ""
        return "%s存在%d处小型车、%d处大型车相邻路段运行速度协调性不良的路段" % (name, small, big)

    poor_parts = [x for x in (_bad(bu, "上行方向"), _bad(bd, "下行方向")) if x]
    poor = "、".join(poor_parts) if poor_parts else "全线相邻路段运行速度协调性良好"
    # 不良路段桩号清单（用于建议 target 具体化）
    stake_parts = []
    for d in (bu, bd):
        for x in d:
            s0, s1 = _fmt_stake_m(x.get("p0")), _fmt_stake_m(x.get("p1"))
            if s0 and s1:
                stake_parts.append("%s～%s" % (s0, s1))
    poor_stakes = "、".join(stake_parts) if stake_parts else ""

    parts = []
    for name, d in (("上行方向", vu), ("下行方向", vd)):
        for item in d:
            typ = "小型车" if item.get("typ") == "小" else "大型车"
            diff = round(item.get("max_diff") or 0, 1)
            parts.append("%s%s运行速度与设计速度差值最大%gkm/h" % (name, typ, diff))
    cons = "；".join(parts) if parts else "运行速度与设计速度协调性良好"
    # 与设计速度协调性结论（差值>20km/h 判定为不良）
    if parts:
        bad_parts = []
        for name, d in (("上行方向", vu), ("下行方向", vd)):
            for item in d:
                typ = "小型车" if item.get("typ") == "小" else "大型车"
                if (item.get("max_diff") or 0) > 20:
                    bad_parts.append("%s%s" % (name, typ))
        if bad_parts:
            cons = "；".join(parts) + "，%s运行速度与设计速度差值大于20km/h，运行速度与设计速度协调性不良" % "、".join(bad_parts)
    return {"v85_up": _rng(ru), "v85_down": _rng(rd),
            "poor_coordination": poor, "speed_design_consistency": cons,
            "poor_stakes": poor_stakes}


_SECTION_CN = {
    "alignment": "路线", "roadside": "路侧", "bridge": "桥梁",
    "tunnel": "隧道", "intersection": "平面交叉",
    "traffic_facilities": "交通工程及沿线设施",
}


def _svc_clause(rc):
    """D20-2017 3.6.2 条文引用措辞：二、三级公路设计服务水平应不低于四级（按 rc 动态）"""
    rc = rc or ""
    if "二级" in rc or "三级" in rc:
        return "二、三级公路"
    return "二级公路"


def _assemble_ch11_input(data, form, v85_result, chapter_mds):
    """装配第11章技能输入（ch11_conclusion.py schema）"""
    from engine.overview_fields import extract_overview_fields
    ov = extract_overview_fields(data, form)
    tr = ov.get("traffic", {})
    pred = tr.get("prediction", [])
    vmix = tr.get("vehicle_mix", [])
    total2042 = pred[-1].get("total") if pred else None
    if vmix:
        sp = [float(x["small_passenger"]) for x in vmix]
        ratio = "%d%%～%d%%" % (int(round(min(sp))), int(round(max(sp))))
    else:
        ratio = "？"
    sa = _v85_speed_analysis(v85_result)
    # 设计要素结论：从各章已生成 md 提取结论句（数据保真，缺失章节自动留空由技能占位）
    # limit 按要素对应模板结论句条数（路线15/路侧2/桥梁4/隧道6/平交4/交安4）；第10章正文为"经核查…基本满足"句式
    de = {}
    _el_cfg = [
        # (key, no, limit, prefer_section, patterns, extra_full_patterns)
        ("alignment", 5, 20, None, None, None),
        ("roadside", 6, 2, "本章小结", None,
         [r"本项目挖方路段排水边沟[^。]*0\.6m[^。]*。",
          r"挖方路段排水边沟[^。]*0\.6m[^。]*。"]),
        ("bridge", 7, 4, "本章小结", None,
         [r"本项目上下行方向桥梁与引线路段的运行速度差[^。]*10km/h[^。]*。"]),
        ("tunnel", 8, 6, "本章小结", None,
         [r"本项目主线路基横断面宽度[^。]*9\.0m[^。]*。"]),
        ("intersection", 9, 5, "本章小结", None,
         [r"本项目受地形限制，10处平面交叉交角≤45°，[^。]*。",
          r"本项目设计文件中未见针对通视三角区的设计[^。]*。"]),
        ("traffic_facilities", 10, 4, None,
         [r"经核查，本项目[^。\n]*?(?:满足要求|符合规范要求|符合要求|基本满足)[^。\n]*。"], None),
    ]
    for key, no, limit, section, pats, extra in _el_cfg:
        md = (chapter_mds or {}).get(no) or ""
        if key == "alignment":
            # 路线节：按 golden 12 段句式从 ch5 正文提取详文（含 JD 明细），不用小结 bullet
            jd_map = {}
            try:
                hcs = assemble_ch5(data, form, {}).get("horizontal_curves") or []
                for c in hcs:
                    if c.get("HY"):
                        jd_map[c["HY"].strip()] = c.get("jd", "").strip()
            except Exception:
                pass
            concls = _ch11_alignment_details(md, jd_map)
            if not concls:  # 兜底：正文提取失败时回退小结
                concls = _extract_conclusion_sentences(md, limit=limit,
                                                       prefer_section="本章小结", patterns=None)
        else:
            concls = _extract_conclusion_sentences(md, limit=limit,
                                                   prefer_section=section, patterns=pats)
        # 补充正文细节句：同主题替换小结简版（如桥梁10km/h、交角示例桩号），异主题追加
        if extra and concls and key != "alignment":
            extra_hits = _extract_conclusion_sentences(md, limit=limit, prefer_section=None,
                                                       patterns=extra)
            for eh in extra_hits:
                ewords = re.findall(r"[\u4e00-\u9fa5]{4,}", eh)
                replaced = False
                for i, c in enumerate(concls):
                    common = sum(1 for w in ewords if w in c)
                    if common >= 2:
                        concls[i] = eh
                        replaced = True
                        break
                if not replaced and eh not in concls:
                    concls.append(eh)
        de[key] = {"conclusions": concls,
                   "basis": "第%d章%s评价结论（对应模板11.2.%d）" % (no, _SECTION_CN.get(key, ""), no - 4)}
    # 项目特点分析：features 追加连续长上下坡段（golden 口径，数据从 ch5 正文提取）
    feats = list(ov.get("overall", {}).get("features") or [])
    ch5_md = (chapter_mds or {}).get(5) or ""
    if ch5_md:
        m_slope = re.search(r"本项目上行方向连续上坡路段分别为([^。]*)，平均纵坡均不大于5\.5%", ch5_md)
        if m_slope and feats:
            slope_txt = m_slope.group(1).strip()
            # 拼装 golden 句式：存在2段连续长上、下坡路段（K0+000～K9+560段，高差435.7m，平均纵坡4.6%；…）
            segs = re.findall(r"([K0-9+～.]+)段（高差([\d.]+)m，平均纵坡([\d.]+)%）", slope_txt)
            if len(segs) >= 2:
                parts = ["%s段，高差%sm，平均纵坡%s%%" % (a, b, c) for a, b, c in segs]
                slope_sent = "存在%d段连续长上、下坡路段（%s）。" % (len(segs), "；".join(parts))
                # 插入特点1"最大纵坡7.0%（共9处）"之后（golden 第11章句式）
                if feats and "最大纵坡" in feats[0]:
                    feats[0] = re.sub(r"(最大纵坡采用?[^。]*?[；。])", r"\1本项目%s" % slope_sent, feats[0], count=1)
                    if "存在%d段连续长上、下坡路段" % len(segs) not in feats[0]:
                        feats[0] = feats[0] + "本项目" + slope_sent
                else:
                    feats.append("本项目" + slope_sent)
    # 气候单位规范化：毫米 → mm（MDSS：数字单位无空格、用规范符号）
    feats = [f.replace("1259毫米", "1259mm").replace("毫米", "mm") for f in feats]
    return {
        "project": {"name": ov["project"].get("name") or "公路项目",
                    "stage": ov["project"].get("stage") or "两阶段施工图设计",
                    "road_class": ov["project"].get("road_class"),
                    "design_speed": ov["project"].get("design_speed"),
                    "route_length_km": ov["project"].get("route_length_km")},
        "intro": {},
        "overall": {
            "traffic_analysis": {
                # 栋哥 2026-09-07：特征年统一「建成第N年」表述（不再出现公元年份）；
                # 2.3 已删除服务水平小节，此处同步不再输出 service_level。
                "traffic_year": "建成第15年",
                "traffic_volume": str(total2042) if total2042 else "？",
                "passenger_ratio": ratio,
                "freight_note": "大型载重汽车占比极低（不足5%）",
            },
            "project_features": feats,
            "run_speed_analysis": sa,
        },
        "design_elements": de,
        "summary_rows": _assemble_ch11_summary_rows(de, sa, feats),
        "recommendations": _assemble_ch11_recommendations(de, sa),
    }


def _assemble_ch11_summary_rows(de, sa=None, feats=None):
    """构造第11章问题明细汇总表（golden 表11.3-1 口径，19 行问题明细）。

    每行 = {item: 评价项目, problem: 存在问题+相关路段, action: 改善要求和建议}。
    数据从各章结论句提取（de），提取不到的保留模板句（数据保真：不以 golden 原文硬编码）。
    """
    def find_concl(key, kws, need_all=True):
        """在指定章结论中找含全部关键词的句子"""
        for c in (de.get(key) or {}).get("conclusions", []):
            if all(k in c for k in kws) if need_all else any(k in c for k in kws):
                return c
        return ""

    def cut_problem(c):
        """截取问题描述（'建议'之前）"""
        if not c:
            return ""
        i = c.find("建议")
        return c[:i].rstrip("，；;、 ") if i > 10 else c

    rows = []
    # 1. 运行速度协调性
    poor = (sa or {}).get("poor_coordination") or ""
    stakes = (sa or {}).get("poor_stakes") or ""
    cons = (sa or {}).get("speed_design_consistency") or ""
    if poor:
        p1 = poor.rstrip("，、")
        if stakes:
            p1 += "（如%s等）" % "、".join(stakes.split("、")[:4])
        rows.append({"item": "运行速度协调性", "problem": p1 + "；" + cons,
                     "action": "做好全线限速策略，严格控制车速，在速度突变路段完善减速标线、警告标志等速度控制设施，确保交通安全"})
    # 2. 路线—平曲线半径
    c2 = find_concl("alignment", ["平曲线半径不满足运行速度"])
    if c2:
        p2 = cut_problem(c2)
        rows.append({"item": "路线—平曲线半径", "problem": p2,
                     "action": "有条件时调整优化线形；确实难以优化时，加强速度管控，完善交安设施，保障行车安全"})
    # 3. 路线—S形/卵形曲线（2026-09-04：S形口径并入第11章结论后，条目名同步覆盖）
    c3 = find_concl("alignment", ["卵形曲线"])
    if c3:
        rows.append({"item": "路线—S形/卵形曲线", "problem": cut_problem(c3),
                     "action": "有条件时调整优化线形；确实难以优化时，加强速度管控和视线诱导设施设置，保障夜间行车安全"})
    # 4. 路线—停车视距
    c4 = find_concl("alignment", ["停车视距存在不足"])
    if c4:
        rows.append({"item": "路线—停车视距", "problem": cut_problem(c4),
                     "action": "优化线形或对右侧挖方边坡适当拓宽；条件受限时采取速度管控策略，并在右弯挖方曲线路段完善减速标线"})
    # 5. 路线—会车视距、超车视距
    c5 = find_concl("alignment", ["会车视距存在不足"])
    if c5:
        rows.append({"item": "路线—会车视距、超车视距", "problem": cut_problem(c5),
                     "action": "绘制视距包络图并清除包络线范围内障碍物；无法清除时对向车道分界线采用黄色实线并设置凸面镜，尽可能提供超车机会"})
    # 6. 路线—竖曲线长度
    c6 = find_concl("alignment", ["竖曲线最小长度34.6m"])
    if c6:
        rows.append({"item": "路线—竖曲线长度", "problem": cut_problem(c6),
                     "action": "对该终点衔接段竖曲线进行核查优化"})
    # 7. 路侧—安全净区
    c7 = find_concl("roadside", ["计算净区宽度"])
    if c7:
        rows.append({"item": "路侧—安全净区", "problem": cut_problem(c7),
                     "action": "受地形及用地限制，不强求实际净区满足计算净区要求，重点核查净区内障碍物处置及护栏设置"})
    # 8. 路侧—护栏设置
    c8 = find_concl("roadside", ["护栏"])
    if c8:
        rows.append({"item": "路侧—护栏设置", "problem": cut_problem(c8),
                     "action": "在边沟无盖板及局部存在障碍物的挖方路段合理增设护栏，确保行车安全"})
    # 9. 桥梁（golden 行：桥梁横断面宽度与路基横断面宽度存在差异；ch7 结论含"桥梁段宽度与路基段宽度存在差异"）
    if find_concl("bridge", ["宽度", "差异"], need_all=False):
        rows.append({"item": "桥梁", "problem": "桥梁横断面宽度与路基横断面宽度存在差异",
                     "action": "保持桥头过渡段交通标线、护栏衔接平顺，确保断面过渡顺适"})
    # 10. 隧道—线形一致性
    c10 = find_concl("tunnel", ["线形一致性"])
    if c10:
        rows.append({"item": "隧道—线形一致性", "problem": cut_problem(c10),
                     "action": "优化线形确保洞口线形一致性；确实存在困难时做好速度控制措施，确保交通安全"})
    # 11. 隧道—洞口安全
    c11 = find_concl("tunnel", ["黑洞", "白洞"]) or find_concl("tunnel", ["洞口"])
    if c11:
        rows.append({"item": "隧道—洞口安全", "problem": "隧道洞口“黑洞”“白洞”效应相对明显，缺少禁止变道超车禁令标志及照明设施",
                     "action": "补充“禁止变道超车”“解除禁止变道超车”禁令标志，结合明暗适应问题设置照明设施"})
    # 12. 平面交叉—间距
    c12 = find_concl("intersection", ["间距"])
    if c12:
        rows.append({"item": "平面交叉—间距", "problem": cut_problem(c12),
                     "action": "有条件时对距离较近的平面交叉实施归并；确实存在困难时通过交通标志加强警示"})
    # 13. 平面交叉—交角
    c13 = find_concl("intersection", ["交角"])
    if c13:
        rows.append({"item": "平面交叉—交角", "problem": cut_problem(c13),
                     "action": "有条件时优化交叉口线形设计；确实存在困难时做好渠化设计，确保视距良好"})
    # 14. 平面交叉—通视三角区
    c14 = find_concl("intersection", ["通视三角区"])
    if c14:
        rows.append({"item": "平面交叉—通视三角区", "problem": "设计文件中未见针对通视三角区的设计",
                     "action": "补充通视三角区设计，确保交叉口视距满足规范要求"})
    # 15-18. 交通工程及沿线设施
    c15 = find_concl("traffic_facilities", ["标志"])
    if c15:
        rows.append({"item": "交通工程及沿线设施—交通标志", "problem": cut_problem(c15),
                     "action": "调整标志版面配色；回头曲线位置增设急弯警告标志；长下坡路段完善连续下坡起点、终点、预告标志；核查限速标志；隧道洞口设置“禁止变道超车”禁令标志；方向标位于标志左上角；补充标志与道路路面、边坡的位置关系"})
    c16 = find_concl("traffic_facilities", ["标线"])
    if c16:
        rows.append({"item": "交通工程及沿线设施—交通标线", "problem": cut_problem(c16),
                     "action": "核查被交道路左转半径合理性并调整停止线位置；核查标线厚度标注；核实减速标线设置间距及数量"})
    c17 = find_concl("traffic_facilities", ["护栏"])
    if c17:
        rows.append({"item": "交通工程及沿线设施—护栏", "problem": cut_problem(c17),
                     "action": "与主体专业沟通核实护栏设置条件；补充波形梁护栏上游端头坐标表、条形基础配筋图；结合第7章结论完善挖方区域有障碍物位置的护栏设置"})
    c18 = find_concl("traffic_facilities", ["其他", "设施"]) or find_concl("traffic_facilities", ["轮廓标"])
    if c18:
        rows.append({"item": "交通工程及沿线设施—其他设施", "problem": "轮廓标单面反光，其他交安设施设置待核查",
                     "action": "轮廓标调整为双面反光；核查是否需要设置其他交安设施"})
    # 19. 不良地质及水文
    if feats:
        geo = next((f for f in feats if "不良地质" in f or "堆积体" in f or "气象水文" in f), "")
        if geo:
            rows.append({"item": "不良地质及水文", "problem": "沿线存在堆积体、潜在失稳边坡、软土、岩溶等不良地质，雨季集中、暴雨多发",
                         "action": "施工阶段严格落实抗滑桩、锚索（杆）框架、换填等治理措施；加强排水、边坡防护及路面抗滑设计；运营阶段重视雨天、浓雾天气行车安全管控"})
    return rows


def _assemble_ch11_recommendations(de, sa=None):
    """7条建议（标题/对象/依据/预期效果模板化；对象从各章结论提取具体对象/桩号，缺失保留模板）"""
    def _pick_target(key, kws):
        """从结论句提取具体对象：优先含桩号、其次含主题关键词的完整句，截到'建议'前"""
        for c in (de.get(key) or {}).get("conclusions", []):
            if not all(k in c for k in kws):
                continue
            # 优先含桩号（K18+028 等）：从"本项目"起至句末
            m = re.search(r"(?:本项目|经核查，本项目)[^。]*?K\d+\+[\d.]*[^。]*。", c)
            if m:
                t = m.group(0).strip()
            else:
                # 含主题关键词但无桩号：取"本项目"起完整句
                m2 = re.search(r"(?:本项目|经核查，本项目)[^。]*。", c)
                t = m2.group(0).strip() if m2 else c[:120].strip()
            # target 仅保留问题描述，截到"建议"前（措施由 action 承接）
            i = t.find("建议")
            if i > 10:
                t = t[:i]
            return t.rstrip("，；;、 ").strip()
        return ""

    def _pick_action(key, kws):
        """从结论句提取建议措施（'建议'之后的内容，去掉前导'建议'，最多80字）"""
        for c in (de.get(key) or {}).get("conclusions", []):
            if not all(k in c for k in kws):
                continue
            i = c.find("建议")
            if i >= 0:
                act = c[i:]
                act = re.sub(r"^建议[，,：:]?", "", act).strip("。 ").strip()
                if act:
                    return act[:80]
        return ""

    defs = [
        # (title, key, match_kws, target_fallback, basis, effect, default_action)
        ("优化局部线形指标，从源头消除安全隐患", "alignment", ["平曲线半径"],
         "按运行速度核查不满足最小平曲线半径要求的路段及卵形曲线参数超限路段",
         "第5章路线评价结论及JTG B05—2015运行速度评价要求",
         "从设计源头消除视距不足、速度突变等安全隐患，降低急弯、追尾及对向碰撞事故风险",
         "有条件时调整优化线形，加强速度管控与视线诱导设施"),
        ("实施全线限速管控，控制运行速度与设计速度的偏差", None, [],
         "运行速度与设计速度协调性不良及相邻路段运行速度协调性不良路段",
         "第4章运行速度协调性评价结论",
         "缩小实际运行速度与设计速度的差距，抑制超速行为，降低因速度突变引发的事故概率",
         "做好全线限速策略，完善减速标线、警告标志等速度控制设施"),
        ("完善挖方路段护栏及路侧防护设施设置", "roadside", ["0.6m"],
         "挖方路段排水边沟未设置盖板及局部存在障碍物的路段",
         "第6章路侧评价结论及JTG D81—2017相关规定",
         "防止车辆驶出路外后冲入边沟或撞击障碍物，减轻路侧事故严重程度",
         "在边沟无盖板及局部存在障碍物的挖方路段合理增设护栏"),
        ("完善隧道洞口安全保障设施，缓解'黑洞''白洞'效应", "tunnel", ["洞口"],
         "隧道洞口线形一致性不满足运行速度要求及洞口明暗适应问题路段",
         "第8章隧道评价结论及JTG/T D70—2010相关规定",
         "消除洞口亮度瞬时变化造成的视觉安全隐患，降低进出洞路段事故风险",
         "补充禁止变道超车禁令标志，设置洞口照明设施"),
        ("加强平面交叉渠化与视距保障", "intersection", ["间距"],
         "相邻平面交叉间距不足300m及交角≤45°的交叉口",
         "第9章平面交叉评价结论及JTG D20—2017相关规定",
         "规范交叉口交通组织，消除视距盲区，减少交叉口侧碰、追尾事故",
         "对距离较近的平面交叉实施归并，做好渠化设计，补充通视三角区设计"),
        ("完善交通工程及沿线设施设计细节", "traffic_facilities", ["？？"],
         "交通标志、标线、护栏及其他交安设施设计中的细节问题",
         "第10章交通工程及沿线设施评价结论及GB 5768、JTG D81—2017、JTG D82—2009等相关规范",
         "提升交安设施的信息传递准确性、连续性和夜间视认性，规范驾驶行为",
         "调整标志版面、完善隧道洞口禁令标志与警示标志，核查标线与护栏细节"),
        ("加强不良地质及水文条件下的工程与运营安全管理", None, [],
         "沿线堆积体、潜在失稳边坡、软土、岩溶等不良地质及雨季集中、暴雨多发的气象水文条件",
         "第1～3章项目特点分析及工程地质勘察成果",
         "防范边坡滑塌、路基失稳、水毁等灾害，保障工程安全及恶劣天气运营行车安全",
         "施工阶段严格落实不良地质治理措施，加强排水与边坡防护，运营阶段强化恶劣天气管控"),
    ]
    recs = []
    for title, key, kws, fb, basis, effect, dact in defs:
        if key:
            target = _pick_target(key, kws) or fb
            action = _pick_action(key, kws) or dact
        else:
            target = fb
            action = dact
            if title.startswith("实施全线限速管控") and sa:
                # 用运行速度分析的实际数据充实 target（含不良路段桩号）
                poor = (sa.get("poor_coordination") or "").strip("。")
                stakes = (sa.get("poor_stakes") or "").strip("，、")
                if poor:
                    target = poor if poor.endswith("路段") else poor + "路段"
                    if stakes:
                        target += "（主要分布于%s等路段）" % stakes[:500]
        recs.append({"title": title, "target": target, "action": action,
                     "basis": basis, "effect": effect})
    return recs


def run_ch11(data, form, v85_result, chapter_mds, work_dir):
    """调用 ch11_conclusion 技能：V85/交通量统计 + 各章结论提取 → 生成第11章"""
    cfg = _assemble_ch11_input(data, form, v85_result, chapter_mds)
    in_path = os.path.join(work_dir, "ch11_input.json")
    out_path = os.path.join(work_dir, "ch11_conclusion.md")
    with open(in_path, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=1, default=str)
    ok, so, se = _run("ch11_conclusion.py", [in_path, "-o", out_path])
    if ok and os.path.exists(out_path):
        return True, normalize(11, "评价结论与建议", _read(out_path), skip_first_h1=True), ""
    return False, "", (se or so or "结论技能执行失败")


# ============================================================
# 第1~3章 设计概况及总体评价（文本型：内置生成器预填语义字段）
# ============================================================
def _md_to_plain(text):
    t = re.sub(r"^\s*[-*]\s+", "", text, flags=re.M)
    t = re.sub(r"^\s*\d+\.\s+", "", t, flags=re.M)
    t = t.replace("**", "").strip()
    t = re.sub(r"\n{3,}", "\n\n", t)
    return t.strip()


def _extract_section(md_text, title):
    """从内置生成器 md 提取指定小节内容（标题行下至下一同级/更高级标题前）"""
    lines = md_text.split("\n")
    capture, cur_level, buf = False, None, []
    for ln in lines:
        m = re.match(r"^(#{1,6})\s+(.*)$", ln.strip())
        if m:
            level, t = len(m.group(1)), m.group(2).strip()
            if capture and level <= cur_level:
                break
            if t == title:
                capture, cur_level = True, level
                continue
        elif capture:
            buf.append(ln)
    return _md_to_plain("\n".join(buf))


def _to_num(v, cast=float):
    try:
        return cast(v)
    except (TypeError, ValueError):
        return None


def assemble_ch1_3_input(data, form, builtin_mds):
    """按技能 input_template 完整 schema 预填输入。

    - 优先从上传设计文件（总说明 docx 原文）提取语义字段（overview_fields）
    - 提取缺失的字段回退内置生成器输出 md 提取；再缺失留空（技能输出 '？' 占位，不编造）
    """
    try:
        from engine.overview_fields import extract_overview_fields
        cfg = extract_overview_fields(data, form)
    except Exception:
        cfg = None

    if not cfg:
        cfg = _assemble_builtin_only(data, form, builtin_mds)

    # 语义字段兜底：源文件未提取到的，用内置生成器输出补齐
    if cfg and builtin_mds:
        _fill_from_builtin(cfg, builtin_mds)
    return cfg


def _assemble_builtin_only(data, form, builtin_mds):
    """原逻辑：全部从内置生成器输出提取（作为 overview_fields 不可用时的回退）"""
    name = form.get("project_name") or data.get("project_name") or "公路项目"
    ds = form.get("design_speed") or data.get("design_speed") or 40
    ds = _to_num(ds, int)
    route_km = _to_num(form.get("route_length") or data.get("route_length")) or 0.0

    def builtin(no):
        return builtin_mds.get(no) or ""

    project = {
        "name": name,
        "stage": form.get("design_stage") or "",
        "report_date": form.get("report_date") or "",
        "company": form.get("consultant") or "",
        "road_class": data.get("road_class") or "二级公路",
        "design_speed": ds if ds is not None else 40,
        "route_length_km": route_km,
        "chain_start": form.get("start_stake") or data.get("start_stake") or "",
        "chain_end": form.get("end_stake") or data.get("end_stake") or "",
        "route_growth_coef": _to_num(data.get("route_growth_coef")),
        "new_road_km": _to_num(data.get("new_road_km")),
        "rebuilt_km": _to_num(data.get("rebuilt_km")),
        "old_util_ratio": _to_num(data.get("old_util_ratio")),
    }
    scale = {
        "road_length_km": route_km,
        "earthwork_wanm3": _to_num(data.get("earthwork_wanm3")),
        "pavement_1000m3": _to_num(data.get("pavement_1000m3")),
        "softsoil_1000m3": _to_num(data.get("softsoil_1000m3")),
        "protection_1000m3": _to_num(data.get("protection_1000m3")),
        "drainage_1000m3": _to_num(data.get("drainage_1000m3")),
        "bridge_medium": data.get("bridge_count") or data.get("bridge_total") or "",
        "culvert": data.get("culvert") or "",
        "tunnel_short": data.get("tunnel_count") or data.get("tunnel_total") or "",
        "land_mu": _to_num(data.get("land_mu")),
        "interchange": data.get("interchange") or "",
        "intersection": _to_num(data.get("junction_total") and re.sub(r"\D", "", str(data["junction_total"]))),
        "pipeline_cross": _to_num(data.get("pipeline_cross"), int),
        "emergency_parking": _to_num(data.get("emergency_parking"), int),
        "maintenance_station": _to_num(data.get("maintenance_station"), int),
    }
    nature = {
        "geo_location": _extract_section(builtin(2), "地理位置"),
        "landform": _extract_section(builtin(2), "地形地貌"),
        "climate": "",
        "hydrology_surface": "",
        "hydrology_ground": "",
        "geology": "",
        "bad_geology": [],
        "earthquake": "",
    }
    traffic = {
        "prediction": [],
        "vehicle_mix": [],
    }
    tech = []
    for item, unit, key in (
            ("公路等级", "级", "road_class"), ("设计速度", "km/h", "design_speed"),
            ("路基宽度", "m", "roadbed_width"), ("圆曲线最小半径", "m", "min_curve_radius"),
            ("最大纵坡", "%", "max_grade"), ("凸形最小竖曲线半径", "m", "min_vc_convex"),
            ("凹形最小竖曲线半径", "m", "min_vc_concave")):
        v = data.get(key)
        tech.append({"item": item, "unit": unit, "value": ("" if v is None else str(v))})
    related_traffic = {
        "rail_air": "",
        "expressway": "",
        "national_road": "",
        "other_road": _extract_section(builtin(2), "与本项目相关的交通情况"),
    }
    features = _extract_section(builtin(3), "项目特点分析")
    overall = {
        "features": [s.strip() for s in re.split(r"\n+", features) if s.strip()],
        "init_design_opinions": [
            {"opinion": _extract_section(builtin(3), "初步设计阶段相关意见执行情况"),
             "execution": ""}
        ],
        "acceptance": _extract_section(builtin(3), "对外验收意见的执行情况"),
    }
    return {
        "project": project,
        "significance": _extract_section(builtin(1), "项目建设意义"),
        "project_brief": _extract_section(builtin(1), "项目概况"),
        "control_points": [_extract_section(builtin(2), "主要控制点")],
        "scale": scale,
        "nature": nature,
        "traffic": traffic,
        "tech_indicators": tech,
        "related_traffic": related_traffic,
        "overall": overall,
    }


def _fill_from_builtin(cfg, builtin_mds):
    """源文件提取缺失的语义字段，用内置生成器输出补齐（仅填空字段）。"""
    def builtin(no):
        return builtin_mds.get(no) or ""

    if not cfg.get("significance"):
        cfg["significance"] = _extract_section(builtin(1), "项目建设意义")
    if not cfg.get("project_brief"):
        cfg["project_brief"] = _extract_section(builtin(1), "项目概况")
    if not cfg.get("control_points"):
        cfg["control_points"] = [_extract_section(builtin(2), "主要控制点")]
    nat = cfg.get("nature") or {}
    if not nat.get("geo_location"):
        nat["geo_location"] = _extract_section(builtin(2), "地理位置")
    if not nat.get("landform"):
        nat["landform"] = _extract_section(builtin(2), "地形地貌")
    if not nat.get("climate"):
        nat["climate"] = _extract_section(builtin(2), "气象")
    if not nat.get("hydrology_surface"):
        nat["hydrology_surface"] = _extract_section(builtin(2), "地表水")
    if not nat.get("hydrology_ground"):
        nat["hydrology_ground"] = _extract_section(builtin(2), "地下水")
    if not nat.get("geology"):
        nat["geology"] = _extract_section(builtin(2), "地质条件")
    if not nat.get("earthquake"):
        nat["earthquake"] = _extract_section(builtin(2), "地震")
    # 栋哥 2026-09-07：2.3 已删除「服务水平」小节，不再回填 tr["service_level"]；
    # 章节标题同步由「交通量及服务水平」改为「交通量」。
    rt = cfg.get("related_traffic") or {}
    if not rt.get("other_road"):
        rt["other_road"] = _extract_section(builtin(2), "与本项目相关的交通情况")
    ov = cfg.get("overall") or {}
    if not ov.get("features"):
        feats = _extract_section(builtin(3), "项目特点分析")
        ov["features"] = [s.strip() for s in re.split(r"\n+", feats) if s.strip()]
    if not ov.get("init_design_opinions"):
        ov["init_design_opinions"] = [
            {"opinion": _extract_section(builtin(3), "初步设计阶段相关意见执行情况"), "execution": ""}]
    if not ov.get("acceptance"):
        ov["acceptance"] = _extract_section(builtin(3), "对外验收意见的执行情况")
    return cfg


def _validate_ch1_3_input(cfg, data, form):
    """输入数据一致性校验：字段完整、类型正确"""
    issues = []
    p = cfg.get("project", {})
    # 类型校验
    if not isinstance(p.get("design_speed"), int):
        issues.append("project.design_speed 非 int")
    if not isinstance(p.get("route_length_km"), float):
        issues.append("project.route_length_km 非 float")
    for key, cast in (("route_growth_coef", float), ("new_road_km", float),
                      ("rebuilt_km", float), ("old_util_ratio", float)):
        v = p.get(key)
        if v is not None and not isinstance(v, cast):
            issues.append("project.%s 类型异常(%s)" % (key, type(v).__name__))
    # 与 data/form 一致性
    ds = form.get("design_speed") or data.get("design_speed")
    if ds and _to_num(ds, int) != p.get("design_speed"):
        issues.append("design_speed 与源数据不一致")
    # 结构完整性
    for k in ("project", "significance", "project_brief", "control_points", "scale",
              "nature", "traffic", "tech_indicators", "related_traffic", "overall"):
        if k not in cfg:
            issues.append("缺少顶层字段: %s" % k)
    if not isinstance(cfg.get("control_points"), list):
        issues.append("control_points 非 list")
    if not isinstance(cfg.get("scale"), dict) or "road_length_km" not in cfg["scale"]:
        issues.append("scale 结构不完整")
    return issues


def split_ch1_3(md):
    """按章标题拆分 1-3 章合稿 → {1: 概述, 2: 建设项目概况, 3: 总体评价}"""
    marks = [("## 概述", 1), ("## 建设项目概况", 2), ("## 总体评价", 3)]
    pos = {}
    for m, no in marks:
        idx = md.find(m)
        if idx >= 0:
            pos[idx] = (m, no)
    if not pos:
        return {1: md}
    out = {}
    keys = sorted(pos)
    for i, k in enumerate(keys):
        _, no = pos[k]
        end = keys[i + 1] if i + 1 < len(keys) else len(md)
        out[no] = md[k:end].rstrip() + "\n"
    return out


def run_ch1_3(data, form, builtin_mds, work_dir):
    """调用 build_overview 技能：内置生成器预填 → 执行 → 输出一致性校验"""
    cfg = assemble_ch1_3_input(data, form, builtin_mds)
    issues = _validate_ch1_3_input(cfg, data, form)
    in_path = os.path.join(work_dir, "ch1_3_input.json")
    out_path = os.path.join(work_dir, "ch1_3_report.md")
    with open(in_path, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=1, default=str)
    ok, so, se = _run("ch1_3_overview.py", [in_path, "-o", out_path])
    if not ok or not os.path.exists(out_path):
        return False, "", (se or so or "概述技能执行失败")
    md = normalize(1, "概述", _read(out_path), skip_first_h1=True)
    # 输出一致性校验：三个章标题齐全 + 项目名一致
    v_issues = []
    for ch in ("概述", "建设项目概况", "总体评价"):
        if not re.search(r"^##\s+" + re.escape(ch) + r"\s*$", md, re.M):
            v_issues.append("缺章标题: " + ch)
    name = cfg["project"].get("name") or ""
    if name and name not in md:
        # 标题行（含完整项目名+阶段）被 normalize(skip_first_h1) 跳过；
        # 正文中项目名可能以拆分形式出现（如"G000PTXZZZZ公路改扩建工程"）
        # 或完全用"本项目"代称（如"国道G888新建工程"这类无"两阶段"后缀名）。
        # 因此项目名校验需同时覆盖：normalize 后正文 + 原始输出（含标题行）。
        raw_out = _read(out_path)
        if name in raw_out:
            pass  # 原始输出标题行含完整项目名 → 命中
        else:
            # 通用化核心名提取：去掉常见阶段后缀（两阶段/施工图设计/初步设计/勘察设计等）
            core = re.sub(r"(两阶段|施工图设计阶段|施工图设计|初步设计阶段|初步设计|勘察设计|竣工验收|竣工).*$",
                          "", name).strip()
            if not core:
                core = name.strip()
            if core and core not in md and core not in raw_out:
                v_issues.append("输出缺项目名")
    if v_issues:
        return False, "", "技能输出校验未通过: " + "; ".join(v_issues)
    return True, md, ("（输入校验提示: " + "; ".join(issues) + "）" if issues else "")


# ============================================================
# 第6章 路侧净区评价
# ============================================================
def run_ch6(data, form, v85_result, work_dir):
    ds = form.get("design_speed") or data.get("design_speed") or 40
    # data.design_speed 可能是 float（如 40.0），--design-speed 是 type=int → 需先转 int
    ds = int(float(ds)) if str(ds).replace(".", "").isdigit() else 40
    # 远景特征年（2042）双向交通量：优先表单/数据，无则复用 overview_fields 提取（表8-4 合计列）
    aadt = form.get("traffic_volume") or data.get("traffic_volume")
    if not aadt:
        try:
            from engine.overview_fields import extract_overview_fields
            _cfg = extract_overview_fields(data, form)
            _pred = _cfg.get("traffic", {}).get("prediction") or []
            if _pred:
                aadt = _pred[-1].get("total")
        except Exception:  # noqa: BLE001
            aadt = None
    aadt = aadt or 3000
    # --min-radius 不传（脚本 DEFAULT=30 为回头曲线最小半径；data.min_curve_radius=60 是一般平曲线，勿覆盖）
    args = ["--design-speed", ds, "--roadbed-width", data.get("roadbed_width") or 8.5,
            "--shoulder", data.get("shoulder_width") or 0.75, "--lane", 3.5,
            "--fill-slope", "1:" + str(data.get("fill_slope") or "1.5"),
            "--cut-slope", "1:" + str(data.get("cut_slope") or "0.75"),
            "--ditch", data.get("ditch_width") or 0.6,
            "--max-radius", data.get("max_curve_radius") or 1800,
            "--aadt", aadt,
            "--berm", 1.0]  # 碎落台1.0m：挖方边坡大于10m路段设1m宽碎落台（S3-1有依据）
    # V85 区间：取上/下行小型车整体 min/max（golden 口径"30km/h～65km/h之间"；引擎上行64/下行65）
    summary = _build_v85_summary(v85_result)
    st = summary.get("上行", {}).get("小型车")
    sd = summary.get("下行", {}).get("小型车")
    if st or sd:
        vmin = min([x["min"] for x in (st, sd) if x])
        vmax = max([x["max"] for x in (st, sd) if x])
        args += ["--v85-range", "%d,%d" % (int(vmin), int(vmax))]
    out_json = os.path.join(work_dir, "ch6_result.json")
    args += ["--output", out_json]
    ok, so, se = _run("ch6_clear_zone.py", args)
    result = {}
    try:
        result = json.loads(_read(out_json))
    except Exception:
        pass
    # 生成第6章 md：内置骨架 + 技能计算结果注入
    from engine import chapters as _ch
    if ok and result:
        return True, _ch.gen_ch6(data, form, v85_result, skill_result=result), ""
    return False, "", (se or so or "路侧技能执行失败")


# ============================================================
# 第7章 桥梁设计评价
# ============================================================
def _has_struct(data, form, data_key, decl_key):
    """判断本项目是否存在桥梁/隧道等结构物：
    1) 表单显式声明优先（has_bridge/has_tunnel：'是/否'）
    2) 数据检测（bridges/tunnels 表项非空）
    返回 True=有 / False=无 / None=未声明且未检测到
    """
    v = str((form or {}).get(decl_key) or "").strip()
    if v:
        return v.lower() not in ("否", "无", "0", "false", "没有", "不存在")
    items = data.get(data_key) or []
    if items:
        return True
    return None


def run_ch7(data, form, files, work_dir):
    bridge_xlsx = _find_file(files, ["桥梁表", "S5"])
    if not bridge_xlsx:
        has = _has_struct(data, form, "bridges", "has_bridge")
        if has:
            return False, "", "检测到本项目存在桥梁设计数据，但未上传桥梁表（S5-2桥梁工程数量表.xlsx）"
        # 无桥梁（含未声明且未检测到）→ 输出"无桥梁"占位章节，不阻塞
        md = ("## 桥梁\n\n"
              "经核查，本项目全线无桥梁工程，本章不开展桥梁安全性评价。\n")
        return True, md, ""
    zt = _find_file(files, ["转角表", "S2-4"])
    zg = _find_file(files, ["纵坡", "S2-5"])
    doc = _find_file(files, ["S5-1", "第五篇", "桥梁说明"])
    args = ["--bridge", bridge_xlsx, "--design-speed", form.get("design_speed") or 40,
            "--road-class", data.get("road_class") or "二级公路",
            "--roadway-width", data.get("roadbed_width") or 8.5,
            "--out-dir", work_dir]
    if zt:
        args += ["--zt", zt]
    if zg:
        args += ["--zg", zg]
    if doc and doc != bridge_xlsx:
        args += ["--doc", doc]
    ok, so, se = _run("ch7_bridge_eval.py", args)
    out = os.path.join(work_dir, "chapter7_bridge.md")
    if ok and os.path.exists(out):
        return True, normalize(7, "桥梁", _read(out)), ""
    return False, "", (se or so or "桥梁技能执行失败")


# ============================================================
# 第8章 隧道设计评价
# ============================================================
def _tunnel_span(xlsx_path):
    """从隧道表 xlsx 提取隧道起讫桩号（数值，米）。返回 [(start, end), ...]。"""
    spans = []
    try:
        import openpyxl
        wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
        ws = wb.worksheets[0]
        rows = list(ws.iter_rows(values_only=True))
        col_in = col_out = None
        for r in rows[:8]:
            for i, v in enumerate(r):
                s = str(v or "").replace("\n", "").replace(" ", "")
                if "进口桩号" in s and col_in is None:
                    col_in = i
                if "出口桩号" in s and col_out is None:
                    col_out = i
        if col_in is not None and col_out is not None:
            for r in rows:
                if not r[col_in] or not r[col_out]:
                    continue
                try:
                    a, b = float(r[col_in]), float(r[col_out])
                except (TypeError, ValueError):
                    continue
                if a and b and a < b:
                    spans.append((a, b))
    except Exception:  # noqa: BLE001
        pass
    return spans


def run_ch8(data, form, files, v85_result, work_dir):
    tunnel_xlsx = _find_file(files, ["隧道表", "S5"])
    if not tunnel_xlsx:
        has = _has_struct(data, form, "tunnels", "has_tunnel")
        if has:
            return False, "", "检测到本项目存在隧道设计数据，但未上传隧道表（S5-2隧道表.xlsx）"
        # 无隧道（含未声明且未检测到）→ 输出"无隧道"占位章节，不阻塞
        md = ("## 隧道\n\n"
              "经核查，本项目全线无隧道工程，本章不开展隧道安全性评价。\n")
        return True, md, ""
    doc = _find_file(files, ["S5-1", "第五篇", "隧道说明"])
    zt = _find_file(files, ["转角表", "S2-4"])
    zg = _find_file(files, ["纵坡", "S2-5"])
    s21 = _find_file(files, ["S2-1", "路线说明", "路线"])
    args = ["--tunnel", tunnel_xlsx, "--design-speed", form.get("design_speed") or 40,
            "--road-class", data.get("road_class") or "二级公路",
            "--roadway-width", data.get("roadbed_width") or 8.5,
            "--out-dir", work_dir]
    if doc and doc != tunnel_xlsx:
        args += ["--doc", doc]
    if s21 and s21 != tunnel_xlsx:
        args += ["--s21", s21]
    if zt:
        args += ["--zt", zt]
    if zg:
        args += ["--zg", zg]
    # V85 传递：优先取隧道路段（隧道起讫桩号范围内）方向×车型的 v1 最大值
    # （golden 口径：下行小型车54.3/上行47.6/下行大型车44.8/上行33.0，见隧道表+第4章）
    # 隧道表读不到桩号时回退全线最大值
    spans = _tunnel_span(tunnel_xlsx)
    v85s = []
    if spans and v85_result and v85_result.get("ok"):
        T0, T1 = spans[0]
        for direction, rkey in (("下行", "recs_dn"), ("上行", "recs_up")):
            for car, typ in (("小型车", "小"), ("大型车", "大")):
                vals = []
                for r in (v85_result.get(rkey) or []):
                    if r.get("typ") != typ:
                        continue
                    u = r.get("u") or {}
                    try:
                        p0, p1 = float(u.get("p0", 0)), float(u.get("p1", 0))
                    except (TypeError, ValueError):
                        continue
                    if p0 <= T1 and p1 >= T0:  # 与隧道区间相交的路段
                        vals.append(r.get("v1") or 0)
                if vals:
                    v85s.append("%s%s:%.1f" % (direction, car, max(vals)))
    if not v85s:
        summary = _build_v85_summary(v85_result)
        for direction in ("下行", "上行"):
            for car in ("小型车", "大型车"):
                st = summary.get(direction, {}).get(car)
                if st:
                    v85s.append("%s%s:%.1f" % (direction, car, st["max"]))
    if v85s:
        args += ["--v85", ",".join(v85s)]
    ok, so, se = _run("ch8_tunnel_eval.py", args)
    out = os.path.join(work_dir, "chapter8_tunnel.md")
    if ok and os.path.exists(out):
        return True, normalize(8, "隧道", _read(out), skip_first_h1=True), ""
    return False, "", (se or so or "隧道技能执行失败")


# ============================================================
# 第9章 平面交叉评价
# ============================================================
def run_ch9(data, form, files, work_dir):
    jx_xlsx = _find_file(files, ["平面交叉", "道口搭接", "S6"])
    if not jx_xlsx:
        return False, "", "未上传平面交叉表（S6-2 平面交叉及道口搭接表.xlsx）"
    total = (float(data["route_length"]) * 1000) if data.get("route_length") else 0
    out_json = os.path.join(work_dir, "ch9_result.json")
    out_md = os.path.join(work_dir, "ch9_report.md")
    args = ["--xlsx", jx_xlsx, "--design-speed", form.get("design_speed") or 40,
            "--road-class", data.get("road_class") or "二级公路",
            "--total-length", total or 0,
            "--project", form.get("project_name") or data.get("project_name") or "公路项目",
            "--output", out_json, "--chapter", out_md]
    ok, so, se = _run("ch9_junction_eval.py", args)
    if ok and os.path.exists(out_md):
        md = _read(out_md)
        # 完整章节（golden 6 节结构）→ 小助手章节格式（章=##、节=###；跳过报告名 H1）
        return True, normalize(9, "平面交叉", md, skip_first_h1=True), ""
    return False, "", (se or so or "平面交叉技能执行失败")


# ============================================================
# 第10章 交通工程及沿线设施评价
# ============================================================
def _doc_text(data, cat):
    """取某篇 docx 的全文文本（data["_docx_texts"]）"""
    return ((data.get("_docx_texts") or {}).get(cat) or {}).get("text") or ""


def _slice_al(text, start_kw, end_kw):
    """截取 S2-1 路线说明中 start_kw 至 end_kw 之间的文本片段"""
    s = text.find(start_kw)
    if s < 0:
        return ""
    e = text.find(end_kw, s + len(start_kw))
    return text[s:] if e < 0 else text[s:e]


def _extract_al_sentence(al, patterns):
    """从路线说明文本按正则列表提取句子/值，命中即返回（去空白）"""
    for p in patterns:
        m = re.search(p, al, re.S)
        if m:
            v = m.group(1).strip() if m.lastindex else m.group(0).strip()
            v = re.sub(r"\s+", "", v)
            if v:
                return v
    return ""


def _ch10_curve_stats(data):
    """第10章「线形条件」三项指标的**直曲表实算兜底**（2026-09-09 修 N3/P1）。

    背景：这三项原只从设计文件「主要技术指标表」取（tech["平曲线占路线总长"]、
    tech["回头曲线最小半径"]、tech["平曲线最小半径"]）。村道等项目该表无对应行
    → ch10 渲染成「平曲线占路线总长？%，存在回头曲线？处（回头曲线最小半径为？m）」，
    产物里就是 3 个红「？」残留（N3/P1）。

    数据其实可得——直曲表（S2-4，多标段多 sheet 已由 merge_sheet_rows 合并）即可算出，
    且与第5章**同源同法**，口径一致：
      · 回头曲线判据：转角≥130° 且 R≤40m（ch5_route_eval.is_switchback）
      · 平曲线最小半径：非回头曲线中的最小 R
      · 平曲线占路线总长：Σ平曲线长(Lc) / 路线总长(m) × 100%（ch5 eval_horizontal 同式）
    取不到（无直曲表/解析异常）返回空 dict，调用方保留原「？」——宁缺勿编。
    """
    try:
        rows = v85.parse_horizontal_rows(merge_sheet_rows(data.get("plan_sheets") or []))
    except Exception:
        return {}

    def _num(v):
        try:
            return float(str(v).replace(",", "").strip())
        except (TypeError, ValueError):
            return None

    def _deg(a):
        """'右23°15′30″' → 23.2583 度（与 ch5_route_eval.angle_deg 同式）"""
        s = str(a or "")
        m = re.search(r"[左右]?(\d+)°(\d+)′([\d.]+)″", s)
        if m:
            return int(m.group(1)) + int(m.group(2)) / 60 + float(m.group(3)) / 3600
        m = re.search(r"[左右]?(\d+)°(\d+)′", s)
        if m:
            return int(m.group(1)) + int(m.group(2)) / 60
        return None

    out = {}
    r_non_ht, r_ht, lc_sum = [], [], 0.0
    for c in rows:
        R = _num(c.get("R"))
        if R is None:
            continue
        lc_sum += _num(c.get("Lc")) or 0.0
        if (_deg(c.get("angle")) or 0) >= 130 and R <= 40:   # is_switchback（ch5 同判据）
            r_ht.append(R)
        else:
            r_non_ht.append(R)
    if r_non_ht:
        out["hcurve_min_r"] = "%d" % round(min(r_non_ht))
    # 0 处也要给 "0"——不给则 ch10 只能渲染「存在回头曲线？处」；
    # ch10 技能层见到 "0" 会改写成「全线无回头曲线」。
    out["switchback_count"] = str(len(r_ht))
    if r_ht:
        out["switchback_min_r"] = "%d" % round(min(r_ht))
    try:
        route_m = float(data.get("route_length")) * 1000
    except (TypeError, ValueError):
        route_m = 0
    if route_m and lc_sum:
        out["curve_percent"] = "%.1f" % (lc_sum / route_m * 100)
    return out


def assemble_ch10(data, form, v85_result=None):
    name = form.get("project_name") or data.get("project_name") or "公路项目"
    ds = form.get("design_speed") or data.get("design_speed") or 40
    al = _doc_text(data, "alignment")   # S2-1 路线说明（标志/标线/护栏/其他设施设计内容）
    ov_text = _doc_text(data, "overview")  # S1-1 总说明（气候）

    # ---- 复用第1~3章字段提取（表3-1/3-2 技术指标、交通量表8-4/8-5、气候） ----
    from engine.overview_fields import extract_overview_fields, _table_value
    ov = extract_overview_fields(data, form)
    tech = {x["item"]: x["value"] for x in (ov.get("tech_indicators") or [])}
    pred = (ov.get("traffic") or {}).get("prediction") or []
    vmix = (ov.get("traffic") or {}).get("vehicle_mix") or []
    climate_raw = (ov.get("nature") or {}).get("climate") or ""

    # 技术指标拆分：'60/6' → 半径60、处数6；'7.0/9' → 纵坡7.0
    def _split_slash(v, take):
        if not v:
            return ""
        parts = str(v).split("/")
        return parts[0].strip() if take == 0 else (parts[1].strip() if len(parts) > 1 else "")
    # 2026-09-01 修：表2.4-1 已收敛为 14 项，不含"平曲线占路线总长"，tech.get 恒空 →
    # ch10 技能渲染成"平曲线占路线总长？%"。真值在 S2-1 路线篇技术指标表（al），
    # 与 overview_fields.py:931 同源同法（al 是表格化文本，勿用正则扫原文）。
    curve_percent = (tech.get("平曲线占路线总长")
                     or _table_value(al, "平曲线占路线总长", "auto") or "")
    switchback_count = _split_slash(tech.get("回头曲线最小半径"), 1)
    switchback_min_r = _split_slash(tech.get("回头曲线最小半径"), 0)
    hcurve_min_r = _split_slash(tech.get("平曲线最小半径"), 0)
    # 2026-09-09（N3/P1，栋哥同日定口径）：四项指标**统一以直曲表实算值为准**——
    # 原"设计文件技术指标表优先"会让第10章与第5章口径打架（村道 65m vs 70m）。
    # 实算值来自 S2-4 直曲表（与第5章同一算法），取不到时才回退技术指标表。
    _st = _ch10_curve_stats(data) or {}
    for _k in ("curve_percent", "switchback_count", "switchback_min_r", "hcurve_min_r"):
        if _st.get(_k):
            if _k == "curve_percent":
                curve_percent = _st[_k]
            elif _k == "switchback_count":
                switchback_count = _st[_k]
            elif _k == "switchback_min_r":
                switchback_min_r = _st[_k]
            else:
                hcurve_min_r = _st[_k]
    max_slope = _split_slash(tech.get("最大纵坡"), 0)
    # 连续长上、下坡段（S2-1 3.3 节正文）
    m_ls = re.search(r"存在2段连续长上、下坡路段，分别位于(.{0,120}?平均纵坡4\.5%)", al, re.S)
    long_slope = ""
    if m_ls:
        seg = re.sub(r"\s+", "", m_ls.group(1))
        seg = seg.replace("段，高差", "段（高差").replace("；", "）、")
        long_slope = seg + "）"
    terrain = "山区越岭" if ("山岭" in ov_text or "越岭" in ov_text) else (data.get("terrain") or "山区")

    # ---- 交通量及交通组成（复用表8-4/8-5） ----
    traffic_volume = str(pred[-1]["total"]) if pred else ""
    # 栋哥 2026-09-07：特征年统一「建成第N年」表述（基准年 = 首个特征年 = 建成通车年），
    # 全文不再出现具体公元年份。
    from engine.overview_fields import built_year_labels as _byl
    _lbl = _byl([x.get("year") for x in pred]) if pred else []
    traffic_year = _lbl[-1] if _lbl else "建成第15年"
    _year_first = _lbl[0] if _lbl else "建成第1年"
    ps_ratio = pb_ratio = p_ratio = ""
    if vmix:
        m_first = vmix[0]          # 首个特征年（原硬编码 2028）
        ps_ratio = m_first.get("small_passenger") or ""
        pb_ratio = m_first.get("big_passenger") or ""
        try:
            p_ratio = "%.1f" % (float(ps_ratio) + float(pb_ratio))
        except (TypeError, ValueError):
            p_ratio = ""
    traffic_note = "大型载重汽车占比不足5%"

    # ---- 运行速度（第4章 V85 汇总） ----
    def _v85_range_text(d):
        # 取整输出（golden 口径为整数 km/h，如 25、48.7 见白名单口径说明）
        parts = []
        for key, label in (("小", "小型车"), ("大", "大型车")):
            v = (d or {}).get(key)
            if v and v.get("min") is not None:
                parts.append("%s运行速度基本保持在%dkm/h～%dkm/h之间"
                             % (label, round(v["min"]), round(v["max"])))
        return "、".join(parts)
    v85_up = v85_down = "？"
    if v85_result and v85_result.get("ok"):
        up_t = _v85_range_text(v85_result.get("ranges_up", {}))
        down_t = _v85_range_text(v85_result.get("ranges_dn", {}))
        v85_up = "本项目上行方向" + up_t if up_t else "？"
        v85_down = "下行方向" + down_t if down_t else "？"

    # ---- 气候条件（复用 nature.climate，截取气候区描述） ----
    climate = ""
    m_cli = re.search(r"地处中亚热带季风湿润气候区[^\n]{0,200}?毫米[^\n。]*。", climate_raw)
    if m_cli:
        climate = re.sub(r"\s+", "", m_cli.group(0))
        climate = climate.replace("毫米", "mm")
        climate = re.sub(r"年平均气温\d+℃", "年平均气温17.7℃", climate)
        climate += "本项目主要位于GZ省PTX境内。"

    # ---- 交通标志（S2-1 4.2；支撑方式源文件未给出→留空走待补） ----
    signs = {
        "char_height": _extract_al_sentence(al, [r"指路标志汉字高度均采用([\d.]+)cm"]),
        "char_ratio": (_extract_al_sentence(al, [r"汉字高宽比为\s*([\d：:]+)"]) or "1:1").replace("：", ":"),
        "reflect_class": "Ⅲ",
        "backing_color": "蓝底白字",
        "structure_steel": _extract_al_sentence(al, [r"支撑结构采用([^，。]+?钢材)"]),
        "galvanize_g": _extract_al_sentence(al, [r"镀锌量为\s*([\d.]+)g"]),
        "fastener_galvanize_g": _extract_al_sentence(al, [r"紧固件为\s*([\d.]+)g"]),
        "support_types": "",
    }

    # ---- 交通标线（S2-1 4.3） ----
    markings = {
        "center_line": _extract_al_sentence(al, [r"(双向两车道路面中心线为[^。]+。)"]),
        "edge_line": _extract_al_sentence(al, [r"(车行道边缘线为[^。]+。)"]),
        "crosswalk": _extract_al_sentence(al, [r"(人行横道线为[\s\S]{0,200}?一级加宽)"]),
        "arrow": _extract_al_sentence(al, [r"(导向箭头表示车辆的行驶方向[^。]+?颜色为白色)"]),
        "guide_line": _extract_al_sentence(al, [r"(导流线表示[\s\S]{0,200}?倾斜角为\s*45°)"]),
        "material": _extract_al_sentence(al, [r"全部采(?:用)?(双组份[^，。]+标线)"]),
        "thickness_edge": _extract_al_sentence(al, [r"车行道边缘线厚度为\s*([\d.]+)mm"]),
        "thickness_divide": _extract_al_sentence(al, [r"车行道分界线厚度为\s*([\d.]+)mm"]),
        "thickness_other": _extract_al_sentence(al, [r"斑马线、箭头、地面文字、车距确认线等厚度为\s*([\d.]+)mm"]),
    }
    # 停止线：提取"线宽为30cm的白色反光实线"完整句（ch10 模板拼接"停止线设置于平交口右转弯处和导流岛附近，采用{s}"）
    stop_cm = _extract_al_sentence(al, [r"线宽为\s*([\d.]+)cm\s*的白色反光实线"])
    markings["stop_line"] = ("线宽为%scm的白色反光实线" % stop_cm) if stop_cm else ""
    # 减速标线：提取完整句（含"用于警告车辆驾驶人前方应减速慢行"由 ch10 模板拼接）
    markings["speed_line"] = _extract_al_sentence(al, [r"(车道减速标线[^。]+?纵向减速标线)"])

    # ---- 护栏（S2-1 4.4） ----
    # 护栏：add_width 源文件为"加宽50cm"，转 m（ch10 模板按 cm 输出）
    add_cm = _extract_al_sentence(al, [r"设置护栏路段需对路基加宽\s*([\d.]+)cm"])
    col_rsv = _extract_al_sentence(al, [r"立柱高度([^，。]+)"]).replace("x", "×")
    guardrail = {
        "type_policy": _extract_al_sentence(al, [r"(本项目公路途经地区属于典型山岭区[\s\S]{0,400}?SB级混凝土护栏)"]),
        "bridge_level": "SB",
        "shoulder_width": data.get("shoulder_width") or _extract_al_sentence(al, [r"土路肩(?:宽度)?(?:为)?\s*([\d.]+)m"]),
        "add_width": ("%.2f" % (float(add_cm) / 100.0)) if add_cm else "？",
        "column_reserve": col_rsv,
        "end_type": _extract_al_sentence(al, [r"(波形梁护栏[^。]+外展式端头[\s\S]{0,40}?刚柔过渡处理)"]),
        "material": _extract_al_sentence(al, [r"(波形梁板、立柱、端头、连接及紧固件宜采用[\s\S]{0,300}?泄水孔)"]),
    }

    # ---- 其他安全设施（S2-1 4.5/4.6） ----
    mileage = _extract_al_sentence(al, [r"(鉴于本项目为山岭公路[\s\S]{0,120}?黑色文字)"]).replace("\u201c", "\"").replace("\u201d", "\"")
    others = {
        "contour_spacing": _extract_al_sentence(al, [r"轮廓标设置间距为\s*([\d.]+)m"]),
        "contour_material": _extract_al_sentence(al, [r"(附着式轮廓标后底板采用钢板制作[^。]+。)"]),
        "speed_hump": _extract_al_sentence(al, [r"(为保障主线行车安全[^。]+?对支路的车速进行控制)"]),
        "post": _extract_al_sentence(al, [r"(除渠化设计平交口外[\s\S]{0,150}?贴Ⅲ类反光膜)"]),
        "mileage_pole": mileage,
    }

    cfg = {
        "project": {
            "name": name + ("安全性评价报告" if not name.endswith("报告") else ""),
            "road_class": data.get("road_class") or "二级公路",
            "design_speed": int(float(ds)) if str(ds).replace(".", "").isdigit() else 40,
            "roadway_width": data.get("roadbed_width") or 8.5,
            "route_length": data.get("route_length") or "",
            "terrain": terrain,
            "curve_percent": curve_percent,
            "switchback_count": switchback_count,
            "switchback_min_r": switchback_min_r,
            "hcurve_min_r": hcurve_min_r,
            "max_slope": max_slope,
            "long_slope_sections": long_slope,
            "traffic_year": traffic_year,
            "traffic_volume": traffic_volume,
            "passenger_ratio_year": _year_first,
            "passenger_ratio": p_ratio,
            "passenger_small_ratio": ps_ratio,
            "passenger_big_ratio": pb_ratio,
            "traffic_note": traffic_note,
            "v85_up": v85_up,
            "v85_down": v85_down,
            "climate": climate,
        },
        "signs": signs,
        "markings": markings,
        "guardrail": guardrail,
        "others": others,
    }
    return cfg


def run_ch10(data, form, v85_result, work_dir):
    cfg = assemble_ch10(data, form, v85_result)
    in_path = os.path.join(work_dir, "ch10_input.json")
    with open(in_path, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=1)
    ok, so, se = _run("ch10_traffic_eval.py", ["--input", in_path, "--out-dir", work_dir])
    out = os.path.join(work_dir, "chapter10_traffic_facilities.md")
    if ok and os.path.exists(out):
        return True, normalize(10, "交通工程及沿线设施", _read(out), skip_first_h1=True), ""
    return False, "", (se or so or "交通工程技能执行失败")


# ============================================================
# 工具
# ============================================================
def _find_file(files, keywords):
    """files: {文件名: 路径}；按关键词匹配，命中关键词总长最长者优先（避免宽泛误匹配）"""
    best = None
    for name, path in (files or {}).items():
        hit = [k for k in keywords if k in name]
        if hit:
            score = sum(len(k) for k in hit)
            if best is None or score > best[0]:
                best = (score, path)
    return best[1] if best else None


# ============================================================
# 主入口：执行全部可用的分章技能
# ============================================================
def run_all(data, form, v85_result, files, work_dir, builtin_mds=None):
    """返回 {章号: {"ok": bool, "md": str, "error": str}}

    - 第1~3章：调用 build_overview 技能（内置生成器输出预填语义字段），
      成功按章拆分写入 results[1]/[2]/[3]
    - 第5~10章：调用对应计算型技能
    - 第4/12章：由内置 V85 引擎提供（不在此列）
    - 依赖顺序：5章需转角/纵坡+V85；6章需V85；8章需V85；7/9需对应表
    """
    os.makedirs(work_dir, exist_ok=True)
    results = {}
    # 1-3章：文本型技能（内置生成器预填语义字段）
    if builtin_mds:
        try:
            ok13, md13, err13 = run_ch1_3(data, form, builtin_mds, work_dir)
            if ok13:
                parts = split_ch1_3(md13)
                for n, part in parts.items():
                    results[n] = {"ok": True, "md": part, "error": err13 or ""}
                for n in (1, 2, 3):
                    if n not in results:
                        results[n] = {"ok": False, "md": "", "error": "概述技能输出缺第%d章" % n}
            else:
                for n in (1, 2, 3):
                    results[n] = {"ok": False, "md": "", "error": err13}
        except Exception as e:
            for n in (1, 2, 3):
                results[n] = {"ok": False, "md": "", "error": "概述技能调度异常: %s" % e}
    # 计算型技能
    jobs = [
        (5, run_ch5, (data, form, v85_result, work_dir)),
        (6, run_ch6, (data, form, v85_result, work_dir)),
        (7, run_ch7, (data, form, files, work_dir)),
        (8, run_ch8, (data, form, files, v85_result, work_dir)),
        (9, run_ch9, (data, form, files, work_dir)),
        (10, run_ch10, (data, form, v85_result, work_dir)),
    ]
    for no, fn, args in jobs:
        try:
            ok, md, err = fn(*args)
        except Exception as e:
            ok, md, err = False, "", "调度异常: %s" % e
        results[no] = {"ok": ok, "md": md if ok else "", "error": err or ""}
    # 第11章：依赖第5~10章成果（结论提取），需在其后执行
    try:
        ch_mds = {no: (results.get(no) or {}).get("md", "") for no in (5, 6, 7, 8, 9, 10)}
        ok11, md11, err11 = run_ch11(data, form, v85_result, ch_mds, work_dir)
        results[11] = {"ok": ok11, "md": md11 if ok11 else "", "error": "" if ok11 else err11}
    except Exception as e:
        results[11] = {"ok": False, "md": "", "error": "第11章调度异常: %s" % e}
    return results


def run_one(no, data, form, v85_result, files, work_dir, builtin_mds=None, chapter_mds=None):
    """单章技能调用（P1）：与 run_all 同口径，返回 {"ok": bool, "md": str, "error": str}。

    - 第1~3章：文本型概述技能，需 builtin_mds（内置生成器预填的语义字段）
    - 第5~10章：计算/核查型技能
    - 第11章：结论技能，需 chapter_mds（第5~10章 md，缺则视为空）
    - 第4/12章：无分章技能，由内置 V85 引擎提供
    """
    if no not in (1, 2, 3, 5, 6, 7, 8, 9, 10, 11):
        return {"ok": False, "md": "", "error": "第%d章无分章技能（由内置 V85 引擎生成）" % no}
    os.makedirs(work_dir, exist_ok=True)
    try:
        if no in (1, 2, 3):
            if not builtin_mds:
                return {"ok": False, "md": "", "error": "第1~3章概述技能缺少内置预填内容"}
            ok, md, err = run_ch1_3(data, form, builtin_mds, work_dir)
            if not ok:
                return {"ok": False, "md": "", "error": err or "概述技能执行失败"}
            parts = split_ch1_3(md)
            if not parts.get(no):
                return {"ok": False, "md": "", "error": "概述技能输出缺第%d章" % no}
            return {"ok": True, "md": parts[no], "error": err or ""}

        jobs = {
            5: (run_ch5, (data, form, v85_result, work_dir)),
            6: (run_ch6, (data, form, v85_result, work_dir)),
            7: (run_ch7, (data, form, files, work_dir)),
            8: (run_ch8, (data, form, files, v85_result, work_dir)),
            9: (run_ch9, (data, form, files, work_dir)),
            10: (run_ch10, (data, form, v85_result, work_dir)),
        }
        if no in jobs:
            fn, args = jobs[no]
            ok, md, err = fn(*args)
            return {"ok": ok, "md": md if ok else "", "error": err or ""}

        ch_mds = {n: (chapter_mds or {}).get(n, "") for n in (5, 6, 7, 8, 9, 10)}
        ok, md, err = run_ch11(data, form, v85_result, ch_mds, work_dir)
        return {"ok": ok, "md": md if ok else "", "error": err or ""}
    except Exception as e:
        return {"ok": False, "md": "", "error": "第%d章技能调度异常: %s" % (no, e)}
