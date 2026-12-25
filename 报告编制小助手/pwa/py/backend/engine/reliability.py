"""章节结论的适用性与证据状态。自动生成的结论均需专业复核。"""
import math


def assess(data, form=None, v85=None):
    values = dict(data or {})
    values.update({k: v for k, v in (form or {}).items() if v is not None and str(v).strip()})
    road = str(values.get("road_class") or "")
    stage = str(values.get("eval_stage") or values.get("design_stage") or "")
    try:
        speed = float(values.get("design_speed"))
        speed_ok = math.isfinite(speed) and speed in (40, 60, 80)
    except (TypeError, ValueError, OverflowError):
        speed_ok = False
    reasons = []
    if road not in ("二级公路", "三级公路"):
        reasons.append("当前协调性分级仅覆盖二、三级公路，需核定适用规则")
    if stage not in ("初步设计阶段", "施工图设计阶段"):
        reasons.append("评价阶段缺失或需另行核定")
    if not speed_ok:
        reasons.append("设计速度缺失或不在规范初始参数的 40/60/80 档内")
    applicable = not reasons
    speed_reasons = list(reasons)
    if not (v85 or {}).get("ok"):
        speed_reasons.append("V85 计算未完成")
    else:
        stakes = (v85 or {}).get("stakes") or []
        units = (v85 or {}).get("units") or []
        grades = {}
        for stake in stakes:
            grade = stake.get("grade")
            if isinstance(grade, (int, float)) and math.isfinite(grade):
                grades[stake["p"]] = grade
        end = max((u["p1"] for u in units), default=0)
        # 同桩号可能有空白标题行，终点也无需提供下一段坡度。
        if not stakes or any(s["p"] < end and s["p"] not in grades for s in stakes):
            speed_reasons.append("纵坡数据缺失，需核对计算采用的坡度")
        if not units or not stakes or min(s["p"] for s in stakes) > min(u["p0"] for u in units) or (
                max(s["p"] for s in stakes) + 500 < max(u["p1"] for u in units)):
            speed_reasons.append("纵坡资料未覆盖全部计算范围")
    speed_ready = not speed_reasons
    rules = {
        "v85": {"reference": "JTG B05—2015 附录B.4、表4.5.1", "applicable": applicable,
                "scope": "二、三级公路，初步或施工图设计，40/60/80 km/h",
                "ready": speed_ready, "reasons": speed_reasons},
        "clear_zone": {"reference": "JTG B05—2015 附录C", "applicable": None, "ready": False,
                       "scope": "路侧净区，需核对查图条件及项目断面",
                       "reasons": ["净区查图值、交通量及现场断面需逐项人工核定"]},
        "alignment": {"reference": "JTG D20—2017", "applicable": None, "ready": False,
                      "scope": "路线设计指标，按等级、速度及具体条款核定",
                      "reasons": ["路线指标需按等级、设计速度和具体条款复核"]},
        "traffic_facilities": {"reference": "JTG D81—2017", "applicable": None, "ready": False,
                               "scope": "交通安全设施，需结合现场条件核定",
                               "reasons": ["设施设置及防护等级需结合现场条件核定"]},
    }
    chapters = {}
    for no in range(3, 13):
        why = []
        if no == 3:
            why = ["项目特点及既有意见落实情况需核对设计与批复资料"]
        elif no in (4, 12):
            why = speed_reasons
        elif no == 6:
            why = rules["clear_zone"]["reasons"]
        elif no == 11:
            why = ["各设计要素结论及建议需依据项目资料逐项复核"]
        elif no in (7, 8, 9):
            field = {7: "bridges", 8: "tunnels", 9: "junctions"}[no]
            if not values.get(field):
                why = ["未识别设施明细，需确认是否涉及及补充设计依据"]
        elif no == 5 and not (values.get("plan_sheets") and values.get("grade_sheets")):
            why = ["缺少路线平纵资料"]
        chapters[no] = {"status": "待核定" if why else "待专业复核", "reasons": why}
    return {"rules": rules, "chapters": chapters}


def apply_to_chapter(no, md, data, form, v85):
    """对生成稿施加统一限制，返回正文和是否替换了技能正文。"""
    if no not in range(3, 13):
        return md, False
    review = assess(data, form, v85)
    entry = review["chapters"][no]
    reasons = "；".join(entry["reasons"])
    titles = {3: "总体评价", 4: "运行速度协调性评价", 5: "路线", 6: "路侧", 7: "桥梁", 8: "隧道",
              9: "平面交叉", 10: "交通工程及沿线设施", 11: "评价结论与建议", 12: "附件：运行速度计算表"}
    replace = (no == 4 and not review["rules"]["v85"]["ready"]) or no in (3, 6, 11)
    replace = replace or (no in (5, 7, 8, 9) and bool(reasons))
    if replace:
        detail = reasons or "各设计要素结论及整改建议需依据本项目资料逐项复核"
        body = "## %d %s\n\n> 待核定，暂不作符合性结论。%s。\n" % (no, titles[no], detail)
        sections = {3: ("项目特点分析", "初步设计及既有评价意见落实情况"),
                    6: ("计算净区宽度", "实际净区宽度", "障碍物与防护设施核查"),
                    11: ("总体评价结论", "设计要素评价结论", "改进建议")}
        for title in sections.get(no, ()):
            body += "\n### %s\n\n【待填：请依据项目资料核定后填写】\n" % title
        if no == 11:
            body += "\n请核对第4～10章的依据、问题及处理建议后填写正式评价结论。\n"
        return body, True
    lines = md.split("\n", 1)
    notice = "> %s。自动生成内容须由专业人员核对资料、规范适用性及判定依据。" % entry["status"]
    if no == 12 and entry["reasons"]:
        notice += " 本附件仅供复核，暂不作为正式评价依据。" + "；".join(entry["reasons"]) + "。"
    return lines[0] + "\n\n" + notice + "\n" + (lines[1] if len(lines) > 1 else ""), False
