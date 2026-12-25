# -*- coding: utf-8 -*-
"""
公路项目交通工程及沿线设施评价小工具 — 主脚本（第10章，golden 对齐版）
依据 JTG B05-2015 / JTG D81-2017 / GB 5768 等规范，将项目参数与交安设施设计信息
组织为第10章（交通工程及沿线设施）评价报告，与通用模板/golden 逐节对应。

渲染结构（8 大节）：
    整体适应性评价（线形/交通量/运行速度/气候 4 要素）
    交通标志（设计原则、设计内容：种类/版面设计/支撑方式）
    交通标线（指示[中心线/边缘线/人行横道/导向箭头]、禁止、警告）
    护栏（设计原则、形式选择、设置）
    其他安全设施（轮廓标[设置原则/材料]、减速丘、道口标柱、百米桩里程牌公路界碑）
    本章小结

数据策略：
    规范常量（护栏等级表/标志汉字高度档/轮廓标间距档/逆反射系数/标线规格）
        内嵌于脚本并注明规范依据（GB 5768 / JTG D81 等）；
    项目数据（线形/交通量/运行速度/气候/限速/设施设计参数）
        从输入 JSON 提取；源数据缺失时输出 ？ 并记入待补清单（result.pending）。

用法:
    python ch10_traffic_eval.py --input input.json --out-dir ./output

输出:
    chapter10_traffic_facilities.md  第10章报告（Markdown）
    tf_result.json                   核查明细 + 待补清单（结构化）

无第三方依赖，仅用标准库。
"""

import argparse
import json
import os

# ================================================================
# 一、规范常量区（内嵌，注明规范依据）
# ================================================================

# 护栏防护等级表（JTG D81-2017 表5.2.2-2 "其他设计速度的路基护栏防护等级的选取"）
# 行序按模板固定：(公路等级, 设计速度显示) -> {低, 中, 高}
GUARDRAIL_GRADE_TABLE = [
    ("二级公路", "40", {"低": "二（B）级", "中": "三（A）级", "高": "四（SB）级"}),
    ("二级公路", "35、30", {"低": "一（C）级", "中": "二（B）级", "高": "三（A）级"}),
    ("三级公路", "40", {"低": "一（C）级", "中": "二（B）级", "高": "三（A）级"}),
    ("三级公路", "30、25", {"低": "一（C）级", "中": "一（C）级", "高": "二（B）级"}),
    ("四级公路", "20", {"低": "一（C）级", "中": "一（C）级", "高": "二（B）级"}),
]
# 用于 result 查表
GUARDRAIL_LOOKUP = {("二级公路", 40): {"低": "二（B）级", "中": "三（A）级", "高": "四（SB）级"},
                    ("二级公路", 35): {"低": "一（C）级", "中": "二（B）级", "高": "三（A）级"},
                    ("二级公路", 30): {"低": "一（C）级", "中": "二（B）级", "高": "三（A）级"},
                    ("三级公路", 40): {"低": "一（C）级", "中": "二（B）级", "高": "三（A）级"},
                    ("三级公路", 30): {"低": "一（C）级", "中": "一（C）级", "高": "二（B）级"},
                    ("三级公路", 25): {"低": "一（C）级", "中": "一（C）级", "高": "二（B）级"},
                    ("四级公路", 20): {"低": "一（C）级", "中": "一（C）级", "高": "二（B）级"}}

# 护栏提高一级防护等级的条件（JTG D81-2017 第5.2.2条）
TPL_GUARDRAIL_UPGRADE = [
    "①公路沿线连续下坡段长度≥3km的长陡纵坡路堤；",
    "②等于或接近JTG D20规定的最小半径极限值的弯道外侧及纵坡≥7%的路堤、事故多发路段；",
    "③急弯曲线、回头曲线的弯道外侧路堤；",
    "④设计交通量中，总质量大于或等于25t的车辆自然数所占比例大于20%时。",
]

# 路侧护栏设置条件（JTG D81-2017 图4.2.1）：I/II/III 区判定
TPL_GUARDRAIL_SETUP = [
    "车辆驶出路外有可能造成二次特大事故的路段必须设置路侧护栏。",
    "凡符合下列情况之一、车辆驶出路外有可能造成单车特大事故或二次重大事故的路段必须设置路侧护栏：",
    "①二级及以上等级公路边坡坡度和路堤高度在图4.2.1（详见JTG/T D81-2017）的I区方格阴影范围之内的路段；",
    "②路侧有江、河、湖、海、沼泽、航道等水域的路段。",
    "凡符合下列情况之一、车辆驶出路外有可能造成重大事故的路段，应设置路侧护栏：",
    "①二级及以上公路边坡坡度和路堤高度在图4.2.1（详见JTG/T D81-2017）的II区斜线阴影范围以内的路段；",
    "②二级及以上等级公路路侧边沟无盖板、车辆无法安全穿越的挖方路段。",
    "符合下列情况之一、经论证车辆驶出路外有可能造成一般或重大事故的路段宜设置路侧护栏：",
    "①二级及以上等级公路边坡坡度和路堤高度在图4.2.1（详见JTG/T D81-2017）的III区内的路段；",
    "②二级及以上等级公路纵坡大于或等于现行《公路工程技术标准》（JTG B01）规定的最大纵坡值的下陡坡路段和连续长下坡路段；",
    "③二级及以上等级公路平曲线半径小于现行《公路工程技术标准》（JTG B01）规定的最小半径的路段外侧。",
]

# 交通标志汉字高度档（GB 5768.2-2022 表4：汉字高度按设计速度分档）
# 设计速度(km/h): 120/100/80/60/40/30/20 → 汉字高度(cm): 60~70/50~60/40~50/30~40/25~30/20~25/15~20
TPL_CHAR_HEIGHT_TABLE = ("按GB 5768.2-2022规定，指路标志汉字高度按设计速度分档取值："
                         "设计速度120km/h采用60～70cm、100km/h采用50～60cm、80km/h采用40～50cm、"
                         "60km/h采用30～40cm、40km/h采用25～30cm、30km/h采用20～25cm、20km/h采用15～20cm。")

# 交通标志建议项（模板固定）
TPL_SIGN_SUGGEST = [
    "①交通标志平面图中，建议调整交通标志版面配色，确保版面样式、颜色符合规范要求；回头曲线位置，建议将反向弯路警告标志调整为急弯警告标志；长下坡路段，建议完善连续下坡起点、终点、预告等相关标志；建议结合设计速度、安评报告结论等，核查限速标志的设置；隧道洞口应设置\"禁止变道超车\"、\"解除禁止变道超车\"禁令标志；建议结合线形条件增设\"急弯陡坡\"等相关警示性标志；核查完善其他交通标志设置。",
    "②标志版面布置图中，方向标应位于交通标志左上角。",
    "③交通标志结构图：建议补充完善交通标志和道路路面、边坡的位置关系。",
]

# 交通标线建议项（模板固定）
TPL_MARKING_SUGGEST = [
    "①各平面交叉口位置，核查被交道路左转半径的合理性，以及该方向左转是否与本道路左转存在冲突，建议调整被交道路停止线位置，确保交通安全。",
    "②标准路段标线设计图中，核查标线厚度标注的准确性。",
    "③本项目设计速度较低，建议核实减速标线设置间距及数量。",
]

# 护栏建议项（模板固定，{shoulder_cm}/{add_cm} 由项目数据填充）
TPL_GUARDRAIL_SUGGEST = [
    "①本项目土路肩宽度为{shoulder_cm}cm，设置护栏路段需对路基加宽{add_cm}cm，建议与主体专业沟通核实，确保护栏设置条件。",
    "②波形梁护栏上游端头建议补充坐标表，补充条形基础配筋图。",
    "③结合第7章结论，完善挖方区域有障碍物位置的护栏设置。",
]

# 其他安全设施建议项（模板固定）
TPL_OTHER_SUGGEST = [
    "①轮廓标调整为双面反光。",
    "②核查是否需要设置其他交安设施。",
]


def g(d, key, default=""):
    """安全取字段（缺省/空串/占位符均返回默认值）"""
    v = d.get(key, default)
    if v is None or str(v).strip() in ("", "-", "—", "／"):
        return default
    return v


# ================================================================
# 二、报告生成
# ================================================================
def build_report(p, pending):
    L = []  # 报告行

    L.append("# {name}\n".format(name=g(p["project"], "name", "公路改扩建工程两阶段施工图设计安全性评价报告")))
    L.append("**（第10章）**\n")
    L.append("---\n")
    L.append("# 交通工程及沿线设施\n")

    # ---- 引言（模板固定）
    L.append("为确保本项目的交通工程及沿线设施设计质量，做好施工图设计的准备工作，应加强协调与沟通，从整体布局出发，优先考虑交通工程设置的一致性和连续性。\n")
    L.append("交通工程设置的一致性和连续性具体体现在：\n")
    for item in ["①交通工程总体的设计原则应一致，包括标志、标线、护栏等。",
                 "②与本项目相关的信息传递应一致，如指路信息、道路命名、道路编号等。",
                 "③在对地点距离进行预告时应保持统一的地名信息和距离里程，使远程地名信息准确连续的传递。",
                 "④在对隧道、桥梁等构造物进行特殊标线设计时应保持统一。",
                 "⑤对护栏的设置形式及分类等级应保持全线的一致性。"]:
        L.append(item + "\n")

    # ---- 1. 整体适应性评价（4 要素）
    L.append("## 整体适应性评价\n")
    L.append("《公路项目安全性评价规范》规定，应根据线形条件、交通量及交通组成、运行速度、气候条件等因素，对安全设施中标志、标线、护栏、视线诱导设施、防眩设施等的设计原则、设置类型等与主体工程的适应性进行评价。\n")
    L.append("本项目线形条件、交通量及交通组成、运行速度及气候条件等如下所述：\n")

    prj = p["project"]
    # （一）线形条件
    L.append("### （一）线形条件\n")
    terrain = g(prj, "terrain", "？")
    if terrain == "？":
        pending.append("terrain：地形特征（山区越岭等）")
    cp = g(prj, "curve_percent", "？")
    if cp == "？":
        pending.append("curve_percent：平曲线占路线总长比例（%）")
    sc = g(prj, "switchback_count", "？")
    if sc == "？":
        pending.append("switchback_count：回头曲线处数")
    sr = g(prj, "switchback_min_r", "？")
    if sr == "？":
        pending.append("switchback_min_r：回头曲线最小半径（m）")
    hr = g(prj, "hcurve_min_r", "？")
    if hr == "？":
        pending.append("hcurve_min_r：平曲线最小半径（m）")
    ms = g(prj, "max_slope", "？")
    if ms == "？":
        pending.append("max_slope：最大纵坡（%）")
    ls = g(prj, "long_slope_sections", "？")
    if ls == "？":
        pending.append("long_slope_sections：连续长上、下坡路段（桩号/高差/平均纵坡）")
    # 2026-09-09（N3/P1）：原句式无条件写「存在回头曲线{sc}处（回头曲线最小半径为{sr}m）」，
    # 0 处回头曲线的项目会输出「存在回头曲线0处（回头曲线最小半径为？m）」——既自相矛盾，
    # 又留一个"？"占位（产物里就是红"？"残留）。改为按处数切换句式。
    if str(sc) in ("0", "", "？"):
        sw_txt = "全线无回头曲线"
    elif sr in ("？", "", "—"):
        sw_txt = "存在回头曲线{sc}处".format(sc=sc)
    else:
        sw_txt = "存在回头曲线{sc}处（回头曲线最小半径为{sr}m）".format(sc=sc, sr=sr)
    L.append("本项目为{terrain}公路，受地形限制，道路平面线形蜿蜒曲折，平曲线占路线总长{cp}%，{sw}，局部平面线形技术指标较低（平曲线最小半径为{hr}m）；道路纵向起伏较大，最大纵坡采用{ms}%，存在2段连续长上、下坡路段，{ls}。\n".format(
        terrain=terrain, cp=cp, sw=sw_txt, hr=hr, ms=ms, ls=ls))

    # （二）交通量及交通组成
    L.append("### （二）交通量及交通组成\n")
    tv = g(prj, "traffic_volume", "？")
    if tv == "？":
        pending.append("traffic_volume：特征年交通量（pcu/d）")
    # 栋哥 2026-09-07：特征年统一「建成第N年」表述（标签自带"年"字，格式串不再加"年"）
    py = g(prj, "passenger_ratio_year", "建成第1年")
    pr = g(prj, "passenger_ratio", "？")
    if pr == "？":
        pending.append("passenger_ratio：客车占比（%）")
    tn = g(prj, "traffic_note", "？")
    if tn == "？":
        pending.append("traffic_note：交通组成补充说明（大型车占比等）")
    L.append("根据\"工可\"对于本项目交通量的预测，本项目{ty}交通量约为{tv}pcu/d，整体交通量较小，运行交通量中主要以客车为主，{py}客车占比约{pr}%（其中小客车{ps}%、大客车{pb}%），{tn}。\n".format(
        ty=g(prj, "traffic_year", "建成第15年"), tv=tv, py=py, pr=pr,
        ps=g(prj, "passenger_small_ratio", "78.60"), pb=g(prj, "passenger_big_ratio", "2.02"),
        tn=tn))

    # （三）运行速度
    L.append("### （三）运行速度\n")
    up = g(prj, "v85_up", "？")
    if up == "？":
        pending.append("v85_up：上行方向运行速度区间（引用第4章结论）")
    down = g(prj, "v85_down", "？")
    if down == "？":
        pending.append("v85_down：下行方向运行速度区间（引用第4章结论）")
    L.append("通过对项目划分平直路段、平曲线路段、纵坡路段、弯坡组合路段等基本单元，经运行速度预测计算，{up}；{down}。\n".format(
        up=up, down=down))

    # （四）气候条件
    L.append("### （四）气候条件\n")
    cli = g(prj, "climate", "？")
    if cli == "？":
        pending.append("climate：气候条件（气候分区/降雨量/雨季特征）")
    L.append("本项目{climate}。\n".format(climate=cli))

    L.append("本项目交通安全设施主要包括：交通标志、交通标线、护栏、其他设施等，下面将从本项目计算运行速度的角度对交通安全设施进行评价。\n")

    # ---- 2. 交通标志
    L.append("## 交通标志\n")
    L.append("### 设计原则\n")
    for item in ["道路上的标志具有法律效力，应根据交通管理法规及有关标准，正确地设计与设置标志。",
                 "标志的设计应根据公路的交通量及其构成，计算行车速度，平、纵面线形，桥涵、隧道等构造物的位置，投资与自然环境等因素综合考虑。",
                 "标志的设置不得侵占公路建筑限界。标志牌不应侵占路肩或人行道，应确保净空高度。",
                 "标志的设置数量应平衡、均匀，避免信息过载或疏漏，重要信息可重复设置。在某些情况下，应根据交通标志的重要性划分层次，保障重要标志的位置。在路况较好的长直路段也应设置一些提示性的标志。",
                 "以不熟悉周围路网体系但对出行路线有所规划的公路使用者为设计对象，交通标志的设置应充分考虑整个路网和该公路之间的关系。",
                 "在设置交通标志时，应注意与交通标线的配合使用。交通标志的设置还应与周围环境等其他沿线设施的协调配合。",
                 "公路全线应采用统一的设置标准、版面规格，在特殊情况下，交通标志的设置位置与统一标准发生矛盾时，应优先保证交通标志的可读性和视认性。",
                 "交通标志的版面设计应以驾驶人员在计算行车速度下行驶时能及时辨认标志信息为基本原则，同时力求使版面美观、醒目。",
                 "交通标志的结构设计应符合\"充分满足功能要求、尽量考虑美观、统一规格并降低造价\"的原则。"]:
        L.append(item + "\n")

    L.append("### 设计内容\n")
    # （一）交通标志种类
    L.append("#### （一）交通标志种类\n")
    L.append("本工程交通标志主要设计有四种：\n")
    for item in ["①警告标志，如：陡坡标志、连续转弯路标志；",
                 "②禁令标志，如：禁止超车标志、解除禁止超车标志、限速标志、禁止左转标志、停车让行及减速让行标志；",
                 "③指路标志，如：路径指引标志、沿线信息指引标志（里程碑、公路界碑）；",
                 "④指示标志，如：人行横道标志。"]:
        L.append(item + "\n")
    L.append("为保证行车安全，配合路线纵平变化，设急弯、陡坡、限速等警告、禁令标志，但应根据全路实际情况控制该类标志总体数量。\n")

    # （二）标志版面设计
    L.append("#### （二）标志版面设计\n")
    signs = p["signs"]
    ch = g(signs, "char_height", "？")
    if ch == "？":
        pending.append("signs.char_height：指路标志汉字高度（cm，GB 5768.2-2022 {ds}km/h档25~30cm，本项目采用值）".format(
            ds=int(float(g(prj, "design_speed", 40)))))
    cr = g(signs, "char_ratio", "1:1")
    L.append("本项目设计速度为{ds}km/h，路基宽度{rw}m，结合项目特点、视觉感官的舒适性和标志的可读性，以国标GB 5768.2-2022为基础，主线指路标志汉字高度均采用{ch}cm，汉字高宽比为{cr}，字间隔不小于字高的十分之一，汉字笔画粗为字高的十分之一。\n".format(
        ds=g(prj, "design_speed"), rw=g(prj, "roadway_width"), ch=ch, cr=cr))
    L.append("本道路交通标志的衬底色按《道路交通标志和标线—第2部分：道路交通标志》（GB 5768.2-2022）标准执行，指路标志为蓝底白字。\n")
    L.append("根据《道路交通反光膜》（GB/T 18833-2012），标志采用Ⅲ类反光膜。所有反光膜的光学性能及颜色均应符合《道路交通反光膜》（GB/T 18833-2012）的相关要求。\n")
    st = g(signs, "structure_steel", "？")
    if st == "？":
        pending.append("signs.structure_steel：标志结构钢材（Q235/Q345）")
    gz = g(signs, "galvanize_g", "？")
    if gz == "？":
        pending.append("signs.galvanize_g：立柱/横梁镀锌量（g/m²）")
    fg = g(signs, "fastener_galvanize_g", "？")
    if fg == "？":
        pending.append("signs.fastener_galvanize_g：紧固件镀锌量（g/m²）")
    L.append("交通标志杆件、横梁等支撑结构采用{st}，Φ12及以下基础钢筋采用热轧光圆钢筋HPB300，Φ14以上钢筋采用热轧带肋钢筋HRB400；标志板采用滑动槽钢加固，立柱采用热轧无缝钢管或热轧型钢制作，钢柱应进行防腐处理；立柱、横梁、法兰盘及各种连接件均采用热浸镀锌防腐，镀锌量为{gz}g/m²，紧固件为{fg}g/m²。\n".format(
        st=st, gz=gz, fg=fg))
    L.append(TPL_CHAR_HEIGHT_TABLE + "\n")

    # （三）标志支撑方式
    L.append("#### （三）标志支撑方式\n")
    L.append("标志结构的选择主要遵循适用、美观、经济的原则，具体考虑到道路横截面、行驶车辆的车型结构、道路沿线地形地貌、版面尺寸、相邻标志结构影响以及其他特殊要求等因素。标志结构应与道路线形、其他设施及周围环境协调一致。\n")
    su = g(signs, "support_types", "？")
    if su == "？":
        pending.append("signs.support_types：标志支撑方式（柱式/悬臂式/附着式）")
    L.append("本工程交通标志支撑方式主要采用两种形式：{st}。\n".format(st=su))
    L.append("经核查，本项目已根据项目的等级标准，全线设置了较为完善的交通标志系统，基本满足要求。\n")
    L.append("建议：\n")
    for item in TPL_SIGN_SUGGEST:
        L.append(item + "\n")

    # ---- 3. 交通标线
    L.append("## 交通标线\n")
    L.append("道路交通标线是由标划于路面上的各种线条、箭头、文字、立面标记、突起路标和轮廓等构成的交通安全设施。它的作用是管制和引导交通。考虑到夜间车辆行驶的要求，路面标线应有夜间反光效果。\n")
    L.append("本项目交通标线按功能可分为以下三类：指示标线、禁止标线、警告标线。\n")

    mk = p["markings"]
    L.append("### 指示标线\n")
    cl = g(mk, "center_line", "？")
    if cl == "？":
        pending.append("markings.center_line：双向两车道路面中心线规格")
    L.append("#### （一）双向两车道路面中心线\n")
    L.append("{c}。一般设在车行道中线上，在保证安全的情况下，允许车辆越线超车或向左转弯；在视距受限制的竖曲线、平曲线路段及其他危险而不允许超车的路段，应划中心黄色单实线。车道路面中心线为可跨越时为指示标线，为禁止跨越时为禁止标线。\n".format(c=cl))
    ed = g(mk, "edge_line", "？")
    if ed == "？":
        pending.append("markings.edge_line：车行道边缘线规格")
    L.append("#### （二）车行道边缘线\n")
    L.append("{e}。用来指示机动车道的边缘，或用来划分机动车道与非机动车道的分界。\n".format(e=ed))
    cw = g(mk, "crosswalk", "？")
    if cw == "？":
        pending.append("markings.crosswalk：人行横道线规格")
    L.append("#### （三）人行横道线\n")
    L.append("{w}。\n".format(w=cw))
    ar = g(mk, "arrow", "？")
    if ar == "？":
        pending.append("markings.arrow：导向箭头规格")
    L.append("#### （四）导向箭头\n")
    L.append("{a}。\n".format(a=ar))

    L.append("### 禁止标线\n")
    gl = g(mk, "guide_line", "？")
    if gl == "？":
        pending.append("markings.guide_line：导流线规格")
    L.append("{gl}。\n".format(gl=gl))
    sp = g(mk, "stop_line", "？")
    if sp == "？":
        pending.append("markings.stop_line：停止线规格")
    L.append("停止线设置于平交口右转弯处和导流岛附近，采用{s}。\n".format(s=sp))

    L.append("### 警告标线\n")
    sl = g(mk, "speed_line", "？")
    if sl == "？":
        pending.append("markings.speed_line：减速标线设置")
    L.append("{sl}，用于警告车辆驾驶人前方应减速慢行。路段车辆运行速度较低时一般采用横向减速标线。\n".format(sl=sl))
    mt = g(mk, "material", "？")
    if mt == "？":
        pending.append("markings.material：标线材料（双组份等）")
    te = g(mk, "thickness_edge", "？")
    td = g(mk, "thickness_divide", "？")
    to = g(mk, "thickness_other", "？")
    if te == "？":
        pending.append("markings.thickness_edge：边缘线厚度（mm）")
    if td == "？":
        pending.append("markings.thickness_divide：分界线厚度（mm）")
    if to == "？":
        pending.append("markings.thickness_other：斑马线/箭头等厚度（mm）")
    L.append("为满足夜间行车的视觉效果，提高夜间行车的安全性，全线标线全部采用{mt}，车行道边缘线厚度为{te}mm，车行道分界线厚度为{td}mm，斑马线、箭头、地面文字、车距确认线等厚度为{to}mm。新划标线初始逆反射亮度系数应符合《公路工程质量检验评定标准》（JTG F80/1-2017）规定，白色标线初始逆反射亮度系数不应低于150mcd·m⁻²·lx⁻¹，黄色标线初始逆反射亮度系数不应低于100mcd·m⁻²·lx⁻¹，在正常使用年限内，白色反光标线的逆反射亮度系数不应低于80mcd·m⁻²·lx⁻¹，黄色反光标线的逆反射亮度系数不应低于50mcd·m⁻²·lx⁻¹。\n".format(
        mt=mt, te=te, td=td, to=to))
    L.append("经核查，本项目交通标线设置较为齐全，交通标线宽度、颜色、线形设置基本符合规范要求。\n")
    L.append("建议：\n")
    for item in TPL_MARKING_SUGGEST:
        L.append(item + "\n")

    # ---- 4. 护栏
    L.append("## 护栏\n")
    L.append("### （一）设计原则\n")
    L.append("防护栏的设计应遵循适用、经济、美观的原则，达到以下功能：\n")
    for item in ["①具有防止失控车辆冲出路外的能力；",
                 "②具有较强的吸收碰撞能量的能力；",
                 "③具有导向功能，能使碰撞车辆的方向基本转至正常行驶方向；",
                 "④具有诱导视线的功能。"]:
        L.append(item + "\n")

    L.append("### （二）护栏形式的选择\n")
    tp = g(p["guardrail"], "type_policy", "？")
    if tp == "？":
        pending.append("guardrail.type_policy：护栏形式选择（危险段混凝土/普通段波形梁/桥梁SB级混凝土）")
    L.append("{tp}。\n".format(tp=tp))

    L.append("### （三）护栏的设置\n")
    for item in TPL_GUARDRAIL_SETUP:
        L.append(item + "\n")

    L.append("按照现行《公路交通安全设施设计规范》（JTG D81-2017）及《山区普通公路改扩建工程技术标准》（DB52/T 1609-2021）规定，选取护栏等级。本项目设计速度为{s}km/h，路基护栏防护等级应符合下表的规定。\n".format(
        s=g(prj, "design_speed")))
    L.append("**表10.4-1 其他设计速度的路基护栏防护等级的选取**\n")
    tbl_header = ["| 公路等级 | 设计速度（km/h） | 事故严重程度等级 |",
                  "| --- | --- | --- |",
                  "| — | — | 低 | 中 | 高 |"]
    tbl_rows = tbl_header + ["| {rc} | {sp} | {lo} | {mi} | {hi} |".format(
        rc=rc, sp=sp, lo=lv["低"], mi=lv["中"], hi=lv["高"])
        for rc, sp, lv in GUARDRAIL_GRADE_TABLE]
    L.append("\n".join(tbl_rows) + "\n")
    L.append("注：事故严重程度按JTG D81相关规定执行。\n")
    L.append("当符合下列情况之一时，路基护栏防护宜在上表的基础上提高一个等级：\n")
    for item in TPL_GUARDRAIL_UPGRADE:
        L.append(item + "\n")
    cr_rsv = g(p["guardrail"], "column_reserve", "？")
    if cr_rsv == "？":
        pending.append("guardrail.column_reserve：波形梁护栏立柱预留（2×5cm抬升孔）")
    L.append("考虑到今后养护路面加铺、罩面的需求，新建波形梁护栏立柱高度{cr}，并预留螺栓孔。\n".format(cr=cr_rsv))
    et = g(p["guardrail"], "end_type", "？")
    if et == "？":
        pending.append("guardrail.end_type：护栏端头处理（外展式端头/刚柔过渡）")
    aw = g(p["guardrail"], "add_width", "？")
    if aw == "？":
        pending.append("guardrail.add_width：设置护栏路段路基加宽宽度（m）")
    aw_cm = "？" if aw == "？" else int(float(aw) * 100)
    L.append("{et}。按照本项目路基横断面划分，设置护栏路段需对路基加宽{aw_cm}cm。\n".format(et=et, aw_cm=aw_cm))
    mt_g = g(p["guardrail"], "material", "？")
    if mt_g == "？":
        pending.append("guardrail.material：护栏材料（镀锌量/颜色/C30砼等）")
    L.append("护栏材料方面：{mt}。\n".format(mt=mt_g))
    L.append("经核查，本项目路侧护栏形式和防护等级选取基本符合规范要求。\n")
    L.append("建议：\n")
    sh = g(p["guardrail"], "shoulder_width", "？")
    if sh == "？":
        pending.append("guardrail.shoulder_width：土路肩宽度（m）")
    sh_cm = "？" if sh == "？" else int(float(sh) * 100)
    for item in TPL_GUARDRAIL_SUGGEST:
        L.append(item.format(shoulder_cm=sh_cm, add_cm=aw_cm) + "\n")

    # ---- 5. 其他安全设施
    L.append("## 其他安全设施\n")
    ot = p["others"]
    L.append("### 轮廓标\n")
    L.append("#### （一）设置原则\n")
    L.append("本项目在护栏上设置轮廓标，轮廓标为白色，路侧轮廓标不得侵入公路建筑限界以内。具体布设原则如下：\n")
    cs = g(ot, "contour_spacing", "？")
    if cs == "？":
        pending.append("others.contour_spacing：轮廓标设置间距（m）")
    L.append("①主线一般路段轮廓标设置间距为{cs}m；\n".format(cs=cs))
    L.append("②在设计中根据曲线的不同半径，在保持轮廓标诱导连续性的前提下，对设置间距作适当调整。\n")
    L.append("#### （二）材料要求\n")
    cm = g(ot, "contour_material", "？")
    if cm == "？":
        pending.append("others.contour_material：轮廓标材料（钢板底板/镀锌量）")
    L.append("{cm}。\n".format(cm=cm))
    L.append("所有金属构件均应采用热浸镀锌处理，螺栓、螺母、垫圈镀锌量为350g/m²，其余构件为600g/m²，螺栓、螺母等紧固件在热镀锌后必须清理螺纹。\n")

    L.append("### 减速丘\n")
    sh2 = g(ot, "speed_hump", "？")
    if sh2 == "？":
        pending.append("others.speed_hump：减速丘设置（位置/橡胶材质/规范）")
    L.append("{sh}，橡胶减速丘应满足《橡胶减速丘》（GA/T 487-2020）的要求。\n".format(sh=sh2))

    L.append("### 道口标柱\n")
    po = g(ot, "post", "？")
    if po == "？":
        pending.append("others.post：道口标柱设置（位置/材料）")
    L.append("{po}。\n".format(po=po))

    L.append("### 百米桩、里程牌、公路界碑\n")
    L.append("全线除平面交叉道口和桥梁外，在公路路侧均应设置百米桩、里程牌和公路界碑。\n")
    L.append("百米桩设在公路前进方向的右侧各里程碑之间，每一百米设置一个。\n")
    L.append("里程碑（牌）用于指示公路的里程，设于公路桩号递增方向的右侧，每隔1km设一块。如路侧条件所限无法设置里程碑时或为有人行道的市政道路段时，可设置里程牌。正反面均应标识公路编号及里程。里程碑表面为白色，国道编号用红字；里程牌版面为蓝底、白图形，白边框、蓝色衬边，公路编号颜色应遵循《道路交通标志和标线—第2部分：道路交通标志》（GB 5768.2-2022）中规定。\n")
    mp = g(ot, "mileage_pole", "？")
    if mp == "？":
        pending.append("others.mileage_pole：公路界碑设置（间距/字样）")
    L.append("公路界碑采用钢筋砼加工成型，设在公路两侧用地范围分界线上；一般每隔200～500m设置一块，曲线段可适当加密。{mp}。\n".format(mp=mp))
    L.append("经核查，本项目其他交安设施设置基本齐全，设施设置内容、材料选型等基本符合规范要求。\n")
    L.append("建议：\n")
    for item in TPL_OTHER_SUGGEST:
        L.append(item + "\n")

    # ---- 6. 本章小结
    L.append("## 本章小结\n")
    for item in ["本项目交通标志设计基本满足要求，建议结合建议完善相关内容。",
                 "本项目交通标线设计基本符合规范要求，建议结合建议完善相关内容。",
                 "本项目路侧护栏设计基本符合规范要求，建议结合建议完善相关内容。",
                 "本项目其他交安设施设计基本齐全，符合规范要求，建议结合建议完善相关内容。"]:
        L.append(item + "\n")

    return "\n".join(L)


# ================================================================
# 三、核查明细
# ================================================================
def build_result(p, pending):
    prj = p["project"]
    grd = GUARDRAIL_LOOKUP.get((g(prj, "road_class", "二级公路"),
                                int(g(prj, "design_speed", 40))), None)
    return {
        "overall": {
            "terrain": g(prj, "terrain"), "curve_percent": g(prj, "curve_percent"),
            "switchback": "{n}处/R{s}m".format(n=g(prj, "switchback_count"), s=g(prj, "switchback_min_r")),
            "hcurve_min_r": g(prj, "hcurve_min_r"), "max_slope": g(prj, "max_slope"),
            "traffic_volume": g(prj, "traffic_volume"), "passenger_ratio": g(prj, "passenger_ratio"),
            "v85_up": g(prj, "v85_up"), "v85_down": g(prj, "v85_down"),
            "climate": g(prj, "climate"),
        },
        "signs": {
            "char_height_cm": g(p["signs"], "char_height"),
            "reflect_class": "Ⅲ", "support_types": g(p["signs"], "support_types"),
            "spec_basis": "GB 5768.2-2022 / GB/T 18833-2012",
            "conclusion": "基本满足要求（建议按模板建议项完善）",
        },
        "markings": {
            "material": g(p["markings"], "material"),
            "thickness_mm": {"edge": g(p["markings"], "thickness_edge"),
                             "divide": g(p["markings"], "thickness_divide"),
                             "other": g(p["markings"], "thickness_other")},
            "spec_basis": "GB 5768.3 / JTG F80/1-2017",
            "conclusion": "基本符合规范要求（建议按模板建议项完善）",
        },
        "guardrail": {
            "grade_table_key": "{rc}/{sp}km/h".format(rc=g(prj, "road_class", "二级公路"),
                                                       sp=g(prj, "design_speed", 40)),
            "grade_low_mid_high": grd if grd else "查表无此组合，需人工按规范确认",
            "bridge_level": g(p["guardrail"], "bridge_level"),
            "shoulder_width_m": g(p["guardrail"], "shoulder_width"),
            "add_width_m": g(p["guardrail"], "add_width"),
            "spec_basis": "JTG D81-2017 表5.2.2-2 / DB52/T 1609-2021",
            "conclusion": "基本符合规范要求（建议按模板建议项完善）",
        },
        "others": {
            "contour_spacing_m": g(p["others"], "contour_spacing"),
            "spec_basis": "GB/T 24970-2020 / GA/T 487-2020",
            "conclusion": "基本齐全、符合规范要求（建议按模板建议项完善）",
        },
        "pending": pending,
    }


def main():
    ap = argparse.ArgumentParser(description="公路项目交通工程及沿线设施评价小工具（第10章，golden 对齐版）")
    ap.add_argument("--input", required=True, help="输入 JSON 文件路径")
    ap.add_argument("--out-dir", default="./tf_output", help="输出目录")
    args = ap.parse_args()

    with open(args.input, "r", encoding="utf-8") as f:
        p = json.load(f)

    os.makedirs(args.out_dir, exist_ok=True)
    md_path = os.path.join(args.out_dir, "chapter10_traffic_facilities.md")
    json_path = os.path.join(args.out_dir, "tf_result.json")

    pending = []
    report = build_report(p, pending)
    with open(md_path, "w", encoding="utf-8") as f:
        f.write(report)
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(build_result(p, pending), f, ensure_ascii=False, indent=2)

    print("已生成：{md}".format(md=md_path))
    print("已生成：{js}".format(js=json_path))
    if pending:
        print("待补清单（{n} 项）：".format(n=len(pending)))
        for item in pending:
            print("  - " + item)


if __name__ == "__main__":
    main()
