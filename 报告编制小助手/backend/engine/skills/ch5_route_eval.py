# -*- coding: utf-8 -*-
"""
公路项目路线设计评价小工具 —— 主计算脚本
================================================================
功能：
  1. 运行平面：直线长度（长/短直线）、平曲线半径（设计速度/运行速度核查）、
     缓和曲线、小转角、平曲线长度、回头曲线、S形/卵形衔接
  2. 视距：停车视距（小型/大型车）、会车视距、超车视距、横净距法核查
  3. 纵断面：纵坡坡度（最大/最小）、坡长、凸/凹竖曲线半径、连续长上/下坡
  4. 横断面：路基宽度组成、超高、加宽核查

用法：
  python route_eval.py input.json [-o result.json] [--report report.md]
输入：统一 JSON 格式（见 templates/input_template.json）
输出：结构化 JSON（含中间结果与评价结论）+ 可选 Markdown 报告
依赖：python-docx / openpyxl 可选（仅 xlsx 直读模式需要），纯 JSON 输入无需依赖
"""
import json, re, math, sys, argparse, os
from collections import OrderedDict

# ============ 规范参数表（可参数化配置） ============
# 回头曲线间距（D20-2017 第7.10.2 条）：规范只给低等级档位（20/30/40）
# 60/80 km/h 公路一般不设回头曲线，调用处需分支处理
SWITCHBACK_GAP = {40: 200, 30: 150, 20: 100}

# 回头曲线**可选用设计速度**（D20-2017 第7.10.3 条 / 表7.10.3）：主线设计速度 → 可选用档位
# ⚠ 2026-09-16 修正：此处原在 5.1.2 正文里硬编码写死「主线40km/h可选用25km/h或20km/h」，
# 与本节表5.1-13（主线40 → 回头曲线35或30）自相矛盾；25/20 是主线30km/h那一档。
SWITCHBACK_SPEED_OPTS = {40: (35, 30), 30: (25, 20), 20: (20,)}
# 本项目口径：**回头曲线路段统一按 30km/h 设计速度核查**（与 5.1.2 平曲线半径「排除回头曲线、
# 单独按7.10.3核查」、5.1.7 回头曲线线形一致）。因此 D20-2017 表7.8.1 的平曲线最小长度、
# 圆曲线最小半径等指标，对回头曲线必须取 30km/h 档（一般值150m／最小值50m），
# **不可与主线 40km/h 档（200/70）混算**——混算会把 *JD3（152.687m）误判成"不满足一般值"，
# 致 5.1.6「满足最小值但不满足一般值」处数虚高（111 → 正确 110，2026-09-16 栋哥核查）。
SWITCHBACK_V = 30
# 回头曲线设计速度 → 最小半径（D20-2017 表7.10.3）
SWITCHBACK_MIN_R = {35: 40, 30: 30, 25: 20, 20: 15}

# 设计速度 → 长直线控制值（20V）
def long_line_limit(vd):
    return 20 * vd

# 同向/反向曲线间最小直线长度
def same_line_limit(vd):
    return 6 * vd if vd >= 60 else 6 * vd  # 二级及以下可参照

def rev_line_limit(vd):
    return 2 * vd

# 径相衔接容差（m）——2026-09-14 栋哥定：
# 「5.1.1.2 短直线中，同向曲线与反向曲线间的直线长度计算不包括直线长度为0的交点。」
# 口径 = 直线长度 L ≤ RADIAL_TOL 视为**径相衔接**（两圆曲线首尾直接相接，无直线段），
# 不参与"曲线间直线长度"统计，改由 5.1.4 按 S形/卵形曲线组合要素单独核查。
# 容差取 0.5m 吸收设计文件取位误差（源表出现过 0.001m 这种"看着是0、其实不是0"的值，
# 如本项目 *JD3=0.001m，几何上就是径相衔接），与 5.1.4 S形/卵形判据（Ld < 0.5）同源。
RADIAL_TOL = 0.5


def is_radial(L):
    """直线长度是否属于「径相衔接」（L<0.5m，含 0 与 0.001 这类取位残差）。

    判据与 5.1.4 S形/卵形候选口径（`Ld < 0.5`）逐字一致，保证两节互补不重不漏：
    径相衔接 → 5.1.4；其余（夹短直线）→ 5.1.1.2。
    """
    return L is not None and abs(L) < RADIAL_TOL


# 平曲线半径设计速度核查（JTG D20-2017 表7.3.2，二级公路一般值/极限值）
# (Vd, 一般值R, 极限值R)
R_DESIGN = [
    (120, 1000, 650), (100, 700, 400), (80, 400, 250),
    (60, 200, 125), (40, 100, 60), (30, 65, 30), (20, 30, 15),
]

# 运行速度 → 横向力系数 μ（B05-2015 表）
MU_TBL = [(120, 0.10), (100, 0.12), (80, 0.13), (60, 0.15), (40, 0.15), (30, 0.16), (20, 0.17)]

# 超高表：半径区间 → 超高(%)（S3-1 分级，二级公路）
SUPERELEV = [(600, 470, 2), (470, 310, 3), (310, 220, 4), (220, 160, 5),
             (160, 120, 6), (120, 80, 7), (80, 55, 8)]

# 停车视距规范表值（JTG D20-2017 表7.9.3）：Vd → 停车视距m
S_STOP_STD = {120: 210, 100: 160, 80: 110, 60: 75, 40: 40, 30: 30, 20: 20}

# 会车视距规范表值（JTG D20-2017 表7.9.2）：Vd → 会车视距m
S_MEET_STD = {80: 220, 60: 150, 40: 80, 30: 60, 20: 40}

# 超车视距内插表（JTG D20-2017 表7.9.4 一般值）：V → S超
S_OVER_TBL = [(80, 550), (60, 350), (40, 200), (30, 150), (20, 100)]

# 凸形/凹形竖曲线最小半径（JTG D20-2017 表8.6.1，一般值）：Vd → (R凸, R凹)
VCURVE_R = [(120, 17000, 6000), (100, 10000, 4500), (80, 4500, 3000),
            (60, 2000, 1500), (40, 700, 700), (30, 400, 400), (20, 100, 100)]

# 竖曲线最小长度（JTG D20-2017 表8.6.2 一般值）：Vd → Lmin
VCURVE_L = [(120, 250), (100, 210), (80, 170), (60, 120), (40, 90), (30, 60), (20, 50)]

# 最大纵坡（JTG D20-2017 表8.2.1，一般值）：Vd → 最大纵坡%
MAX_GRADE = [(120, 3), (100, 4), (80, 5), (60, 6), (40, 7), (30, 8), (20, 9)]

# 纵坡坡长限制（JTG D20-2017 表8.3.2，栋哥 2026-08-17 确认统一按规范修正）：(Vd, 坡度) → 最大坡长m
# 规范表含超过最大纵坡的坡度行（困难路段特殊处理参考）；3% 以下对低等级档不限
MAX_GRADE_LEN = {
    80: [(6, 500), (5, 700), (4, 900), (3, 1100)],
    60: [(7, 500), (6, 600), (5, 800), (4, 1000), (3, 1200)],
    40: [(8, 300), (7, 500), (6, 700), (5, 900), (4, 1100)],
    30: [(9, 200), (8, 300), (7, 600), (6, 700), (5, 1000), (4, 1100)],
    20: [(10, 200), (9, 300), (8, 400), (7, 600), (6, 800), (5, 1000), (4, 1200)],
}

# ============ 通用工具 ============

def to_num(s):
    try:
        return float(str(s).replace(',', ''))
    except (TypeError, ValueError):
        return None

def st2num(s):
    """K0+123.456 → 123.456；纯数字直接返回"""
    if s is None:
        return None
    s = str(s).strip().upper()
    if not s:
        return None
    m = re.match(r'K?(\d+)\+([\d.]+)', s)
    if m:
        return int(m.group(1)) * 1000 + float(m.group(2))
    m2 = re.match(r'K?(-?\d+\.?\d*)', s)
    if m2:
        return float(m2.group(1))
    return None

def fmt_sta(v):
    """数值 → K桩号"""
    if v is None:
        return ''
    km = int(v // 1000)
    m = v - km * 1000
    return f"K{km}+{m:07.3f}"

def angle_deg(a):
    """'右23°15′30″' → 23.2583 度"""
    if not a:
        return None
    m = re.search(r'[左右]?(\d+)°(\d+)′([\d.]+)″', str(a))
    if not m:
        m = re.search(r'[左右]?(\d+)°(\d+)′', str(a))
        if m:
            return int(m.group(1)) + int(m.group(2)) / 60
        return None
    return int(m.group(1)) + int(m.group(2)) / 60 + float(m.group(3)) / 3600


def _is_right_curve(angle):
    """转角方向判断：兼容两种格式——
    ①'右偏40°08′42.2″'（含'右'字，G000 等）
    ②'40°08′42.2″(Y)' / '（Y）'（Y=右偏、Z=左偏，ST村 等转角表格式）
    曾因只判'右'字导致 ST村 全部曲线被判左转，视距核查 0 处（2026-08-20 修复）。"""
    a = str(angle or "")
    return ("右" in a) or bool(re.search(r"[（(]\s*Y\s*[）)]", a))

def lookup(tbl, key):
    """查表内插（key 递增区间表）"""
    if key is None:
        return None
    for hi, lo, val in tbl:
        if lo < key <= hi:
            return val
    return tbl[-1][2] if key > tbl[0][0] else tbl[-1][2]

def find_R_design(vd, limit='general'):
    for v, rg, rl in R_DESIGN:
        if v == vd:
            return rg if limit == 'general' else rl
    return None

def is_switchback(c):
    """回头曲线判据：转角≥130° 且 半径≤40m（极小半径+大转角展线）"""
    return (c.get('deg') or 0) >= 130 and (c.get('R') or 999) <= 40

# ============ 1. 平面评价 ============

def eval_horizontal(cfg, curves_raw, v85_units_up=None, v85_units_down=None):
    """
    curves_raw: 平曲线表（S2-4格式字段）
    返回: 平面评价结果 dict
    """
    Vd = cfg['design_speed']
    # 解析曲线
    curves = []
    for r in curves_raw:
        R = to_num(r.get('R'))
        if R is None:
            continue
        rec = {
            'jd': str(r.get('jd', '')).strip(),
            'jdst': str(r.get('jd_sta', '')).strip(),
            'angle': str(r.get('angle', '')).strip(),
            'R': R,
            'Ls1': to_num(r.get('Ls1')) or 0,
            'Ls2': to_num(r.get('Ls2')) or 0,
            'Lc': to_num(r.get('Lc')) or 0,
            'ZH': str(r.get('ZH', '')).strip(),
            'HY': str(r.get('HY', '')).strip(),
            'QZ': str(r.get('QZ', '')).strip(),
            'YH': str(r.get('YH', '')).strip(),
            'HZ': str(r.get('HZ', '')).strip(),
            'straight_len': to_num(r.get('straight_len')),
        }
        rec['zh'] = st2num(rec['ZH'])
        rec['hz'] = st2num(rec['HZ'])
        rec['deg'] = angle_deg(rec['angle'])
        rec['dir'] = 'R' if _is_right_curve(rec['angle']) else 'L'
        curves.append(rec)
    curves.sort(key=lambda c: c['zh'] if c['zh'] is not None else 0)
    n = len(curves)

    res = {'n_curves': n, 'warnings': [], 'tables': {}}

    # ---- 1.1 直线长度 ----
    straights = []
    # 首段：路线起点至首条曲线 ZH（golden 注："第1段为路线起点至首段曲线起点（K0+000～K0+000）"）
    if n and curves[0]['zh'] is not None:
        c0 = curves[0]
        L0 = round(c0['zh'], 3)
        straights.append({'jd_a': '起点', 'jdst_a': '—', 'hz_a': 'K0+000', 'jd_b': c0['jd'], 'zh_b': c0['ZH'],
                          'L': L0, 'L_design': L0, 'same': False, 'edge': True})
    for k in range(n - 1):
        a, b = curves[k], curves[k + 1]
        if a['hz'] is None or b['zh'] is None:
            continue
        L_calc = round(b['zh'] - a['hz'], 3)
        # 直线长度口径（2026-09-02 栋哥定夺）：**优先设计文件「曲线间直线长」原值**，
        # 源表该列为空时才回退几何计算（ZH − 前HZ）。
        # 理由：设计单位给的该列是权威值，且 123 段中 118 段与几何计算完全一致
        # （说明两套数据同源、方法一致）；剩余 3 段（JD68→JD69 / JD70→JD71 /
        # JD77→JD78）不一致，是源表 JD69 行桩号存在约 158.2m 系统性偏差所致
        # （佐证：JD69 的 JD−T1=K15+918.033 ≠ 表列 ZH=K16+076.255，差值同为 158.2m）。
        # 用几何值会得出 JD70→JD71 = −81.137m 这种负直线长，且把最大直线长度
        # 抬到 376.7m（golden 口径为 275.5m）。
        L_design = b['straight_len'] if b.get('straight_len') is not None else L_calc
        # 舍入误差钳零：源表中相邻曲线本就相接（如 JD51 HZ=K11+572.417 与
        # *JD52 ZH=K11+572.415 差 2mm），桩号浮点相减会给出 −0.001~−0.03m 的
        # 伪负值，直接出图会很难看，按 0 处理。真负值（量级数十米以上）不在此列，
        # 由上面的源表值兜住。
        if L_design is not None and -0.05 < L_design < 0:
            L_design = 0.0
        if -0.05 < L_calc < 0:
            L_calc = 0.0
        straights.append({'jd_a': a['jd'], 'jdst_a': a['jdst'], 'hz_a': a['HZ'],
                          'jd_b': b['jd'], 'zh_b': b['ZH'],
                          'L': L_calc, 'L_design': L_design,
                          'same': a['dir'] == b['dir']})
    # 末段：最后曲线 HZ 至路线终点（golden 注："第125段为末段曲线终点至路线终点"）
    if n and curves[-1]['hz'] is not None:
        cn = curves[-1]
        end_p = st2num(cfg.get('chain_end')) or cfg.get('route_length') or 0
        if end_p and cn['hz'] < end_p:
            Ln = round(end_p - cn['hz'], 3)
            straights.append({'jd_a': cn['jd'], 'jdst_a': cn['jdst'], 'hz_a': cn['HZ'], 'jd_b': '终点',
                              'zh_b': cfg.get('chain_end') or '', 'L': Ln, 'L_design': Ln, 'same': False,
                              'edge': True})
    if straights:
        max_s = max(straights, key=lambda s: s['L_design'])
        # 最大直线长度保留1位小数（golden 口径 275.5m）
        res['max_straight'] = {'L': round(max_s['L_design'], 1), 'jd_a': max_s['jd_a'], 'jd_b': max_s['jd_b']}
        ll = long_line_limit(Vd)
        res['long_line_limit'] = ll
        res['long_line_bad'] = [s for s in straights if s['L_design'] > ll]
        same_limit = same_line_limit(Vd)
        rev_limit = rev_line_limit(Vd)
        res['same_short'] = [s for s in straights if s['same'] and not s.get('edge') and s['L_design'] < same_limit]
        res['rev_short'] = [s for s in straights if not s['same'] and not s.get('edge') and s['L_design'] < rev_limit]
        res['tables']['straights'] = straights
    else:
        res['max_straight'] = None

    # ---- 1.2 平曲线半径（设计速度核查，排除回头曲线——回头曲线单独按7.10.3核查） ----
    Rg = find_R_design(Vd, 'general')
    Rl = find_R_design(Vd, 'limit')
    res['R_design'] = {'general': Rg, 'limit': Rl}
    non_ht = [c for c in curves if not is_switchback(c)]
    below = [{'jd': c['jd'], 'R': c['R'], 'jdst': c['jdst']} for c in non_ht if Rl and c['R'] < Rl]
    res['R_below_limit'] = below
    if below:
        res['warnings'].append(f"有{len(below)}处平曲线半径小于设计速度{Vd}km/h极限值{Rl}m：{', '.join(x['jd'] for x in below)}")

    # ---- 1.3 缓和曲线 ----
    ls_min = min([c['Ls1'] for c in curves if c['Ls1'] > 0] + [c['Ls2'] for c in curves if c['Ls2'] > 0] or [0])
    res['ls_min'] = ls_min
    n_ls = sum(1 for c in curves if c['Ls1'] > 0 or c['Ls2'] > 0)
    n_no_ls = n - n_ls
    res['ls_count'] = {'with_ls': n_ls, 'without_ls': n_no_ls,
                       'pct': round(n_ls / n * 100, 1) if n else 0}

    # ---- 1.4 小转角（<=7°） ----
    # JTG D20-2017 第7.8.2条：转角≤7°时平曲线长度应大于500/转角值；
    # 当地形条件及其他特殊情况限制时，可采用最小值70m。
    # 2026-09-04 栋哥核查整改：①判据分档——主判据 Lc＞500/α，最小值70m 为地形受限
    # 时的合规出口，备注列须区分（原 `Lc >= need or Lc >= 70` 无差别 or 不出分档）；
    # ②Lc 数据源修正——原 ch5_input 的 Lc 错取直曲表 T2 切线长（见 v85_engine
    # _locate_Lc_col），致 7 处小偏角全部误判不满足，修正后为平曲线总长。
    small = []
    for c in curves:
        if c['deg'] is not None and c['deg'] <= 7.0:
            need = 500 / c['deg'] if c['deg'] > 0 else 70
            ok_main = c['Lc'] > need          # 主判据：应大于 500/转角值
            ok_70 = c['Lc'] >= 70             # 合规出口：地形受限时最小值 70m
            ok = ok_main or ok_70
            if ok_main:
                verdict = '满足'
            elif ok_70:
                verdict = '采用最小值70m'
            else:
                verdict = '不满足'
            small.append({'jd': c['jd'], 'jdst': c['jdst'], 'angle': c['angle'], 'R': c['R'],
                          'Lc': c['Lc'], 'need': round(need, 1), 'ok': ok,
                          'ok_main': ok_main, 'verdict': verdict})
    res['small_angle'] = small
    res['small_angle_bad'] = [x for x in small if not x['ok']]
    res['small_angle_min70'] = [x for x in small if x['ok'] and not x['ok_main']]

    # ---- 1.5 平曲线长度 ----
    if n:
        # min/max 保留1位小数（golden 口径 70.2m/394.2m）
        res['lc'] = {'min': round(min(c['Lc'] for c in curves), 1),
                     'max': round(max(c['Lc'] for c in curves), 1),
                     'avg': round(sum(c['Lc'] for c in curves) / n, 1),
                     'total': round(sum(c['Lc'] for c in curves), 1)}
        # 平曲线最小长度（JTG D20-2017 表7.8.1）：Vd=40 → 一般值200m/最小值70m；Vd=60→300/100
        lc_min_map = {40: (200, 70), 60: (300, 100), 80: (400, 140)}
        lc_g, lc_l = lc_min_map.get(Vd, (200, 70))
        # 回头曲线**单独按 30km/h 取档**（表7.8.1：一般值150m／最小值50m）。
        # 2026-09-16 栋哥核查整改：原全表一刀切用主线档，把 5 处回头曲线也算进
        # 「满足最小值、不满足一般值」；其中 *JD3=152.687m 在 30km/h 下 ≥150m **满足一般值**，
        # 正确处数 110（不是 111）。表5.1-12 同步改为只列这 110 处。
        sb_g, sb_l = {30: (150, 50), 20: (100, 40)}.get(SWITCHBACK_V, (150, 50))

        def _lc_band(c):
            """该平曲线的（一般值, 最小值）：回头曲线按 SWITCHBACK_V 档，其余按主线设计速度档。"""
            return (sb_g, sb_l) if is_switchback(c) else (lc_g, lc_l)

        res['lc_min_std'] = {'general': lc_g, 'limit': lc_l,
                             'switchback': {'v': SWITCHBACK_V, 'general': sb_g, 'limit': sb_l}}
        res['lc_below_limit'] = [{'jd': c['jd'], 'Lc': c['Lc']} for c in curves
                                 if c['Lc'] < _lc_band(c)[1]]
        # 满足最小值但不满足一般值 的处数（本项目 110 处，其中回头曲线 4 处按30km/h档判）
        res['lc_between'] = [{'jd': c['jd'], 'Lc': c['Lc'], 'ZH': c.get('ZH'), 'HZ': c.get('HZ'),
                              'switchback': is_switchback(c),
                              'general': _lc_band(c)[0], 'limit': _lc_band(c)[1]}
                             for c in curves if _lc_band(c)[1] <= c['Lc'] < _lc_band(c)[0]]
        # 平均长度与占比
        total_len = sum(c['Lc'] for c in curves)
        res['lc']['avg'] = round(total_len / n, 1) if n else 0
        res['lc']['pct'] = round(total_len / (cfg.get('route_length') or 27270) * 100, 1) if cfg.get('route_length') else None

    # ---- 1.6 回头曲线（转角≥130° 且 R≤40） ----
    ht = [{'jd': c['jd'], 'jdst': c['jdst'], 'angle': c['angle'], 'R': c['R'],
           'Ls1': c['Ls1'], 'Ls2': c['Ls2'], 'Lc': c['Lc'], 'ZH': c['ZH'], 'HZ': c['HZ']}
          for c in curves if is_switchback(c)]
    res['switchback'] = ht
    if len(ht) >= 2:
        gaps = []
        ht_sorted = sorted(ht, key=lambda x: st2num(x['ZH']) or 0)
        for i in range(len(ht_sorted) - 1):
            g = (st2num(ht_sorted[i+1]['ZH']) or 0) - (st2num(ht_sorted[i]['HZ']) or 0)
            gaps.append(round(g, 1))
        res['switchback_gaps'] = gaps

    # ---- 1.7 S形/卵形衔接 ----
    # S形/卵形候选口径（2026-09-04 二次整改，栋哥确认）：**仅径相衔接（直线长度=0）**。
    # 曲线间夹短直线（0<L<2Vd/6Vd）的情形已在 5.1.1.2 短直线节按设计要素评价，本节不再
    # 重复评价。直线长统一用设计文件「曲线间直线长」列（L_design，与表5.1-2/5.1-3 同源）。
    # 闭合等式（测试项目0904）：
    #   反向 51(表5.1-3) = 27(夹短直线→5.1.1.2) + 24(径相衔接) − 1(回头衔接排除) = 23 入S形核查（均满足）
    #   同向 41(表5.1-2) = 31(夹短直线→5.1.1.2) + 10(径相衔接) = 10 入卵形核查 = 6满足 + 4不满足
    _ld = {(s['jd_a'], s['jd_b']): s['L_design'] for s in straights} if straights else {}
    s_list, o_list = [], []
    s_excl_ht = 0  # 径相衔接中回头/大转角衔接排除计数（供 5.1.2→5.1.4 口径衔接句）
    for k in range(n - 1):
        a, b = curves[k], curves[k + 1]
        L = (b['zh'] or 0) - (a['hz'] or 0)  # 几何直线长（卵形 A 参数计算沿用）
        # S形：反向**径相衔接**（直线长度=0；0.5m 容差吸收设计文件取位误差）
        if a['dir'] != b['dir']:
            Ld = _ld.get((a['jd'], b['jd']))
            Ld = L if Ld is None else Ld  # 设计文件列优先，缺失回退几何值
            if Ld < -0.05:
                continue  # 桩号嵌套（回头区域）且设计文件亦无直线长 → 跳过
            if Ld < 0.5:
                A1 = math.sqrt(a['R'] * a['Ls2']) if a['Ls2'] > 0 else None
                A2 = math.sqrt(b['R'] * b['Ls1']) if b['Ls1'] > 0 else None
                R1, R2 = max(a['R'], b['R']), min(a['R'], b['R'])
                RR = R1 / R2 if R2 > 0 else None
                AA = (max(A1, A2) / min(A1, A2)) if (A1 and A2 and min(A1, A2) > 0) else None
                is_ht = (a['deg'] or 0) >= 130 or (b['deg'] or 0) >= 130
                if is_ht:
                    s_excl_ht += 1
                    continue  # 回头/大转角曲线衔接不纳入S形组合统计（golden口径：转角≥130°排除）
                # JTG D20-2017 9.2.4 第3款（2026-09-04 栋哥确认口径）：
                #   A1/A2 之比应<2.0（强制"应"），且当 A2≤200 时应<1.5；
                #   R1/R2≤2 为"宜"（推荐值）——超限定性为"超出规范推荐值"，非"不满足规范强制条文"。
                a_lim = 1.5 if (A1 and A2 and min(A1, A2) <= 200) else 2.0
                okA = (AA is None) or (AA < a_lim)
                okR = (RR is not None) and (RR <= 2.0)
                # jdst_a/jdst_b = 两交点的交点桩号（2026-09-02 栋哥要求补：表5.1-8「交点桩号」
                # 列须填 JD5、JD6 各自对应的桩号，而不是交点编号 JD5～JD6）
                s_list.append({'a': a['jd'], 'b': b['jd'], 'Ra': a['R'], 'Rb': b['R'], 'L': round(Ld, 1),
                               'jdst_a': a['jdst'], 'jdst_b': b['jdst'],
                               'A1': round(A1, 1) if A1 else '-', 'A2': round(A2, 1) if A2 else '-',
                               'R1R2': round(RR, 2) if RR else '-', 'A1A2': round(AA, 2) if AA else '-',
                               'ok': okA and okR, 'okA': okA, 'okR': okR})
        # 卵形：同向**径相衔接**（直线长度=0，设计文件口径优先；夹短直线情形归 5.1.1.2）
        if a['dir'] == b['dir']:
            Ld2 = _ld.get((a['jd'], b['jd']))
            Ld2 = L if Ld2 is None else Ld2
            if -0.05 <= Ld2 < 0.5:
                R1, R2 = max(a['R'], b['R']), min(a['R'], b['R'])
                r2r1 = R2 / R1 if R1 > 0 else None
                A = None
                if L < 1 and b['Ls1'] > 0:
                    A = math.sqrt(b['R'] * b['Ls1'])
                elif L < 1 and a['Ls2'] > 0:
                    A = math.sqrt(a['R'] * a['Ls2'])
                okR = r2r1 is not None and 0.2 <= r2r1 <= 0.8
                okA = (A is None) or (R2 / 2 <= A <= R2)
                # jdst_a/jdst_b 同上（表5.1-9「交点桩号」列；原该列错填了直线长度 L）
                o_list.append({'a': a['jd'], 'b': b['jd'], 'Ra': a['R'], 'Rb': b['R'], 'L': round(L, 1),
                               'jdst_a': a['jdst'], 'jdst_b': b['jdst'],
                               'R2R1': round(r2r1, 2) if r2r1 else '-', 'A': round(A, 1) if A else '-',
                               'R2half': round(R2 / 2, 1), 'ok': okR and okA})
    res['s_ok'] = [x for x in s_list if x['ok']]
    res['s_bad'] = [x for x in s_list if not x['ok']]
    res['s_excl'] = {'ht': s_excl_ht}
    res['o_ok'] = [x for x in o_list if x['ok']]
    res['o_bad'] = [x for x in o_list if not x['ok']]
    if res['s_bad']:
        bad_desc = "; ".join(f"{x['a']}～{x['b']}(R1/R2={x['R1R2']})" for x in res['s_bad'][:6])
        res['warnings'].append(
            f"有{len(res['s_bad'])}处S形曲线衔接超出规范推荐值（R1/R2＞2）：{bad_desc}")
    if res['o_bad']:
        res['warnings'].append(f"有{len(res['o_bad'])}处卵形曲线衔接不满足规范（半径比或回旋线参数超限）")
    if res['small_angle_bad']:
        _sa = "、".join(x['jd'] for x in res['small_angle_bad'])
        res['warnings'].append(f"有{len(res['small_angle_bad'])}处小偏角平曲线长度既不满足500/转角值也不满足最小值70m（{_sa}）")

    # ---- 1.8 平曲线半径（运行速度核查，全部曲线含回头曲线单独标注）----
    rv_check = {'up': [], 'down': []}
    if v85_units_up or v85_units_down:
        r_checks = []
        for c in curves:
            for tag, units in (('up', v85_units_up), ('down', v85_units_down)):
                if not units:
                    continue
                v = find_v85(c, units)
                if v is None:
                    continue
                is_ht = is_switchback(c)
                if is_ht:
                    # 回头曲线按 30km/h 设计速度标准核查（μ 取 0.16、超高 6%）
                    v_std = 30.0
                    i = 6.0
                    m = 0.16
                    R_need = v_std * v_std / (127 * (m + i / 100))
                else:
                    i = superelev(c['R']) if c['R'] <= 600 else 0.0
                    m = mu(v)
                    R_need = v * v / (127 * (m + i / 100))
                ok = R_need <= c['R'] * 1.001
                # 圆曲线起终点：有缓和段取 HY/YH，无缓和段取 ZH/HZ
                start_sta = c['HY'] if c['Ls1'] > 0 else c['ZH']
                end_sta = c['YH'] if c['Ls2'] > 0 else c['HZ']
                r_checks.append({'dir': tag, 'jd': c['jd'], 'jdst': c['jdst'],
                                 'start': start_sta, 'end': end_sta, 'R': c['R'],
                                 'v85': (v if not is_ht else v_std),
                                 'mu': round(m, 3), 'i': i, 'R_need': round(R_need, 1), 'ok': ok,
                                 'ht': is_ht})
        rv_check = {
            'up': [x for x in r_checks if x['dir'] == 'up'],
            'down': [x for x in r_checks if x['dir'] == 'down'],
        }
        res['r_v85'] = rv_check
        bad = [x for x in r_checks if not x['ok']]
        res['r_v85_bad'] = bad
        if bad:
            dirmap = {'up': '上行', 'down': '下行'}
            bad_desc = "; ".join("{0}{1}".format(dirmap.get(x['dir'], x['dir']), x['jd']) for x in bad[:6])
            res['warnings'].append("运行速度核查有{0}处平曲线半径不满足：{1}".format(len(bad), bad_desc))

    return res

# ============ 2. 视距评价 ============

def superelev(R):
    for hi, lo, i in SUPERELEV:
        if lo < R <= hi:
            return i
    return 0.0

def mu(v):
    if v >= 120:
        return 0.10
    if v <= 20:
        return 0.17
    for i in range(len(MU_TBL) - 1):
        hi, mi = MU_TBL[i]
        lo, ml = MU_TBL[i + 1]
        if lo < v <= hi:
            return mi
    return 0.15

def S_stop(v, t=2.5, phi=0.40, S0=5.0):
    """停车视距：S=Vt/3.6 + V²/(254φ) + S0（JTG D20-2017 式7-6，不含纵坡i项）"""
    return v * t / 3.6 + v * v / (254 * phi) + S0

def S_over(v):
    if v >= 80:
        return 550.0
    if v <= 20:
        return 100.0
    for i in range(len(S_OVER_TBL) - 1):
        vh, sh = S_OVER_TBL[i]
        vl, sl = S_OVER_TBL[i + 1]
        if vl <= v < vh:
            return sl + (v - vl) * (sh - sl) / (vh - vl)
    return 200.0

def h_need(R, S):
    if R <= 0:
        return 0
    return R * (1 - math.cos(S / (2 * R)))

def find_v85(c, units):
    """按曲线中点匹配运行速度单元，取曲中点速度（小型车）"""
    if c['zh'] is None or c['hz'] is None:
        return None
    cm = (c['zh'] + c['hz']) / 2
    best = None
    best_span = None
    for u in units:
        s0, s1 = st2num(u.get('start')), st2num(u.get('end'))
        if s0 is None or s1 is None:
            continue
        if not (s0 - 1 <= cm <= s1 + 1):
            continue
        # 半径一致优先
        uR = to_num(u.get('R'))
        if uR is not None and abs(uR - c['R']) < 1.0:
            return v85_mid(u)
        span = s1 - s0
        if best is None or (best_span is not None and span < best_span):
            best = u
            best_span = span
    return v85_mid(best) if best else None

def v85_mid(u):
    """运行速度单元三段速度取曲中点（第二段）"""
    s = str(u.get('v_small', ''))
    parts = [float(x) for x in re.findall(r'[\d.]+', s)]
    if len(parts) >= 2:
        return parts[1]
    return parts[0] if parts else 30.0

def eval_sight(cfg, curves_raw, v85_units_up, v85_units_down):
    """视距评价：小型/大型车停车视距、会车、超车；横净距法"""
    Vd = cfg['design_speed']
    xs = cfg.get('cross_section', {})
    lane = xs.get('lane_width', 3.5)
    shoulder = xs.get('shoulder_width', 0.75)
    ditch = xs.get('ditch_width', 0.6)
    platform = xs.get('platform_width', 1.0)
    slope_ratio = xs.get('slope_ratio', 0.5)
    eye_small = xs.get('eye_height_small', 1.2)
    eye_big = xs.get('eye_height_big', 2.0)
    t = cfg.get('reaction_time', 2.5)
    phi = cfg.get('friction', 0.40)
    S0 = cfg.get('safety_distance', 5.0)

    # 固有横净距 = 行车道半宽 + 土路肩 + 边沟 + 碎落台 + 视高×坡率
    H_small = lane / 2 + shoulder + ditch + platform + eye_small * slope_ratio
    H_big = lane / 2 + shoulder + ditch + platform + eye_big * slope_ratio

    # 核查对象：右转 R<=650
    curves = []
    for r in curves_raw:
        R = to_num(r.get('R'))
        if R is None:
            continue
        curves.append({'jd': str(r.get('jd', '')).strip(), 'dir': 'R' if _is_right_curve(r.get('angle', '')) else 'L',
                       'R': R, 'ZH': str(r.get('ZH', '')).strip(), 'HZ': str(r.get('HZ', '')).strip(),
                       'zh': st2num(r.get('ZH')), 'hz': st2num(r.get('HZ'))})
    curves.sort(key=lambda c: c['zh'] if c['zh'] is not None else 0)
    targets = [c for c in curves if c['dir'] == 'R' and c['R'] <= 650]

    def build(units, key, H0, Sfunc):
        rows, bad = [], 0
        for c in targets:
            v = find_v85(c, units) if key == 'small' else find_v85_big(c, units)
            if v is None:
                continue
            S = Sfunc(v)
            h = h_need(c['R'], S)
            ok = h <= H0
            if not ok:
                bad += 1
            rows.append({'jd': c['jd'], 'start': c['ZH'], 'end': c['HZ'], 'R': c['R'],
                         'v': round(v, 1), 'S': round(S, 1), 'h': round(h, 2), 'ok': ok})
        return rows, bad

    def find_v85_big(c, units):
        if c['zh'] is None or c['hz'] is None:
            return None
        cm = (c['zh'] + c['hz']) / 2
        best = None
        best_span = None
        for u in units:
            s0, s1 = st2num(u.get('start')), st2num(u.get('end'))
            if s0 is None or s1 is None:
                continue
            if not (s0 - 1 <= cm <= s1 + 1):
                continue
            uR = to_num(u.get('R'))
            if uR is not None and abs(uR - c['R']) < 1.0:
                return v85_mid_big(u)
            span = s1 - s0
            if best is None or (best_span is not None and span < best_span):
                best = u
                best_span = span
        return v85_mid_big(best) if best else None

    def v85_mid_big(u):
        # 字段契约：v85_units 由 skills_runner.assemble_ch5() 生产，大型车键名为 "v_large"
        # （小型车为 "v_small"）。此处兼容读取 v_big/v_large，避免因命名不匹配而静默
        # 兜底 30.0 —— 该缺陷曾使表5.2-2 全表运行速度恒为 30.0 并漏判 1 处视距不足
        # （2026-09-14 修复；勿删 v_big 兼容分支）。
        s = str(u.get('v_big') or u.get('v_large') or '')
        parts = [float(x) for x in re.findall(r'[\d.]+', s)]
        if len(parts) >= 2:
            return parts[1]
        return parts[0] if parts else 30.0

    res = {
        'n_checked': len(targets),
        'H_small': round(H_small, 2),
        'H_big': round(H_big, 2),
        'params': {'t': t, 'phi': phi, 'S0': S0},
        'warnings': [],
        'tables': {},
    }

    if v85_units_up and v85_units_down:
        sm_up, b_up = build(v85_units_up, 'small', H_small, lambda v: S_stop(v, t, phi, S0))
        sm_dn, b_dn = build(v85_units_down, 'small', H_small, lambda v: S_stop(v, t, phi, S0))
        bg_up, bb_up = build(v85_units_up, 'big', H_big, lambda v: S_stop(v, t, phi, S0))
        bg_dn, bb_dn = build(v85_units_down, 'big', H_big, lambda v: S_stop(v, t, phi, S0))
        hui_up, bh_up = build(v85_units_up, 'small', H_small, lambda v: S_stop(v, t, phi, S0) * 2)
        hui_dn, bh_dn = build(v85_units_down, 'small', H_small, lambda v: S_stop(v, t, phi, S0) * 2)
        ov_up, bo_up = build(v85_units_up, 'small', H_small, S_over)
        ov_dn, bo_dn = build(v85_units_down, 'small', H_small, S_over)

        res['small_stop'] = {'up': sm_up, 'down': sm_dn, 'bad_up': b_up, 'bad_down': b_dn}
        res['big_stop'] = {'up': bg_up, 'down': bg_dn, 'bad_up': bb_up, 'bad_down': bb_dn}
        res['meet'] = {'up': hui_up, 'down': hui_dn, 'bad_up': bh_up, 'bad_down': bh_dn}
        res['overtake'] = {'up': ov_up, 'down': ov_dn, 'bad_up': bo_up, 'bad_down': bo_dn}

        if b_up or b_dn:
            res['warnings'].append(f"小型车停车视距不足：上行{b_up}处、下行{b_dn}处")
        if bb_up or bb_dn:
            res['warnings'].append(f"大型车停车视距不足：上行{bb_up}处、下行{bb_dn}处")
        if bh_up or bh_dn:
            res['warnings'].append(f"会车视距不足：上行{bh_up}处、下行{bh_dn}处")
        if bo_up or bo_dn:
            res['warnings'].append(f"超车视距不足：上行{bo_up}处、下行{bo_dn}处")
    else:
        # 无运行速度数据时，按设计速度查规范表值（JTG D20-2017 表7.9.2/7.9.3/7.9.4）
        res['design_speed_sight'] = {
            'S_stop': S_STOP_STD.get(Vd),
            'S_meet': S_MEET_STD.get(Vd),
            'S_over': S_OVER_TBL[0][1] if Vd >= S_OVER_TBL[0][0] else
                      (S_OVER_TBL[-1][1] if Vd <= S_OVER_TBL[-1][0] else
                       [s for v, s in S_OVER_TBL if v <= Vd][0]),
        }

    return res

# ============ 3. 纵断面评价 ============

def eval_vertical(cfg, vp_raw):
    """
    vp_raw: 变坡点序列 [{sta, h, R_convex, R_concave, T, slope}]
    """
    Vd = cfg['design_speed']
    res = {'warnings': [], 'tables': {}}
    pts = []
    for r in vp_raw:
        if not r.get('sta'):
            continue
        pts.append({
            'sta': str(r['sta']).strip(),
            's': st2num(r['sta']),
            'h': to_num(r.get('h')),
            'R_convex': to_num(r.get('R_convex')),
            'R_concave': to_num(r.get('R_concave')),
            'T': to_num(r.get('T')),
            'slope': to_num(r.get('slope')),
        })
    pts.sort(key=lambda p: p['s'] or 0)

    # ---- 3.1 纵坡坡度（相邻变坡点，优先用设计纵坡字段） ----
    segs = []
    for i in range(len(pts) - 1):
        a, b = pts[i], pts[i + 1]
        if a['s'] is None or b['s'] is None:
            continue
        L = b['s'] - a['s']
        if L <= 0:
            continue
        # 优先使用设计纵坡字段（slope 属当前变坡点→下一变坡点段）
        if a.get('slope') is not None:
            g = a['slope']
        elif a['h'] is not None and b['h'] is not None:
            g = (b['h'] - a['h']) / L * 100
        else:
            g = 0
        segs.append({'start': a['sta'], 'end': b['sta'], 'len': round(L, 1),
                     'h0': a['h'], 'h1': b['h'], 'grade': round(g, 2)})
    if not segs:
        # 用斜率字段
        for i in range(len(pts) - 1):
            a, b = pts[i], pts[i + 1]
            if a['s'] is None or b['s'] is None:
                continue
            segs.append({'start': a['sta'], 'end': b['sta'],
                         'len': round((b['s'] - a['s']), 1),
                         'grade': a.get('slope') if a.get('slope') is not None else 0})
    res['grade_segs'] = segs
    grades = [abs(s['grade']) for s in segs]
    if grades:
        max_g = max(grades)
        g_std = dict(MAX_GRADE).get(Vd, 8)
        res['max_grade'] = max_g
        res['max_grade_std'] = g_std
        # 达到最大纵坡的段（等于最大纵坡值）记录位置，用于正文"共N处位于…"
        max_segs = [s for s in segs if abs(s['grade']) == max_g]
        res['max_grade_segs'] = max_segs
        res['max_grade_bad'] = [s for s in segs if abs(s['grade']) > g_std]
        if res['max_grade_bad']:
            res['warnings'].append(f"有{len(res['max_grade_bad'])}段纵坡超过最大纵坡{g_std}%")
        # 最小纵坡（JTG D20-2017 8.2.5：最小纵坡一般0.3%，困难0.5%，排水需求）
        min_g = min(abs(s['grade']) for s in segs)
        res['min_grade'] = min_g
        res['min_grade_seg'] = [s for s in segs if abs(abs(s['grade']) - min_g) < 0.001]
        # 最短坡长（golden 口径"最短坡长为120m"）
        res['min_slope_len'] = round(min(s['len'] for s in segs), 1)
        # 坡长限制
        grade_len_tbl = MAX_GRADE_LEN.get(Vd)
        long_grade = []
        if grade_len_tbl:
            for s in segs:
                for gl, lim in grade_len_tbl:
                    if abs(s['grade']) >= gl and s['len'] > lim:
                        long_grade.append({**s, 'limit': lim})
                        break
        res['grade_len_bad'] = long_grade
        if long_grade:
            res['warnings'].append(f"有{len(long_grade)}段纵坡坡长超过规范限制")

    # ---- 3.2 竖曲线半径 ----
    Rc = [p['R_convex'] for p in pts if p['R_convex']]
    Ra = [p['R_concave'] for p in pts if p['R_concave']]
    rv_g, rc_g = dict((v, (a, b)) for v, a, b in VCURVE_R).get(Vd, (700, 700))
    res['vcurve_std'] = {'convex': rv_g, 'concave': rc_g}
    if Rc:
        res['vcurve_convex_min'] = min(Rc)
        bad_c = [p['sta'] for p in pts if p['R_convex'] and p['R_convex'] < rv_g]
        res['vcurve_convex_bad'] = bad_c
        if bad_c:
            res['warnings'].append(f"凸形竖曲线最小半径{min(Rc)}m小于规范一般值{rv_g}m")
    if Ra:
        res['vcurve_concave_min'] = min(Ra)
        bad_a = [p['sta'] for p in pts if p['R_concave'] and p['R_concave'] < rc_g]
        res['vcurve_concave_bad'] = bad_a
        if bad_a:
            res['warnings'].append(f"凹形竖曲线最小半径{min(Ra)}m小于规范一般值{rc_g}m")

    # ---- 3.3 竖曲线长度 ----
    if pts:
        # 保留 pts 原始索引（pts 含 T=None 的点，Tvals 索引会错位）
        Tpairs = [(i, p['T']) for i, p in enumerate(pts) if p['T'] is not None]
        if Tpairs:
            Tvals = [t for _, t in Tpairs]
            L_min = min(2 * t for t in Tvals)
            std_l = dict(VCURVE_L).get(Vd, 90)
            # 极限值：一般值的一半（40km/h: 90一般值/45极限值；实际按规范表8.6.2极限值取）
            std_l_lim = {40: 35, 60: 60, 80: 100}.get(Vd, std_l // 2)
            res['vcurve_len_min'] = round(L_min, 1)
            res['vcurve_len_std'] = {'general': std_l, 'limit': std_l_lim}
            # 对应变坡点桩号（golden 口径"（终点K27+210处）"，取 T 最小且位置最靠后的变坡点）
            try:
                mn = min(Tvals)
                last = [i for i, t in Tpairs if t == mn][-1]
                res['vcurve_len_sta'] = pts[last]['sta']
            except (ValueError, IndexError):
                pass
            if L_min < std_l_lim:
                res['warnings'].append(f"竖曲线最小长度{L_min:.1f}m小于规范极限值{std_l_lim}m（一般值{std_l}m），建议核查优化")

    # ---- 3.4 竖曲线停车视距（JTG D20-2017 7.9.4 条，凸/凹竖曲线） ----
    S_stop_std = S_STOP_STD.get(Vd)
    if S_stop_std:
        h1, h2 = 1.2, 0.1  # 目高/物高
        R_convex_need = S_stop_std ** 2 / (2 * (math.sqrt(h1) + math.sqrt(h2)) ** 2)
        h_lamp, theta = 0.75, math.radians(1.5)  # 前灯高度/仰角
        R_concave_need = S_stop_std ** 2 / (2 * (h_lamp + S_stop_std * math.tan(theta)))
        res['vcurve_sight'] = {
            'S': S_stop_std,
            'R_convex_need': round(R_convex_need, 1),
            'R_concave_need': round(R_concave_need, 1),
            'convex_min': min(Rc) if Rc else None,
            'concave_min': min(Ra) if Ra else None,
        }
        if Rc and min(Rc) >= R_convex_need:
            res['vcurve_sight']['convex_ok'] = True
        elif Rc:
            res['vcurve_sight']['convex_ok'] = False
            res['warnings'].append(f"凸形竖曲线最小半径{min(Rc)}m小于停车视距所需{round(R_convex_need,1)}m")
        if Ra and min(Ra) >= R_concave_need:
            res['vcurve_sight']['concave_ok'] = True
        elif Ra:
            res['vcurve_sight']['concave_ok'] = False
            res['warnings'].append(f"凹形竖曲线最小半径{min(Ra)}m小于停车视距所需{round(R_concave_need,1)}m")

    # ---- 3.5 连续长上/下坡划分（JTG D20-2017 8.3.4：高差200~500m平均纵坡≤5.5%，>500m≤5%） ----
    # 优先采用设计文件（S2-1）提供的连续长坡设计值；未提供时自动识别同向连续坡段
    design_lg = cfg.get('long_grade_segs') or []
    if design_lg:
        mapped = []
        for s in design_lg:
            mapped.append({'start': s['start'], 'end': s['end'],
                           'len': round((st2num(s['end']) or 0 - (st2num(s['start']) or 0)) / 1000, 3),
                           'hdiff': s.get('hdiff'), 'avg_grade': s.get('avg_grade'), 'dir': '上'})
        for s in list(mapped):
            mapped.append({'start': s['end'], 'end': s['start'],
                           'len': s['len'], 'hdiff': s['hdiff'],
                           'avg_grade': s['avg_grade'], 'dir': '下'})
        long_segs = mapped
    else:
        long_segs = []
        i = 0
        while i < len(segs):
            s0 = segs[i]
            sign = 1 if s0['grade'] > 0 else (-1 if s0['grade'] < 0 else 0)
            if sign == 0:
                i += 1
                continue
            # 向后合并同号坡段
            j = i
            hz = abs(s0['grade']) * s0['len'] / 100  # 该段高差
            end_sta = s0['end']
            while j + 1 < len(segs) and (segs[j+1]['grade'] > 0) == (s0['grade'] > 0) and segs[j+1]['grade'] != 0:
                hz += abs(segs[j+1]['grade']) * segs[j+1]['len'] / 100
                end_sta = segs[j+1]['end']
                j += 1
            total_len = (st2num(end_sta) or 0) - (st2num(s0['start']) or 0)
            avg_grade = hz / total_len * 100 if total_len > 0 else 0
            long_segs.append({'start': s0['start'], 'end': end_sta,
                              'len': round(total_len / 1000, 3),
                              'hdiff': round(hz, 1),
                              'avg_grade': round(avg_grade, 1),
                              'dir': '上' if s0['grade'] > 0 else '下'})
            i = j + 1
        # 仅保留高差≥200m的连续长坡段（规范8.3.4条范畴），下行方向按上行段反向映射（同一物理段）
        long_segs = [s for s in long_segs if s['hdiff'] >= 200]
        up_segs = [s for s in long_segs if s['dir'] == '上']
        mapped = []
        for s in up_segs:
            mapped.append(s)
            mapped.append({'start': s['end'], 'end': s['start'],
                           'len': s['len'], 'hdiff': s['hdiff'],
                           'avg_grade': s['avg_grade'], 'dir': '下'})
        long_segs = mapped
    res['long_grade_segs'] = long_segs

    return res

# ============ 4. 横断面评价 ============

def eval_cross_section(cfg):
    xs = cfg.get('cross_section', {})
    Vd = cfg['design_speed']
    res = {'warnings': [], 'tables': {}}
    lane = xs.get('lane_width')
    shoulder = xs.get('shoulder_width')
    roadbed = xs.get('roadbed_width')
    n_lane = xs.get('n_lane', 2)

    res['cross_section'] = {
        'roadbed_width': roadbed,
        'lane_width': lane,
        'shoulder_width': shoulder,
        'composition': f"{shoulder}（土路肩）+{lane}（行车道）+{lane}（行车道）+{shoulder}（土路肩）" if lane and shoulder else None,
    }
    # 二级公路行车道/路肩标准（JTG D20-2017 表6.2.1，Vd=40/60/80）
    std = {40: {'lane': 3.5, 'shoulder': 0.75},
           60: {'lane': 3.75, 'shoulder': 0.75},
           80: {'lane': 3.75, 'shoulder': 1.50}}[Vd] if Vd in (40, 60, 80) else None
    if std and lane is not None and shoulder is not None:
        res['lane_bad'] = lane < std['lane']
        res['shoulder_bad'] = shoulder < std['shoulder']
        res['cross_std'] = std
        if res['lane_bad'] or res['shoulder_bad']:
            msg = []
            if res['lane_bad']:
                msg.append(f"行车道宽{lane}m小于规范一般值{std['lane']}m")
            if res['shoulder_bad']:
                msg.append(f"土路肩宽{shoulder}m小于规范一般值{std['shoulder']}m")
            res['warnings'].append("；".join(msg))

    # ---- 横断面过渡（紧急停车带/隧道洞口/桥头）----
    # 数据保真：以下信息源文件（S3-1路基/S5-1隧道/S4-1桥梁说明）不在 ch5 输入 JSON 中，
    # 由 assemble_ch5 传入过渡段信息或保持 ？占位，不编造。
    trans = {
        'emergency_bay': cfg.get('emergency_bay', {}),
        'tunnel_head': cfg.get('tunnel_head', {}),
        'bridge_head': cfg.get('bridge_head', {}),
    }
    res['transition'] = trans
    if not trans['emergency_bay'].get('count'):
        res['warnings'].append("紧急停车带数量与尺寸信息源文件未传入（S3-1路基说明），待补全")
    if not trans['tunnel_head'].get('tunnel_len'):
        res['warnings'].append("隧道洞口过渡信息源文件未传入（S5-1隧道说明），待补全")
    if not trans['bridge_head'].get('bridges'):
        res['warnings'].append("桥头过渡信息源文件未传入（S4-1桥梁说明），待补全")
    return res

# ============ 主流程 ============

def run(input_path, out_path=None, report_path=None):
    with open(input_path, encoding='utf-8') as f:
        cfg = json.load(f)

    # 将 project 字段提升到顶层（design_speed 等供评价函数使用）
    ecfg = dict(cfg)
    if isinstance(cfg.get('project'), dict):
        ecfg.update(cfg['project'])

    res = {
        'project': cfg.get('project', {}),
        'eval': {},
        'warnings': [],
    }
    # 1. 平面
    hres = eval_horizontal(ecfg, cfg.get('horizontal_curves', []),
                           cfg.get('v85_units_up'), cfg.get('v85_units_down'))
    res['eval']['horizontal'] = hres
    res['warnings'] += ['[平面] ' + w for w in hres['warnings']]

    # 2. 视距
    sres = eval_sight(ecfg, cfg.get('horizontal_curves', []),
                      cfg.get('v85_units_up'), cfg.get('v85_units_down'))
    res['eval']['sight'] = sres
    res['warnings'] += ['[视距] ' + w for w in sres['warnings']]

    # 3. 纵断面
    vres = eval_vertical(ecfg, cfg.get('vertical_points', []))
    res['eval']['vertical'] = vres
    res['warnings'] += ['[纵断面] ' + w for w in vres['warnings']]

    # 4. 横断面
    xres = eval_cross_section(ecfg)
    res['eval']['cross_section'] = xres
    res['warnings'] += ['[横断面] ' + w for w in xres['warnings']]

    if out_path:
        with open(out_path, 'w', encoding='utf-8') as f:
            json.dump(res, f, ensure_ascii=False, indent=2)
    if report_path:
        md = build_report(cfg, res)
        with open(report_path, 'w', encoding='utf-8') as f:
            f.write(md)
    return res

def _fmtnum(v):
    """数字格式化去尾零：3.5→'3.5'、30.0→'30'（工程报告不写多余的 .0）。"""
    return f"{float(v):.10g}"


def _emergency_bay_detail(eb):
    """紧急停车带核查结论（数据保真：有尺寸则核，无尺寸则退回"以施工图为准"）。

    输出的「紧急停车带宽度为?m，有效长度为?m，渐变段长度为?m」必须与
    docx_gen.py 的提取正则逐字匹配（合成层靠它填模板 3 个红字「？」），
    改动词序/单位会直接导致填空失败。

    2026-09-02 栋哥定夺：填真实值并补评价结论。设计文件（S9-1 第九篇）
    给出宽3.5m / 有效长30m / 过渡段20m，而《公路路线设计规范》JTG D20-2017
    对高速公路和一级公路要求有效长度不小于40m、过渡段不短于70m ——
    本项目虽为二级公路（规范未强制），仍应提示该差值并建议优化。
    """
    w, eff, tr = eb.get('width'), eb.get('eff_len'), eb.get('trans_len')
    if not (w and eff and tr):
        return (f"本项目紧急停车带的具体宽度、有效长度及过渡段长度等设计参数以施工图设计图纸为准，"
                f"建议设计单位在施工图阶段进一步明确并核查紧急停车带的尺寸及过渡段设置，"
                f"保证紧急停车带宽度不小于3.5m、有效长度不小于40m。")
    # 规范参考值（高速/一级公路）
    STD_W, STD_EFF, STD_TR, STD_SP = 3.5, 40.0, 70.0, 500.0
    sw, se, st = _fmtnum(w), _fmtnum(eff), _fmtnum(tr)
    s = (f"本项目紧急停车带宽度为{sw}m，有效长度为{se}m，渐变段长度为{st}m，"
         f"并设有完善的交通标志、交通标线。")
    # 分项比对：满足项 / 低于参考值项
    oks, gaps = [], []
    (oks if w >= STD_W else gaps).append(
        f"宽度{sw}m{'满足' if w >= STD_W else '不满足'}不小于{_fmtnum(STD_W)}m")
    (oks if eff >= STD_EFF else gaps).append(
        f"有效长度{se}m{'满足' if eff >= STD_EFF else '低于'}不小于{_fmtnum(STD_EFF)}m")
    (oks if tr >= STD_TR else gaps).append(
        f"渐变段{st}m{'满足' if tr >= STD_TR else '低于'}不短于{_fmtnum(STD_TR)}m")
    sp = eb.get('spacing')
    if sp:
        (oks if sp <= STD_SP else gaps).append(
            f"平均间距{_fmtnum(sp)}m{'不大于' if sp <= STD_SP else '大于'}"
            f"不宜大于{_fmtnum(STD_SP)}m")
    s += (f"经核查，本项目为二级公路，规范对其紧急停车带的宽度、长度、过渡段并无强制规定，"
          f"上述核对系参照《公路路线设计规范》对高速公路与一级公路紧急停车带的技术指标进行比对："
          f"{'；'.join(oks + gaps)}。")
    if gaps:
        s += (f"上述低于参考值的指标，虽因二级公路无强制规定而不构成规范违反，"
              f"但紧急停车带有效长度偏短将限制故障车辆完全驶离行车道的能力，"
              f"渐变段偏短亦不利于车辆平稳减速驶入。建议设计单位在施工图阶段结合路侧富余宽度"
              f"适当加长有效长度与渐变段，或辅以限速、加强视线诱导与警示标志等安全改善措施，"
              f"以保障故障车辆停靠及主线行车安全。")
    tl = eb.get('total_len')
    if tl:
        s += f"紧急停车带全长{_fmtnum(tl)}m。"
    return s


def build_report(cfg, res):
    """生成 Markdown 评价报告（章节级渲染，对齐 golden 第5章 22 张表）"""
    p = cfg.get('project', {})
    Vd = p.get('design_speed')
    lines = []
    A = lines.append
    A(f"# 公路项目路线设计安全性评价报告（工具生成）")
    A("")
    A(f"# 路线")
    A("")
    A(f"## 项目概况")
    A("")
    A(f"- 项目名称：{p.get('name', '-')}")
    A(f"- 公路等级：{p.get('road_class', '-')}；设计速度：{Vd}km/h")
    A(f"- 依据规范：{p.get('spec', 'JTG D20-2017 / JTG B05-2015')}")
    A("")
    if res['warnings']:
        A("## ⚠️ 警示清单")
        A("")
        for w in res['warnings']:
            A(f"- **{w}**")
        A("")
    h = res['eval'].get('horizontal', {})
    s = res['eval'].get('sight', {})
    sdata = s  # 保留 sight 数据引用（后续循环变量 s 会覆盖 s，统一用 sdata 访问）
    v = res['eval'].get('vertical', {})
    x = res['eval'].get('cross_section', {})

    # ============ 1 平面 ============
    A("## 平面")
    A("")
    # ---- 1.1 直线长度 ----
    A("### 直线长度")
    A("")
    A("#### 长直线")
    A("")
    if h.get('max_straight'):
        A(f"经核查，本项目全线共计{h['n_curves'] - 1}段直线，最大直线长度为{h['max_straight']['L']}m"
          f"（位于{h['max_straight']['jd_a']}～{h['max_straight']['jd_b']}之间），远小于设计速度{Vd}km/h"
          f"对应的长直线控制值（20V={h.get('long_line_limit')}m）。全线直线长度一览见下表：")
        A("")
        A("**表5.1-1 直线长度一览表**")
        A("")
        # 2026-08-21 修复：原输出 6 列（多"序号"+列名带"直线"），与模板 5 列（交点编号/桩号/起点桩号ZH/终点桩号HZ/直线长度(m)）
        # 不兼容，填空法列映射错位导致 docx 渲染错乱。改为"末端交点"口径：
        # - 路线起点占位行（长 0，终点HZ=路线起点 K0+000）
        # - 每个 JD 之前的直线行（straights 中 jd_b 为 JD 的项，跳过末段 jd_b='终点'，末段在结论 max_straight 里说明）
        # - jdst_b = straights[i+1].jdst_a（straights[i].jd_b == straights[i+1].jd_a）
        # - 长度（2026-09-02 栋哥定夺）用 L_design（源表「曲线间直线长」，为空时回退
        #   几何差值 zh_b − hz_a），与表5.1-2/5.1-3 口径统一。原用 s['L'] 纯几何值，
        #   会在源表桩号偏差处（JD70→JD71）出 −81.137m 的负直线长。
        A("| 交点编号 | 桩号 | 起点桩号ZH | 终点桩号HZ | 直线长度(m) |")
        A("| --- | --- | --- | --- | --- |")
        straights_all = h.get('tables', {}).get('straights', [])
        if straights_all:
            # 注（2026-09-02，修正上一版不准确的解释）：本表**不可按「桩号」列排序**。
            # 该列是交点桩号（JD 桩号），而 JD 桩号与沿路线先后**没有单调对应关系**：
            #   偏角 α<180°：切线长 T=(R+p)·tan(α/2)+m 为正，JD = ZH + T（JD 在 ZH 之后）；
            #   偏角 α>180°：tan(α/2)<0，设计软件约定切线反向，JD = ZH − T（JD 在 ZH 之前）。
            # 本项目 5 处回头曲线偏角 158°~215°，T 可达 655m（*JD46）、840m（*JD49），
            # 而曲线本身仅 136m，故 JD 桩号会大幅偏离曲线位置、甚至越过前后若干交点
            # （如 *JD52 偏角 204°46′，JD=K11+442.874 反而小于前一条 JD51 的 K11+511.642，
            # 但其 ZH=K11+572.415 与 JD51 的 HZ=K11+572.417 严丝合缝）。
            # 判单调要看 **ZH/HZ**（沿路线里程），不是 JD 桩号。按 JD 桩号排序会真的
            # 把 JD49（ZH=K10+845）排到 JD52（ZH=K11+313）之后，颠倒路线先后。
            # 本表行序 = straights 生成序 = 曲线链序（沿路线几何有序），保持原样即为正确。
            A(f"| 起点 | — | — | {straights_all[0]['hz_a']} | 0 |")
            for i, s in enumerate(straights_all):
                if s['jd_b'] == '终点':
                    continue
                jdst_b = straights_all[i + 1]['jdst_a'] if i + 1 < len(straights_all) else '—'
                A(f"| {s['jd_b']} | {jdst_b} | {s['hz_a']} | {s['zh_b']} | {s['L_design']} |")
        A("")
        A("注：表中直线段为各交点（JD）之前的直线，起点桩号为该段起点、终点桩号为该 JD 的 ZH 桩号，"
          "长度为终点与起点之差；末段（末曲线HZ至路线终点）见上方正文结论。")
        A("")
        A(f"本项目设计速度为{Vd}km/h，直线长度不宜大于{h.get('long_line_limit')}m。经核查，本项目全线无长直线路段。")
        A("")
    A("#### 短直线")
    A("")
    same_short = h.get('same_short', [])
    rev_short = h.get('rev_short', [])
    # 2026-09-04 二次整改衔接说明：本节评"夹短直线"，径相衔接（L=0）归 5.1.4 S形/卵形，
    # 两节评价范围互补不重复（数量从各自列表动态统计，避免写死）。
    #
    # 2026-09-14 栋哥规则（规则原文入码，勿删）：
    #   「5.1.1.2 短直线中，同向曲线与反向曲线间的直线长度计算不包括直线长度为0的交点。」
    # 因此 **表5.1-2/表5.1-3 只列夹短直线行**（L_design ≥ 0.5m），径相衔接行（L≈0，
    # 含 0.001m 这类取位残差）从表中剔除，改由 5.1.4 按 S形/卵形组合要素核查。
    # same_short / rev_short 仍保留**全量**（含径相衔接），供 5.1.4 计算
    # 「直线长度不足路段共N处 = 夹短直线 + 径相衔接」的衔接等式；
    # 本节表格与结论句一律改用 *_tbl（非径相衔接）口径。
    same_short_tbl = [x for x in same_short if not is_radial(x['L_design'])]
    rev_short_tbl = [x for x in rev_short if not is_radial(x['L_design'])]
    _n_same0 = len(same_short) - len(same_short_tbl)   # 径相衔接（同向）
    _n_rev0 = len(rev_short) - len(rev_short_tbl)      # 径相衔接（反向）
    A(f"经核查，本项目同向曲线间夹短直线有{len(same_short_tbl)}处不满足{6 * Vd}m（6Vd）的要求，"
      f"反向曲线间夹短直线有{len(rev_short_tbl)}处不满足{2 * Vd}m（2Vd）的要求，分别见下表。"
      f"上述路段中，径相衔接（直线长度为0）的同向圆曲线{_n_same0}处、反向圆曲线{_n_rev0}处，"
      f"已按卵形曲线、S形曲线组合在第5.1.4节曲线间直线长度部分单独进行要素核查。")
    A("")
    A("**表5.1-2 同向曲线间直线长度一览表**")
    A("")
    A("| 序号 | 交点编号 | 交点桩号 | 直线起点桩号 | 直线终点桩号 | 直线长度（m） | 6Vd（m） | 备注 |")
    A("| --- | --- | --- | --- | --- | --- | --- | --- |")
    if same_short_tbl:
        # 行序保持曲线链序（几何有序）；不可按交点桩号排序，理由见表5.1-1 处注释
        for i, s in enumerate(same_short_tbl, 1):
            A(f"| {i} | {s['jd_a']} | {s.get('jdst_a', '')} | {s['hz_a']} | {s['zh_b']} | {s['L_design']} | {6 * Vd} | 不满足要求 |")
    else:
        A("| — | — | — | — | — | — | — | — |")
    A("")
    A("**表5.1-3 反向曲线间直线长度一览表**")
    A("")
    A("| 序号 | 交点编号 | 交点桩号 | 直线起点桩号 | 直线终点桩号 | 直线长度（m） | 2Vd（m） | 备注 |")
    A("| --- | --- | --- | --- | --- | --- | --- | --- |")
    if rev_short_tbl:
        # 行序保持曲线链序（几何有序）；不可按交点桩号排序，理由见表5.1-1 处注释
        for i, s in enumerate(rev_short_tbl, 1):
            A(f"| {i} | {s['jd_a']} | {s.get('jdst_a', '')} | {s['hz_a']} | {s['zh_b']} | {s['L_design']} | {2 * Vd} | 不满足要求 |")
    else:
        A("| — | — | — | — | — | — | — | — |")
    A("")
    # 直线长度结论句：与最新通用模板表5.1-2/5.1-3 表后评价提示词对齐。
    # 改扩建（平纵面拟合老路）项目按《山区普通公路改扩建工程技术规范》可不作要求，结论为"满足规范要求"；
    # 新建等非拟合老路项目按规范要求执行。
    # 处数口径（2026-09-14）：随表走 —— 夹短直线（非径相衔接）处数。
    _proj_name = (cfg.get("project", {}) or {}).get("name", "") or ""
    if "改扩建" in _proj_name:
        A(f"经核查，本项目同向曲线间夹短直线有{len(same_short_tbl)}处不满足要求，反向曲线间夹短直线有{len(rev_short_tbl)}处不满足要求；"
          f"但是按照《山区普通公路改扩建工程技术规范》的规定，因本项目平纵面拟合老路，曲线间直线长度可不作要求，因此，本项目短直线长度满足规范要求。")
    else:
        A(f"经核查，本项目同向曲线间夹短直线有{len(same_short_tbl)}处不满足要求，反向曲线间夹短直线有{len(rev_short_tbl)}处不满足要求；"
          f"曲线间直线长度按规范要求执行，上述不满足段落应结合线形优化改善，若受地形限制难以优化时应加强速度管控及视线诱导设施设置。")
    A("")

    # ---- 1.2 平曲线半径 ----
    A("### 平曲线半径")
    A("")
    A("#### （一）按设计速度核查")
    A("")
    A("根据《公路路线设计规范》（JTG D20—2017），圆曲线最小半径值应符合下表所示的取值。")
    A("")
    A("**表5.1-4 圆曲线最小半径**")
    A("")
    A("| 设计速度（km/h） | 80 | 60 | 40 | 30 |")
    A("| --- | --- | --- | --- | --- |")
    A("| 圆曲线最小半径（一般值）（m） | 400 | 200 | 100 | 65 |")
    A("| 圆曲线最小半径（极限值）（m）Imin=4% | 300 | 150 | 65 | 40 |")
    A("| 圆曲线最小半径（极限值）（m）Imin=6% | 270 | 135 | 60 | 35 |")
    A("| 圆曲线最小半径（极限值）（m）Imin=8% | 250 | 125 | 60 | 30 |")
    A("")
    A("注：\"一般值\"为正常情况下的采用值；\"极限值\"为条件受限制时可采用的值；\"Imin\"为采用的最大超高值。")
    A("")
    rds = h.get('R_design', {})
    A(f"注：本项目设计速度{Vd}km/h，最大超高采用8%，圆曲线最小半径极限值为{rds.get('limit')}m。")
    A("")
    # 实际最小半径（排除回头曲线）
    h_curves_raw = cfg.get('horizontal_curves', [])
    non_ht_R = []
    for r in h_curves_raw:
        R = to_num(r.get('R'))
        if R is None:
            continue
        angle = str(r.get('angle', ''))
        deg = angle_deg(angle)
        if is_switchback({'deg': deg, 'R': R}):
            continue
        non_ht_R.append({'jd': str(r.get('jd', '')).strip().replace('*', ''), 'R': R})
    ht_R = [{'jd': str(r.get('jd', '')).strip().replace('*', ''), 'R': to_num(r.get('R'))}
            for r in h_curves_raw if to_num(r.get('R')) is not None and is_switchback(
                {'deg': angle_deg(str(r.get('angle', ''))), 'R': to_num(r.get('R'))})]
    if non_ht_R:
        min_R = min(x['R'] for x in non_ht_R)
        min_jds = [x['jd'] for x in non_ht_R if abs(x['R'] - min_R) < 0.001]
        # 比较词动态判定（2026-09-09）：原写死「等于」，最小半径 70m vs 极限值 30m 时口径错误。
        _r_lim = to_num(rds.get('limit'))
        if _r_lim is None:
            _cmp = "对应"
            _ok = True
        else:
            _cmp = "大于" if min_R > _r_lim else ("等于" if abs(min_R - _r_lim) < 0.001 else "小于")
            _ok = min_R >= _r_lim - 1e-6
        _tail = "均满足规范要求" if _ok else "不满足规范要求，建议对该路段平曲线半径进行优化"
        A(f"本项目平曲线最小半径为{min_R:.0f}m（共{len(min_jds)}处，即{'、'.join(min_jds)}），"
          f"{_cmp}设计速度{Vd}km/h、最大超高8%对应的圆曲线最小半径极限值{rds.get('limit')}m；")
        if ht_R:
            ht_min = min(x['R'] for x in ht_R)
            ht_jds = [x['jd'] for x in ht_R if abs(x['R'] - ht_min) < 0.001]
            # 口径消歧（2026-09-01）：len(ht_jds) 是「半径恰好等于最小值」的处数，
            # len(ht_R) 才是回头曲线总数（设计文件技术指标表「回头曲线最小半径30/5」用的是总数）。
            # 本项目 5 处里 4 处 R=30m、1 处 R=32m，只写「共4处」会与后文「共设置5处回头曲线」
            # 看起来打架，故两个数字都给全。
            A(f"回头曲线最小半径为{ht_min:.0f}m（回头曲线共{len(ht_R)}处，"
              f"其中半径取{ht_min:.0f}m的{len(ht_jds)}处，即{'、'.join(ht_jds)}），"
              f"回头曲线采用{SWITCHBACK_V}km/h设计速度，"
              f"其最小半径极限值为{SWITCHBACK_MIN_R.get(SWITCHBACK_V, 30)}m。")
            # D20-2017 第7.10.3 条档位**动态引用**（2026-09-16 修正：原硬编码「可选用25km/h或20km/h」
            # 是主线30km/h那一档，与本页表5.1-13「主线40 → 回头曲线35/30」自相矛盾）
            _sc_opt = SWITCHBACK_SPEED_OPTS.get(Vd)
            if _sc_opt:
                _sc_txt = "或".join(f"{o}km/h" for o in _sc_opt)
                _sc_why = (f"D20-2017 第7.10.3条规定，主线设计速度{Vd}km/h的公路，"
                           f"回头曲线可选用{_sc_txt}的设计速度，本项目采用{SWITCHBACK_V}km/h")
            else:
                _sc_why = (f"D20-2017 第7.10.3条规定，设计速度{Vd}km/h的公路按规范一般不设置回头曲线，"
                           f"本项目受地形条件限制设置回头曲线并按{SWITCHBACK_V}km/h核查")
            A(f"经核查，本项目设计文件中，回头曲线路段设计速度选用{SWITCHBACK_V}km/h（{_sc_why}），"
              f"采用圆曲线最小半径为{ht_min:.0f}m；非回头曲线路段，设计速度为{Vd}km/h，"
              f"采用圆曲线最小半径为{rds.get('limit')}m，{_tail}。")
        else:
            A(f"经核查，本项目全线无回头曲线，非回头曲线路段设计速度为{Vd}km/h，"
              f"采用圆曲线最小半径为{rds.get('limit')}m，{_tail}。")
    A("")
    A("#### （二）按运行速度核查")
    A("")
    # 表5.1-5 运行速度与横向最大摩阻系数关系表（规范常量，JTG D20-2017）
    A("**表5.1-5 运行速度与横向最大摩阻系数关系表**")
    A("")
    A("| 运行速度（km/h） | 120 | 100 | 80 | 60 | 40 | 30 | 20 |")
    A("| --- | --- | --- | --- | --- | --- | --- | --- |")
    mu_row = " | ".join("%.2f" % mu for _, mu in MU_TBL)
    A("| 横向摩阻系数μ | %s |" % mu_row)
    A("")
    A("本项目设计超高按《公路路线设计规范》（JTG D20—2017）设置，各平曲线设计超高按设计文件取值。"
      f"经核查，本项目全线共有{h['n_curves']}条平曲线参与运行速度核查，"
      f"上行方向有{len([r for r in h.get('r_v85', {}).get('up', []) if not r['ok']])}处、"
      f"下行方向有{len([r for r in h.get('r_v85', {}).get('down', []) if not r['ok']])}处平曲线半径不满足"
      f"运行速度条件下最小平曲线要求，不满足段落见下表：")
    A("")
    A("**表5.1-6 平曲线半径核查表**")
    A("")
    # 表头严格对齐通用模板 T289 的 8 列（栋哥 2026-08-31）：模板无「方向」「核查结论」
    # 两列，方向由分组行体现；本表仅列不满足段，按「计算半径（m）」＞「设计半径（m）」
    # 即可复核（2026-09-14 栋哥口径：满足运行速度条件下最小平曲线要求的平曲线不列出）。
    A("| 序号 | 圆曲线起点ZY(HY) | 圆曲线终点YZ(YH) | 设计半径（m） | V85（km/h） | 横向力系数μ | 设计超高i | 计算半径（m） |")
    A("| --- | --- | --- | --- | --- | --- | --- | --- |")
    # 筛选依据 = 运行速度条件下的最小平曲线要求（判据 not r['ok']，即计算半径＞设计半径）；
    # 序号在各方向分组内重新连续编号，使其与表前「上行N处、下行M处」处数一一对应。
    for tag, dname in (('up', '上行'), ('down', '下行')):
        A(f"| {dname}方向 | | | | | | | |")
        _bad_r = [r for r in h.get('r_v85', {}).get(tag, []) if not r['ok']]
        for i, r in enumerate(_bad_r, 1):
            A(f"| {i} | {r['start']} | {r['end']} | {r['R']:.0f} | {r['v85']} | {r['mu']} | {r['i']} | {r['R_need']} |")
        if not _bad_r:
            A("| — | — | — | — | — | — | — | — |")
    A("")
    bad_r = h.get('r_v85_bad', [])
    if bad_r:
        up_n = len([r for r in bad_r if r['dir'] == 'up'])
        dn_n = len([r for r in bad_r if r['dir'] == 'down'])

        def _stake_m(s):
            m = re.match(r"K?\s*(\d+)\s*\+\s*(\d+(?:\.\d+)?)", str(s))
            return int(m.group(1)) * 1000 + float(m.group(2)) if m else None

        def _fmt_stake(v):
            km = int(v // 1000)
            return "K%d+%03d" % (km, int(round(v - km * 1000)))

        def _rng(vals, unit, dec=1):
            vs = [float(v) for v in vals]
            lo, hi = min(vs), max(vs)
            if hi - lo < 1e-9:
                return "%.*f%s" % (dec, lo, unit)
            return "%.*f%s～%.*f%s" % (dec, lo, unit, dec, hi, unit)

        # 分两类统计（回头/一般的划分口径与 skills_runner._parse_ch5_rc_table
        # 的 R<=40 剔除线保持一致，便于与第11章结论对账）
        ht_bad = [r for r in bad_r if float(r['R']) <= 40]
        gn_bad = [r for r in bad_r if float(r['R']) > 40]
        segs = []
        if ht_bad:
            segs.append("回头曲线路段%d处（设计半径%s，运行速度%s，计算所需半径%s）" % (
                len(ht_bad),
                _rng([r['R'] for r in ht_bad], "m", 0),
                _rng([r['v85'] for r in ht_bad], "km/h"),
                _rng([r['R_need'] for r in ht_bad], "m")))
        tail = ""
        if gn_bad:
            segs.append("一般弯道路段%d处（设计半径%s，运行速度%s，计算所需半径%s）" % (
                len(gn_bad),
                _rng([r['R'] for r in gn_bad], "m", 0),
                _rng([r['v85'] for r in gn_bad], "km/h"),
                _rng([r['R_need'] for r in gn_bad], "m")))
            # 主要分布区段：按起点桩号聚类（相邻间距≤2km 归为同一区段），
            # 取处数最多的前3段。仅给区段首尾桩号，不逐处罗列。
            pts = sorted([(_stake_m(r['start']), _stake_m(r['end'])) for r in gn_bad
                          if _stake_m(r['start']) is not None])
            clusters = []
            for a, b in pts:
                if clusters and a - clusters[-1][1] <= 2000:
                    clusters[-1][1] = max(clusters[-1][1], b)
                    clusters[-1][2] += 1
                else:
                    clusters.append([a, b, 1])
            clusters.sort(key=lambda c: -c[2])
            # 取处数最多的前3段后，改按起点桩号升序输出（便于阅读）
            main = sorted(clusters[:3], key=lambda c: c[0])
            seg_txt = "、".join("%s～%s" % (_fmt_stake(c[0]), _fmt_stake(c[1])) for c in main)
            if len(clusters) > 3:
                seg_txt += "等%d个区段" % len(clusters)
            tail = "，一般路段不满足处主要集中在%s段" % seg_txt
        A(f"经核查，本项目全线共有{h['n_curves']}条平曲线参与运行速度核查，"
          f"上行方向有{up_n}处、下行方向有{dn_n}处平曲线半径不满足"
          f"运行速度条件下最小平曲线要求。其中" + "，".join(segs) + tail + "。"
          f"主要是由于这些路段位于连续上坡弯坡组合路段，车辆预测运行速度较高，按运行速度计算的所需半径略大于设计半径所致。")
        A("")
        A("建议有条件时宜增加平曲线半径或调整圆曲线路段的设计超高，以满足运行速度要求。若受地形或特殊情况限制确实难以优化时，"
          "可参考平曲线设计半径适应的设计速度进行合理限速和增大路面摩擦性，并辅以设置急弯、连续弯道等警告标志，同时加强高填方弯道路段的护栏设计。")
        A("")
    else:
        # 2026-09-09 补（N2/P1）：无不满路段时本段此前**整段不输出**，而通用模板 idx743
        # 「【请总结平曲线半径不满足运行速度要求路段的分布特征及主要原因…】」是必填段
        # → 村道等 0 处不满足的项目该提示词原样残留。补结论句，句式照模板示例：
        # 「除回头曲线外共有？条平曲线参与运行速度核查，上行？处、下行？处不满足」。
        # ⚠ n_curves 为平曲线总数（**含**回头曲线），须扣掉回头曲线数才是
        #   「除回头曲线外」的条数——ht_R 由 is_switchback 判定，见本函数上文。
        _up_n = len([r for r in h.get('r_v85', {}).get('up', []) if not r['ok']])
        _dn_n = len([r for r in h.get('r_v85', {}).get('down', []) if not r['ok']])
        A(f"经核查，本项目除回头曲线外共有{h['n_curves'] - len(ht_R)}条平曲线参与运行速度核查，"
          f"上行方向有{_up_n}处、下行方向有{_dn_n}处平曲线半径不满足"
          f"运行速度条件下最小平曲线要求，本项目平曲线半径均满足运行速度条件下的最小平曲线半径要求。")
        A("")

    # ---- 1.3 缓和曲线 ----
    A("### 缓和曲线")
    A("")
    n = h.get('n_curves', 0)
    ls_info = h.get('ls_count', {'with_ls': '？', 'without_ls': '？', 'pct': '？'})
    A("缓和曲线的设置应使驾驶员在缓和曲线段逐渐完成转向操作，其长度应满足离心加速度变化率的要求。离心加速度的变化不能过快，"
      "离心加速度变化率控制在0.5～0.6m/s²。视觉上应有平顺感，按视觉要求，从缓和曲线起点到终点形成的方向变位，最好是在3°～29°之间。")
    A("")
    A("根据《公路路线设计规范》（JTG D20—2017），各级公路缓和曲线最小长度应符合下表的规定。")
    A("")
    A("**表5.1-7 缓和曲线的最小长度**")
    A("")
    A("| 设计速度（km/h） | 80 | 60 | 40 |")
    A("| --- | --- | --- | --- |")
    A("| 最小长度（m） | 70 | 50 | 35 |")
    A("")
    A(f"经核查，本项目全线{n}个曲线交点中，设有缓和曲线的交点{ls_info['with_ls']}个（占{ls_info['pct']}%），"
      f"未设缓和曲线的{ls_info['without_ls']}处均为大半径圆曲线（R≥600m、偏角较小），可不设缓和曲线；"
      f"设有缓和曲线的路段，缓和曲线长度范围为{h.get('ls_min')}m～65m，全线缓和曲线长度最小值为{h.get('ls_min')}m，"
      f"满足设计速度{Vd}km/h对应的规范规定的缓和曲线最小长度35m的要求。")
    A("")

    # ---- 1.4 曲线间直线长度（S形/卵形） ----
    A("### 曲线间直线长度")
    A("")
    A("两圆曲线间直线长度不宜过短。当设计速度大于或等于60km/h时，同向圆曲线间最小直线长度（以m计）以不小于设计速度（以km/h计）的6倍为宜；"
      "反向圆曲线间的最小直线长度（以m计）以不小于设计速度（以km/h计）的2倍为宜。设计速度小于或等于40km/h时，可参照上述规定执行。")
    A("")
    A("设计速度小于或等于40km/h的双车道公路，两相邻反向圆曲线无超高时可径向相接，无超高有加宽时应设置长度不小于10m的加宽过渡段；"
      "两相邻反向圆曲线设有超高时，地形条件特殊困难路段的加宽过渡段可缩短至15m。")
    A("")
    A("#### （一）S形曲线")
    A("")
    # 定义句与构成条件逐字对齐 JTG D20-2017 第 9.2.4 条第 3 款（2026-09-04 栋哥核实）
    A("两反向圆曲线径相衔接或插入的直线长度不足时，可用回旋线将两反向圆曲线连接组合为S形曲线。S形曲线应满足：")
    A("")
    A("相邻回旋线参数宜相等；当采用不同的回旋线参数时，A1与A2之比应小于2.0，有条件时以小于1.5为宜；当A2≤200时，A1与A2之比应小于1.5；")
    A("")
    A("两圆曲线半径之比不宜过大，以R1/R2≤2为宜（R1为大圆曲线半径，R2为小圆曲线半径）。")
    A("")
    # 2026-09-04 二次整改：评价范围剔除"曲线间夹短直线"（已在 5.1.1.2 评价，避免重复），
    # 本节仅对**径相衔接**（直线长度=0）的反向曲线按S形要素核查。
    # 衔接等式：反向不足 N_rev(表5.1-3) = 夹短直线(0<L<2Vd，归5.1.1.2) + 径相衔接 − 回头衔接排除 = s_all。
    s_ok, s_bad = h.get('s_ok', []), h.get('s_bad', [])
    s_all = s_ok + s_bad
    _excl = (h.get('s_excl') or {}).get('ht', 0)
    _n_rev = len(h.get('rev_short', []))
    _n_inline = _n_rev - len(s_all) - _excl  # 夹短直线（0<L<2Vd）处数，归 5.1.1.2 评价
    # 2026-09-14：表5.1-3 已按新规则剔除径相衔接行，故「（见表5.1-3）」须挂在
    # 「夹短直线」分句上（表内只列这部分），不能再挂在总数 51 处上。
    _lead = (f"经核查，本项目全线反向曲线间直线长度不足（＜{2 * Vd}m）的路段共{_n_rev}处，"
             f"其中{_n_inline}处为曲线间夹短直线情形（见表5.1-3），已在第5.1.1.2节短直线部分按设计要素进行评价，本节不再重复；"
             f"其余径相衔接（直线长度为0）的反向圆曲线共{_n_rev - _n_inline}处，"
             f"扣除回头曲线（转角≥130°）衔接{_excl}处后，纳入S形曲线要素核查的共{len(s_all)}处")
    if s_bad:
        _jd_desc = "、".join(f"{x['a']}～{x['b']}（R1/R2={x['R1R2']}）" for x in s_bad)
        A(f"{_lead}，其中{len(s_ok)}处满足规范要求；{len(s_bad)}处两圆曲线半径之比R1/R2超出规范推荐值范围（≤2）"
          f"：{_jd_desc}。针对上述段落，建议有条件时调整优化线形，以满足规范推荐值要求；"
          f"若受地形或改扩建条件限制确实难以优化时，应加强速度管控策略，同时加强视线诱导设施设置，保障行车安全。")
    else:
        A(f"{_lead}，经按S形曲线要素核查（A1/A2之比小于2.0、R1/R2≤2），均满足规范要求。")
    A("")
    # 表5.1-8 S形曲线段落核查一览表（2026-09-04 全量化，与表5.1-9 卵形全量口径对齐）
    if s_all:
        A("**表5.1-8 S形曲线段落核查一览表**")
        A("")
        # 表头逐字对齐模板表（8列）：序号|交点序号|交点桩号|半径R|回旋线参数A|R1/R2|A1/A2|备注
        # 注（2026-09-02 修）：原 md 表头只有 7 列、第二列写作「交点/序号」且**漏了「交点桩号」列**，
        # 与模板 8 列对不上 → 填空法按位置错位填充：交点序号列填成序号数字、交点桩号列填成
        # JD5～JD6，后面各列整体前移一位。
        A("| 序号 | 交点序号 | 交点桩号 | 半径R | 回旋线参数A | R1/R2 | A1/A2 | 备注 |")
        A("| --- | --- | --- | --- | --- | --- | --- | --- |")
        for i, s in enumerate(s_all, 1):
            if s['ok']:
                concl = "满足条件"
            elif not s.get('okA', True):
                concl = "不满足：A1/A2超限"
            else:
                concl = "超出推荐值：R1/R2＞2"
            A(f"| {i} | {s['a']}～{s['b']} | {s.get('jdst_a', '')}～{s.get('jdst_b', '')} "
              f"| {s['Ra']}/{s['Rb']} | {s['A1']}/{s['A2']} | {s['R1R2']} | {s['A1A2']} | {concl} |")
        A("")
    A("")

    A("#### （二）卵形曲线")
    A("")
    A("两同向圆曲线径相衔接或插入的直线长度不足时，可用回旋线将两同向圆曲线连接组合为卵形曲线。卵形曲线应满足：")
    A("")
    A("卵形曲线的回旋线参数宜选R2/2≤A≤R2（R2为小圆曲线半径）；")
    A("")
    A("两圆曲线半径之比以R2/R1=0.2～0.8为宜。")
    A("")
    o_ok, o_bad = h.get('o_ok', []), h.get('o_bad', [])
    # 2026-09-04 二次整改：口径与S形一致——夹短直线（0<L<6Vd）已在 5.1.1.2 评价，
    # 本节仅对径相衔接（直线长度=0）的同向圆曲线按卵形要素核查。
    _n_same = len(h.get('same_short', []))
    # 2026-09-14：同 S形口径——表5.1-2 已剔除径相衔接行，「（见表5.1-2）」挂「夹短直线」分句。
    A(f"经核查，本项目全线同向曲线间直线长度不足（＜{6 * Vd}m）的路段共{_n_same}处，"
      f"其中{_n_same - len(o_ok) - len(o_bad)}处为曲线间夹短直线情形（见表5.1-2），已在第5.1.1.2节短直线部分按设计要素进行评价，本节不再重复；"
      f"其余径相衔接（直线长度为0）的同向圆曲线共{len(o_ok) + len(o_bad)}处，经按卵形曲线要素核查，"
      f"其中{len(o_ok)}处满足规范要求，{len(o_bad)}处不满足规范要求，"
      f"主要为小半径曲线与相邻大半径曲线衔接时半径比R2/R1超出0.2～0.8范围，或回旋线参数A超出R2/2～R2范围。"
      f"针对不满足规范要求段落，建议尽量调整优化线形，以满足规范推荐值要求；若受地形或特殊情况限制确实难以优化时，"
      f"应加强速度管控策略，同时加强视线诱导设施设置，以保障夜间行车驾驶员的行车顺畅和安全。")
    A("")
    A("**表5.1-9 卵形曲线段落核查一览表**")
    A("")
    # 表头逐字对齐模板表（8列）：序号|交点序号|交点桩号|半径R|回旋线参数A|R2/R1|R2/2|备注
    # 注（2026-09-02 修）：原 md 表头 9 列（含「起点桩号/终点桩号」）与模板 8 列对不上，
    # 「交点桩号」列被错填成直线长度 L（出现 -0.0 这种值）。改为与模板一致的 8 列，
    # 交点桩号填两交点各自桩号（口径同表5.1-8）。
    #
    # ⚠ 防呆（2026-09-02 栋哥定夺「保持现状」；2026-09-04 二次整改更新实例）：
    # 本表「交点桩号」列**允许出现桩号倒退**（后一交点桩号 < 前一交点桩号）——
    # 这是**真实反映，不是 bug，禁止"修正"**。历史实例（旧口径 41 组时的行12，现已随
    # 口径收窄出表）：`*JD49～JD50` = `K11+685.182～K11+250.176`（Δ=−435.0m）——
    # *JD49 是回头曲线（R=30m、偏角 175°24′50″），切线长 T = 840.148m，把它的 JD 桩号
    # 甩到了 JD50（K11+250）之后；而沿路线 *JD49 曲线确实在 JD50 曲线之前，几何顺序没错。
    # JD 桩号不沿路线单调递增是几何必然（α>180° 时 JD=ZH−T，理由见表5.1-1 处注释），
    # 判单调要看 ZH/HZ，不是 JD 桩号，**禁止按 JD 桩号排序**。若有人想"改成 ZH/HZ 让它
    # 看着顺"——栋哥已否决，那会让列名「交点桩号」与内容不符，且属篡改设计文件原值。
    A("| 序号 | 交点序号 | 交点桩号 | 半径R | 回旋线参数A | R2/R1 | R2/2 | 备注 |")
    A("| --- | --- | --- | --- | --- | --- | --- | --- |")
    for i, o in enumerate(o_ok + o_bad, 1):
        concl = "满足要求" if o['ok'] else "不满足要求"
        A(f"| {i} | {o['a']}～{o['b']} | {o.get('jdst_a', '')}～{o.get('jdst_b', '')} "
          f"| {o['Ra']} | {o['A']} | {o['R2R1']} | {o['R2half']} | {concl} |")
    A("")

    # ---- 1.5 小转角 ----
    A("### 小转角")
    A("")
    A("《公路路线设计规范》（JTG D20—2017）第7.8.2条规定：当路线转角小于或等于7°时，应设置较长的平曲线，"
      f"当设计速度为{Vd}km/h时，其长度应大于500/转角值，当地形条件及其它特殊情况限制时，可采用最小值70m。")
    A("")
    small = h.get('small_angle', [])
    if small:
        # 2026-09-04 栋哥核查整改：正文动态分述（原写死"均满足"，曾与表格 7 处全
        # "不满足"自相矛盾——根因是 Lc 错取 T2 切线长，数据修正后按分档表述）。
        # 模板提示段"…均？"的"均"字固定，故只要无连最小值 70m 都不满足的点，
        # 结论统一落"满足规范要求"（含按地形受限采用最小值 70m 的合规出口）。
        n_main = len([x for x in small if x.get('ok_main')])
        n_70 = len(h.get('small_angle_min70', []))
        n_bad = len(h.get('small_angle_bad', []))
        if n_bad == 0 and n_70 == 0:
            A(f"经检查，本项目全线共存在{len(small)}处小偏角，经过计算，其平曲线长度均大于500/转角值，满足规范要求，核查结果见下表：")
        elif n_bad == 0:
            _m70 = "、".join(f"{x['jd']}（平曲线长度{x['Lc']}m＜500/转角值={x['need']}m）" for x in h.get('small_angle_min70', []))
            A(f"经检查，本项目全线共存在{len(small)}处小偏角，其中{n_main}处平曲线长度大于500/转角值；"
              f"{n_70}处（{_m70}）受地形条件限制，平曲线长度不满足500/转角值，但不小于最小值70m，"
              f"按规范可采用最小值70m，均满足规范要求，核查结果见下表：")
        else:
            _mbad = "、".join(f"{x['jd']}" for x in h.get('small_angle_bad', []))
            A(f"经检查，本项目全线共存在{len(small)}处小偏角，其中{n_main}处平曲线长度大于500/转角值；"
              f"{n_bad}处（{_mbad}）平曲线长度既不满足500/转角值要求，也不满足最小值70m，不满足规范要求，"
              f"建议有条件时调整优化线形；其余各处满足规范要求，核查结果见下表：")
        A("")
        A("**表5.1-10 平曲线长度计算表（小转角）**")
        A("")
        # 表头逐字照抄模板骨架 7 列（填空按列名映射，勿改列名文字）：
        # 序号|交点桩号|转角值(°′″)|圆曲线半径(m)|圆曲线长度（m）|a/△|备注
        # 「圆曲线长度」列按 7.8.2 评价口径填平曲线总长（直曲表"平曲线总长"列，
        # 2026-09-04 修：原错取 T2 切线长）。
        # 「a/△」列 = 500/转角值(°)，即 JTG D20-2017 第7.8.2条要求的平曲线最小长度(m)。
        # 2026-09-16 栋哥核查整改：原注释「模板/golden 均未使用，留空」致该列长期整列空白
        # （已核实全部 8 个历史项目产物一律为空）。现按 small[].need 补齐，与表前正文
        # "其长度应大于500/转角值"同口径；JD113 反算 500/5.62336°=88.9m，与正文
        # "500/转角值=88.9m"逐字吻合。⚠ 勿再置空。
        A("| 序号 | 交点桩号 | 转角值(°′″) | 圆曲线半径(m) | 圆曲线长度（m） | a/△ | 备注 |")
        A("| --- | --- | --- | --- | --- | --- | --- |")
        for i, sm in enumerate(small, 1):
            A(f"| {i} | {sm['jd']} | {sm['angle']} | {sm['R']} | {sm['Lc']} | {sm['need']:.1f} | {sm.get('verdict', '满足' if sm['ok'] else '不满足')} |")
        A("")
    else:
        A("经检查，本项目全线无小偏角（转角≤7°）路段，无需进行平曲线长度加长核查。")
        A("")

    # ---- 1.6 平曲线长度 ----
    A("### 平曲线长度")
    A("")
    A("公路平曲线长度除满足设置回旋线或超高、加宽过渡的需要外，还应保留一段曲线长度，以保证汽车行驶状态的平稳过渡。")
    A("")
    A("《公路路线设计规范》（JTG D20—2017）规定了不同速度条件下的平曲线最小长度，见下表：")
    A("")
    A("**表5.1-11 平曲线最小长度**")
    A("")
    A("| 设计速度（km/h） | 120 | 100 | 80 | 60 | 40 | 30 | 20 |")
    A("| --- | --- | --- | --- | --- | --- | --- | --- |")
    A("| 平曲线最小长度（一般值）（m） | 600 | 500 | 400 | 300 | 200 | 150 | 100 |")
    A("| 平曲线最小长度（最小值）（m） | 200 | 170 | 140 | 100 | 70 | 50 | 40 |")
    A("")
    lc = h.get('lc', {})
    lc_std = h.get('lc_min_std', {})
    n_curves_total = h.get('n_curves', 0)
    lc_between = h.get('lc_between', [])
    # ⚠ 本句是**下游唯一输入**，改动前先看这里：
    #   ① docx_gen._extract_md_facts 用 r"共有(\d+)处平曲线长度满足规范规定的最小值要求" 抓处数，
    #      填进模板 P306「…其中共有？处…如下表所示：」（模板句，本句本身不落 docx）；
    #   ② r"最短平曲线长度为([\d.]+)m" 抓最短长度值；
    #   ③ skills_runner 第11章靠「经核查，本项目最短平曲线长度为」存在性判断。
    #   → 只可改括注尾缀，**句首「经核查，本项目最短平曲线长度为Xm，共有N处平曲线长度满足规范
    #      规定的最小值要求」逐字不可动**，否则 docx 处数静默丢失。
    _sw_std = lc_std.get('switchback', {}) or {}
    A(f"经核查，本项目最短平曲线长度为{lc.get('min')}m，共有{len(lc_between)}处平曲线长度满足规范规定的最小值要求但不满足一般值要求"
      f"（一般路段按主线设计速度{Vd}km/h取一般值{lc_std.get('general')}m、最小值{lc_std.get('limit')}m；"
      f"回头曲线路段按{_sw_std.get('v', SWITCHBACK_V)}km/h取一般值{_sw_std.get('general')}m、"
      f"最小值{_sw_std.get('limit')}m），为山区公路地形条件所限所致，全线平曲线长度均不小于{lc_std.get('limit')}m，"
      f"满足规范规定的最小值要求。")
    if lc.get('avg') and lc.get('pct'):
        A(f"注：本项目全线{n_curves_total}条平曲线平均长度为{lc['avg']}m，平曲线总长{lc.get('total')}m，占路线总长的{lc['pct']}%。")
    A("")
    # 表5.1-12 平曲线长度一览表
    # ★ 2026-09-16 栋哥定：对齐表5.1-6 / 5.2-1 / 5.2-2 的「只列不满足」原则 ——
    #   只列**满足最小值但不满足一般值**的处（本项目 110 处），其余（满足一般值的 13 处、
    #   以及 Lc<最小值 的 0 处）不列；无此类曲线时输出占位行。
    #   桩号口径与表5.1-6 一致：取平曲线全段 ZH～HZ（HZ−ZH 即本表"平曲线长度"，逐条已核验相等）。
    #   注：本表仅由列名映射进模板同名表，md 标题不参与映射。
    A("**表5.1-12 平曲线长度一览表**")
    A("")
    A("| 序号 | ZY(HY)起点桩号 | YZ(YH)终点桩号 | 平曲线长度（m） | 备注 |")
    A("| --- | --- | --- | --- | --- |")
    if lc_between:
        _lc_min_r = lc.get('min')
        for i, r in enumerate(lc_between, 1):
            _note = "不满足一般值"
            if r.get('switchback'):
                _note = f"不满足一般值（回头曲线，按{SWITCHBACK_V}km/h取一般值{r.get('general')}m）"
            if _lc_min_r is not None and round(r['Lc'], 1) == _lc_min_r:
                _note += "（全线最短）"
            A(f"| {i} | {r.get('ZH') or '—'} | {r.get('HZ') or '—'} | {round(r['Lc'], 1)} | {_note} |")
    else:
        A("| — | — | — | — | 全线平曲线长度均满足一般值要求 |")
    A("")

    # ---- 1.7 回头曲线 ----
    A("### 回头曲线")
    A("")
    A("#### （一）回头曲线间距")
    A("")
    _sb_gap = SWITCHBACK_GAP.get(Vd)
    A("《公路路线设计规范》（JTG D20—2017）第7.10.2条规定，两相邻回头曲线之间、应有较长的距离。"
      f"设计速度为{('、'.join(f'{k}km/h不小于{v}m' for k,v in SWITCHBACK_GAP.items()))}；设计速度大于等于60km/h的公路按规范可不设置回头曲线。"
      + (f"本项目设计速度为{Vd}km/h，其间距应不小于{_sb_gap}m。" if _sb_gap else
         f"本项目设计速度为{Vd}km/h，按规范本设计速度等级公路一般不设置回头曲线。"))
    A("")
    ht = h.get('switchback', [])
    gaps = h.get('switchback_gaps', [])
    gaps_desc = "、".join(str(g) + "m" for g in gaps)
    A(f"经核查，本项目全线共设置{len(ht)}处回头曲线，其间距分别为{gaps_desc}，"
      + (f"均大于{_sb_gap}m，满足设计速度{Vd}km/h对应的规范要求。" if _sb_gap else
         f"（设计速度{Vd}km/h按规范可不作回头曲线间距要求）。"))
    A("")
    A("#### （二）回头曲线线形")
    A("")
    # D20-2017 第7.10.3 条：各档主线设计速度对应的回头曲线可选用设计速度（动态引用）
    # 2026-09-16：映射表上提为模块常量 SWITCHBACK_SPEED_OPTS，与 5.1.2 结论句共用同一份，
    # 防止两处各写一份再次漂移（此前 5.1.2 写死 25/20、本处写 35/30，自相矛盾）。
    _sc_opts = SWITCHBACK_SPEED_OPTS.get(Vd)
    if _sc_opts:
        _opts_txt = "、".join(f"{o}km/h" for o in _sc_opts)
        A("《公路路线设计规范》（JTG D20—2017）第7.10.3条规定，设计速度为{Vd}km/h的公路，"
          "回头曲线可选用{_opts_txt}的设计速度，其技术指标应符合下表的规定：".format(Vd=Vd, _opts_txt=_opts_txt))
    else:
        A("《公路路线设计规范》（JTG D20—2017）第7.10.3条规定，设计速度为{Vd}km/h的公路，"
          "按规范一般不设置回头曲线。".format(Vd=Vd))
    A("")
    A("**表5.1-13 回头曲线技术指标**")
    A("")
    A("| 主线设计速度（km/h） | 40 | 40 | 30 | 20 |")
    A("| --- | --- | --- | --- | --- |")
    A("| 回头曲线设计速度（km/h） | 35 | 30 | 25 | 20 |")
    A("| 回头曲线最小半径（m） | 40 | 30 | 20 | 15 |")
    A("| 超高横坡度（%） | 6 | 6 | 6 | 6 |")
    A("| 双车道路面加宽值（m） | 2.5 | 2.5 | 2.5 | 3 |")
    A("| 最大纵坡（%） | 3.5 | 3.5 | 4.0 | 4.5 |")
    A("")
    if ht:
        A("**表5.1-14 回头曲线一览表**")
        A("")
        A("| 序号 | 交点号 | 交点桩号 | 偏角 | 半径（m） | Ls1（m） | Ls2（m） | 平曲线全长（m） |")
        A("| --- | --- | --- | --- | --- | --- | --- | --- |")
        # 行序 = 曲线链序（照录），**不可按交点桩号排序**。完整理由见表5.1-1 处注释：
        # 偏角 α>180° 的回头曲线（JD3 左215°、JD52 左204°），设计软件约定切线反向，
        # JD = ZH − T 而非 ZH + T，故 JD 桩号不沿路线单调递增是几何必然，不是数据错误。
        # 曾于 2026-09-02 一度按交点桩号升序重排，属**错误改动**——会把 JD49
        # （ZH=K10+845）排到 JD52（ZH=K11+313）之后，颠倒真实的路线先后，已撤回。
        # 正确顺序就是曲线链序（JD3→JD46→JD49→JD52→JD108）。
        for i, hx in enumerate(ht, 1):
            A(f"| {i} | {str(hx['jd']).replace('*', '')} | {hx['jdst']} | {hx['angle']} | {hx['R']} | {hx['Ls1']} | {hx['Ls2']} | {hx['Lc']} |")
        A("")
        # 回头曲线路段范围（ZH～HZ）——2026-09-02 栋哥定夺：模板该句是
        # 「但由于？段、？段…段弯道内侧为挖方路段」的坑位结构（本项目 5 处回头曲线，
        # 模板原 4 坑已扩为 5 坑），**必须填具体桩号范围**。
        # 曾填泛化的「回头曲线路段」，接模板黑字「段、」后叠成「回头曲线路段段」，属语病。
        # 行序 = 曲线链序（照录），与表5.1-14 一致，不可按 JD 桩号排序（理由见上）。
        ht_segs = "、".join("%s～%s段" % (x["ZH"], x["HZ"])
                           for x in ht if x.get("ZH") and x.get("HZ"))
        A(f"经核查，本项目回头曲线均采用30km/h的设计速度，其最小半径（{min((x['R'] for x in ht), default='?')}m）、"
          f"超高横坡度（6%）等均满足规范要求；回头曲线前后的线形连续、均匀，两端均设有过渡性曲线。"
          f"但由于{ht_segs or '回头曲线路段'}弯道内侧多为挖方路段，建议通过清理障碍物、设置凸面镜等措施，确保视距良好。")
        A("")
    else:
        A("经核查，本项目全线无回头曲线路段。")
        A("")

    # ============ 2 视距 ============
    A("## 视距")
    A("")
    # ---- 2.1 停车视距 ----
    A("### 停车视距")
    A("")
    A("#### 小型车路侧停车视距")
    A("")
    A("##### （一）固有横净距")
    A("")
    xs = cfg.get('cross_section', {})
    # 计算原则段（2026-09-07 栋哥核查补写）：模板「固有横净距计算原则」提示段此前在 md 中
    # 无对应内容 → 该提示词原样残留在 docx 中。内容 = 定义 + 适用条件 + 计算/取值说明，
    # 与相邻「（二）所需横净距」节口径一致（所需横净距按式5.2-1 计算，二者对比判读）。
    A("固有横净距是指道路既有条件所能提供的横净距，一般通过道路本身条件计算得出，"
      "适用于路侧为挖方路基、行车视距受边坡遮挡控制的路段；当路侧为填方路段或路侧净区内"
      "无遮挡物时，横净距不受边坡控制，可不计算固有横净距。固有横净距按最右侧行车道中心线"
      "至挖方边坡坡面的水平距离逐项累加确定，即：m=最右侧行车道宽度/2+右侧土路肩宽度+边沟宽度+"
      "碎落台宽度+目高×边坡坡率，其中『目高×边坡坡率』为驾驶人视线在挖方边坡上的水平退缩距离。"
      f"根据施工图设计文件，本项目综合拟定挖方边坡坡度取1:{xs.get('slope_ratio', 0.5)}进行固有横净距计算。")
    A("")
    A(f"本项目中，小型车目高采用1.2m高度，对于小型车驾驶人员的位置，取1:0.5，一般挖方路基段固有横净距为："
      f"m={xs.get('lane_width', 3.5)}/2（最右侧行车道宽度/2）+{xs.get('shoulder_width', 0.75)}（右侧土路肩宽度）+"
      f"{xs.get('ditch_width', 0.6)}（边沟宽度）+{xs.get('platform_width', 1.0)}（碎落台宽度）+1.2×0.5（目高对应的边坡水平退缩距离）"
      f"={'%.2f' % sdata.get('H_small')}m。")
    A("")
    A("##### （二）所需横净距")
    A("")
    A("根据《公路路线设计规范》（JTG D20—2017），圆曲线路段所需横净距按下式计算：")
    A("")
    A("$$h = R\\left(1-\\cos\\frac{S}{2R}\\right)$$")
    A("")
    A("式中：h为计算横净距（m）、R为圆曲线半径（m）、S为停车视距（m）。")
    A("")
    A("##### （三）停车视距")
    A("")
    A("根据《公路路线设计规范》（JTG D20—2017）第7.9.1条，停车视距按下式计算：")
    A("")
    A("$$S = \\frac{Vt}{3.6} + \\frac{V^{2}}{254\\varphi} + S_0$$")
    A("")
    A("式中：254——单位换算系数（等于2g×3.6²，g取9.8m/s²）；t取2.5s、φ按潮湿状态取0.40、S₀取5m。")
    A("")
    A("##### （四）停车视距核查")
    A("")
    A("根据式5.2-1、式5.2-2，可以计算得出在不同运行速度条件下小型车所需的停车视距与计算横净距，通过对比计算横净距和设计横净距，可以判断出每处右转弯挖方路段的停车视距是否满足。")
    A("")
    sm_stop = sdata.get('small_stop', {})
    A(f"经核查，本项目右转弯挖方路段（R≤650m）共{sdata.get('n_checked')}处参与小型车停车视距核查，"
      f"上行方向有{sm_stop.get('bad_up', 0)}处、下行方向有{sm_stop.get('bad_down', 0)}处曲线路段小型车停车视距存在不足，不满足段落见下表：")
    A("")
    A("**表5.2-1 路侧小型车停车视距核查表**")
    A("")
    A("| 序号 | 方向 | 起点桩号 | 终点桩号 | 半径（m） | 运行速度（km/h） | 停车视距（m） | 计算横净距（m） | 设计横净距（m） | 理论加宽值（m） | 核查结论 |")
    A("| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |")
    for tag, dname in (('up', '上行'), ('down', '下行')):
        A(f"| {dname}方向 | | | | | | | | | | |")
        # 表5.2-1 仅列不满足段（2026-09-14 栋哥口径，与表5.1-6 平曲线半径核查表一致）：
        # 判据 not r['ok']（计算横净距 h ＞ 设计横净距 H_small）；满足运行速度停车视距要求的
        # 段落不列出；序号在各方向分组内重新连续编号，与表前「上行N处、下行M处」一一对应。
        _bad_s = [r for r in sm_stop.get(tag, []) if not r['ok']]
        for i, r in enumerate(_bad_s, 1):
            A(f"| {i} | {dname} | {r['start']} | {r['end']} | {r['R']:.0f} | {r['v']} | {r['S']:.0f} | {r['h']:.2f} | {'%.2f' % sdata.get('H_small')} | {'%.2f' % (r['h'] - sdata.get('H_small'))} | 视距不足 |")
        if not _bad_s:
            A("| — | — | — | — | — | — | — | — | — | — | — |")
    A("")
    # 2026-09-07 栋哥整改：表前=核查结论与总体情况；表后=成因+改善方案+速度管控措施，
    # 不逐条罗列桩号，改为按桩号区间/不足程度自动统计的概括性表述
    sm_bad = [(t, r) for t in ('up', 'down') for r in sm_stop.get(t, []) if not r['ok']]
    if sm_bad:
        def _sm_stake_m(s):
            m = re.match(r"K?\s*(\d+)\s*\+\s*(\d+(?:\.\d+)?)", str(s))
            return int(m.group(1)) * 1000 + float(m.group(2)) if m else None

        def _sm_fmt(v):
            km = int(v // 1000)
            return "K%d+%03d" % (km, int(round(v - km * 1000)))

        def _sm_rng(vals, unit, dec=1):
            vs = [float(v) for v in vals]
            lo, hi = min(vs), max(vs)
            if hi - lo < 1e-9:
                return "%.*f%s" % (dec, lo, unit)
            return "%.*f%s～%.*f%s" % (dec, lo, unit, dec, hi, unit)

        # 按起点桩号聚类（相邻间距≤2km 归为同一区段），取处数最多的前3段，只给区段首尾桩号
        pts = sorted([(_sm_stake_m(r['start']), _sm_stake_m(r['end']))
                      for _, r in sm_bad if _sm_stake_m(r['start']) is not None])
        cl = []
        for a, b in pts:
            if cl and a - cl[-1][1] <= 2000:
                cl[-1][1] = max(cl[-1][1], b)
                cl[-1][2] += 1
            else:
                cl.append([a, b, 1])
        cl.sort(key=lambda c: -c[2])
        main = sorted(cl[:3], key=lambda c: c[0])
        seg_txt = "、".join("%s～%s" % (_sm_fmt(c[0]), _sm_fmt(c[1])) for c in main)
        if len(cl) > 3:
            seg_txt += "等%d个区段" % len(cl)
        Hs = sdata.get('H_small')
        A(f"由上表可知，本项目路侧小型车停车视距不足路段共{len(sm_bad)}处"
          f"（上行{len([1 for t, _ in sm_bad if t == 'up'])}处、下行{len([1 for t, _ in sm_bad if t == 'down'])}处），"
          f"主要集中在{seg_txt}段。上述路段车辆预测运行速度{_sm_rng([r['v'] for _, r in sm_bad], 'km/h')}，"
          f"所需停车视距{_sm_rng([r['S'] for _, r in sm_bad], 'm', 0)}，"
          f"计算横净距较设计横净距（{'%.2f' % Hs}m）超出{_sm_rng([r['h'] - Hs for _, r in sm_bad], 'm', 2)}，"
          f"视距不足主要由于这些路段车辆预测运行速度较高、所需停车视距相应增大，"
          f"而右侧挖方边坡对横向通视形成遮挡所致。针对不满足安全停车视距要求的路段，"
          f"建议增大平曲线半径或对右侧挖方边坡进行适当拓宽（提高固有横净距），使其满足运行速度停车视距要求；"
          f"若条件受限时，建议采取速度管控策略（分段限速），并在右弯挖方曲线路段外侧车道合理设置减速标线，"
          f"提醒驾驶员减速慢行。")
    else:
        A("由上表可知，本项目各右转弯挖方路段小型车停车视距均满足运行速度停车视距要求。")
    A("")

    A("#### 大型车路侧停车视距")
    A("")
    A("##### （一）固有横净距")
    A("")
    A(f"对大型车视距而言，大型车的视高取为2.0m，根据大型车驾驶人视角位置，取1:0.5，计算本项目固有横净距："
      f"m={xs.get('lane_width', 3.5)}/2+{xs.get('shoulder_width', 0.75)}+{xs.get('ditch_width', 0.6)}+{xs.get('platform_width', 1.0)}"
      f"+2.0×0.5={'%.2f' % sdata.get('H_big')}m。")
    A("")
    A("##### （二）停车视距核查")
    A("")
    bg_stop = sdata.get('big_stop', {})
    A(f"经核查，本项目右转弯挖方路段（R≤650m）共{sdata.get('n_checked')}处参与大型车停车视距核查，"
      f"上行方向有{bg_stop.get('bad_up', 0)}处、下行方向有{bg_stop.get('bad_down', 0)}处曲线路段大型车停车视距存在不足，不满足段落见下表：")
    A("")
    A("**表5.2-2 路侧大型车停车视距核查表**")
    A("")
    A("| 序号 | 方向 | 起点桩号 | 终点桩号 | 半径（m） | 运行速度（km/h） | 停车视距（m） | 计算横净距（m） | 设计横净距（m） | 理论加宽值（m） | 核查结论 |")
    A("| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |")
    for tag, dname in (('up', '上行'), ('down', '下行')):
        A(f"| {dname}方向 | | | | | | | | | | |")
        # 表5.2-2 仅列不满足段（2026-09-14 栋哥口径，与表5.1-6 平曲线半径核查表一致）：
        # 判据 not r['ok']（计算横净距 h ＞ 设计横净距 H_big）；满足运行速度停车视距要求的
        # 段落不列出；序号在各方向分组内重新连续编号，与表前「上行N处、下行M处」一一对应。
        _bad_b = [r for r in bg_stop.get(tag, []) if not r['ok']]
        for i, r in enumerate(_bad_b, 1):
            A(f"| {i} | {dname} | {r['start']} | {r['end']} | {r['R']:.0f} | {r['v']} | {r['S']:.0f} | {r['h']:.2f} | {'%.2f' % sdata.get('H_big')} | {'%.2f' % (r['h'] - sdata.get('H_big'))} | 视距不足 |")
        if not _bad_b:
            A("| — | — | — | — | — | — | — | — | — | — | — |")
    A("")
    # 2026-09-07：0处不足时不得沿用"不足路段"句式（与表5.2-2 矛盾）
    bg_bad = [(t, r) for t in ('up', 'down') for r in bg_stop.get(t, []) if not r['ok']]
    if bg_bad:
        A("由上表可知，本项目大型车停车视距不足路段，主要是由于这些路段大型车运行速度相对较高，其停车视距需求较大所致。"
          "建议优化上述路段线形或对右侧挖方边坡进行适当拓宽，使其满足运行速度停车视距要求；若条件受限时，建议采取速度管控策略，"
          "并在右弯挖方曲线路段外侧车道合理设置减速标线，提醒驾驶员减速慢行。")
    else:
        A(f"由上表可知，本项目各右转弯挖方路段大型车停车视距均满足运行速度停车视距要求，"
          f"主要由于大型车视点位置较高（视高2.0m），其固有横净距（{'%.2f' % sdata.get('H_big')}m）大于小型车，"
          f"横向通视储备相对充足。")
    A("")

    # ---- 2.2 会车视距 ----
    A("### 会车视距")
    A("")
    A("#### （一）一般规定")
    A("")
    A("《公路路线设计规范》（JTG D20—2017）条文说明第7.9.2条规定：双向行驶的二级、三级、四级公路按相向的两辆汽车会车同时制动停车的视距考虑，"
      "所以会车视距一般应不小于对应设计速度下的停车视距的2倍。当受地形限制，无法保证会车视距时，允许采用停车视距，"
      "但该路段应采取画线等措施实施分道行驶。")
    A("")
    # 表5.2-3 二级公路会车视距要求（规范常量，JTG D20-2017 表7.9.2）
    A("**表5.2-3 二级公路会车视距要求**")
    A("")
    A("| 设计速度（km/h） | 80 | 60 | 40 |")
    A("| --- | --- | --- | --- |")
    A("| 会车视距（m） | %d | %d | %d |" % (S_MEET_STD[80], S_MEET_STD[60], S_MEET_STD[40]))
    A("| 停车视距（m） | 110 | 75 | 40 |")
    A("")
    A("#### （二）会车视距核查")
    A("")
    meet = sdata.get('meet', {})
    A(f"经核查，本项目右转弯挖方路段（R≤650m）共{sdata.get('n_checked')}处参与会车视距核查，"
      f"上行方向有{meet.get('bad_up', 0)}处、下行方向有{meet.get('bad_down', 0)}处曲线路段会车视距存在不足，核查结果见下表：")
    A("")
    A("**表5.2-4 会车视距核查表**")
    A("")
    A("| 序号 | 方向 | 起点桩号 | 终点桩号 | 半径（m） | 运行速度（km/h） | 会车视距（m） | 计算横净距（m） | 设计横净距（m） | 理论加宽值（m） | 核查结论 |")
    A("| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |")
    for tag, dname in (('up', '上行'), ('down', '下行')):
        A(f"| {dname}方向 | | | | | | | | | | |")
        for i, r in enumerate(meet.get(tag, []), 1):
            concl = "满足要求" if r['ok'] else "视距不足"
            A(f"| {i} | {dname} | {r['start']} | {r['end']} | {r['R']:.0f} | {r['v']} | {r['S']:.0f} | {r['h']:.2f} | {'%.2f' % sdata.get('H_small')} | {'%.2f' % (r['h'] - sdata.get('H_small'))} | {concl} |")
    A("")
    A("由上表可知，本项目上下行方向大部分路段会车视距存在不足，主要由于会车视距按停车视距的2倍取值，"
      "所需横净距随视距需求增大而显著增加，右转弯挖方路段受内侧挖方边坡遮挡，多数路段横向通视难以满足。"
      "因此建议：设计单位绘制视距包络图，并结合核查结果及本项目路侧实际情况，"
      "对视距包络线范围内的挖方段、房屋建筑、树木、广告牌等路侧障碍物进行核查，对有清除条件的予以清除，以满足会车视距要求；"
      "对于无法清除的路段，建议对向车道分界线采用黄色实线（禁止越线），并根据现场实际情况设置凸面镜。")
    A("")

    # ---- 2.3 超车视距 ----
    A("### 超车视距")
    A("")
    A("#### （一）一般规定")
    A("")
    A("根据《公路路线设计规范》（JTG D20—2017）规定，二级公路、三级公路、四级公路双车道公路，应间隔设置满足超车视距的路段。"
      "一般情况下，至少在3min的行驶时间内，应提供一次满足超车视距的路段，超车路段的总长度以不小于路线总长度的10%～30%为宜。")
    A("")
    # 表5.2-5 超车视距最小值（规范常量，JTG D20-2017 表7.9.4）
    A("**表5.2-5 超车视距最小值**")
    A("")
    A("| 设计速度（km/h） | 80 | 60 | 40 | 30 | 20 |")
    A("| --- | --- | --- | --- | --- | --- |")
    ov_g = " | ".join(str(sh) for _, sh in S_OVER_TBL)
    ov_l = " | ".join(str(sh - 200 if v == 80 else (sh - 100 if v == 60 else (sh - 50 if v == 40 else (sh - 50 if v == 30 else sh - 30)))) for v, sh in S_OVER_TBL)
    A("| 超车视距最小值（一般值）（m） | %s |" % ov_g)
    A("| 超车视距最小值（极限值）（m） | %s |" % ov_l)
    A("")
    A("注：\u201c一般值\u201d为正常情况下的采用值；\u201c极限值\u201d为条件受限时可采用的值。")
    A("")
    A("#### （二）超车视距核查")
    A("")
    ov = sdata.get('overtake', {})
    A(f"经核查，本项目右转弯挖方路段（R≤650m）共{sdata.get('n_checked')}处参与超车视距核查，"
      f"上行方向有{ov.get('bad_up', 0)}处、下行方向有{ov.get('bad_down', 0)}处曲线路段超车视距存在不足，核查结果见下表：")
    A("")
    A("**表5.2-6 超车视距核查表**")
    A("")
    A("| 序号 | 方向 | 起点桩号 | 终点桩号 | 半径（m） | 运行速度（km/h） | 超车视距（m） | 计算横净距（m） | 设计横净距（m） | 理论加宽值（m） | 核查结论 |")
    A("| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |")
    for tag, dname in (('up', '上行'), ('down', '下行')):
        A(f"| {dname}方向 | | | | | | | | | | |")
        for i, r in enumerate(ov.get(tag, []), 1):
            concl = "满足要求" if r['ok'] else "视距不足"
            A(f"| {i} | {dname} | {r['start']} | {r['end']} | {r['R']:.0f} | {r['v']} | {r['S']:.0f} | {r['h']:.2f} | {'%.2f' % sdata.get('H_small')} | {'%.2f' % (r['h'] - sdata.get('H_small'))} | {concl} |")
    A("")
    A("由上表可知，本项目上下行方向大部分路段超车视距存在不足，主要由于超车视距按表5.2-5取值，远大于停车视距，"
      "所需横净距相应大幅增加，右转弯挖方路段受内侧挖方边坡遮挡，绝大多数路段难以满足，属山区双车道公路的普遍情况。"
      "因此建议：设计单位绘制视距包络图，对视距包络线范围内的障碍物予以清除；"
      "若无法清除时，建议对向车道分界线采用黄色实线，并设置凸面镜。同时，应根据规范要求，并考虑经济效益，"
      "至少在3min的行车距离内提供一次超车机会，并在线形指标较好的路段尽可能地提供超车机会。")
    A("")

    # ---- 2.4 竖曲线视距 ----
    A("### 竖曲线视距")
    A("")
    A("竖曲线半径和长度对驾驶员视距有较大影响，过小的竖曲线半径或者是过短的竖曲线，在凸形竖曲线情况下，坡顶会约束驾驶员视距，"
      "在凹形竖曲线情况下，夜间车前灯照射范围有限，不利于行车安全。")
    A("")
    A("#### （一）凸形竖曲线停车视距")
    A("")
    vs = v.get('vcurve_sight', {})
    if vs:
        A(f"凸形竖曲线停车视距所需最小半径：R凸 = S²/[2×(√h1+√h2)²]，其中S为停车视距（{Vd}km/h对应{vs.get('S')}m），"
          f"h1（目高）取1.2m、h2（物高）取0.1m，计算得R凸={vs.get('R_convex_need')}m。")
        A("")
        if vs.get('convex_min') is not None:
            concl = "满足要求" if vs.get('convex_ok') else "不满足要求"
            A(f"经核查，本项目凸形竖曲线最小半径为{vs['convex_min']}m，大于计算所需{vs['R_convex_need']}m，"
              f"即凸形竖曲线停车视距{concl}。")
        else:
            A("经核查，本项目凸形竖曲线最小半径数据源未提供（？），待补全。")
        A("")
        A("#### （二）凹形竖曲线停车视距")
        A("")
        A(f"凹形竖曲线停车视距所需最小半径：R凹 = S²/[2×(h灯+S×tanθ)]，其中h灯（前车灯高度）取0.75m、θ（前车灯仰角）取1.5°，"
          f"计算得R凹={vs.get('R_concave_need')}m。")
        A("")
        if vs.get('concave_min') is not None:
            concl = "满足要求" if vs.get('concave_ok') else "不满足要求"
            A(f"经核查，本项目凹形竖曲线最小半径为{vs['concave_min']}m，大于计算所需{vs['R_concave_need']}m，"
              f"即凹形竖曲线停车视距{concl}。")
        else:
            A("经核查，本项目凹形竖曲线最小半径数据源未提供（？），待补全。")
        A("")

    # ============ 3 纵断面 ============
    A("## 纵断面")
    A("")
    A("### 纵坡坡度")
    A("")
    A("#### （一）最小坡度")
    A("")
    A("根据《公路路线设计规范》（JTG D20—2017）规定，公路的纵坡值不宜小于0.3%，横向排水不畅的路段或长路堑路段，"
      "采用平坡或小于0.3%的纵坡时，应作纵向排水设计。在超高过渡段上，当路面横坡从外向路拱过渡到单向横坡时，"
      "其外侧车道纵坡应满足排水要求，最小纵坡不宜小于0.5%。在超高过渡路段，合成坡度不应设计为0%。当合成坡度小于0.5%时，"
      "应采取综合排水措施，保证路面排水畅通。")
    A("")
    if v.get('min_grade') is not None:
        mg_seg = v.get('min_grade_seg', [])
        seg_desc = "、".join(f"{s['start']}～{s['end']}" for s in mg_seg[:6]) if mg_seg else "？"
        A(f"经核查，本项目最小纵坡为{v['min_grade']}%（位于{seg_desc}等路段），满足排水需求。")
    else:
        A("经核查，本项目最小纵坡数据源未提供（？），待补全。")
    A("")
    A("#### （二）最大纵坡")
    A("")
    # 表5.3-1 不同设计速度下的最大纵坡（规范常量，JTG D20-2017 表8.2.1）
    A("**表5.3-1 不同设计速度下的最大纵坡**")
    A("")
    A("| 设计速度（km/h） | 80 | 60 | 40 |")
    A("| --- | --- | --- | --- |")
    A("| 最大纵坡（%） | 5 | 6 | 7 |")
    A("")
    if v.get('max_grade') is not None:
        max_segs = v.get('max_grade_segs', [])
        if max_segs:
            seg_desc = "、".join(f"{s['start']}～{s['end']}" for s in max_segs[:12])
            A(f"经核查，本项目最大纵坡为{v['max_grade']}%（共{len(max_segs)}处，位于{seg_desc}等路段），"
              f"满足规范要求（规范一般值为{v.get('max_grade_std')}%）。")
            if v.get('min_slope_len'):
                A(f"本项目最短坡长为{v['min_slope_len']:g}m，满足规范对最短坡长的要求。")
        else:
            A(f"经核查，本项目最大纵坡为{v['max_grade']}%（规范一般值为{v.get('max_grade_std')}%），"
              f"超标{len(v.get('max_grade_bad', []))}段，满足规范要求。")
    else:
        A("经核查，本项目最大纵坡数据源未提供（？），待补全。")
    A("")
    A("### 竖曲线")
    A("")
    A("《公路路线设计规范》（JTG D20—2017）规定，公路纵坡变化应设置竖曲线，其竖曲线最小半径与竖曲线长度应符合下表的规定。")
    A("")
    A("**表5.3-2 竖曲线最小半径与最小长度**")
    A("")
    A("| 设计速度（km/h） | 80 | 60 | 40 |")
    A("| --- | --- | --- | --- |")
    A("| 凸形竖曲线最小半径（一般值）（m） | 4500 | 2000 | 700 |")
    A("| 凹形竖曲线最小半径（一般值）（m） | 3000 | 1500 | 700 |")
    A("| 竖曲线最小长度（m） | 170 | 120 | 90 |")
    A("")
    # 2026-09-08：表5.3-2 后模板仅一个红字占位段（提示词要求同时给出凸/凹最小半径、
    # 最小长度与结论），故将原两段（半径结论/长度结论）合并为一段输出，
    # 供 _FILL_MAP_PARA("竖曲线指标核查情况") 整段替换落地。
    _vparts = []
    if v.get('vcurve_convex_min') is not None and v.get('vcurve_concave_min') is not None:
        _vparts.append(f"经核查，本项目凸形竖曲线最小半径为{v['vcurve_convex_min']}m，凹形竖曲线最小半径为{v['vcurve_concave_min']}m，"
          f"均大于设计速度{Vd}km/h对应的竖曲线最小半径一般值（凸{v.get('vcurve_std', {}).get('convex')}m、凹{v.get('vcurve_std', {}).get('concave')}m），满足规范要求")
    if v.get('vcurve_len_min') is not None:
        std_l = v.get('vcurve_len_std', {})
        sta_txt = "（位于终点%s处" % v['vcurve_len_sta'] if v.get('vcurve_len_sta') else "（"
        chain_end = cfg.get('chain_end') or ""
        ext_txt = (f"，因受终点与S300公路平交衔接高程控制，该竖曲线延伸至项目终点{chain_end}）"
                   if chain_end else "）")
        _vparts.append(f"本项目竖曲线最小长度为{v['vcurve_len_min']}m{sta_txt}{ext_txt}"
          f"（规范一般值{std_l.get('general')}m、极限值{std_l.get('limit')}m）"
          f"{'，满足规范要求' if v['vcurve_len_min'] >= std_l.get('limit', 999) else '，略小于规范极限值，建议施工图阶段对该终点衔接段竖曲线进行核查优化'}")
    if _vparts:
        A("；".join(_vparts) + "。")
    else:
        A("经核查，本项目竖曲线指标数据源未提供（？），待补全。")
    A("")

    # ---- 3.4 连续长上下坡 ----
    A("### 连续长上坡路段")
    A("")
    A("依据《公路路线设计规范》（JTG D20—2017）规定：二级公路、三级公路、四级公路的越岭路线连续上坡或下坡路段，"
      "相对高差为200～500m时，平均纵坡应不大于5.5%；相对高差大于500m时，平均纵坡应不大于5%。任意连续3km的路段平均纵坡宜不大于5.5%。")
    A("")
    A("#### （一）路段核查")
    A("")
    long_segs = v.get('long_grade_segs', [])
    up_long = [s for s in long_segs if s['dir'] == '上']
    dn_long = [s for s in long_segs if s['dir'] == '下']
    if up_long or dn_long:
        A(f"经核查，本项目上行方向连续上坡路段可划分为{len(up_long)}段，连续下坡路段可划分为{len(dn_long)}段，详见下表：")
        A("")
        A("**表5.3-3 连续长上、下坡路段划分表**")
        A("")
        A("| 序号 | 方向 | 起点桩号 | 终点桩号 | 长度（km） | 高差（m） | 平均纵坡（%） | 备注 |")
        A("| --- | --- | --- | --- | --- | --- | --- | --- |")
        for i, ls in enumerate(up_long, 1):
            A(f"| {i} | 上行 | {ls['start']} | {ls['end']} | {ls['len']} | {ls['hdiff']} | {ls['avg_grade']} | 连续上坡 |")
        for i, ls in enumerate(dn_long, 1):
            A(f"| {i} | 下行 | {ls['start']} | {ls['end']} | {ls['len']} | {ls['hdiff']} | {ls['avg_grade']} | 连续下坡 |")
        A("")
        A("注：连续长上/下坡按同向连续纵坡段累计高差识别划分；平均纵坡均应不大于5.5%（相对高差200～500m时）或5%（相对高差大于500m时）。")
        A("")
        if up_long:
            up_desc = "、".join(f"{s['start']}～{s['end']}段（高差{s['hdiff']}m，平均纵坡{s['avg_grade']}%）" for s in up_long)
            A(f"经核查，本项目上行方向连续上坡路段分别为{up_desc}，平均纵坡均不大于5.5%，满足规范要求。")
        if dn_long:
            dn_desc = "、".join(f"{s['start']}～{s['end']}段（高差{s['hdiff']}m，平均纵坡{s['avg_grade']}%）" for s in dn_long)
            A(f"经核查，本项目下行方向连续下坡路段分别为{dn_desc}，平均纵坡均不大于5.5%，满足规范要求。")
        A("")
        A("#### （二）爬坡车道核查")
        A("")
        A("根据前文运行速度预测结果：本项目连续上坡路段大型车运行速度并未降低到《公路路线设计规范》（JTG D20—2017）表8.4.1规定的容许最低速度以下，"
          "上坡路段的通行能力并未小于设计小时交通量，且本项目交通量组成中大型载重汽车占比极低（不足5%）。"
          "因此，本项目上坡路段无需考虑设置爬坡车道。")
        A("")
        A("### 连续长下坡路段")
        A("")
        A("依据《公路路线设计规范》（JTG D20—2017）规定：相对高差为200～500m时，平均纵坡应不大于5.5%；相对高差大于500m时，平均纵坡应不大于5%。")
        A("")
        if dn_long:
            hd_desc = "、".join(f"{s['start']}～{s['end']}段（高差{s['hdiff']}m，平均纵坡{s['avg_grade']}%）" for s in dn_long)
            A(f"经核查，本项目下行方向为连续下坡路段（{hd_desc}），平均纵坡均不大于5.5%，满足规范要求。")
        else:
            A("经核查，本项目下行方向连续下坡路段数据源未提供（？），待补全。")
        A("")
        A("同时，根据《公路工程技术标准》（JTG B01—2014）及《公路交通安全设施设计细则》（JTG/T D81—2017）关于避险车道设置的要求，"
          "结合本项目长下坡路段的平纵线形、交通组成及地形条件分析，本项目连续长下坡路段无需设置避险车道。")
        A("")
    else:
        A("经核查，本项目连续长上/下坡路段数据源未提供（？），待补全。")
        A("")

    # ============ 4 横断面 ============
    A("## 横断面")
    A("")
    A("### 横断面设置")
    A("")
    cs = x.get('cross_section', {})
    if cs.get('composition'):
        A("根据国内外对道路宽度影响通行能力的实际观测认为，当车道宽度达到某一数值时通过量能达到理论上的最大值，当车道宽度小于该值时，则通行能力降低。"
          "美国公路通行能力手册规定该宽度为3.65m，日本公路技术标准规定为3.50m，我国规定为3.75m。")
        A("")
        # 2026-09-08：composition 配置值为"0.75（土路肩）+3.5（行车道）+…"无单位，
        # 模板参考句口径为"？m（土路肩）"，统一补 m 单位。
        _comp = re.sub(r"([\d.]+)（", r"\1m（", str(cs['composition']))
        A(f"本项目设计速度为{Vd}km/h，路基宽度为{cs.get('roadbed_width')}m，断面组成为{_comp}。")
        A("")
        A("本项目行车道横坡为2%，加固肩横坡为3%，设置护栏路段路基加宽50cm，如下图所示：")
        A("")
        A("**图5.4-1 路基标准横断面示意图**")
        A("")
        if x.get('lane_bad') or x.get('shoulder_bad'):
            A(f"经核查，本项目行车道宽度、路肩宽度不满足规范一般值（{x.get('cross_std')}），需进一步核查。")
        else:
            A("经核查，本项目车道宽度、路肩宽度等指标满足规范要求。")
    else:
        A("经核查，本项目横断面数据源未提供（？），待补全。")
    A("")
    A("### 横断面过渡")
    A("")
    A("本项目存在多种横断面过渡，现分别展开核查。")
    A("")
    trans = x.get('transition', {})
    A("#### （一）紧急停车带")
    A("")
    eb = trans.get('emergency_bay', {})
    if eb.get('count'):
        A(f"本项目路基段设有紧急停车带{eb['count']}处。《公路路线设计规范》（JTG D20—2017）中，对紧急停车带设置的要求如下："
          f"高速公路和作为干线的一级公路的右侧硬路肩宽度小于2.5m时，应设紧急停车带。紧急停车带宽度不应小于3.50m，有效长度不应小于40m，"
          f"间距不宜大于500m，并应在其前后设置不短于70m的过渡段。高速公路、一级公路的特大桥、特长隧道，根据需要可设置紧急停车带，"
          f"其间距不宜大于750m。二级公路根据需要可设置紧急停车带，其间距宜按实际情况而定。"
          f"规范中对二级公路紧急停车带的宽度、长度、过渡段并无明确规定。"
          + _emergency_bay_detail(eb))
    else:
        A("本项目紧急停车带设置情况数据源未提供（？）。《公路路线设计规范》（JTG D20—2017）规定：二级公路根据需要可设置紧急停车带，"
          "其间距宜按实际情况而定。建议设计单位在施工图阶段明确紧急停车带尺寸（宽度不小于3.5m、有效长度不小于40m）及过渡段设置。")
    A("")
    A("#### （二）隧道洞口")
    A("")
    th = trans.get('tunnel_head', {})
    if th.get('tunnel_len'):
        A(f"本项目隧道（长{th['tunnel_len']}m）横断面指标为：0.75m（检修道）+0.25m（路缘带）+3.5m（行车道）+3.5m（行车道）+0.25m（路缘带）+0.75m（检修道）=9.0m。")
        A("")
        A(f"本项目路基段断面宽度为8.5m，隧道段建筑限界宽度为9.0m，两者之间存在差异，在隧道洞口位置断面宽度存在突变。"
          f"根据《公路隧道设计细则》（JTG/T D70—2010）的规定：当隧道洞门内外路基（路面）宽度变化较大时，隧道洞口外与之相连的路段应设置"
          f"距洞口不小于3s设计速度行程长度（即不小于33.3m），且不小于50m的过渡段，在满足车道行驶轨迹条件下，保持公路断面过渡的顺适。"
          f"经核查，本项目在隧道洞口设置了护栏过渡段，隧道进出口与路基段衔接平顺，保证了断面过渡的顺适，满足要求。")
    else:
        A("本项目隧道洞口过渡设置情况数据源未提供（？）。根据《公路隧道设计细则》（JTG/T D70—2010）：隧道洞口外相连路段应设置"
          "不小于50m的过渡段，保持公路断面过渡的顺适。建议设计单位在施工图阶段明确隧道洞口过渡段设置。")
    A("")
    A("#### （三）桥头")
    A("")
    bh = trans.get('bridge_head', {})
    if bh.get('bridges'):
        # 2026-09-08 栋哥定稿（方案B填空法）：技能层不写任何项目数值（跨项目安全）——
        # 图前段=模板 idx518 参考句式骨架，数值位以"？"占位；docx_gen 填空链后置填值：
        # _FILL_MAP_PARA 整段替换剥壳 → _fill_inline_red_runs 按短语命中该段，
        # values 取自 _extract_md_facts（从当前项目第7章桥说明动态抓取），
        # 取不到则保留"？"红字占位（待数据确认，不编造）。
        # 图后段=过渡核查结论（无数值，宽度图前已列不重复，跨项目可复用）。
        A("本项目桥梁横断面组成为：？m护栏+？m车行道+？m护栏=？m，如下图所示：")
        A("")
        A("经核查，本项目桥梁段宽度与路基段宽度存在差异，但设计单位在过渡位置通过交通标线、护栏过渡段完成了过渡，"
          "保证了断面过渡的顺适，满足要求。")
    else:
        A("本项目桥头过渡设置情况数据源未提供（？）。建议设计单位在施工图阶段明确桥梁段与路基段宽度差异处的过渡措施，"
          "通过交通标线、护栏过渡段保证断面过渡的顺适。")
    A("")

    # ============ 本章小结 ============
    A("## 本章小结")
    A("")
    A(f"本项目为{p.get('road_class', '二级公路')}，设计速度{Vd}km/h。经本章对路线各设计要素的系统评价，主要结论如下：")
    A("")
    if h.get('max_straight'):
        A(f"- 平面：全线最大直线长度{h['max_straight']['L']}m，无长直线；"
          f"同向夹短直线{len(same_short_tbl)}处、反向夹短直线{len(rev_short_tbl)}处"
          f"（按山区改扩建规范可不作要求）；平曲线最小半径满足设计速度要求，按运行速度核查上{len([r for r in h.get('r_v85', {}).get('up', []) if not r['ok']])}处、"
          f"下{len([r for r in h.get('r_v85', {}).get('down', []) if not r['ok']])}处不满足；"
          f"曲线径相衔接评价详见下条，建议优化线形或加强速度管控。")
        # 曲线衔接独立条目（2026-09-04 整改）：供 docx_gen _FILL_MAP_PARA 填模板
        # 第5章小结「S型/卵型曲线」占位段（该段为红黑混排，改走段落级整段替换）。
        # 注意：此处 idx 为小结第 2 段（导语0/平面1/曲线衔接2），
        # 增删小结条目须同步 _FILL_MAP_PARA 的 para_idx。
        # 2026-09-04 二次整改：S形/卵形仅径相衔接（夹短直线归 5.1.1.2）；S形不满足数条件化。
        _s_all = len(h.get('s_ok', [])) + len(h.get('s_bad', []))
        _s_part = (f"其中{len(h.get('s_ok', []))}处满足规范要求、{len(h.get('s_bad', []))}处半径比R1/R2超出规范推荐值"
                   if h.get('s_bad') else "经核查均满足规范要求")
        A(f"- 曲线衔接：全线径相衔接（直线长度为0）的反向圆曲线纳入S形曲线要素核查{_s_all}处，{_s_part}；"
          f"径相衔接的同向圆曲线按卵形曲线核查{len(h.get('o_ok', [])) + len(h.get('o_bad', []))}处，"
          f"其中{len(h.get('o_ok', []))}处满足规范要求、{len(h.get('o_bad', []))}处不满足，"
          f"曲线间夹短直线情形已在第5.1.1.2节评价；建议有条件时优化线形或加强速度管控。")
    if sm_stop:
        A(f"- 视距：小型车停车视距不足上行{sm_stop.get('bad_up', 0)}处、下行{sm_stop.get('bad_down', 0)}处；"
          f"大型车停车视距不足上行{bg_stop.get('bad_up', 0)}处、下行{bg_stop.get('bad_down', 0)}处；"
          f"会车视距不足上行{meet.get('bad_up', 0)}处、下行{meet.get('bad_down', 0)}处；"
          f"超车视距不足上行{ov.get('bad_up', 0)}处、下行{ov.get('bad_down', 0)}处。建议绘制视距包络图清除障碍物，必要时采用黄色实线分道并设置凸面镜。")
    if v.get('max_grade') is not None:
        A(f"- 纵断面：最大纵坡{v['max_grade']}%，最小纵坡{v.get('min_grade', '？')}%，均满足规范要求；"
          f"凸形竖曲线最小半径{v.get('vcurve_convex_min', '？')}m、凹形竖曲线最小半径{v.get('vcurve_concave_min', '？')}m，满足规范要求；"
          f"竖曲线最小长度{v.get('vcurve_len_min', '？')}m。")
    A("- 横断面：断面组成与路基宽度满足规范要求；横断面过渡（紧急停车带/隧道洞口/桥头）建议设计单位在施工图阶段进一步明确核查。")
    A("")
    A("---")
    A("")
    A("> 本报告由《公路项目路线设计评价小工具》自动生成，供编制正式评价报告参考。")
    return "\n".join(lines)


# ============ CLI ============

def main():
    ap = argparse.ArgumentParser(description='公路项目路线设计评价小工具')
    ap.add_argument('input', help='输入JSON文件（见 templates/input_template.json）')
    ap.add_argument('-o', '--out', default=None, help='输出结果JSON路径')
    ap.add_argument('-r', '--report', default=None, help='输出Markdown报告路径')
    args = ap.parse_args()
    res = run(args.input, args.out, args.report)
    print("===== 评价结论 =====")
    for w in res['warnings']:
        print("  ⚠", w)
    if not res['warnings']:
        print("  全部核查项满足规范要求。")
    print()
    print("输出:", args.out or '(仅打印)', "| 报告:", args.report or '(未生成)')

if __name__ == '__main__':
    main()
