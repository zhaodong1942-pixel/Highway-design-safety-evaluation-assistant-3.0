# -*- coding: utf-8 -*-
"""全局配置：路径、端口"""
import os

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FRONTEND_DIR = os.path.join(BASE_DIR, "frontend")
DATA_DIR = os.path.abspath(os.environ.get("HIGHWAY_REPORT_DATA_DIR") or os.path.join(BASE_DIR, "data"))

HOST = "127.0.0.1"
PORT = int(os.environ.get("HIGHWAY_REPORT_PORT") or 8016)

# 上传文件分类目录
UPLOAD_SUBDIRS = {
    "template": "template",      # 通用模板.docx
    "data": "data",              # 基础数据文件（docx/xlsx/pdf）
    "spec": "spec",              # 规范 PDF 及释义手册
    "skill": "skill",            # 分章技能文档（zip/md）
}

# 默认输出模板（模板基底生成）：优先用用户上传的 template 分类文件，无则用此默认模板
# 2026-11-30 独立项目化：模板随仓库入库（backend/assets/），不再依赖项目目录外的 02通用模板
DEFAULT_TEMPLATE = os.path.join(
    BASE_DIR, "backend", "assets", "公路施工图设计安全性评价--通用模版.docx")
DEFAULT_TEMPLATE = os.path.abspath(DEFAULT_TEMPLATE)

# ---- 第1~3章一致性校验（MDSS，与提示词版 golden 样例比对） ----
# golden 样例路径：为空则生成时不启用校验；指定后 generate_all 生成第1~3章自动比对
# 2026-11-30 独立项目化：golden 样例随仓库入库（golden/），不再依赖项目目录外的 04报告编制
GOLDEN_CH1_3 = os.path.join(
    BASE_DIR, "golden",
    "G000PTXZZZZ公路改扩建工程两阶段施工图设计安全性评价报告_第1至3章.md")
GOLDEN_CH1_3 = os.path.abspath(GOLDEN_CH1_3)
# 白名单：golden 特有、源文件无依据、允许目标缺失的数据点（逗号分隔，见 docs/generate_rules.md）
# 48.7km/h：第10章运行速度口径差异——V85引擎实算上行大型车上限45km/h（45.46取整），golden为48.7，以引擎为准入白名单
# 14处,7处,K16+310.578：第4章不良路段口径差异——K16+310.578~K16+542.269 段源表纵坡为 2.924%+5.9999% 两坡段
#   （加权 4.55%≥3% 归纵坡路段，v30→30 不判不良，引擎正确判定 13处小/6处大）；golden 按短平直加速段（+1.38% 无源依据）
#   判 14处/7处——以引擎实际判定为准
# K27+227.324：第5章 golden 方向分组行终点桩号口径（K27+227.324），数据源/表单为 K27+227.319，以数据源为准
# 401.6m：第5章凸形竖曲线计算半径——公式计算 401.4m（40²/[2×(√1.2+√0.1)²]），golden 401.6 为人工口径，以计算为准
# 445.0m：第5章凹形竖曲线计算半径——公式计算 445.1m（40²/[2×(0.75+40×tan1.5°)]），golden 445.0 为人工取整，以计算为准
# 50处：第5章会车视距不足上行处数——引擎/脚本判定 48 处，golden 50 处（2处判定口径差异），以脚本实际判定为准
# K13+505：第5章最小纵坡位置段边界（golden 分段 K13+280～K13+505），脚本按设计纵坡段划分不同，属口径差异
# 第5章表5.1-6 运行速度核查行值（45.3km/h/60.0m/70.0m/70.3m/72.4m/80.0m/81.2m）：脚本按 V85 引擎匹配计算，
#   golden 为提示词版手工计算值，以脚本计算为准
# 120m：第5章最短坡长——golden 120m，脚本按坡度段最小长度算得 17.3m（竖曲线切线重叠段），golden 值无直接源，登记口径
# K13+280～K13+505、K14+200～K14+630：第5章最小纵坡 0.3% 段边界（golden 分段），脚本按设计纵坡段划分不同
# K16+310.578～K16+542.269：第11章汇总表运行速度协调性示例桩号——V85 引擎判定该段为纵坡路段（v30→30 不判不良，
#   引擎正确 13处/6处），golden 按短平直加速段（+1.38% 无源依据）列为不良路段，以引擎为准
CONSISTENCY_ALLOW = "1%,1.4%,20%,27%,3处,4个,2036,K26+730～K26+830,48.7km/h,14处,7处,K16+310.578,K16+310.578～K16+542.269,K27+227.324,401.6m,445.0m,50处,K13+505,120m,120.0m,45.3km/h,60.0m,60m,70.0m,70m,70.3m,72.4m,80.0m,80m,81.2m,K13+280～K13+505,K14+200～K14+630,K27+168.312～K27+227.324,445m,2处"

# ---- 第4~12章一致性校验 golden 样例（提示词版单章 md） ----
# 章号 → golden 文件路径；未配置的章不启用校验（生成时跳过）
_GOLDEN_DIR = os.path.join(BASE_DIR, "golden")
GOLDEN_CHAPTERS = {
    4: "G000PTXZZZZ公路改扩建工程两阶段施工图设计安全性评价报告_第4章_运行速度协调性评价.md",
    5: "G000PTXZZZZ公路改扩建工程两阶段施工图设计安全性评价报告_第5章_路线.md",
    6: "G000PTXZZZZ公路改扩建工程两阶段施工图设计安全性评价报告_第6章_路侧.md",
    7: "G000PTXZZZZ公路改扩建工程两阶段施工图设计安全性评价报告_第7章_桥梁.md",
    8: "G000PTXZZZZ公路改扩建工程两阶段施工图设计安全性评价报告_第8章_隧道.md",
    9: "G000PTXZZZZ公路改扩建工程两阶段施工图设计安全性评价报告_第9章_平面交叉.md",
    10: "G000PTXZZZZ公路改扩建工程两阶段施工图设计安全性评价报告_第10章_交通工程及沿线设施.md",
    11: "G000PTXZZZZ公路改扩建工程两阶段施工图设计安全性评价报告_第11章_评价结论与建议.md",
    12: "G000PTXZZZZ公路改扩建工程两阶段施工图设计安全性评价报告_第12章附件_运行速度计算表.md",
}
GOLDEN_CHAPTERS = {no: os.path.abspath(os.path.join(_GOLDEN_DIR, fn))
                   for no, fn in GOLDEN_CHAPTERS.items()}
