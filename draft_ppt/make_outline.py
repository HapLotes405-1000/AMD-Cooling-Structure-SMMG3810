# -*- coding: utf-8 -*-
"""Write the bilingual outline from the deck itself, so the two cannot drift apart.

    python make_outline.py     -> Presentation_Outline_演示大纲_双语.md

Every script, condition line and Q&A answer below is read from build_deck.NOTES,
which is the same text that goes into the speaker notes of the pptx.
"""
import csv
import io
import os
import sys

import build_deck as b
import team_data

BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, "Presentation_Outline_演示大纲_双语.md")

PAGES = [
    (1, "开场：课程要求、我们的零件、四段路线图", "A 316L heat sink for a 65 W CPU",
     "开场页，深蓝底。左下课程 Fig. 3，右上 CAD 渲染，右下四段路线图。",
     "course_fig3b.png（课程 Fig. 3，白底圆角衬板）；cad_v2_iso.png（CAD 渲染，白底圆角衬板）；路线图四行"),
    (2, "接口逐条对应", "Designed interface by interface",
     "每条课程要求对应到零件的一个特征。",
     "section_ours.png（剖面）；top_ours.png（俯视）；五行“课程要求 → 本件”；大数字 ρ_rel"),
    (3, "拓扑筛选：直鳍胜出", "Straight fins win a %d-candidate screen" % b.CAND["rows"],
     "四个拓扑族放进同一个 1D 模型比较；316L 上提高对流收益很小。",
     "candidates.png（读原始 CSV 现算）；htrend.png（1D 趋势）；决策句；老师答复的记录条"),
    (4, "共轭传热模型", "Conjugate CFD: flow and heat solved together",
     "不假设对流系数：流场直接求解，并把热量带走。",
     "domain.png（流场域剖面）；dp.png（压降）；三个大数字；S-FAN"),
    (5, "校核：网格、功率、1D 估算", "Three meshes, two powers: fine mesh adopted",
     "R_hs 从粗网格到细网格变化约 10%；报告采用细网格。",
     "mesh.png；三张 COMSOL 网格截图；四个大数字；注"),
    (6, "预测性能", "Predicted 129.4 °C at 65 W; 1.606 K/W for the sink",
     "细网格上的共轭模型，过鳍入口；92 mm 风扇算例未做一事只在口播和备答里各说一次，不写在页面上。",
     "gauge.png；p4_temp_a.png（COMSOL 表面温度，未改动）；浅灰带内三个大数字"),
    (7, "L-PBF 打印", "Printed upright at E = 66.7 J/mm³",
     "E = P / (v · t · h) 落在 316L 文献窗口 60–100 J/mm³ 内。",
     "window.png；S-PART（实物照片位）；打印记录五行；两处对照点（bridge_top.png、cavity_section.png）"),
    (8, "测试环节怎么测、怎么比", "After the talks: what the rig will measure",
     "先讲后测（课程指南 §3）：这一页讲怎么计分、怎么对照。",
     "两张课程台架照片；四步流程箭头；compare.png；指标表；结论句"),
]

REQUIREMENTS = [
    ("L38", "Slides (maximum 8 content slides)，12-06 23:59 交", "全片 8 页", "满足"),
    ("L120–122", "Cover the design rationale", "第 1–3 页", "满足"),
    ("L54–56、L121", "AM-specific features", "第 3 页：四个拓扑族（含点阵、针阵列、分段鳍）同一 1D 模型筛选，给出决策句",
     "打印件本身没有 AM 专属特征；用筛选数据回答"),
    ("L121、L230–235", "COMSOL evidence and iterations", "第 3–6 页", "满足；h 三档的固体模型数值待填"),
    ("L121、L97–108", "L-PBF choices；the printed part", "第 7 页", "参数与取向满足；实物照片、卡尺、称重待填；工艺窗口的文献出处待报告侧确认"),
    ("L121", "predicted performance", "第 6 页", "满足"),
    ("L122", "Every member speaks", "三人各 110 s", "满足"),
    ("L282–287", "Clear six-minute story；readable figures；balanced participation；strong Q&A",
     "四段式 + 章节导航；最小 12 pt；110/110/110；每页备注有备答", "满足"),
    ("L285–287", "a candid comparison of prediction and measurement", "第 8 页：对照方案",
     "展示时做不了——先讲后测（L39–40、L124）；对照在测试后的课程数据表上完成"),
    ("L45–53", "包络、接触面、底板 ≥ 2.0 mm、风扇平面、鳍区开放", "第 2 页", "满足；鳍尖比顶圈低 2 mm，不共面，表内照实写"),
    ("L76–78、L91", "h = 50 基线；h = 30 / 50 / 80 敏感性", "第 3 页",
     "老师 2026-12-06 书面答复：已做固液共轭的不用再查 h；h 值只用于非耦合的纯传热算例 → 第 3 页标注并进备答；1D 趋势仍在图上"),
    ("L83–85", "65 W、k = 16、25 °C；报告 R_hs 并写明工况；88 W 裕度", "第 4、5、6 页", "满足"),
    ("L86–88", "2.2 m/s 过 92 mm 风扇面或等效质量流量；过鳍流量比例", "第 4 页",
     "边界满足（入口为 40×40 过鳍校核）；流量比例填 team_results.csv"),
    ("L89–90", "两个以上变体或一次扫描，并说明改变了哪个决定", "第 3 页",
     "满足：98 个候选的 1D 扫描 + 100 针变体的共轭算例（1.893 vs 1.606 K/W，差 17.9%，故排除）+ 决策句；更早的 lattice 类候选不收敛，数据待作者补"),
    ("L140–161", "R_eff、ρ_rel、ΔT_ref、FoM 定义并带单位", "第 8 页", "定义满足；数值在测试后"),
]


def main():
    out = []
    add = out.append
    add("# 路演大纲 Presentation Outline（v0.4 · 8 页 · 四段式）\n")
    add("> 本文件由 `make_outline.py` 从 `build_deck.py` 直接生成：口播稿、工况、备答与 pptx 的讲者备注逐字相同。"
        "改内容请改 `build_deck.py`，再运行 `python build_deck.py` 和 `python make_outline.py`。\n")
    add("> 口径：幻灯片英文；本大纲与讲者备注双语。行号指课程原文 txt 的行号。\n")
    add("## 一、主线与结构\n")
    add("| 段 | 页 | 讲者 / 秒 | 标题（英文） | 中文意思 |\n|---|---|---|---|---|")
    for n, cn, en, _, _ in PAGES:
        add("| %s | 第 %d 页 | %s · %d s | %s | %s |" % (
            "%02d %s" % (b.SECTION[n], b.SEC_NAME[b.SECTION[n]]) if n > 1 else "开场", n,
            b.SPEAKER[n], b.SECONDS[n], en, cn))
    add("")
    add("每页右上角有四段导航（当前段加粗），页码 3 / 8 式排在页脚。三人各 110 s，合计 330 s，留 30 s 缓冲。\n")
    add("叙事规则（v0.3 起）：标题只写做了什么、查到了什么；限定词放进副标题、图注和讲稿；"
        "结果只陈述一次；幻灯片上没有任何实测值（课程安排是先讲后测）。\n")

    add("## 二、课程要求逐条对应\n")
    add("| 课程原文行号 | 要求 | 对应页面 | 现状 |\n|---|---|---|---|")
    for line, req, page, status in REQUIREMENTS:
        add("| %s | %s | %s | %s |" % (line, req, page, status))
    add("")

    add("## 三、报告侧还要交付的数（填 `team_results.csv`）\n")
    add("页面上对应的灰框是中性的“内容位”，值填进去后重跑 `python make_figures.py` 和 `python build_deck.py`，"
        "灰框自动换成正式内容；没有填的值不会出现在页面上，也不会被编造。\n")
    add("| key | 用在哪 | 怎么取 |\n|---|---|---|")
    with open(team_data.RESULTS, encoding="utf-8-sig") as handle:
        for row in csv.DictReader(handle):
            add("| `%s` | %s | %s |" % (row["key"], row["used_on"], row["how_to_get"]))
    todo = team_data.missing(b.RES)
    add("")
    add("当前仍为空：" + ("；".join(todo) if todo else "无") + "。\n")

    add("## 四、逐页大纲\n")
    labels = {"[EN script]": "**英文口播稿**", "[中文要点]": "**中文要点**",
              "[工况 Conditions]": "**工况与出处**", "[备答 Q&A]": "**备答**", "[换页 Transition]": "**换页**"}
    for n, cn, en, deck, visuals in PAGES:
        add("### 第 %d 页 · %s\n" % (n, en))
        add("**%s** ｜ %s · %d s ｜ %s\n" % (cn, "Speaker " + b.SPEAKER[n], b.SECONDS[n], deck))
        add("- **画面**：" + visuals)
        current = None
        for text, is_label in b.NOTES[n]:
            if is_label:
                current = text
                add("- " + labels.get(text, text) + "：")
            elif current == "[备答 Q&A]":
                out[-1] = out[-1] + "\n  - " + text
            else:
                out[-1] = out[-1] + text
        add("")

    add("## 五、数字出处\n")
    add("| 数字 | 出处 | 必带的限定 |\n|---|---|---|\n")
    rows = [
        ("1.606 K/W、402.55 K = 129.4 °C、405.28 K", "报告 §3.1（L67）", "L1 CHT、65 W、细网格；基板平均，不是 CPU 温度"),
        ("436.81 K = 163.7 °C、1.5757 K/W", "报告 §3.1（L67）、Table 2", "88 W"),
        ("1.4268 / 1.5061 / 1.5757 K/W；+5.27% / +4.42%", "报告 §2.3 与 Table 2（L40）", "三档网格，88 W；4.42% 为复算值，报告正文写 4.41%"),
        ("1.9%", "65 W 与 88 W 的 R_hs 相对差", "细网格"),
        ("1.530 K/W；2.07 / 1.53 / 1.19 K/W", "报告 §2.1（L36）、§3.1（L67）", "1D estimate；h = 30 / 50 / 80"),
        ("拓扑筛选四个值与质量", "data/topology_sweep_results.csv（2026-11-27）", "1D series model；图上已对直翅归一化；不与 1.606 直接比"),
        ("2.2 m/s、7.46 CFM、15.7 Pa、17.2 Pa", "报告 §2.1、§3.2（L36、L70）", "入口为 40×40 面，约额定风量的 19%；17.2 Pa 属 41×41 算例"),
        ("16 W/(m·K)；≈ 900 mm² = 10.6%", "报告 §2.2（L38）、课程 L83", "10.6% 是面积比，不是流量比"),
        ("17,328 mm³、138.6 g、ρ_rel 0.271", "报告 §1（L13）", "CAD 值；称重后换成 m / 512 g"),
        ("E = 66.7 J/mm³；P / v = 0.20 J/mm", "报告 §4（L88）", "E 只用于定位，不证明打印质量"),
        ("每队约 7 分钟；末 60 s 平均", "课程 L124–137", "测试在全部展示之后"),
    ]
    for a, c, d in rows:
        out[-1] = out[-1] + "\n| %s | %s | %s |" % (a, c, d)
    add("")

    add("## 六、需要团队知道的口径问题\n")
    add("1. 报告 §2.3 正文写 4.41%，复算 (1.5757 − 1.5061) / 1.5757 = 4.42%；幻灯片用 4.42%，报告需统一。\n")
    add("2. “about 20” 处搭桥与俯视图的 24 处（12 缝 × 两端）不一致；幻灯片不写数量，报告需取一。\n")
    add("3. 拓扑筛选的直翅是 16–28 片、0.8 mm、28 mm 高，不是打印的 13 片 1.0 mm 件：所以图上做归一化，备答里有说明。\n")
    add("4. 深槽（2.167 × 26 mm）只作加工性论据，不当 AM 专属特征讲；课程判据见 L54–56。\n")
    add("5. 评分表的“candid comparison of prediction and measurement”在展示时做不了；建议向老师或 TA 确认测试后怎么交。\n")
    add("6. 报告 §4 的 316L 工艺窗口 60–100 J/mm³：报告正文的提取文本里没有找到文献条目，而课程 L107 要求 “a cited 316L process window”。请核对报告是否已给出出处；讲者要能说出该文献。\n")

    add("## 七、相对 v0.2 的改动\n")
    add("| 项 | v0.2 | v0.3 |\n|---|---|---|\n")
    changes = [
        ("结构", "八页并列，看不出分段", "四段式（Design / Simulation / Build / Test）+ 章节导航 + 开场路线图"),
        ("顺序", "第 2 页先报超温", "设计 → 仿真 → 预测 → 打印 → 测试；结果只讲一次"),
        ("标题", "“no AM-specific feature”“Why it falls short”等自述式标题", "陈述句，写做了什么、查到了什么"),
        ("AM 与变体", "两个“Pending”灰框", "98 个候选的 1D 拓扑筛选图 + 决策句（读原始 CSV 现算）"),
        ("第 8 页", "“Measured 12-07”列，默认展示前能拿到实测值", "测试方案页，无任何实测值；先讲后测"),
        ("待填项", "7 个灰框", "3 个内容位，由 team_results.csv 驱动；填数后自动换成正式内容"),
        ("版式", "标题 + 细线 + 图和小字", "深蓝开场页；字号 40 / 30 / 20 / 18 / 15 / 12，最小 12 pt；每页一个重心"),
    ]
    for a, c, d in changes:
        out[-1] = out[-1] + "\n| %s | %s | %s |" % (a, c, d)
    add("\n\n旧版全文保留在 `_archive/`（v0.1 六页文字版、v0.2 八页图文版及其大纲和分工）。\n")

    with io.open(OUT, "w", encoding="utf-8", newline="\n") as handle:
        handle.write("\n".join(out) + "\n")
    print("wrote", os.path.basename(OUT), len(out), "blocks")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    main()
