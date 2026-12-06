# 路演大纲 Presentation Outline（v0.4 · 8 页 · 四段式）

> 本文件由 `make_outline.py` 从 `build_deck.py` 直接生成：口播稿、工况、备答与 pptx 的讲者备注逐字相同。改内容请改 `build_deck.py`，再运行 `python build_deck.py` 和 `python make_outline.py`。

> 口径：幻灯片英文；本大纲与讲者备注双语。行号指课程原文 txt 的行号。

## 一、主线与结构

| 段 | 页 | 讲者 / 秒 | 标题（英文） | 中文意思 |
|---|---|---|---|---|
| 开场 | 第 1 页 | A · 35 s | A 316L heat sink for a 65 W CPU | 开场：课程要求、我们的零件、四段路线图 |
| 01 DESIGN | 第 2 页 | A · 40 s | Designed interface by interface | 接口逐条对应 |
| 01 DESIGN | 第 3 页 | A · 35 s | Straight fins win a 98-candidate screen | 拓扑筛选：直鳍胜出 |
| 02 SIMULATION | 第 4 页 | B · 35 s | Conjugate CFD: flow and heat solved together | 共轭传热模型 |
| 02 SIMULATION | 第 5 页 | B · 35 s | Three meshes, two powers: fine mesh adopted | 校核：网格、功率、1D 估算 |
| 02 SIMULATION | 第 6 页 | B · 40 s | Predicted 129.4 °C at 65 W; 1.606 K/W for the sink | 预测性能 |
| 03 BUILD | 第 7 页 | C · 55 s | Printed upright at E = 66.7 J/mm³ | L-PBF 打印 |
| 04 TEST | 第 8 页 | C · 55 s | After the talks: what the rig will measure | 测试环节怎么测、怎么比 |

每页右上角有四段导航（当前段加粗），页码 3 / 8 式排在页脚。三人各 110 s，合计 330 s，留 30 s 缓冲。

叙事规则（v0.3 起）：标题只写做了什么、查到了什么；限定词放进副标题、图注和讲稿；结果只陈述一次；幻灯片上没有任何实测值（课程安排是先讲后测）。

## 二、课程要求逐条对应

| 课程原文行号 | 要求 | 对应页面 | 现状 |
|---|---|---|---|
| L38 | Slides (maximum 8 content slides)，12-06 23:59 交 | 全片 8 页 | 满足 |
| L120–122 | Cover the design rationale | 第 1–3 页 | 满足 |
| L54–56、L121 | AM-specific features | 第 3 页：四个拓扑族（含点阵、针阵列、分段鳍）同一 1D 模型筛选，给出决策句 | 打印件本身没有 AM 专属特征；用筛选数据回答 |
| L121、L230–235 | COMSOL evidence and iterations | 第 3–6 页 | 满足；h 三档的固体模型数值待填 |
| L121、L97–108 | L-PBF choices；the printed part | 第 7 页 | 参数与取向满足；实物照片、卡尺、称重待填；工艺窗口的文献出处待报告侧确认 |
| L121 | predicted performance | 第 6 页 | 满足 |
| L122 | Every member speaks | 三人各 110 s | 满足 |
| L282–287 | Clear six-minute story；readable figures；balanced participation；strong Q&A | 四段式 + 章节导航；最小 12 pt；110/110/110；每页备注有备答 | 满足 |
| L285–287 | a candid comparison of prediction and measurement | 第 8 页：对照方案 | 展示时做不了——先讲后测（L39–40、L124）；对照在测试后的课程数据表上完成 |
| L45–53 | 包络、接触面、底板 ≥ 2.0 mm、风扇平面、鳍区开放 | 第 2 页 | 满足；鳍尖比顶圈低 2 mm，不共面，表内照实写 |
| L76–78、L91 | h = 50 基线；h = 30 / 50 / 80 敏感性 | 第 3 页 | 老师 2026-12-06 书面答复：已做固液共轭的不用再查 h；h 值只用于非耦合的纯传热算例 → 第 3 页标注并进备答；1D 趋势仍在图上 |
| L83–85 | 65 W、k = 16、25 °C；报告 R_hs 并写明工况；88 W 裕度 | 第 4、5、6 页 | 满足 |
| L86–88 | 2.2 m/s 过 92 mm 风扇面或等效质量流量；过鳍流量比例 | 第 4 页 | 边界满足（入口为 40×40 过鳍校核）；流量比例填 team_results.csv |
| L89–90 | 两个以上变体或一次扫描，并说明改变了哪个决定 | 第 3 页 | 满足：98 个候选的 1D 扫描 + 100 针变体的共轭算例（1.893 vs 1.606 K/W，差 17.9%，故排除）+ 决策句；更早的 lattice 类候选不收敛，数据待作者补 |
| L140–161 | R_eff、ρ_rel、ΔT_ref、FoM 定义并带单位 | 第 8 页 | 定义满足；数值在测试后 |

## 三、报告侧还要交付的数（填 `team_results.csv`）

页面上对应的灰框是中性的“内容位”，值填进去后重跑 `python make_figures.py` 和 `python build_deck.py`，灰框自动换成正式内容；没有填的值不会出现在页面上，也不会被编造。

| key | 用在哪 | 怎么取 |
|---|---|---|
| `flow_through_fin_pct` | slide 4 | 92 x 92 mm flow-only model, inlet mass flow 0.02205 kg/s (40 CFM): share of the inlet flow that passes through the fin field |
| `mass_measured_g` | slides 2, 7, 8 | weigh the printed part; rho_rel = m / 512 g |
| `part_photo` | slide 7 | photo of the printed part saved under draft_ppt/assets/, e.g. assets/part_photo.jpg |
| `caliper_note` | slide 7 | one line with the measured envelope |

当前仍为空：flow_through_fin_pct (slide 4: 92 x 92 mm flow split)；mass_measured_g (slides 2, 7, 8: weighed mass)；part_photo (slide 7: photo of the printed part)。

## 四、逐页大纲

### 第 1 页 · A 316L heat sink for a 65 W CPU

**开场：课程要求、我们的零件、四段路线图** ｜ Speaker A · 35 s ｜ 开场页，深蓝底。左下课程 Fig. 3，右上 CAD 渲染，右下四段路线图。

- **画面**：course_fig3b.png（课程 Fig. 3，白底圆角衬板）；cad_v2_iso.png（CAD 渲染，白底圆角衬板）；路线图四行
- **英文口播稿**：Good morning. Our project is a heat sink for a 65-watt CPU, printed in 316L. Bottom left is the brief from the course: a fan on top, blowing air down through the sink. Top right is what we built: thirteen straight fins on a two-millimetre base, under a land ring that seats the fan. We will walk through four parts: the design, the CFD check, the build, and the test plan.
- **中文要点**：开场三句：①左下是课程要求（风扇上置、向下吹风、侧向出风）；②右上是我们的零件，一句话交代几何：13 片直鳍、2 mm 底座、顶圈承风扇；③指右侧路线图说明全片分四段：设计 → 仿真 → 打印 → 测试。不逐个念数字，数字留给后面各页。
- **工况与出处**：13 fins 1.0 × 40 × 26 mm, pitch 3.167 mm, gap 2.167 mm; base 2 mm; land ring 2 mm with a 36 × 36 mm opening; CAD volume 17,328 mm³; 138.6 g at 8.0 g/cm³; ρ_rel = 138.6 / 512 = 0.271 (CAD design value). 出处：报告 §1（L11–13）；课程 Fig. 3（L115–117）。
- **备答**：
  - Q: Is the mass weighed?  A: 138.6 g is the CAD value; the scored ρ_rel uses the weighed mass over 512 g.
  - Q: Why 30 mm and not the full 40 mm box?  A: The design is 2 + 26 + 2 = 30 mm tall; the other 10 mm of the envelope is unused in this version.
- **换页**：“First, why it has this shape.” (A continues)

### 第 2 页 · Designed interface by interface

**接口逐条对应** ｜ Speaker A · 40 s ｜ 每条课程要求对应到零件的一个特征。

- **画面**：section_ours.png（剖面）；top_ours.png（俯视）；五行“课程要求 → 本件”；大数字 ρ_rel
- **英文口播稿**：The shape follows the course interfaces. The base is a solid two-millimetre plate, flat on the CPU. On top, a land ring gives the fan one flat seat, with the fin tips two millimetres below it. Between them, twelve straight channels, open at both ends: air enters at the top, leaves at the sides, and powder escapes after printing. The fins are one millimetre thick. That gives a relative density of 0.271, inside the course's 0.15 to 0.40 band for a good fin field.
- **中文要点**：对着右表讲“课程要求 → 本件怎么做”，不逐字念。重点三句：①顶圈给风扇一个平面座位，鳍尖比顶圈低 2 mm；②12 条直缝两端开口，进风出风兼清粉；③ρ_rel 0.271 落在课程 0.15–0.40 的“good fin field”区间（称重后这个数换成 m / 512 g）。深槽只当加工性论据讲一句：316L 里 2.167 × 26 mm 的槽铣削不现实，L-PBF 一次成形、没有接触热阻；不当 AM 专属特征讲。
- **工况与出处**：Geometry per report §1 (L13): 2.0 mm base; 13 fins 1.0 × 40 × 26 mm; land ring 40 × 40 × 2 mm, top at z = 30 mm, fin tips at z = 28 mm; 36 × 36 mm opening. Course guide L45–53 (interfaces), L97–106 (minimum feature 0.30 mm, powder removal), L150 (ρ_rel 0.15–0.40 for a good fin field). 出处：报告 §1、§4（L86）。
- **备答**：
  - Q: Are the fin tips coplanar with the land, as the guide asks?  A: No. The tips are 2 mm below the land top; the fan seats on the ring, and the recess is one of the two points on slide 7.
  - Q: Is 0.271 the scored value?  A: It is the CAD value. The scored ρ_rel uses the weighed mass over 512 g.
  - Q: Do the deep channels count as the AM feature?  A: They are hard to mill in 316L and L-PBF forms them in one piece, which is why the process suits the part. We do not present them as an AM-specific feature; that is answered with the screen on the next slide.
- **换页**：“How did we settle on straight fins of this size?” (A continues)

### 第 3 页 · Straight fins win a 98-candidate screen

**拓扑筛选：直鳍胜出** ｜ Speaker A · 35 s ｜ 四个拓扑族放进同一个 1D 模型比较；316L 上提高对流收益很小。

- **画面**：candidates.png（读原始 CSV 现算）；htrend.png（1D 趋势）；决策句；老师答复的记录条
- **英文口播稿**：We screened four topology families with a one-dimensional model, 98 candidates in all. Straight fins came out lowest; pins and lattice were 52 to 64 percent worse. Then we ran the pin array itself in the coupled model, on the same 65 watts and the same inlet: 18 percent worse than the straight-fin design. That is the decision we made before the freeze: keep straight fins.
- **中文要点**：左图：四个拓扑族各取“可打印且未淘汰”里最好的一个，同一个 1D 模型，共 98 个候选；直翅最低，分段鳍差 2% 以内，针阵列和点阵差 52–64%。右图：真正跑过的候选——100 根 2 × 2 × 20 mm 方柱，同样的 65 W、2.2 m/s、无重力，算出来 1.893 K/W，比直翅的 1.606 差 18%，所以没打印它。这就是“仿真结果改变了设计决策”的那一步，讲的时候要把这句说出来。口径：①1D 筛选和共轭算例是两件事，别说混；②1D 里的直翅是 16–28 片、0.8 mm，不是打印的 13 片件，图上做了归一化，不和 1.606 直接比；③右下那句话是老师 2026-12-06 的书面答复。
- **工况与出处**：1D topology sweep (team data, 2026-11-27): 98 rows; per family (straight / segmented / pins / lattice) screened 7 / 27 / 24 / 40, printable and not eliminated 6 / 27 / 24 / 10; bars = lowest R_hs of the latter, 1.064, 1.085, 1.749, 1.621 K/W, mass 162, 158, 85, 143 g; one 1D series model, each at its own fan operating point. Pin variant (team run, 2026-12-06): 100 pins 2 x 2 x 20 mm at 4 mm pitch on a 40 x 40 x 2 mm base, 65 W, inlet 2.2 m/s, no gravity; T_base,avg = 421.20 K, R_hs = 1.8931 K/W, mass 89.6 g, rho_rel 0.175. Domain 39,329 mm3 (COMSOL). 1D h-trend 2.07 / 1.53 / 1.19 K/W at h = 30 / 50 / 80 (report L67). Instructor's written answer (course consultation, 2026-12-06): with heat transfer in solid and fluid coupled, no h-value check is needed; the listed h values are for uncoupled heat-transfer-only runs. 出处：final_project/topology_sweep_results.csv；报告 §3.1；课程 §2.1–2.2（L89–91）；邮件答复 2026-12-06。
- **备答**：
  - Q: Is there an AM-specific feature?  A: Not in the printed part: it keeps straight fins. The pin array was the AM candidate we actually ran, and it came out 18 percent worse; lattice and segmented fins were screened in the 1D model and were no better either.
  - Q: Why does the screen read about 1.06 K/W while slide 6 reads 1.606?  A: Different geometry and model. The screen rows are 16-28 fins of 0.8 mm, 28 mm tall, without a land ring, in a 1D model; 1.606 is the conjugate model on the printed 13-fin part.
  - Q: Did simulation drive the design?  A: Yes. The 100-pin array was built and run in the coupled model before the freeze, at 65 W and 2.2 m/s; it gave 1.893 K/W against 1.606 for the straight-fin design, so it was dropped and the straight-fin part was printed.
  - Q: Where is the h = 30 / 50 / 80 check?  A: Not needed for us: the instructor answered in writing on 2026-12-06 that a model coupling heat transfer in solid and fluid needs no h-value check; those values are for uncoupled, heat-transfer-only runs. The 1D trend, 2.07 / 1.53 / 1.19 K/W, is still shown on the slide as a 1D estimate.
- **换页**：“[Speaker B] now takes you through the model behind these numbers.” (A → B)

### 第 4 页 · Conjugate CFD: flow and heat solved together

**共轭传热模型** ｜ Speaker B · 35 s ｜ 不假设对流系数：流场直接求解，并把热量带走。

- **画面**：domain.png（流场域剖面）；dp.png（压降）；三个大数字；S-FAN
- **英文口播稿**：This is the model: conjugate heat transfer, so the heat transfer coefficient is an output, not an input. 65 watts enter through the contact face. Air comes in from a forty-millimetre face at 2.2 metres per second and leaves through the four sides at zero pressure. That is 7.46 CFM, about nineteen percent of the fan's rated flow, so it is a through-sink check. The pressure drop across the sink is 15.7 pascals.
- **中文要点**：讲模型边界：CHT（h 是输出不是输入）；65 W 接触面；40×40 入口 2.2 m/s、25 °C；四侧 0 Pa；重力未开。7.46 CFM 约为额定 40 CFM 的 19%，说成“过鳍校核（through-sink check）”即可，一句带过。压降两点：15.7 Pa（L1）、17.2 Pa（41×41）。右下：92 mm 风扇域的过鳍流量比例填进 team_results.csv 后，灰框自动换成百分比数字。
- **工况与出处**：Inlet 40 × 40 mm at 2.2 m/s = 7.46 CFM; the 41 × 41 mm case carries 7.84 CFM; Δp 15.7 Pa (L1, 65 W fine-mesh inlet mean pressure) and 17.2 Pa (41 × 41 case); 316L k = 16 W/(m·K). 出处：报告 §2.1、§3.2（L36、L70）。
- **备答**：
  - Q: Why 40 × 40 and not 92 × 92?  A: The model sends the whole inlet through the sink, so it is a through-sink check. The 92 × 92 mm flow model adds the bypass.
  - Q: Where is h = 50?  A: h is solved, not prescribed. The course's h = 50 baseline and the 30/50/80 check use a separate solid model (slide 3).
  - Q: Is 15.7 Pa the fan operating point?  A: No, it is the through-sink check; the 40 CFM point is not modelled.
  - Q: How much of the inlet flow passes through the fins?  A: The 92 × 92 mm flow model gives that number; until it is in team_results.csv, say only that 10.6% on slide 6 is an area ratio.
- **换页**：“How far can that model be trusted? Several checks.” (B continues)

### 第 5 页 · Three meshes, two powers: fine mesh adopted

**校核：网格、功率、1D 估算** ｜ Speaker B · 35 s ｜ R_hs 从粗网格到细网格变化约 10%；报告采用细网格。

- **画面**：mesh.png；三张 COMSOL 网格截图；四个大数字；注
- **英文口播稿**：Three checks. The mesh: three levels from 319,600 to 4.85 million elements, with element quality improving as the mesh refines. The resistance rises with each refinement, five percent and then four point four, so we report the fine level, the most conservative. Second, power: at 65 and at 88 watts the resistance differs by under two percent. Third, the 1D estimate lands within five percent of the CFD value.
- **中文要点**：三档网格的最小单元质量随加密上升（0.0463 → 0.0819）；R 随加密上升 5.27% / 4.42%，采用细档（三档里最保守）。2% 判据未达到，照实说一句“still above the 2% criterion”，不展开、不说“网格无关”。功率校核：65 W 与 88 W 的 R 相差 1.9%。第四个数字：1D 估算 1.530 与 CFD 1.606 相差 5% 以内；不要说“CFD 验证了设计”。图里与注里的网格值都是 88 W。
- **工况与出处**：At 88 W: R_hs 1.4268 / 1.5061 / 1.5757 K/W; T_base,avg 423.71 / 430.69 / 436.81 K; minimum quality 0.0463 / 0.0579 / 0.0819. 65 W on the fine mesh: 1.606 K/W, 1.9% from the 88 W value. 1D estimate 1.530 K/W (fixed mass flow 0.00370 kg/s, h = 50); 41 × 41 case at 65 W: 1.5812 K/W (−1.5% from 1.606). 出处：报告 §2.3 与 Table 2（L40）、§3.1（L67–68）、§3.3 与 Table 3（L72）。
- **备答**：
  - Q: Is the mesh independent?  A: Not by the 2% criterion: the last step is still 4.42%. The fine level is adopted and the step is declared.
  - Q: 4.41% or 4.42%?  A: 4.42% by (1.5757 − 1.5061) / 1.5757; the report text says 4.41% and should be harmonised.
  - Q: Would a finer mesh change the verdict?  A: Not run beyond the fine level.
  - Q: Did any candidate get dropped on CFD evidence?  A: Yes: the 100-pin array was run in the coupled model before the freeze and came out 18% worse than the straight-fin design, so it was not printed.
- **换页**：“So here is what the model predicts.” (B continues)

### 第 6 页 · Predicted 129.4 °C at 65 W; 1.606 K/W for the sink

**预测性能** ｜ Speaker B · 40 s ｜ 细网格上的共轭模型，过鳍入口；92 mm 风扇算例未做一事只在口播和备答里各说一次，不写在页面上。

- **画面**：gauge.png；p4_temp_a.png（COMSOL 表面温度，未改动）；浅灰带内三个大数字
- **英文口播稿**：At 65 watts on the fine mesh, the base averages 129.4 degrees Celsius, and the heat-sink resistance is 1.606 kelvin per watt. The allowable rise is 70 kelvin, which would need 1.077, so this is 1.49 times higher; at the 88-watt peak it reaches 163.7 degrees. Two things set that number: conduction along the 316L fins, about a tenth of copper, and the open inlet area, 10.6 percent of the fan face. This result covers the through-sink inlet; the 92-millimetre fan case has not been run.
- **中文要点**：报主数字：65 W、细网格、CHT，基板平均 129.4 °C，R_hs 1.606 K/W，是 1.077 K/W 目标的 1.49 倍；88 W 峰值 163.7 °C。只说一次，语气是陈述结果，不是道歉。两个原因各一句：316L 导热（k = 16）和顶部净开口 ≈ 900 mm²（10.6%，面积比）。工况限定一句带过：过鳍入口，92 mm 风扇算例未做。129.4 °C 是基板平均温度，不是 CPU 温度。
- **工况与出处**：R_hs = (402.55 − 298.15) / 65 = 1.606 K/W; T_max 405.28 K; target (95 − 25) / 65 = 1.077 K/W; 88 W: T_base,avg 436.81 K (163.7 °C), R_hs 1.5757 K/W on the fine mesh. Net top opening ≈ 900 mm² (36 × 36 opening minus 11 fin tops) against a fan face of 8,464 mm²; hub Ø33–41 mm assumed. 出处：报告 §3.1（L67）、§2.2（L38）。
- **备答**：
  - Q: Is 129.4 °C the CPU temperature?  A: No, it is the base average of the heat-sink model; the CPU runs hotter once grease and contact are included.
  - Q: Would more airflow fix it?  A: Not on its own; the 1D trend on slide 3 shows diminishing returns because conduction is the bottleneck.
  - Q: Is 10.6% the flow ratio?  A: No, an area ratio. The flow split comes from the 92 × 92 mm model.
- **换页**：“That is the prediction. [Speaker C] covers how the part was built and how it will be tested.” (B → C)

### 第 7 页 · Printed upright at E = 66.7 J/mm³

**L-PBF 打印** ｜ Speaker C · 55 s ｜ E = P / (v · t · h) 落在 316L 文献窗口 60–100 J/mm³ 内。

- **画面**：window.png；S-PART（实物照片位）；打印记录五行；两处对照点（bridge_top.png、cavity_section.png）
- **英文口播稿**：The part was built by laser powder bed fusion in 316L, with the base flat on the platform and the fins growing upright, so they are self-supporting vertical walls. The recorded parameters are 200 watts, one metre per second, 0.1 millimetre hatch and 30-micron layers, with the hatch rotated 67 degrees between layers. That puts the volumetric energy density at 66.7 joules per cubic millimetre, inside the 316L literature window of 60 to 100. Two contour passes and a chessboard field in the base are there to limit residual stress. For the CAD-to-part comparison we look at two points: the land bridges over the fin gaps, and the two-millimetre recess above the fin tips.
- **中文要点**：参数来自打印记录；E = 66.7 J/mm³ 在 316L 文献窗口 60–100 的中下部，但 E 本身不证明打印质量，只用于定位。取向：基板平放、鳍片竖直，自支撑，无需内部支撑。最后两句用平常语气讲“看哪里”：顶圈在鳍缝上的搭桥下表面、鳍尖上方的凹腔。实物照片：存到 assets/ 下并把文件名填进 team_results.csv 的 part_photo，灰框自动换成照片；卡尺一行填 caliper_note。
- **工况与出处**：E = P / (v · t · h) = 200 / (1000 × 0.03 × 0.10) = 66.7 J/mm³; line energy P / v = 0.20 J/mm. Scan strategy: 2 contour passes, stripe hatch rotated 67° between layers, chessboard base field, contour/skin 10–20% lower energy on thin walls, raft and edge supports at the base edges. Points to inspect: (i) about 20 land bridges of 2.167 mm, above the < 1 mm rule of thumb; (ii) fin tips 2 mm below the land top. 出处：报告 §4（L86–88）、§5 与 Table 5。
- **备答**：
  - Q: Does E = 66.7 J/mm³ prove good quality?  A: No; it only positions the point in the literature window.
  - Q: Where does the 60–100 J/mm³ window come from?  A: From the 316L process window cited in report §4; the course asks for a cited window, so name that reference once the report side has added it.
  - Q: Why keep the bridges?  A: The land ring is the fan seat; it spans the gaps and is declared as a print-risk point.
  - Q: Is the mass weighed?  A: 138.6 g is the CAD value; the scored ρ_rel uses the weighed mass over 512 g.
- **换页**：“The part is built. The last slide is how it will be tested.” (C continues)

### 第 8 页 · After the talks: what the rig will measure

**测试环节怎么测、怎么比** ｜ Speaker C · 55 s ｜ 先讲后测（课程指南 §3）：这一页讲怎么计分、怎么对照。

- **画面**：两张课程台架照片；四步流程箭头；compare.png；指标表；结论句
- **英文口播稿**：Last, the testing block. Talks come first and the test follows, so no team has a measured number yet. Each team gets about seven minutes on one rig: two minutes to mount, four minutes under load, one minute to swap. The score is the average of the final sixty seconds. From that, the course computes R_eff, the resistance of the whole mounted system, the relative density from the weighed mass, and a figure of merit against the stock cooler. One point for reading the result: our 1.606 is the sink body alone. The measured number also carries the grease and the real fan flow, so the two are compared with that difference stated, not subtracted. Thank you.
- **中文要点**：先说明日程：课程安排是先讲后测（课程指南第 3 节），所以今天没有实测值，这一页只讲“测什么、怎么算”。流程（课程原表）：0–2 分钟安装与基线、2–5 分钟满载、5–6 分钟计分（末 60 秒平均，负载不停）、6–7 分钟换件，共约 7 分钟。指标：R_eff（整机）、ρ_rel（称重/512 g）、FoM（对原装散热器）。最后一句：1.606 是本体 R_hs，与整机 R_eff 不是同一个量，对照时把差别说清楚，不相减。幻灯片上没有任何实测值，也不要口头预报结果。
- **工况与出处**：Course guide L39–40 (8 min talks, then supervised testing), L124–137 (7 min per team: 0–2 mount, 2–5 fixed load, 5–6 scoring interval = final 60 s, 6–7 swap), L140–161 (R_eff, ρ_rel, FoM); same CPU, board, BIOS, fan and grease for every team. 出处：课程 §3、§3.1；报告 §1（指标定义）、§6。
- **备答**：
  - Q: Where are your measured results?  A: The testing block follows the presentation block (course guide §3), so no team has data during the talks. We compare on the course data sheet right after our slot.
  - Q: Is P_CPU the 65 W TDP?  A: No. The rubric marks down TDP used instead of the measured package power, so the data sheet uses the logged package power.
  - Q: What do you predict for R_eff?  A: We have not published an R_eff number. 1.606 K/W is the sink body alone under the modelled through-sink condition; the measured R_eff also includes the TIM and the real fan flow.
  - Q: Is the mass weighed?  A: 138.6 g is the CAD value; the scored ρ_rel uses the weighed mass over 512 g.
- **换页**：Close. “Thank you — we are ready for questions.” Stay on this slide for Q&A.

## 五、数字出处

| 数字 | 出处 | 必带的限定 |
|---|---|---|

| 1.606 K/W、402.55 K = 129.4 °C、405.28 K | 报告 §3.1（L67） | L1 CHT、65 W、细网格；基板平均，不是 CPU 温度 |
| 436.81 K = 163.7 °C、1.5757 K/W | 报告 §3.1（L67）、Table 2 | 88 W |
| 1.4268 / 1.5061 / 1.5757 K/W；+5.27% / +4.42% | 报告 §2.3 与 Table 2（L40） | 三档网格，88 W；4.42% 为复算值，报告正文写 4.41% |
| 1.9% | 65 W 与 88 W 的 R_hs 相对差 | 细网格 |
| 1.530 K/W；2.07 / 1.53 / 1.19 K/W | 报告 §2.1（L36）、§3.1（L67） | 1D estimate；h = 30 / 50 / 80 |
| 拓扑筛选四个值与质量 | data/topology_sweep_results.csv（2026-11-27） | 1D series model；图上已对直翅归一化；不与 1.606 直接比 |
| 2.2 m/s、7.46 CFM、15.7 Pa、17.2 Pa | 报告 §2.1、§3.2（L36、L70） | 入口为 40×40 面，约额定风量的 19%；17.2 Pa 属 41×41 算例 |
| 16 W/(m·K)；≈ 900 mm² = 10.6% | 报告 §2.2（L38）、课程 L83 | 10.6% 是面积比，不是流量比 |
| 17,328 mm³、138.6 g、ρ_rel 0.271 | 报告 §1（L13） | CAD 值；称重后换成 m / 512 g |
| E = 66.7 J/mm³；P / v = 0.20 J/mm | 报告 §4（L88） | E 只用于定位，不证明打印质量 |
| 每队约 7 分钟；末 60 s 平均 | 课程 L124–137 | 测试在全部展示之后 |

## 六、需要团队知道的口径问题

1. 报告 §2.3 正文写 4.41%，复算 (1.5757 − 1.5061) / 1.5757 = 4.42%；幻灯片用 4.42%，报告需统一。

2. “about 20” 处搭桥与俯视图的 24 处（12 缝 × 两端）不一致；幻灯片不写数量，报告需取一。

3. 拓扑筛选的直翅是 16–28 片、0.8 mm、28 mm 高，不是打印的 13 片 1.0 mm 件：所以图上做归一化，备答里有说明。

4. 深槽（2.167 × 26 mm）只作加工性论据，不当 AM 专属特征讲；课程判据见 L54–56。

5. 评分表的“candid comparison of prediction and measurement”在展示时做不了；建议向老师或 TA 确认测试后怎么交。

6. 报告 §4 的 316L 工艺窗口 60–100 J/mm³：报告正文的提取文本里没有找到文献条目，而课程 L107 要求 “a cited 316L process window”。请核对报告是否已给出出处；讲者要能说出该文献。

## 七、相对 v0.2 的改动

| 项 | v0.2 | v0.3 |
|---|---|---|

| 结构 | 八页并列，看不出分段 | 四段式（Design / Simulation / Build / Test）+ 章节导航 + 开场路线图 |
| 顺序 | 第 2 页先报超温 | 设计 → 仿真 → 预测 → 打印 → 测试；结果只讲一次 |
| 标题 | “no AM-specific feature”“Why it falls short”等自述式标题 | 陈述句，写做了什么、查到了什么 |
| AM 与变体 | 两个“Pending”灰框 | 98 个候选的 1D 拓扑筛选图 + 决策句（读原始 CSV 现算） |
| 第 8 页 | “Measured 12-07”列，默认展示前能拿到实测值 | 测试方案页，无任何实测值；先讲后测 |
| 待填项 | 7 个灰框 | 3 个内容位，由 team_results.csv 驱动；填数后自动换成正式内容 |
| 版式 | 标题 + 细线 + 图和小字 | 深蓝开场页；字号 40 / 30 / 20 / 18 / 15 / 12，最小 12 pt；每页一个重心 |


旧版全文保留在 `_archive/`（v0.1 六页文字版、v0.2 八页图文版及其大纲和分工）。

