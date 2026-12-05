# SMMG3810 Roadshow 演示大纲（双语 Bilingual · v0.2 · 8 页）

> **配套文件 / Files**（均在 `team_repo_clean/draft_ppt/`）
> - 幻灯片 `SMMG3810_roadshow_v0.2.pptx`：英文，8 页，每页 2–5 张图，正文只留结论与数字
> - 讲者备注：每页双语（英文口播稿 + 中文要点 + 工况 + 备答 + 换页词）
> - `Speaker_Division_三人分工.md`、`PPT风格规范与交接说明.md`
>
> **依据 / Sources**：课程原文（309 行，记作“课 L##”）；报告正文 `报告正文_docx提取.txt`（196 行，记作“报 L##”）。
> **语言 / Language**：幻灯片英文；本大纲与备注双语。幻灯片只放结论和数字，细节由讲者口播。
> **取代**：`final_project/PPT大纲_2026-12-05.md`（旧稿保留备查，其主数字 1.5757 / 127.4 °C / 1.46× 已作废）与六页文字版 v0.1（`_archive/`）。

---

## 0. 一页速览 At a glance

| # | Title on slide | 中文标题 | 主视觉 Main visual(s) | Speaker | s |
|---|---|---|---|---|---:|
| 1 | What we built: a 13-fin plate heat sink, 30 mm tall | 我们做了什么：13 片直鳍板翅散热器，高 30 mm | 课程 Fig. 3b 流路剖面 + 本队 CAD 渲染 | A | 35 |
| 2 | Predicted 129.4 °C at 65 W — 34.4 K over the limit | 预测 129.4 °C，超 95 °C 达 34.4 K | COMSOL 表面温度图 + 温度/热阻标尺图 | A | 40 |
| 3 | Frozen before simulation; no AM-specific feature | 先冻版后仿真；成品无 AM 专属特征 | 四步流程条 + 课程 Fig. 1/2 + 本件剖面图 | A | 35 |
| 4 | Model: through-sink CHT at 19% of the rated flow | 模型：额定风量 19% 的过鳍 CHT 校核 | 流场域剖面示意 + 压降图 | B | 35 |
| 5 | Mesh check: R<sub>hs</sub> still rises 4.42% at the last step | 网格检查：最后一级仍差 4.42% | 网格曲线 + 三档网格截图 | B | 35 |
| 6 | Why it falls short: 316L conduction, 10.6% inlet | 为何不达标：316L 导热与 10.6% 进风口 | COMSOL 温度/速度切片 + 风扇面对比图 | B | 40 |
| 7 | L-PBF build: E = 66.7 J/mm³, two known deviations | 打印：E = 66.7 J/mm³，两处已知偏差 | 工艺窗口图 + CAD + 两张偏差示意图 | C | 55 |
| 8 | Test day: R<sub>eff</sub> is measured; 1.606 K/W is R<sub>hs</sub> | 实测日：测的是整机 R<sub>eff</sub> | 两张台架照片 + 流程条 + 对照表 | C | 55 |

合计 330 s + 30 s 缓冲 = 360 s。A 110 / B 110 / C 110。

---

## 1. 老师要求对照 Requirement map

| Course requirement（原文） | 中文 | 落在哪页 | 状态 |
|---|---|---|---|
| “Slides (maximum 8 content slides)”（课 L38） | 内容页 ≤ 8 | 8 页 | 已满足 |
| “Cover the design rationale”（课 L120） | 设计理由 | P1、P3 | 已覆盖 |
| “the AM-specific features”（课 L120） | AM 专属特征 | P3 | 已覆盖：照实说明成品没有；候选待补（S-AM） |
| “COMSOL evidence and iterations”（课 L120–121） | COMSOL 证据与迭代 | P4、P5、P6；P3 说明未做仿真迭代 | 证据已覆盖；“迭代/变体改变了哪个决定”待补（S-SWEEP） |
| “L-PBF choices”（课 L121） | 打印工艺选择 | P7 | 已覆盖 |
| “the printed part”（课 L121） | 打印件 | P7 | 照片与卡尺待补（S-PART） |
| “predicted performance”（课 L121） | 预测性能 | P2、P6；P8 给预测口径 | 已覆盖 |
| “Every member speaks”（课 L122） | 每人都讲 | A/B/C 各 110 s | 已满足 |
| “h = 50 baseline and 30/50/80 sensitivity”（课 L78、L91、L230–235） | h 三档 | P4 | 未完成：空槽 S-H |
| “Report what fraction of the inlet flow passes through the fin field”（课 L86–88） | 过鳍流量比例 | P6 | 未完成：空槽 S-FAN |
| “Clear six-minute story … candid comparison of prediction and measurement”（课 L282–287） | 六分钟叙事、坦诚对照 | 330 s + 30 s；P8 | 已满足；实测列待填（S-TEST） |

---

## 2. 逐页大纲 Page by page

### P1 · What we built: a 13-fin plate heat sink, 30 mm tall
**我们做了什么：13 片直鳍板翅散热器，高 30 mm** ｜ Speaker A · 35 s

- **一句话结论 / One message**：零件是什么、多大、多重。
- **图 / Visuals**：课程 Fig. 3(b)“section · flow: fan → sink → CPU”（左）；本队 v2 CAD 渲染（右）；底部五个数字卡。
- **EN script**：This is what we built: a plate-fin heat sink in 316L, printed by laser powder bed fusion. Thirteen straight fins, one millimetre thick and twenty-six tall, on a two-millimetre base, with a land ring on top that seats the fan. It is thirty millimetres high, inside the forty-millimetre box, and 138.6 grams as modelled. Air comes down from the fan and leaves sideways.
- **中文要点**：指着图讲，左图是课程要求，右图是我们的零件。数字只报 13、30 mm、138.6 g 三个。

| 数字 Number | 出处 Source | 必须带的限定 Qualifier |
|---|---|---|
| 13 fins, 1.0 × 40 × 26 mm；pitch 3.167 mm；gap 2.167 mm | 报 L13 | — |
| 2 mm base + 26 mm fins + 2 mm land = 30 mm | 报 L13 | 总高在 40 mm 包络内 |
| 36 × 36 mm top inlet；land ring | 报 L13 | 风扇坐在 z = 30 的顶圈上 |
| 138.6 g；ρ<sub>rel</sub> = 138.6 / 512 = 0.271 | 报 L13；课 L148–152 | **CAD 设计值**；512 g 是 40×40×40 实心参考质量，不是零件质量 |

- **必说 / Must say**：138.6 g 是 CAD 值，不是称重值。
- **禁语 / Must not say**：不要把本件说成满足“fin tips coplanar with the land”——鳍尖比顶圈低 2 mm，这是偏差（见 P7）。
- **备答 Q&A**：
  - 为什么直鳍加顶圈？→ 顶圈给风扇平座，2.167 mm 缝是清粉通道（报 §4）；鳍尖低 2 mm 列为偏差。
  - 138.6 g 是实测吗？→ 不是；计分的 ρ<sub>rel</sub> 用称重除以 512 g。
- **换页 / Transition**：“Here is the performance we predict for this part.”（A 继续）

### P2 · Predicted 129.4 °C at 65 W — 34.4 K over the limit
**预测 129.4 °C，超限 34.4 K** ｜ Speaker A · 40 s

- **一句话结论**：先给结论——现有模型下不达标。
- **图 / Visuals**：COMSOL 表面温度图（报 Fig. 4a，原图未改）；温度标尺与热阻对比图（按报 L67 现画）；一句范围声明。
- **EN script**：The predicted result comes first. This is the surface temperature at 65 watts from the conjugate model, on the fine mesh. The base averages 402.55 kelvin, 129.4 degrees Celsius. That is 34.4 kelvin above the throttle limit. In resistance terms, 1.606 kelvin per watt against a target of 1.077: one and a half times too high. At the 88-watt peak it reaches 163.7 degrees. One caveat: the real 92-millimetre fan case was not run.
- **中文要点**：402.55 K = 129.4 °C 是基板平均温度，不是 CPU 温度；1.606 对 1.077 是 1.49 倍；88 W 峰值 163.7 °C。主动说 92 mm 风扇算例未做。

| 数字 | 出处 | 限定 |
|---|---|---|
| R<sub>hs</sub> = 1.606 K/W；T<sub>base,avg</sub> = 402.55 K = 129.4 °C；T<sub>max</sub> = 405.28 K | 报 L67 | **L1 CHT、65 W、细网格**；基板平均 |
| +34.4 K = 129.4 − 95 | 复算 | 对 95 °C 节流线 |
| 目标 1.077 K/W = (95 − 25) / 65；1.49× = 1.606 / 1.077 | 复算 | — |
| 88 W：436.81 K = 163.7 °C；R<sub>hs</sub> 1.5757 K/W | 报 L67 | 同一细网格 |

- **必说**：92 mm 风扇算例未做，结论只限现有模型工况。
- **备答**：129.4 °C 是 CPU 温度吗？→ 不是，是散热器模型基板平均；加硅脂与接触后 CPU 更热。加大风量能解决吗？→ 单靠风量不行，报 §3.1 的 1D h 趋势说明对流侧收益递减，瓶颈是 316L 导热。
- **换页**：“Before these numbers existed, the geometry was already fixed. Here is the sequence.”（A 继续）

### P3 · Frozen before simulation; no AM-specific feature
**先冻版后仿真；成品无 AM 专属特征** ｜ Speaker A · 35 s

- **一句话结论**：仿真没有迭代设计；成品没有 AM 专属特征。
- **图 / Visuals**：四步流程条（1D 估算 → 冻版 → 打印 → COMSOL 事后校核）；课程 Fig. 1（TPMS/异构散热器示例）与 Fig. 2（曲面鳍打印件）；本件剖面图；两个空槽 S-AM、S-SWEEP。
- **EN script**：The order matters. The geometry was frozen from 1D estimates and a mass target, then printed, and only then checked in COMSOL: 1.606 against 1.530, within five percent. Simulation did not iterate this design. And compared with what the course shows, our part is plain: straight fins and a land ring, no TPMS, lattice or graded fins. An AM candidate and a variant comparison are still pending; we will say so.
- **中文要点**：不说“COMSOL 优化了设计”。对着三张图对比：课程示例是 TPMS/曲面鳍，我们是直鳍+顶圈。两个空槽补到就填，补不到照实说未做。

| 数字 | 出处 | 限定 |
|---|---|---|
| 1D：R<sub>hs</sub> = 1.530 K/W | 报 L36、L72 | **1D estimate**；固定质量流 0.00370 kg/s、h = 50 |
| L1：1.606 K/W | 报 L72 | CHT、65 W、细网格；与 1D 相差 5% 以内 |

- **必说**：成品没有 AM 专属特征（报 L115）。
- **禁语**：“COMSOL 优化了设计”“仿真驱动了设计”。
- **备答**：为什么没有 AM 特征？→ 本版优先可制造性、网格效率与质量指标（报 §5）；曲面/渐变鳍与局部点阵列为后续方向；课程规定每队只打一件、不重打。仿真改变了哪个决定？→ COMSOL 没有；鳍数、间距与质量由 1D 估算和质量目标在打印前定下。
- **换页**：“[Speaker B] now takes you through the model that produced these numbers.”（A → B）

### P4 · Model: through-sink CHT at 19% of the rated flow
**模型：额定风量 19% 的过鳍 CHT 校核** ｜ Speaker B · 35 s

- **一句话结论**：模型把入口空气全部压过散热器，只是过鳍校核，不是真实风扇工况。
- **图 / Visuals**：L1 流场域剖面示意（按报 L36 现画）；压降图（报 Fig. 5 同数据重绘）；三个数字卡；空槽 S-H。
- **EN script**：This is the model behind those numbers. It is conjugate heat transfer, so the heat transfer coefficient is an output. 65 watts enter through the contact face. Air comes in from a 40-millimetre square face at 2.2 metres per second and leaves through the four sides at zero pressure. That is 7.46 CFM, about nineteen percent of the fan's rated flow, so this is a through-sink check. Pressure drop is about 16 pascals.
- **中文要点**：CHT 里 h 是输出；65 W 接触面；40×40 入口 2.2 m/s、25 °C；四侧 0 Pa；重力未开。7.46 CFM 约为额定 40 CFM 的 19%。h 三档空槽：没跑就说没跑。

| 数字 | 出处 | 限定 |
|---|---|---|
| 入口 40 × 40 mm、2.2 m/s → 7.46 CFM | 报 L36 | 约为额定 40 CFM 的 19% |
| 41 × 41 mm 算例 7.84 CFM；Δp 17.2 Pa | 报 L36、L70 | L3；1D 阻力线仅作趋势 |
| L1 入口平均压力 15.7 Pa | 报 L70 | 65 W、细网格 |

- **必说**：这是 through-sink check，不是 92 mm 风扇工况。
- **禁语**：“老师豁免了 h”“h 三档已做”。
- **备答**：为什么不做 h = 30/50/80？→ 那是另一个纯固体导热模型，尚未跑；目前只有 1D h 趋势（2.07 / 1.53 / 1.19 K/W，1D estimate），不能替代。为什么是 40×40 而不是 92×92？→ 这正是局限；92×92 纯流场待补。
- **换页**：“How much can we trust that mesh? That is the next slide.”（B 继续）

### P5 · Mesh check: R<sub>hs</sub> still rises 4.42% at the last step
**网格检查：最后一级仍差 4.42%** ｜ Speaker B · 35 s

- **一句话结论**：三档网格未达 2% 判据，采用细档并声明差距。
- **图 / Visuals**：网格曲线（按报 Table 2 现画，含 ±2% 带）；三档 COMSOL 网格截图（报 Fig. 3 裁切）；三个数字卡；88 W 数值框。
- **EN script**：We ran three meshes, from 319,600 to 4.85 million elements. The resistance rises with every refinement: plus 5.27 percent, then plus 4.42 percent. Our criterion was 2 percent between adjacent levels, so the fine mesh is not yet independent, and we do not claim it is. We adopted the fine mesh and we declare the gap. All three levels converged, with minimum element quality above 0.04.
- **中文要点**：图里和框里的值都是 **88 W**。相邻差 5.27% / 4.42%，不说“网格无关”。

| 数字 | 出处 | 限定 |
|---|---|---|
| 319,600 / 1,029,017 / 4,851,517 单元 | 报 L40、Table 2 | — |
| R<sub>hs</sub> 1.4268 / 1.5061 / 1.5757 K/W | 报 Table 2 | **88 W** |
| T<sub>base,avg</sub> 423.71 / 430.69 / 436.81 K | 报 Table 2 | **88 W** |
| +5.27% = (1.5061 − 1.4268) / 1.5061；+4.42% = (1.5757 − 1.5061) / 1.5757 | 复算 | 以较细档为分母 |
| 最小质量 0.0463 / 0.0579 / 0.0819 | 报 L40 | 均 > 0.04 |

- **待统一**：报告 §2.3 正文写 4.41%，复算为 4.42%；幻灯片用 4.42%，报告需同步。
- **备答**：更细的网格会改变结论吗？→ 细档以内未再跑；R<sub>hs</sub> 每次加密都上升，且 65 W 结果超温升预算约 49%，不是网格量级的差别。
- **换页**：“So the number stands. The question is why it is so high.”（B 继续）

### P6 · Why it falls short: 316L conduction, 10.6% inlet
**为何不达标：316L 导热与 10.6% 进风口** ｜ Speaker B · 40 s

- **一句话结论**：两层瓶颈——材料导热、顶部进风面积。
- **图 / Visuals**：COMSOL 温度切片与速度切片（报 Fig. 4b、4c，原图未改）；92 mm 风扇面对比顶部净开口示意（按报 L38 现画）；空槽 S-FAN。
- **EN script**：Two things limit it. On the left, the temperature slice: the fins are hot at the base and cool toward the tips. 316L conducts about a tenth of copper, so the conduction path is the bottleneck, and more airflow would return little. On the right, the top view: the fan face is 92 by 92, but the net opening above the fins is only about 900 square millimetres, 10.6 percent. That is an area ratio. The actual flow ratio is still pending.
- **中文要点**：10.6% 是**面积比**，不是流量比；流量比未知；92 mm 算例未做。

| 数字 | 出处 | 限定 |
|---|---|---|
| 316L k = 16 W/(m·K)，约为铜的十分之一 | 报 L67 | — |
| 顶部净开口 ≈ 900 mm²；风扇面 8,464 mm²；10.6% | 报 L38 | **面积比**（an area ratio, not a flow ratio） |
| 风扇毂 Ø33–41 mm | 报 L38 | **假定范围**，非实测 |

- **禁语**：“89% 是旁通率”“10.6% 是流量比例”。
- **备答**：10.6% 是流量比吗？→ 不是；流量比需要 92×92 流场模型（待补）。约 89% 是实测旁通吗？→ 不是，是“仅顶部进风、均匀面速”的几何估算。
- **换页**：“That is the prediction and its limits. [Speaker C] covers the build and the test plan.”（B → C）

### P7 · L-PBF build: E = 66.7 J/mm³, two known deviations
**打印：E = 66.7 J/mm³，两处已知偏差** ｜ Speaker C · 55 s

- **一句话结论**：工艺参数与取向成立；两处几何偏差照实说；实物照片待补。
- **图 / Visuals**：P–v 工艺窗口图（报 Fig. 6 同数据重绘）；本件 CAD 作参照；空槽 S-PART；四个参数卡；两张偏差示意图（顶圈搭桥俯视、鳍尖凹腔剖面）。
- **EN script**：The part was built by laser powder bed fusion in 316L, with the base flat on the platform and the fins growing upright, so no internal supports were needed. The recorded parameters are 200 watts, one metre per second, 0.1 millimetre hatch and 30-micron layers. That gives a volumetric energy density of 66.7 joules per cubic millimetre, in the lower-middle of the published window. Two deviations are known. The land ring bridges the fin gaps, about twenty spans of 2.167 millimetres, above the one-millimetre rule of thumb. And the fin tips sit two millimetres below the land, leaving a cavity under the fan hub. The photo and caliper comparison are still to be added.
- **中文要点**：E = 66.7 J/mm³ 在 316L 文献窗口 60–100 的中下部，但 E 本身不证明打印质量。基板平放、鳍片沿 z 竖直生长，无需内部支撑。

| 数字 | 出处 | 限定 |
|---|---|---|
| P 200 W；v 1000 mm/s；hatch 0.10 mm；layer 30 µm | 报 L88、Table 4 | 打印记录（2026-11-27 制造方案） |
| E = P / (v · t · h) = 66.7 J/mm³ | 报 L88 | 体积能量密度；文献窗口 60–100 J/mm³ |
| P / v = 0.20 J/mm | 报 L88 | 线能量 |
| 约 20 处 2.167 mm 搭桥；< 1 mm 经验值 | 报 L87、Table 5 | 悬空投影经验限值 |
| 鳍尖 z = 28，顶圈 z = 30，差 2 mm | 报 L13、L114 | 36 × 36 × 2 mm 凹腔面向风扇毂 |

- **待统一**：俯视图标出 24 处搭桥（12 条缝 × 两端），报告写“about 20”；二者取一并同步。
- **备答**：E 能证明质量吗？→ 不能，只定位工艺点。为什么保留搭桥？→ 顶圈是风扇座，列为打印风险点。
- **换页**：“The part is built, so the last question is what the test rig will measure.”（C 继续）

### P8 · Test day: R<sub>eff</sub> is measured; 1.606 K/W is R<sub>hs</sub>
**实测日：测的是整机 R<sub>eff</sub>，不是我们的 R<sub>hs</sub>** ｜ Speaker C · 55 s

- **一句话结论**：台架测整机 R<sub>eff</sub>；R<sub>hs</sub> 与 R<sub>eff</sub> 不相减、不互换。
- **图 / Visuals**：课程台架照片两张（Fig. 4 与课程 PDF 第 5 页照片）；流程条（2 min / 4 min / last 60 s / 1 min）；对照表（含空槽 S-REFF、S-TEST）；一句声明。
- **EN script**：Finally, what happens on test day. The rig runs a fixed load and scores the average of the final sixty seconds. From that we get the effective resistance of the whole mounted system, including the grease and the CPU, plus the relative density from weighing, the reference cooler's temperature rise, and the figure of merit. One caution: our 1.606 is the heat-sink body alone. It is not compared directly with the measured system number, and the two are never subtracted. The predicted system value adds a stated increment for grease and contact; that interval is still being finalised. Whatever the measurement gives, we will report the gap against this prediction and explain it. Thank you.
- **中文要点**：实测值今天没有，不预报结果；只承诺给出坦诚对照。

| 指标 Metric | 定义 Definition | 预测 / 设计值 | 12-07 实测 |
|---|---|---|---|
| R<sub>hs</sub>（散热器本体） | (T<sub>base,avg</sub> − T<sub>amb</sub>) / P | 1.606 K/W（65 W，L1 CHT，细网格） | 不在课程数据表内 |
| R<sub>eff</sub>（整机） | (T<sub>CPU,avg</sub> − T<sub>amb,avg</sub>) / P<sub>CPU,avg</sub>，末 60 s | **S-REFF 待补**：1.606 K/W + 硅脂/接触增量 | **S-TEST** |
| ρ<sub>rel</sub> | m / 512 g | 0.271（CAD 值） | **S-TEST**（称重） |
| ΔT<sub>ref</sub> | 同平台同日原装铝散热器 | 参考值，台架记录 | **S-TEST** |
| FoM | (ΔT<sub>ref</sub> − ΔT<sub>eff</sub>) / ρ<sub>rel</sub> | 测后计算 | **S-TEST** |

出处：报 L14、L133–146；课 L124–142、L161。

- **必说**：P<sub>CPU</sub> 用实测封装功率，不是 65 W TDP（评分表 Poor 栏点名）。
- **备答**：R<sub>eff</sub> 预测多少？→ 基准是 L1 的 1.606 K/W 加一个写明依据的硅脂/接触增量，区间今天未定，测前给出并对照。为什么没测 R<sub>hs</sub>？→ 课程数据表报 R<sub>eff</sub>、ρ<sub>rel</sub>、ΔT<sub>ref</sub>、FoM；R<sub>hs</sub> 是仿真指标，在 L1/L2/L3 间交叉核对。
- **收尾**：“Thank you — we are ready for questions.” 停留本页答问。

---

## 3. 配图清单 Figure sources

| 图 File | 用于 | 来源类型 | 说明 |
|---|---|---|---|
| `assets/course/p4_img1_Image51.png` → `gen/course_fig3b.png` | P1 | 课程插图（裁取 (b) 面板） | 课 L115–117 Fig. 3 |
| `assets/cad_v2_iso.png` | P1、P7 | 本队 CAD 渲染 | `final_project/platefin_v2/PlateFin_v2_ISO.png` |
| `assets/p4_temp_a.png`、`gen/slice_temp.png`、`gen/slice_vel.png` | P2、P6 | 报告 Fig. 4 原图裁切 | **未改色、未裁画面内容**；坐标刻度偏小，建议 COMSOL 负责人重导出大字号版替换 |
| `gen/gauge.png` | P2 | 现画 | 报 L67 数值 |
| `assets/course/p1_img1_Image26.jpg`、`p1_img2_Image27.jpg` | P3 | 课程插图 | 课 Fig. 1、Fig. 2 |
| `gen/section_ours.png` | P3 | 现画 | 报 L13 几何 |
| `gen/domain.png` | P4 | 现画 | 报 L36 边界 |
| `gen/dp.png` | P4 | 报 Fig. 5 同数据重绘 | 两点 15.7 / 17.2 Pa 与 1D 线不变，仅放大字号 |
| `gen/mesh.png` | P5 | 现画（取代含旧值的 image2） | 报 Table 2，88 W |
| `gen/mesh_a/b/c.png` | P5 | 报告 Fig. 3 裁切 | 仅裁掉内嵌标题行，标题改为幻灯片原生文字 |
| `gen/footprint.png` | P6 | 现画 | 报 L38；风扇毂为假定范围 |
| `gen/window.png` | P7 | 报 Fig. 6 同数据重绘 | E = P/(v·t·h)，窗口 60–100 J/mm³ |
| `gen/bridge_top.png`、`gen/cavity_section.png` | P7 | 现画 | 报 §5 Table 5 (i)(ii) |
| `assets/course/p6_img1_Image57.jpg`、`p5_img1_Image54.jpg` | P8 | 课程照片 | 课 Fig. 4 与第 5 页照片 |

现画图由 `make_figures.py` 生成，裁切由 `prep_images.py` 生成，改数后重跑即可。

---

## 4. 空槽清单 Slots（灰底虚线，形状名即 ID）

| ID | 页 | 现有文案（EN） | 取得后填什么 | 最终未取得时写 |
|---|---|---|---|---|
| `S-AM` | P3 | Pending: an AM candidate checked under the same conditions | 候选几何、功能、同工况 R<sub>hs</sub> 与质量 | Printed part has no AM-specific feature |
| `S-SWEEP` | P3 | Pending: which decision a variant or sweep changed | 两个可比变体或一次扫描 + 一句可核对的决策句；标注 1D 或 CHT | No same-condition variant comparison was run |
| `S-H` | P4 | Pending: h = 30 / 50 / 80 check — not yet run | 三档 h 与对应 R<sub>hs</sub>，注明施加面 | Standalone h check not completed |
| `S-FAN` | P6 | Pending: through-fin flow fraction | 92×92 流场模型的过鳍流量比例及积分截面 | Flow ratio not obtained |
| `S-PART` | P7 | Pending: photo of the printed part and caliper dimensions | 实物照片 + 卡尺尺寸（报 Fig. 7、Table 5 (iii)） | 保留灰槽 |
| `S-REFF` | P8 | Pending: 1.606 K/W + a TIM/contact term | R<sub>eff</sub> 预测区间及增量依据 | 预测区间未定 |
| `S-TEST` | P8 | 表内 “—” | 末 60 s 实测的 R<sub>eff</sub>、ρ<sub>rel</sub>、ΔT<sub>ref</sub>、FoM | 测前保留 |

---

## 5. 与旧版的差异 What changed

| 项 | 12-05 旧大纲 | v0.1 六页版 | **v0.2（本版）** |
|---|---|---|---|
| 页数 | 8 | 6 | **8**（课程上限） |
| 主数字 | 1.5757 / 127.4 °C / 1.46×（作废） | 1.606 / 129.4 °C / 1.49× | 同 v0.1 |
| 图 | 以文字为主 | 每页 1 张图，其余为文字表格 | **每页 2–5 张图**，正文 400–860 字符 |
| 分工 | A 115 / B 115 / C 100 s | 2/2/2 页，各 110 s | **3/3/2 页，各 110 s** |
| image2（含旧值 1.6062） | 作主图 | 禁用 | 用现画 `mesh.png` 取代 |
| image3、image6 | Q&A 备用 | 不上正文 | 同数据重绘后上 P4、P7 |
| 课程插图 | 未用 | 未用 | P1、P3、P8 使用并注明出处 |

---

## 6. 待团队处理 Open items

| # | 事项 | 谁 | 说明 |
|---|---|---|---|
| 1 | 填 7 个空槽 | 见分工表 | 按第 4 节 |
| 2 | 报告 §2.3 的 4.41% 改为 4.42% | 报告排版 | 复算 (1.5757 − 1.5061) / 1.5757 = 4.42% |
| 3 | 搭桥数量“about 20”与俯视图 24 处取一 | 报告排版 | 12 条缝 × 两端 = 24 |
| 4 | COMSOL 切片图重导出（刻度字号加大） | 仿真 | 课程要求 “readable units and color scales”（课 L309） |
| 5 | R<sub>eff</sub> 预测区间在 12-07 前给出 | 仿真/数据 | 填 S-REFF |
