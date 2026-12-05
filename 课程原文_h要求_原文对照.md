# 课程原文中关于 h 的全部要求（原文 + 译文）

> 用途：确认"h = 30/50/80 三档敏感性"是否属于课程硬要求，以及是否存在"用 CHT 即可免做 h"的豁免。
> 方法：通读课程 PDF 提取出的 309 行全文，检索 `h`、`sensitivity`、`waiver` 等关键词，把**所有**相关段落原文照录，逐句附中文译文。
> 约定：原文保留英文原样（含排版换行），译文紧随其后。**不做任何引申、不补充文档里没有的要求。**

---

## 0. 一句话结论

课程文档中 **h 出现在三处**（§2.1 表格、§2.2 列表第四条、§4 评分表 COMSOL 栏），三处都是明确要求；**全文没有任何一句说"采用 CHT 可以不做 h 三档"**。文档中不存在 `waiver`（豁免）一词。

---

## 1. 出处一：§2.1 的表格（"Simulation / design item" 表）

### 1.1 上下文标识

该表标题为 **"Simulation / design item | Required value | How to apply it"**，位于 PDF 第 2–3 页。

### 1.2 原文（逐行照录）

```
Simulation / design item          Required value                          How to apply it
------------------------------------------------------------------------------------------------
Model and size                     AVC DASH0925R2MP005, 92 × 92 × 25 mm    Sits on the 40 mm top face; the frame overhangs the sink
Airflow ≈ 40 CFM = 68 m³/h (0.019 m³/s), approximately                     Free-air maximum, not the flow through a 40 mm sink
Approach velocity                  2.2 m/s over the 92 mm fan face         You may use it as the inlet condition for COMSOL
Inlet air                          25 °C, downward onto the sink            Baseline model; log the real ambient during the test
Baseline convection                h = 50 W/(m²·K), approximately          Air-exposed fin and land surfaces; never the contact face
Convection sensitivity             h = 30 / 50 / 80 W/(m²·K)               Run all three; state exactly where h is applied
```

### 1.3 脚注原文

```
* h lumps the fan, blockage, and recirculation into one number, so use 50 W/(m²·K)
  for the baseline and 30/50/80 for sensitivity, state where it is applied, and
  do not raise it to flatter the prediction.
```

### 1.4 译文

| Simulation / design item（仿真／设计项） | Required value（要求值） | How to apply it（如何应用） |
|---|---|---|
| Model and size（型号与尺寸） | AVC DASH0925R2MP005，92 × 92 × 25 mm | 坐在 40 mm 顶面上；风扇外框悬出散热器之外 |
| Airflow（风量） | 约 40 CFM = 68 m³/h（0.019 m³/s），近似值 | 自由送风最大值，不是穿过 40 mm 散热器的流量 |
| Approach velocity（迎面风速） | 92 mm 风扇面上 2.2 m/s | 可将它用作 COMSOL 的入口条件 |
| Inlet air（入口空气） | 25 °C，向下吹向散热器 | 基线模型；测试时记录真实环境温度 |
| **Baseline convection（基线对流）** | **h = 50 W/(m²·K)，约值** | **暴露于空气的鳍片与顶圈表面；绝不包括接触面** |
| **Convection sensitivity（对流敏感性）** | **h = 30 / 50 / 80 W/(m²·K)** | **三者全跑；并说明 h 究竟施加在哪些面上** |

脚注译文：

> * h 把风扇、遮挡与回流集总成一个数，因此基线用 50 W/(m²·K)、敏感性用 30/50/80，并说明它施加在何处，**不得为了把预测结果修饰得好看而上调 h**。

### 1.5 要点

- 这是**一个表格里的两行**，一行叫"基线"，一行叫"敏感性"。
- 敏感性的"如何应用"栏写的是 **"Run all three"（三者全跑）**——不是"建议"，是祈使句。
- 脚注进一步解释了为什么这么要求，并禁止上调 h。

---

## 2. 出处二：§2.2 的列表第四条

### 2.1 原文（§2.2 全部四条，按原顺序照录）

```
2.2 COMSOL simulation requirements
● Geometry and load: final geometry, 65 W over the 40 × 40 mm contact patch (q″ = 40.6 kW/m²),
  316L k = 16 W/(m·K), inlet air 25 °C. Report R_hs = (T_base,avg − T_amb)/65 with the condition
  used. Repeat at CPU peak power of 88 W as a margin check.
● Flow: 2.2 m/s downward over the 92 mm fan face, or the equivalent mass flow, with a pressure
  outlet on the four side faces. Report what fraction of the inlet flow passes through the fin
  field, most of a 40 mm sink is bypassed, and quantifying it is part of the answer.
● You can also compare two or more variants, or run a parameter sweep, and show which decision
  the results actually changed.
● Verify with a three-level heat transfer coefficient check, e.g., h = 30 / 50 / 80 W/(m²·K)
  sensitivity study.
```

### 2.2 译文

**2.2 COMSOL 仿真要求**

- **几何与载荷**：最终几何，在 40 × 40 mm 接触面上施加 65 W（热流密度 q″ = 40.6 kW/m²），316L 导热系数 k = 16 W/(m·K)，入口空气 25 °C。报告 `R_hs = (T_base,avg − T_amb)/65`，**并注明所用工况**。在 CPU 峰值功率 88 W 下重复一次，作为余量校核。
- **流动**：92 mm 风扇面上向下 2.2 m/s，或等效的质量流量，四个侧面设压力出口。报告入口流量中有多大比例穿过了鳍片区——40 mm 散热器的大部分气流被旁通，**量化它是答案的一部分**。
- 你还可以比较两个或更多方案，或跑一次参数扫描，并展示**结果究竟改变了哪个决定**。
- **用三级传热系数校核来验证**，例如 h = 30 / 50 / 80 W/(m²·K) 敏感性研究。

### 2.3 要点

- 这是**同一个列表下的四个并列条目**：几何与载荷 / 流动 / 变体或扫描 / h 三档校核。
- **"Flow"是第二条，"h 三档"是第四条，两者并列，不是包含关系。**
- 第四条用的是 "Verify with..."——作为**验证手段**，与第二条的"计算工况"是不同性质的条目。

---

## 3. 出处三：§4 评分表（COMSOL & engineering analysis，25%）

### 3.1 原文

```
Criteria              Weight   Excellent
------------------------------------------------------------------------------------
COMSOL & engineering
analysis              25%      Correct model; h = 50 baseline and 30/50/80 sensitivity;
                               two variants or a sweep; three-mesh check; 88 W margin
                               case; results drive the final design.
```

### 3.2 译文

| 评分项 | 权重 | Excellent（优秀）档的判据 |
|---|---|---|
| COMSOL 与工程分析 | 25% | 模型正确；**h = 50 基线与 30/50/80 敏感性**；两个方案或一次扫描；三套网格检查；88 W 余量算例；**结果驱动了最终设计** |

### 3.3 要点

评分表把 **"h = 50 baseline and 30/50/80 sensitivity"** 与"three-mesh check""88 W margin case"并列写成 **Excellent 档的硬性判据**，用分号隔开，属于同一档里必须同时具备的清单项。

---

## 4. 全文检索结果：文档中不存在"豁免"

对 309 行全文检索以下词，结果如下：

| 检索词 | 命中 | 说明 |
|---|---|---|
| `waiver` | **0** | 全文无此词 |
| `waive` | **0** | 全文无此词 |
| `exempt` | **0** | 全文无此词 |
| `h = 30` / `30/50/80` | 3 处 | 即上面三处 |
| `sensitivity` | 5 处 | §2.1 表、§2.1 脚注、§2.2 第四条、评分表，及 §5 提示段 |
| `conjugate heat transfer` / `CHT` | 0 | 文档未用此缩写，也未讨论 CHT 与 h 的关系 |

**结论：文档里没有"采用 CHT 就不需要 h"这类表述，也没有任何可以引用的豁免条款。**

---

## 5. 文档里与 h 相关的补充说明（§5 Getting started & hints）

### 5.1 原文

```
● Treat h = 50 W/(m²·K) as a starting assumption; compare 30 / 50 / 80 and explain how fin
  spacing and blockage change the real airflow.
● 316L conducts about a tenth as well as copper. A thin or heavily perforated base can lose more
  by spreading than it gains in area; short conduction paths beat long thin fins.
```

### 5.2 译文

- 把 h = 50 W/(m²·K) 当作**起始假设**；比较 30 / 50 / 80，并解释鳍片间距与阻塞如何改变真实气流。
- 316L 的导热能力约为铜的十分之一。薄或大量开孔的基板，因扩散而损失的可能多于因面积而获得的；**短导热路径胜过又长又薄的鳍片**。

### 5.3 要点

这段把 h = 50 明确定位为 **"starting assumption"（起始假设）**，并要求"比较 30/50/80 + 解释气流如何变化"。这与"用 CHT 就把 h 算出来"是两种不同的论证路线：前者检验假设，后者求解真实场。

---

## 6. 与报告现有表述的对照

### 6.1 报告原文（第 36 段）

```
Per the instructor's waiver, a CHT model does not require a prescribed h, so the
h = 30/50/80 W/(m²·K) sensitivity is not performed; §3.1 instead carries the
sensitivity role with a 65 W vs 88 W power check ...
```

### 6.2 译文

> 依据教师的豁免，CHT 模型不需要给定 h，因此**未进行 h = 30/50/80 W/(m²·K) 敏感性分析**；§3.1 改用 65 W 与 88 W 的**功率校核**来承担敏感性角色……

### 6.3 逐项对照

| 报告的说法 | 课程文档的实际情况 |
|---|---|
| "Per the instructor's waiver"（依据教师豁免） | 文档全文无 `waiver` / `waive` / `exempt`；三处 h 要求均未提及例外 |
| "a CHT model does not require a prescribed h"（CHT 不需要给定 h） | 文档未讨论 CHT；§2.1 与 §2.2 的 h 要求是独立条目 |
| "the h = 30/50/80 sensitivity is not performed" | §2.1 写 "Run all three"；评分表把它列为 Excellent 判据 |
| "carries the sensitivity role with a 65 W vs 88 W power check" | 功率校核在文档中没有出现，无法替代 §2.2 第四条 |

---

## 7. 两种论证路线的不对等之处（仅陈述文档内容，不加判断）

| | 文档 §2.2 第二条（Flow / CHT） | 文档 §2.1 + §2.2 第四条（h 三档） |
|---|---|---|
| 文档要求的形式 | 2.2 m/s 或等效质量流 | h 取 30 / 50 / 80 三个值 |
| 输入是什么 | 入口速度／质量流量、出口压力 | 表面换热系数 h（作为已知输入） |
| 解出什么 | 流场 + 温度场，h 由流场得出 | 只有温度场，h 是假设值 |
| 回答的问题 | "在这个风量下，温度是多少" | "如果 h 这个假设错了，结论会不会翻" |
| 文档中的位置 | 列表第二条 | 列表第四条 + 评分表明文判据 |

两条在文档中是**并列条目**，未出现"满足其一即可"的表述。

---

## 8. 如果确有口头豁免，报告中应当如何引用

（以下为写法建议，非文档内容）

若教师或 TA 曾口头或在非正式渠道说明可免做 h 三档，报告中应避免使用无出处的 "the instructor's waiver"，改为可核对的形式：

- 写明时间、场合、渠道（例如："经 2026-12-0X 课堂口头确认" / "经 TA 于某渠道确认"）；
- 或附上截图／邮件作为附件；
- 若无法取得书面记录，则不宜把"豁免"写成既成事实，可改为："本报告未进行 h 三档敏感性；现有 CHT 结果与 1D 参考表明……"，把陈述限定在**自身做过的事**上，不对第三方决定作陈述。

---

## 9. 附：本次核查的方法与范围

| 项 | 内容 |
|---|---|
| 依据文件 | `SMMG3810 (26F)_final project instruction_heat sink challenge.txt`（由课程 PDF 提取，共 309 行，7 页） |
| 核查方式 | 全文逐行阅读 + 关键词检索（`waiver`、`waive`、`exempt`、`h`、`sensitivity`、`30/50/80`、`conjugate`、`CHT`） |
| 覆盖范围 | 文档全部章节：§1 时间线、§2 约束与规则、§2.1 风扇与强制对流、§2.2 COMSOL 要求、§2.3 L-PBF 要求、§3 竞赛日、§3.1 指标与 FoM、§4 评分表、§5 提示 |
| 未覆盖 | 课堂口头说明、Canvas 公告、其它补充材料——这些不在本次核查的文件范围内 |
