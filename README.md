# DCFEval: From-Scratch Institutional DCF & Integrated 3-Statement Financial Modeling Benchmark (Harbor Format)

[![DCFEval CI](https://github.com/tsinggao0410/DCFEval/actions/workflows/ci.yml/badge.svg)](https://github.com/tsinggao0410/DCFEval/actions/workflows/ci.yml)
[![Harbor Verified](https://img.shields.io/badge/Harbor-12%2F12%20Lint%20Passed-brightgreen)](#4-完整复现与运行命令)
[![Oracle Score](https://img.shields.io/badge/Oracle%20Baseline-100.00%2F100%20(12%2F12)-brightgreen)](#3-模型实测分数表)
[![Claude Opus 5.5](https://img.shields.io/badge/Claude%20Opus%205.5-75.18%2F100%20(12%2F12)-blue)](#3-模型实测分数表)
[![Scaling](https://img.shields.io/badge/Programmatic%20Scaling-50%20Tasks%20in%203.78s-orange)](#27-scaling-方案与自动化实测)

**DCFEval** 是一个面向前沿 AI Agent 的**从零构建（From-Scratch）、完全离线、机构买方/投行级 DCF 估值与三表联动财务建模评测集**（Harbor 标准格式）。

与现有依赖预设 Excel 模板填空、或仅评测单一简化公式的金融测试不同，DCFEval 要求 Agent **在无网络、无 Excel 模板骨架的空白环境下**，从 22 份多期异构原始 Dataroom 文件（10-K、10-K/A 追溯重述、10-Q 季度现金流、8-K 与 8-K/A 收购修订、DEF 14A 股权激励、Exhibit 10.1/10.2 信贷契约与 Capped Call、CapIQ 混合单位可比表、TRACE 债券逐笔成交日志、未标注 61 科目总账试算表、含噪声运营台账、管理层电话会纪要等）中独立完成数据清洗、跨文件时序覆写（Chronological Supersession）、会计-税务重分类、三表动态勾稽、WACC 与 DCF 估值、经济公允价值股权桥与非线性的稀释瀑布求解，最终交付一份可直接经 LibreOffice 动态重算与 5 路压力扰动验证的完整工作簿 `output.xlsx`。

---

## 核心指标总览

| 评估维度 | 目标要求 | DCFEval 实测结果 | 状态 |
| :--- | :--- | :--- | :---: |
| **任务格式与规模** | Harbor 标准格式，`>= 10` 题 | **12 道机构级任务**（3 难度梯队 × 12 行业），`harbor lint` 12/12 通过 | PASS |
| **起点与联网约束** | 完全空白工作簿（无模板），完全离线 | 无任何 `.xlsx` 模板；`network_mode = "no-network"` + `disable_web_search=true` | PASS |
| **Oracle 验证** | `harbor run -a oracle` 全量 1.0 | **12/12 = `100.00 / 100`**（0 异常，所有 8 项指标均为 100.0%，耗时 2m 26s） | PASS |
| **Nop 基线** | 无模型输出为 0.0 | **`0.00 / 100`**（0 异常，31s） | PASS |
| **前沿模型区分度** | 最强模型平均分 `<= 80 / 100` | **`anthropic/claude-opus-5-5` = `75.18 / 100`**（12/12 完成，**0 超时、0 异常**，范围 `60.35–100.00`） | PASS |
| **可解性与零歧义证明** | 区分度来自真实金融错误而非题干缺陷 | 全量 12/12 题 `WACC 中间项 = 5/5`、`运营预测 = 100%`、`L3 公式与平衡 = 100%`；Tier 3 复杂题 `dcf_11` 实测 **`100.00 / 100`** | PASS |
| **防作弊与工程验证** | 拒绝硬编码、公式缺失、假链接、不平表 | 5 项对抗测试（`test_anticheat.py`）**5/5 通过** + **18 项金融恒等式单元测试（`pytest`）全绿** + GitHub Actions CI 自动验证 | PASS |
| **自动化 Scaling 能力** | 纯代码程序化批量扩展，零人工干预 | `scripts/test_scaling.py 50` 实测 **`3.78s` 零人工生成 50 道独立 Harbor 任务** | PASS |

---

## 1. 项目目录结构

```text
DCFEval-Project/
├── README.md                          # 本文档（造题方案、实测分数、复现命令、深度 Case 分析）
├── pyproject.toml                     # Python 依赖声明
├── dcfeval_manifest.json              # 12 道最终锁定任务的完整元数据与特性清单
├── generator/                         # 100% 程序化造题引擎（Code-as-Truth 闭环）
│   ├── corpus/
│   │   └── real_company_baselines.json  # 从 SEC EDGAR XBRL API 自主采集的 12 家真实美股公司历史财务基线
│   ├── corpus_fetcher.py              # SEC EDGAR XBRL 公开财报基线采集脚本
│   ├── schema.py                      # 任务配置 Schema、3 级难度梯队与全套金融/会计参数定义
│   ├── archetypes.py                  # 12 行业原型库 + 确定性伪随机参数采样器（支持任意 N 题扩展）
│   ├── market_sim.py                  # 真实市场数据仿真（157 周股价/拆股/分红、TRACE 债券成交、国债曲线、61 科目平账 GL）
│   ├── dcf_engine.py                  # 机构级权威金融计算引擎（单源真理，同时驱动 Ground Truth 与 5 路扰动真值）
│   ├── excel_builder.py               # 纯公式动态 Oracle 参考工作簿生成器（100% Excel 原生公式，零硬编码结果）
│   ├── data_renderer.py               # 22 份异构 Dataroom 渲染器（PDF / 电话会纪要 / 含噪声原始 CSV）
│   ├── pdf_writer.py                  # 零第三方重依赖的纯 Python 机构版式 PDF 排版器
│   ├── output_contract.py             # 空白工作簿输出契约定义（仅锁定两张汇总表锚点，支撑表完全自由）
│   ├── verifier_template.py           # 4 层防作弊确定性评分器模板（L0–L4，LibreOffice 动态重算 + 5 路扰动）
│   ├── harbor_packager.py             # Harbor 任务目录打包器（Dockerfile / task.toml / instruction.md / solve.sh / tests/）
│   └── build_dataset.py               # 一键批量造题与本地 LibreOffice Oracle 全量自检入口
├── DCFEval/                           # 12 道最终版 Harbor 标准评测任务（已全量通过 harbor lint 与 Oracle=1.0）
│   ├── dcf_01_helios_industrial/      # Tier 1 | Industrial Automation | 5Y | USD | Gordon
│   ├── ...                            # 每题包含 instruction.md, task.toml, environment/, solution/, tests/
│   └── dcf_12_cinder_precision/       # Tier 3 | Precision Diagnostics | 7Y | USD | McKinsey
├── .github/workflows/ci.yml           # GitHub Actions CI（pytest + LibreOffice 防作弊 + Scaling + 取证核验）
├── assets/charts/                     # 由 scripts/generate_charts.py 程序化生成的 4 张论文级可视化分析图
├── tests/
│   └── test_generator.py              # 18 项金融恒等式、税会因果、扰动单调性与 Harbor 打包完整性单元测试
├── results/                           # 完整可核验的评测汇总报告（Tracked JSON）
│   ├── oracle_final_summary.json      # Oracle 全量 12/12 = 100.00%
│   ├── nop_final_summary.json         # Nop 基线 = 0.00%
│   ├── claude_opus_5_5_final_summary.json  # Claude Opus 5.5 全量 12/12 = 75.18%
│   └── calibration_history/           # v2–v10 实证难度校准历史快照（完整呈现迭代轨迹）
└── scripts/                           # 运维、验证、取证与绘图脚本
    ├── run_oracle.sh                  # Harbor Oracle 全量验证脚本
    ├── run_eval_claude.sh             # 前沿模型安全串行评测脚本（支持断点续跑与瞬态网络重试）
    ├── summarize_results.py           # Harbor 任务结果聚合器
    ├── forensic_audit.py              # 自动化取证脚本（一键复现 5 类失败模式归因与公式级审计）
    ├── generate_charts.py             # 基于 Tracked JSON 一键复现全部 4 张可视化图表
    ├── test_anticheat.py              # 5 项防作弊回归测试套件（LibreOffice 动态重算）
    └── test_scaling.py                # N=50 纯程序化批量造题压力测试脚本
```

---

## 2. 造题方案深度解读与 Scaling 架构

### 2.1 设计哲学：为什么必须是「无模板、离线、Code-as-Truth」？

构建高质量买方财务建模 Benchmark 时，最容易踩入三个陷阱：
1. **给模板填空导致评测退化为“补公式”**：若提供预制 Excel 骨架，前沿代码 Agent 可直接按单元格位置套公式，无法评估其构建三表勾稽架构、处理会计重分类与资本结构瀑布的端到端金融能力。DCFEval 要求 Agent **从零创建空白工作簿 `/workspace/output.xlsx`**，支撑工作表（Supporting Tabs）的命名、拆分和排版完全自由，仅在 `Valuation_Summary` 与 `Three_Statement_Summary` 两张汇总表上约定输出坐标与 5 个单一事实来源输入锚点（`B4:B8`），从而兼顾**真实建模自由度**与**100% 确定性自动判分**。
2. **抓取现成题目导致数据污染与低上限**：网上公开案例或券商研报模型早已被前沿模型记忆，且缺乏动态重算真值。DCFEval 采用 **真实 SEC EDGAR XBRL 财务基线 + 程序化合成多期异构 Dataroom + 权威代码计算引擎（Code-as-Truth）**，保证每一道题均拥有真实企业的规模量级与财务结构，同时 100% 原创、零数据污染。
3. **单一答案比对无法防作弊**：如果仅核对静态最终数值，Agent 用 Python 算出死数字直接写进 Excel 即可拿高分，但这在投行/买方实践中是完全不可用的“死模型”。DCFEval 通过 **LibreOffice Headless 动态重算 + 全表公式覆盖率检查 + 三表逐年资产负债表平衡校验 + 5 路动态扰动（含 `-25%` 严重衰退压力测试及冲击后平账/末期 DTL 核验）**，彻底杜绝硬编码与局部断链。

### 2.2 Code-as-Truth 四件套闭环流水线

```text
SEC EDGAR XBRL 真实历史财务基线 (12 家跨行业龙头: HON, CRM, SYK, TXN, NKE, REGN, NEE, PANW, UNP, ECL, BKNG, TMO)
        │
        ▼
[1] archetypes.py + schema.py ──▶ 确定性参数采样（行业、币种、预测期 5–7Y、M&A、资本结构、会计/税务开关组合）
        │
        ▼
[2] market_sim.py ──────────────▶ 合成 157 周拆股/分红股价、TRACE 债券成交日志、国债曲线、61 科目精确平账 GL 试算表、含噪声运营台账
        │
        ▼
[3] dcf_engine.py (单源真理) ───▶ 精确求解 WACC、3 业务线预测、6 路税务/NOL、3 表联动与信贷契约、股权桥、稀释瀑布、5×5 敏感性、5 路扰动真值
        │
        ├──────────────────────────────┬──────────────────────────────┐
        ▼                              ▼                              ▼
[4a] data_renderer.py           [4b] excel_builder.py          [4c] verifier_template.py
渲染 22 份离线 Dataroom          生成纯原生 Excel 公式的         生成自包含 grade.py + ground_truth.json
(14 PDF + 2 电话会 + 6 CSV)     reference.xlsx (Oracle 解)      (L0–L4 四层防作弊确定性评分器)
        │                              │                              │
        └──────────────────────────────┴──────────────────────────────┘
                                       ▼
                     [5] harbor_packager.py + build_dataset.py
         自动打包 Harbor 任务目录 + 本地 LibreOffice 强制复算验证 Oracle = 1.0000
```

所有数值流（Dataroom 文档披露、Oracle 参考模型公式、Verifier 黄金真值）共享同一份 `dcf_engine.py` 确定性状态，从根源上杜绝“题干写错、答案对不上、手工维护崩坏”的问题。

### 2.3 22 份机构级离线 Dataroom（零预测 CSV、多期时序覆写）

每道任务在 `/workspace/data/` 下提供 **22 份全英文机构原始资料**（14 份 PDF + 2 份电话会/投资者日逐字稿 + 6 份原始 CSV），**绝不提供整理好的预测假设表或 Excel 模板**。Agent 必须自行跨文档交叉核对，并遵循**按披露时间先后覆盖（Chronological Supersession）**原则：

| 文件类别 | 具体文件清单（共 22 份） | 核心信息提取与陷阱设计 |
| :--- | :--- | :--- |
| **法定年报与追溯重述** | `FY2025_Form_10K.pdf`<br>`FY2025_Form_10KA_Amendment.pdf` | 历史财务、附注（LIFO 储备、经营/融资租赁到期表、养老金、税务递延、联营公司、可转债/优先股/期权条款）；**10-K/A（2026-03-04）追溯重述 ASC 985 R&D→COGS 重分类**，覆盖原 10-K 口径 |
| **季报与现金流 Stub** | `Q1_2025_Earnings_Press_Release.pdf`<br>`Q2_2025_Earnings_Press_Release.pdf`<br>`Q3_2025_Earnings_Press_Release.pdf`<br>`Q1_2026_Form_10Q.pdf` | 2025 年前 3 季剥离终止经营（Discontinued Ops）历史；**Q1 2026 10-Q（估值基准日 2026-03-31）**提供已实现的 Q1 现金流 Stub（须在 Y1 折现口径 UFCF 中剔除）与最新联营/股票分红披露 |
| **并购与资本运作公告** | `Form_8K_Acquisition_and_Capital.pdf`<br>`Exhibit_2_1_TargetCo_PPA_Appraisal.pdf`<br>`Form_8KA_PPA_and_Subseq_Amendment.pdf` | 股权收购 TargetCo 交易结构、PPA 公允价值评估、融资/回购；**Form 8-K/A（2026-03-26）按 ASC 805 计量期修订 PPA 资产评估与协同效应节奏**，推翻 1 月份 8-K 初始数字 |
| **法律契约与治理文件** | `Exhibit_10_1_Credit_Agreement_Extract.pdf`<br>`Exhibit_10_2_Capped_Call_Confirmation.pdf`<br>`FY2026_DEF14A_Proxy_Statement.pdf` | **Ex 10.1**：TLB 三档杠杆定价网格、SUN 票息 Step-Up、PIK-Toggle 杠杆触发线、Revolver 承诺费及 GAAP Covenant EBITDA 定义；**Ex 10.2**：可转债 NSS 叠加购买的 Capped Call 上限行权价；**DEF 14A**：RSU、TSR 线性插值 PSU 归属倍数、分批 NQSO 与认股权证清单 |
| **指引与卖方研报** | `SellSide_Broker_Initiation_Jan2026.pdf`<br>`Q4_2025_Investor_Day_Guidance.txt`<br>`Q1_2026_Earnings_Call_Update.txt` | **1 月卖方研报（刻意含过时/错误口径作为干扰）** vs **2 月投资者日基线指引** vs **5 月 Q1 电话会最新覆写**（覆盖 Segment 1 毛利率、扩张 CapEx 顺延、目标资本结构降杠杆路径） |
| **原始市场与总账 CSV** | `Raw_GL_Trial_Balance.csv` (61 科目)<br>`raw_operating_ledger.csv`<br>`peer_weekly_prices.csv` (157 周)<br>`corporate_actions.csv`<br>`trace_bond_trades.csv`<br>`treasury_yield_curve.csv`<br>`CapitalIQ_Peer_Comp_Book.pdf` | 未标注分区的 61 科目总账（精确平账至 `0.00`）；含终止经营和噪声分录的运营台账；含**拆股、反向拆股（Reverse Split）、股票股利（Stock Dividend）**及干扰事件的 157 周可比公司行情；含应计利息（Dirty-to-Clean）与大宗成交过滤的 TRACE 债券成交日志；CapIQ 混合单位（`M` / `B` / `K`）及受限现金附注 |

### 2.4 覆盖的核心机构金融与会计机制（10 大模块）

1. **三层会计规范化调整（与资产负债表/DTL 严密勾稽）**：
   - **LIFO → FIFO 四腿调整**：调整历史/预测 COGS、存货账面值，同步按法定税率确认 `DTL = LIFO_Reserve × t` 与税后留存收益 `RE += LIFO_Reserve × (1 - t)`。
   - **ASC 842 经营租赁四腿资本化**：由 10-K 附注未来租金与 IBR 反算未披露的租赁负债现值 `PV`，资本化入 EBITDA、折旧、替代 CapEx 与桥接类债务，**严格避免在非杠杆现金税中重复扣除隐含利息税盾**（税盾已计入税后 WACC `Kd`）。
   - **Damodaran R&D 资本化（5 腿）**：按历史 R&D 年份摊销构建初始研究资产 `RA_0`，同步确认 `DTL = RA_0 × t` 与 `RE += RA_0 × (1 - t)`，并在预测期逐年计提 `ΔDTL_RD = (RD_Cap - RD_Amort) × t`。
2. **ASC 606 收入确认瀑布 & 产能硬上限**：Segment 1 采用“开票额（Billings）→ 递延收入 → GAAP 收入”跨期确认，叠加产能天花板触发扩张 CapEx 与多币种远期汇率曲线。
3. **6 路美国税法与递延税引擎**：
   - 联邦+可抵扣州税复合法定税率；
   - **IRC §174**：国内 R&D 强制 5 年期年中法（Mid-Year Convention）税务摊销，与 Damodaran 账面资本化完全独立，差异形成 DTA；
   - **ASC 460 / IRC §461(h)**：产品质量保证金（Warranty）按权责发生制计入 COGS，但税法仅允许实际现金赔付抵扣，差额形成 DTA；
   - **IRC §162(m)**：高管不可抵扣股权激励永久性纳税调增；
   - **IRC §163(j)**：净商业利息扣除上限为 `30% × ATI`（明确包含融资租赁利息、排除经营租赁隐含利息），超额结转形成 DTA；
   - **双桶 NOL + 研发税收抵免 + 海外子公司的税收隔离（Ring-Fencing）**：Pre-2018 §382 限额且 2028 年到期 NOL 桶 + Post-2017 80% 限额无限期 NOL 桶，海外控股子公司（SubCo）按当地税率独立纳税。
4. **市场价值加权 YTW 债务成本 (`Kd`)**：从 TRACE 逐笔日志清洗大宗交易并由含息价（Dirty Price）扣减应计利息（Accrued Interest）还原净价（Clean Price），对**含赎回条款的高级无担保债（SUN）与 NC-2 可赎回 PIK 票据**严格计算 Yield-to-Worst（`min(YTM, YTC)`），连同 TLB、可转债与融资租赁按**公允市场价值加权**求取税前 `Kd`。
5. **去现金纯主业可比 Beta + 主权国家风险溢价（CRP）**：先按拆股/反向拆股/股票股利复权 157 周股价计算 OLS 原始 Beta 并做 Blume 调整，再结合 CapIQ 混合单位表（剔除受限现金）按**含税盾 Hamada 债务 Beta 公式 `(1-t)`** 去杠杆与去现金调整求中位数纯主业 Beta，最后按逐年降杠杆目标资本结构动态重杠杆，叠加 Damodaran 国家风险溢价（按海外 SubCo 收入占比加权）得到逐年动态 WACC 与复利折现因子。
6. **信贷契约驱动的完整三表与现金瀑布**：基于期初总杠杆倍数（以剔除当年一次性整合费用的 GAAP Covenant EBITDA 为分母）动态判定 TLB 三档利率网格、SUN 票息跳升与 PIK-Toggle 开关；按优先级自动执行强制分红、TLB 强制摊还、最低营运现金缺口触发的 Revolver 提款/还款与 50% 超额现金清偿（Cash Sweep），**逐年保证资产负债表 `Assets == Liab + Equity` 精确平衡至 `0.00`**。
7. **独立外币子公司 SOTP 少数股东权益（NCI）**：海外非全资子公司（如瑞士/墨西哥/巴西/爱尔兰/英国 SubCo）单独按当地税率与 100% 当地 CRP 折现率做独立 DCF，折算至报告币种后扣除其独立净债求得少数股东公允经济价值。
8. **经济公允价值 EV-to-Equity 桥**：超额现金扣除收购现金、回购、自愿预付、**最低营运现金**与**海外留存现金汇回预提税（Repatriation WHT）**；加回联营公司报价公允价值；扣除含累积未付股息的优先股清算价值、税后养老金缺口与租赁负债。
9. **非线性的联合稀释瀑布（Iterative / Piecewise Fixed-Point Dilution）**：同步迭代求解可转换优先股（清算价值 vs 转股价值取大）、物理/净股结算（NSS）可转债叠加 **Exhibit 10.2 Capped Call**、以及区分 **IRC §83(h) 税务抵扣效应的 NQSO 期权**与 **IRC §1032 无税务抵扣效应的认股权证**。
10. **双终值法混合校准（50% Gordon Growth / 50% McKinsey Value Driver）**：7 题采用 McKinsey 价值驱动公式 `NOPAT × (1 - g / RONIC) / (WACC - g)`，5 题采用标准 Gordon Growth，并全部交叉输出 Exit EV/EBITDA 隐含永续增长率与 5×5 WACC × TGR 敏感性矩阵。

### 2.5 四层防作弊确定性验证器（`L0–L4`）与对抗回归测试

每道任务的 `tests/grade.py` 在隔离容器内独立调用 Headless LibreOffice 对 `/workspace/output.xlsx` 执行原生重算，随后按以下 4 层严格评分（总分 `1.0000`）：

| 验证层级 | 权重 | 核验内容与容差 | 防作弊作用 |
| :--- | :---: | :--- | :--- |
| **L0 结构硬门禁** | Gate | 文件可读、LibreOffice 重算成功、`Valuation_Summary` 存在；任一失败直接 `0.0000` | 拒绝损坏文件或非标格式 |
| **L1 核心估值精度** | **37%** | 22 个核心输出格（Blended Tax、Terminal WACC、PGM/Exit 两列下的 PV UFCF / TV / PV TV / EV / Implied Mult & TGR / NCI / Equity Value / FD Shares / Share Price），机构级紧容差 **`0.20%`** | 精准区分会计/税务/桥接误差 |
| **L2a DCF 明细与敏感性** | **14%** | WACC 5 项中间值、16 行逐年 DCF 预测、8 项桥接分项、5×5 WACC×TGR 敏感性矩阵（容差 `0.25%–0.30%`） | 防止“错负得正”巧合命中终值 |
| **L2b 三表联动精度** | **21%** | `Three_Statement_Summary` 27 行 × `N` 年（含现金/PIK 利息、§163(j)、杠杆现金税、递延税费、NI、CFO/CFI/CFF、Cash、PP&E、Intangibles、Goodwill、DTA、Debt、DTL、APIC、RE，容差 `0.30%`） | 验证三表勾稽与 ASC 740 递延税完整性 |
| **L3 公式与会计完整性** | **12%** | 全表零 `#REF!/#DIV/0!/#VALUE!/#N/A` 错误（**2%**）+ 全套 260+ 目标格均为真实含单元格引用/函数的 Excel 公式（**5%**）+ 逐年资产负债表 `abs(A - L - E) <= 0.05`（**5%**） | 惩罚硬编码死数字、公式报错与不平表 |
| **L4 5 路动态扰动** | **16%** | 修改 `Valuation_Summary!B4:B8` 经 LibreOffice 实测重算 5 组冲击：<br>① `TGR +50bps` ② `Exit Mult +1.0x` ③ `Rf +100bps`（WACC + EV）④ `Seg1 Growth +100bps`（EV + 冲击后平账）⑤ **`Seg1 衰退 -25%`（双倍权重：检查 EV 变动、末期股价、末期债务、末期现金、末期 DTL 及冲击后资产负债表仍 100% 平衡！）** | 彻底粉碎“Python 离线算死数字再套假公式”的作弊行为，并检验极端衰退下的信贷契约与税务非线性传导 |

**5 项防作弊对抗回归实测（`.venv/bin/python scripts/test_anticheat.py`）**：

| 对抗测试案例 | 注入的作弊/缺陷手法 | 得分 | L3/L4 拦截表现 | 结果 |
| :--- | :--- | :---: | :--- | :---: |
| Case 1: Clean Oracle | 完整原生公式参考解 | `1.0000` | 全项 `1.000` | PASS |
| Case 2: Value-Only Hardcoded Cheat | 抹去全部公式仅保留精确到 10 位小数的死数字 | `0.7400` | `L3_fml=0.000`, `L3_bs=0.000`, **`L4=0.000`** | PASS |
| Case 3: Hidden `#DIV/0!` Error | 在支撑表隐蔽单元格注入 `=1/0` 错误 | `0.9900` | `L3_err` 精确扣分并定位错误坐标 | PASS |
| Case 4: Decoupled TGR Anchor | 将 `B40` 终值公式脱离输入格 `B6` 硬编码 TGR | `0.9733` | `L4 tgr_plus_50bps` 立即检测 `delta=0` 判负 | PASS |
| Case 5: Broken Balance Sheet | 破坏期末留存收益使三表失衡 | `0.9678` | `L3_bs` 与 `L4 post_shock_bs_balance` 双重拦截 | PASS |

### 2.6 实证难度校准历程（v1 → v11 针对 `anthropic/claude-opus-5-5`）

我们并非凭空堆砌难度，而是坚持**“发现瓶颈 → 真实华尔街机制升级 → 逐格审计排除任何题干歧义 → 实证复测”**的严谨科学闭环。以下为 `v1 → v11` 完整演进轨迹（所有历史快照均留存于 [results/calibration_history/](results/calibration_history/)）：

![DCFEval Empirical Calibration Trajectory v2 to v11](assets/charts/01_calibration_curve.png)

| 版本 | 关键机制升级与公平性审计修订 | Claude Opus 5.5 实测均值 | 核心发现与工程决策 |
| :--- | :--- | :---: | :--- |
| **v1–v2** | 完整 3 表、10-K/A、8-K PPA、TRACE、CapIQ、157 周 Beta、§163(j)、SubCo NCI、NSS Capped Call | `100.00` (pilot) | 单轮 Python+LibreOffice 即可完美破解常规教材级 DCF |
| **v3–v6** | 强化多期指引覆写、Q1 Stub、双桶 NOL、时变 WACC 复利折现 | `96.05` (v4) / `66.67` (v5 超时) | 确认超时由任务时间上限引起，排除非能力性超时干扰 |
| **v7** | 推出 22/23 文件原始 Dataroom、LIFO→FIFO、经营租赁资本化、Ex 10.1 信贷契约、Ex 10.2 Capped Call、L4 `-25%` 衰退扰动 | `86.18` (3-tier pilot) | 审计捕捉并修复 2 处融资租赁利息/行标签歧义；首次观测到真实 LIFO DTL 遗漏 |
| **v8** | 修复 v7 歧义 + 新增 Damodaran R&D 资本化、ASC 606 递延收入瀑布、Damodaran 国家 CRP、GAAP Covenant EBITDA | `88.05` (3-tier pilot) | 发现 Opus 5.5 在 3/3 题上重复扣除经营租赁非杠杆税盾，但当时租赁占比偏小未充分拉大分差 |
| **v9** | 去除手把手推导提示 + 可赎回债 YTW + IRC §174 R&D 税务摊销 + 去现金可比 Beta | `69.78` (3-tier pilot) — **主动驳回** | **逐格审计发现 `instruction.md` 误将 `(1-t)` Hamada 债务 Beta 写成 `Harris-Pringle` 术语冲突！坚决拒绝不公平降分，全部推倒修复** |
| **v10** | 修复 Hamada 术语 + 彻底移除预测假设 CSV + 新增 Form 8-K/A 修订、ASC 460/§461(h) 质保、§162(m)、外币 SubCo、经济估值桥、50/50 Gordon/McKinsey、真实经营租赁体量（3.2%–5.0% 收入） | `81.64` (3-tier pilot) | 审计再次捕捉 2 处极细微措辞歧义（`B45` 联营资本利得税与 Ex 10.1 整合费口径）；确认 3/3 ASC 740 R&D DTL 漏计为纯模型错误 |
| **v11（最终锁定）** | 修复上述全部措辞歧义 + 超时提升至 `1500s`（杜绝超时噪音）+ 新增反向拆股/股票股利、CapIQ 受限现金、PIK NC-2 可赎回 YTW、市值加权 `Kd`、§83(h) NQSO vs §1032 认股权证 + 均衡评分权重与 L4 末期 DTL 校验 | **`75.18 / 100`** (**全量 12/12**) | **0 超时、0 异常、0 题干歧义**；`wacc_intermediates=5/5`（12/12）、`forecast_operating=100%`（12/12）、`dcf_11=100.00` 证明 100% 可解且精准落在 `<= 80` 黄金区间！ |

### 2.7 Scaling 方案与自动化实测

DCFEval 并非手工编写的 12 道固定题目，而是一套**参数化、组合空间巨大的纯代码任务工厂**：
- **组合扩展维度**：12 套真实 SEC EDGAR 企业财务基线 × 3 级难度梯队 × 5/6/7 年预测期 × 3 种报告/输出币种（USD/EUR/CHF）× 7 个海外 SubCo 司法辖区 × 2 种终值范式（Gordon / McKinsey）× 4 组独立会计开关（LIFO、OpLease、R&D Cap、NSS/Physical 可转债 + Capped Call）× 连续随机扰动的运营/宏观/信贷参数与噪声数据生成，**轻松支持 100–500+ 道互不重复、全部经过本地平账与动态公式自检的独立 Harbor 任务**。
- **扩展真实底座**：只需在 `generator/corpus_fetcher.py` 列表中追加任意 SEC EDGAR 美股 Ticker，即可自动抓取其 XBRL 历史三表并扩充行业原型库。
- **实测 Scaling 性能**：运行 `.venv/bin/python scripts/test_scaling.py 50`：
  - **耗时**：**`3.78 秒`** 零人工生成 **50 道完整 Harbor 任务**（含 1,100 份独立 PDF/CSV/TXT Dataroom 文件、50 份纯公式 Oracle Excel 与 50 套评分器）；
  - **校验结果**：50/50 唯一公司名称、唯一 Ticker、唯一 EV 真值，全部通过结构与目录完整性校验。

---

## 3. 模型实测分数表

### 3.1 总体基线对比（Harbor 容器内完全离线实测）

| 评测模型 / Agent | 执行模式 | 完成题数 | 超时 / 异常 | 平均分 (0–100) | 中位数 | 分数区间 | L1 估值 (37%) | L2a DCF (14%) | L2b 三表 (21%) | L3 公式/平账 (12%) | L4 5路扰动 (16%) | 平均耗时/题 |
| :--- | :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| **Oracle (`solve.sh`)** | Harbor Docker | 12 / 12 | 0 / 0 | **100.00** | 100.00 | 100.00–100.00 | 100.0% | 100.0% | 100.0% | 100.0% | 100.0% | 0.2m |
| **Nop Baseline** | Harbor Docker | 1 / 1 | 0 / 0 | **0.00** | 0.00 | 0.00–0.00 | 0.0% | 0.0% | 0.0% | 0.0% | 0.0% | 0.5m |
| **Claude Code (`anthropic/claude-opus-5-5`)** | 离线串行 `-n 1` | **12 / 12** | **0 / 0** | **75.18** | **69.80** | **60.35–100.00** | **59.8%** | **76.8%** | **75.8%** | **100.0%** | **89.8%** | **14.7m** |

> 数据来源：[results/oracle_final_summary.json](results/oracle_final_summary.json)、[results/nop_final_summary.json](results/nop_final_summary.json)、[results/claude_opus_5_5_final_summary.json](results/claude_opus_5_5_final_summary.json)。Claude Code 容器内版本 `@anthropic-ai/claude-code@2.1.332`，关闭网页搜索（`--ak disable_web_search=true`），容器限制 `max_turns=45`、`timeout=1500s`（25 分钟）。

### 3.2 `anthropic/claude-opus-5-5` 全量 12 题逐题实测明细

![Claude Opus 5.5 Per-Task Weighted Score Decomposition](assets/charts/02_task_score_breakdown.png)

| 任务 ID | 梯队 | 行业（EDGAR 基线） | 预测/币种 | 终值法 | 特性开关 (`OpL/R&D/LIFO/Conv`) | 总分 | L1 估值 | L2a DCF | L2b 三表 | L3 (错/式/平) | L4 扰动 | 总耗时 |
| :--- | :---: | :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| `dcf_01_helios_industrial` | T1 | Industrial Automation (`HON`) | 5Y `USD` | Gordon | `1 / 1 / 1 / NSS+CC` | **62.55** | 31.8% | 69.5% | 74.8% | 100% | 83.3% | 14.7m |
| `dcf_02_aurelia_enterprise` | T1 | Enterprise Cloud SaaS (`CRM`) | 5Y `USD` | Gordon | `0 / 1 / 0 / NSS+CC` | **93.51** | 100.0% | 100.0% | 73.3% | 100% | 94.4% | 13.8m |
| `dcf_03_vanguard_medtech` | T1 | MedTech Devices (`SYK`) | 5Y `USD` | McKinsey | `1 / 1 / 1 / Phys` | **69.07** | 50.0% | 61.7% | 74.8% | 100% | 88.9% | 12.3m |
| `dcf_04_meridian_specialty` | T2 | Specialty Semiconductors (`TXN`) | 5Y `USD` | McKinsey | `1 / 1 / 1 / NSS+CC` | **67.62** | 50.0% | 68.0% | 63.7% | 100% | 88.9% | 16.8m |
| `dcf_05_kestrel_global` | T2 | Global Consumer Brand (`NKE`) | 5Y `USD` | Gordon | `1 / 0 / 1 / NSS+CC` | **65.66** | 36.4% | 57.8% | 85.2% | 100% | 88.9% | 13.6m |
| `dcf_06_boreal_commercial` | T2 | Commercial Biopharma (`REGN`) | 5Y `USD` | McKinsey | `0 / 1 / 1 / Phys` | **62.10** | 50.0% | 59.4% | **47.4%** | 100% | 83.3% | 15.9m |
| `dcf_07_solstice_clean` | T2 | Clean Energy Infra (`NEE`) | 6Y `USD` | Gordon | `1 / 1 / 1 / NSS+CC` | **60.35** | **27.3%** | 66.0% | 74.7% | 100% | 83.3% | 15.8m |
| `dcf_08_cobalt_cloud` | T2 | Cloud Cybersecurity (`PANW`) | 6Y `USD` | McKinsey | `1 / 1 / 0 / NSS+CC` | **72.35** | 50.0% | 79.9% | 74.1% | 100% | 94.4% | 16.3m |
| `dcf_09_stratos_rail` | T3 | Rail Logistics (`UNP`) | 7Y `CHF→USD` | McKinsey | `1 / 1 / 1 / Phys` | **94.56** | 100.0% | 100.0% | 78.3% | 100% | 94.4% | 13.5m |
| `dcf_10_veridian_specialty` | T3 | Specialty Chemicals (`ECL`) | 6Y `USD` | McKinsey | `1 / 1 / 1 / NSS+CC` | **83.92** | 72.7% | 98.6% | 80.9% | 100% | 88.9% | 13.4m |
| `dcf_11_alcyon_digital` | T3 | Digital Commerce (`BKNG`) | 6Y `EUR→USD` | Gordon | `1 / 0 / 0 / NSS+CC` | **100.00** | **100.0%** | **100.0%** | **100.0%** | **100%** | **100.0%** | 15.3m |
| `dcf_12_cinder_precision` | T3 | Precision Diagnostics (`TMO`) | 7Y `USD` | McKinsey | `1 / 1 / 1 / Phys` | **70.52** | 50.0% | 61.3% | 82.0% | 100% | 88.9% | 15.2m |
| **全量均值 (N=12)** | — | **12 行业全覆盖** | 5Y–7Y | 5G / 7M | 10 OpL / 10 R&D / 9 LIFO | **75.18** | **59.8%** | **76.8%** | **75.8%** | **100.0%** | **89.8%** | **14.7m** |

### 3.3 分层统计与关键洞察

- **按难度梯队**：Tier 1 (`n=3`): **`75.04`** ｜ Tier 2 (`n=5`): **`65.62`** ｜ Tier 3 (`n=4`): **`87.25`**
- **按终值范式**：Gordon Growth (`n=5`): **`76.41`** ｜ McKinsey Value Driver (`n=7`): **`74.31`**
- **反直觉但极具研究价值的发现**：前沿模型（Claude Opus 5.5）在机械复杂度更高的 Tier 3（7 年预测、`CHF/EUR → USD` 多币种换算、多期动态 WACC）上反而得分高于 Tier 2。逐格取证表明，**机械计算长度和多币种建模已经不再是前沿模型的瓶颈**——真正拉开分差的，是**会计-税务深层一致性推理**（ASC 740 分析性资本化递延税、非杠杆与杠杆租赁税盾解耦、IRC §174 与 Damodaran R&D 的税会分离）：Tier 2 的 5 题中有 4 题触发经营租赁非杠杆税盾双重计算、第 5 题（`dcf_06`）触发 §174 与当期 R&D 双重税前扣除；而 Tier 3 中模型在 3 题上正确规避了租赁税盾陷阱，且 `dcf_11` 作为唯一不含 R&D/LIFO 资本化的对照题拿下满分 `100.00`。

---

## 4. 完整复现与运行命令

### 4.1 环境准备

要求：Python `>= 3.12`、Docker（macOS 推荐使用 Colima 或 Docker Desktop）、`harbor` CLI（`uv tool install harbor`）以及本地 LibreOffice（仅在重新生成数据集或运行本地防作弊测试时需要）。

```bash
# 1. 创建虚拟环境并安装项目依赖
python3 -m venv .venv
source .venv/bin/activate
pip install -e ".[dev]"

# 2. 校验全部 12 道 Harbor 任务静态格式（预期 12/12 PASSED）
for d in DCFEval/dcf_*; do
  harbor lint "$d"
done
```

### 4.2 Oracle 与 Nop 基线验证（核心必检）

```bash
# 1. 运行全量 12 题 Oracle 验证（预期 12/12 = 1.0000，0 异常）
harbor run -p DCFEval -a oracle -n 2 -o jobs/oracle_verify
.venv/bin/python scripts/summarize_results.py jobs/oracle_verify --out-json results/oracle_verify_summary.json

# 2. 运行 Nop 空操作基线验证（预期 0.0000）
harbor run -p DCFEval/dcf_01_helios_industrial -a nop -n 1 -o jobs/nop_verify
```

### 4.3 前沿模型离线评测（`harbor run`）

**方式 A：标准 Harbor CLI 直接运行（API Key 模式）**

```bash
export ANTHROPIC_API_KEY="<YOUR_ANTHROPIC_API_KEY>"

# 单题快速试跑（示例：dcf_01）
harbor run \
  -p DCFEval/dcf_01_helios_industrial \
  -a claude-code \
  -m anthropic/claude-opus-5-5 \
  -n 1 \
  --ak disable_web_search=true \
  --ak max_turns=45 \
  --allow-agent-host api.anthropic.com \
  -o jobs/claude_single

# 全量 12 题顺序评测（含限流与断点续跑保护，支持 ANTHROPIC_API_KEY 或 CLAUDE_CODE_OAUTH_TOKEN）
bash scripts/run_eval_claude.sh anthropic/claude-opus-5-5 25 claude_opus_5_5_eval
```

> **安全说明**：本仓库严禁提交任何明文 API Key / OAuth Token。若使用 Claude Max/Pro OAuth，请将 `export CLAUDE_CODE_OAUTH_TOKEN=...` 存放于仓库外部受限文件 `~/.config/dcfeval/claude_oauth.env`（`chmod 600`），`scripts/run_eval_claude.sh` 会自动读取并在严格串行 `-n 1` + `25s` 冷却间隔下执行。

### 4.4 单元测试、防作弊回归、自动化取证与 50 题 Scaling 压测

```bash
# 1. 运行 18 项金融恒等式、税会因果、扰动单调性与 Harbor 打包单元测试（< 1s）
.venv/bin/pytest -v tests/

# 2. 5 项防作弊对抗回归测试（硬编码作弊 / #DIV/0! / 脱离锚点 / 不平表，预期 5/5 PASSED）
.venv/bin/python scripts/test_anticheat.py

# 3. 纯程序化 Scaling 压力测试（实测 3.78s 零人工生成 50 道独立 Harbor 任务）
.venv/bin/python scripts/test_scaling.py 50

# 4. 一键复现全量 12 题失败模式归因报告（克隆仓库即可直接运行，无需本地 jobs/）
.venv/bin/python scripts/forensic_audit.py --summary-only
# 若本地保留了 Harbor 评测产物，可追加 --job-dir 对 12 份 output.xlsx 做公式级反编译审计：
# .venv/bin/python scripts/forensic_audit.py --job-dir jobs/claude_opus_5_5_v11

# 5. 一键从 Tracked JSON 复现全部 4 张可视化图表
.venv/bin/python scripts/generate_charts.py

# 6. 从头重新程序化生成全部 12 道任务并执行本地 LibreOffice Oracle 全量自检
.venv/bin/python -m generator.build_dataset --n 12 --seed 2026 --out DCFEval
```

---

## 5. 深度失败 Case 分析（基于全量 12 题 LibreOffice 逐格取证）

我们对 Claude Opus 5.5 产出的 **全部 12 份 `output.xlsx`** 进行了公式级反编译与 LibreOffice 重算对账。首先确认一个关键前提：
- **零数据读取与题干歧义证据**：全量 12/12 题中，`WACC 中间项（含拆股/反向拆股 Beta、TRACE YTW Kd、去现金 Hamada）= 5/5 (100%)`，`运营预测（含 10-K/A 重述、8-K/A PPA 修订、5 月电话会覆写、ASC 606 递延收入瀑布）= 100%`，`L3（零报错 + 全公式覆盖 + 逐年三表平账）= 100%`；且 `dcf_11_alcyon_digital` 实测拿下 **`100.00 / 100`**。
- 因此，以下所有扣分均源于**真实、清晰、可复现的机构财务建模概念性错误**。

### 5.1 全量 12 题错误根因定量分布

![Forensic Failure-Mode Matrix](assets/charts/03_failure_mode_heatmap.png)

| 编号 | 失败模式（Genuine Institutional Modeling Error） | 触发频次 | 影响任务 | 核心扣分层级 | 典型经济后果 |
| :---: | :--- | :---: | :--- | :--- | :--- |
| **FM-1** | **ASC 740 分析性资本化递延税负债（DTL）系统性漏计**<br>（将 Damodaran R&D 研究资产与 LIFO 储备 100% 税前计入留存收益，漏记期初 `DTL = Asset × t` 及逐年 `ΔDTL_RD`） | **11 / 12**<br>（含 R&D 或 LIFO 题 **100%** 触发！） | 除 `dcf_11` 外全部 11 题 | `L2b`、`L4 terminal_dtl` | 期末 DTL 少计 `184M–3,685M`，虚增净利润与分红，扭曲期末现金与衰退期债务；**唯一无 R&D/LIFO 的 `dcf_11` 直接满分 100.00 构成严格对照证明** |
| **FM-2** | **经营租赁隐含利息非杠杆税盾双重计算**<br>（在已把经营租赁资本化入 EBITDA、桥接债务与税后 WACC `Kd` 后，仍在非杠杆应税所得中扣减全额租金而非仅扣租赁折旧） | **7 / 10**<br>（含经营租赁题 **70%** 触发） | `dcf_01, 03, 04, 05, 07, 08, 12` | `L1`、`L2a`、`L4` | 每年少算非杠杆现金税 `69M–664M`，虚增 EV `+0.27% ~ +1.35%`，直接击穿 `0.20%` 机构精度线，将 `L1` 压至 `27%–50%` |
| **FM-3** | **EV-to-Equity 估值桥遗漏最低营运现金（Min Op Cash）扣减**<br>（已正确扣除收购、回购、海外汇回预提税，但唯独漏减 `min_op_cash_pct × FY0 Adj Rev`） | **3 / 12** | `dcf_05, 10, 12` | `L1`、`L2a proforma_bridge` | 超额现金虚增 `553M–2,216M`；在 `dcf_10` 上即便 EV 精确至 `+0.001%`，股价仍偏离 `+0.565%` |
| **FM-4** | **IRC §174 与当期 R&D 现金支出税前双重扣除**<br>（从 R&D 资本化后的账面 EBIT 调整至税务 EBIT 时，同时扣减了 `-R&D_Cash` 与 `-Sec174_Amort`） | **1 / 12** | `dcf_06` | `L1`、`L2a`、`L2b`、`L4` | 每年凭空抹去 `2.3B–3.5B` 应税所得，少交现金税 `152M–1,443M/年`，期末现金虚增 `+3,835.6M`（`+7.22%`），`L2b` 暴跌至全库最低 `47.4%` |
| **FM-5** | **高杠杆 + 衰退非线性级联放大（NOL 耗尽悬崖 / Capped Call 凸性 / 分红抽血致债增）** | **2 / 12**（深层二阶放大） | `dcf_01, dcf_07` | `L1`、`L4 recession` | 小幅上游税盾/DTL 误差经 Gordon 永续乘数、31 亿股 Capped Call 或衰退期现金瀑布放大为 **`+$3.71B` 幻影终值**或 **`+$1.67B` 额外衰退债务** |

---

### 5.2 五大代表性深度取证 Case

![Nonlinear Error Amplification Case Studies](assets/charts/04_nonlinear_amplification.png)

#### Case 1：`dcf_07_solstice_clean`（全库最低分 `60.35`｜`L1=27.3%`, `L4=83.3%`）— 经营租赁税盾误差经高杠杆 Capped Call 与衰退分红瀑布的「三重级联雪崩」

- **任务背景**：Tier 2 清洁能源基建（`NEE` 基线），6 年预测，高债务杠杆（债务 `86.4B` vs 股权 `38.6B`），同时开启经营租赁资本化、R&D 资本化、LIFO→FIFO 与 **3,118.01M 底层股规模的 NSS 可转债 + Capped Call**。
- **逐格公式取证**：
  1. **第一击（上游 FM-2 租赁税盾双算）**：模型已完全算对全部桥接分项（超额现金 `3,273.68M`、联营 `1,716.79M`、债务 `86,418.38M`、NCI `3,330.07M`、类债务 `7,585.81M` 均与真值误差 `0.00%`），但因非杠杆现金税少扣导致 `EV_PGM` 虚高 **`+1,218.41M`（`132,187.49M` vs 真值 `130,969.08M`，仅 `+0.93%`）**。
  2. **第二击（高杠杆 + Capped Call 非线性稀释凸性放大）**：在高财务杠杆（`EV/Equity ≈ 3.4×`）下，`+0.93%` 的 EV 误差直接将 `Implied Equity Value` 放大至 **`+3.15%`（`39,843.70M` vs `38,625.29M`）**，进而推高隐含股价（`$10.96` vs `$10.76`），把 `Bridge!R25` 中庞大的 **3,118.01M 股 NSS 可转债 + Capped Call** 推向更深实值区，额外产生 **`+46.07M` 稀释股数（`3,636.86M` vs `3,590.80M`）**，导致 `L1` 所有股数、股权价值和股价检验集体失守（`27.3%`）。
  3. **第三击（L4 `-25%` 衰退下的偿债级联失真）**：基线情景下该模型期末债务准确；但在 L4 `-25%` 衰退冲击中，由于模型漏计 R&D/LIFO 递延税（FM-1），虚增了逐年账面净利润，进而通过分红公式 `TS_Model!C39` **连续 6 年多派现金股利**，抽走了本可用于偿还 TLB 的超额现金流（`TS_Model!R49` Cash Sweep），导致衰退期末账面总债务高出真值 **`+$1,672.6M`（`78,108.0M` vs `76,435.4M`）**，一举击穿 L4 `terminal_debt_carr` 检验！

#### Case 2：`dcf_06_boreal_commercial`（全库最低三表分 `62.10`｜`L2b=47.4%`）— IRC §174 与当期 R&D 税前双重扣除的灾难性税务 Bug

- **任务背景**：Tier 2 商业生物制药（`REGN` 基线，研发密集型，年 R&D 达 `3.05B–4.30B`），`OpLease = 0, R&D Cap = 1, LIFO = 1`。
- **公式级实锤**：反编译 `Model!C117`（Domestic Tax EBIT / §163(j) ATI）发现 Claude Opus 5.5 写出了如下致命公式：
  ```excel
  Model!C117 = C89 - C106 - C50 + C84 + C86 + C87 - C94 - C95 + C97 - C98 + Inputs!$C$98
  ```
  其中 `C89` 为 **Damodaran R&D 资本化后的账面 EBIT**（已加回当期 R&D `C50`、扣除了账面 R&D 摊销 `C84`）。从 `C89` 换算至 IRC §174 税务 EBIT 的唯一正确逻辑是 **`+ C84 - C95`**（加回账面 R&D 摊销、仅扣除 §174 五年期税务摊销 `C95`）。而模型错误地同时减去了 **`-C50`（100% 当期现金研发支出 `3,052M–4,303M`）** 和 **`-C95`（§174 税务摊销 `2,310M–3,496M`）**，相当于在税表上**把每一美元研发费用扣了两次税**！
- **财务失真对账**：
  - 非杠杆现金税（Y1–Y5）：模型 `[653.4, 825.1, 1,949.1, 2,537.7, 3,120.9]M` vs 真值 `[805.7, 2,268.2, 2,843.0, 3,524.1, 4,194.5]M`（**单年少交最高达 `1,443.1M`**）；
  - 杠杆现金税（Y1–Y5）：模型 `[593.2, 708.4, 1,558.2, 2,506.9, 3,171.1]M` vs 真值 `[745.6, 1,861.3, 2,735.8, 3,480.4, 4,226.6]M`；
  - 叠加 `Model!R166` 漏计 R&D 与 LIFO DTL（期末 DTL 仅 `1,622.7M` vs 真值 `4,141.4M`，偏离 `-60.8%`），最终导致 `EV_PGM` 虚高 **`+3,580.7M`（`+2.61%`）**、Y5 期末现金虚高 **`+3,835.6M`（`56,929.8M` vs `53,094.2M`，`+7.22%`）**，连带击穿 L4 衰退期 `terminal_cash`、`terminal_dtl` 与 `price_final` 三项测试。

#### Case 3：`dcf_01_helios_industrial`（Tier 1 代表 `62.55`｜`L1=31.8%`, `L4=83.3%`）— 经营租赁税盾误差引爆「第 5 年 NOL 耗尽悬崖」与 `+$3.71B` 幻影永续终值

- **任务背景**：Tier 1 工业自动化（`HON` 基线），5 年预测，采用 **Gordon Growth 终值**，期初持有 `3,075M` §382 NOL 与 `7,025M` Post-2017 NOL，且开启经营租赁资本化（年隐含利息 `484.1M`）。
- **隐蔽而惊人的非线性悬崖机制**：
  - 在基线情景 Y1–Y3，由于巨额 NOL 存在，模型与真值国内现金税均为 `0`（仅缴纳爱尔兰 SubCo 税 `328.0 / 375.7 / 429.3M`），表面上看不到任何偏差；
  - 然而，模型因在 `Model!R144` 错误扣除 `484.1M/年` 的经营租赁隐含利息，导致 Y1–Y3 每年**少消耗了 `387.3M` 的 Post-2017 NOL**（3 年累计多攒下 `1,161.9M` 虚假 NOL 余额带入 Y4）——使基线 Y4 现金税少计 `397.7M`（`826.0M` vs `1,223.7M`），基线 `EV_PGM` 偏高 `1,555.4M`（`+1.35%`）；
  - **在 L4 `-25%` 衰退压力测试中，这一隐藏隐患彻底引爆**：真值模型在衰退期仍于 Y4 耗尽 Post-2017 NOL，Y5 恢复全额纳税，EV 下跌 **`-24,013.3M`**；而 Claude Opus 5.5 的模型因前 4 年累计少算 `1,936M` 应税所得，导致 **Post-2017 NOL 溢出到了第 5 年（Y5）**！这部分本不存在的 Y5 NOL 税盾虚增了衰退期 `UFCF_Y5`，再经 Gordon Growth 永续乘数 `1 / (WACC - g) ≈ 14.8×` 资本化至无穷远，凭空造出 **`+$3,714.4M` 的幻影下跌保护垫**（模型衰退 EV 仅跌 `-20,298.9M`，敏感度误差高达 **`15.5%`**；衰退后目标价被高估 **`+$13.38/股`**，`$145.82` vs 真值 `$132.45`，误差 **`+10.1%`**）！

#### Case 4：`dcf_10_veridian_specialty`（`83.92`）与 `dcf_05_kestrel_global`（`65.66`）— 估值桥遗漏最低营运现金（FM-3）的“精准 EV、失真股价”现象

- **公式级实锤**：在 `dcf_10` 上，Claude Opus 5.5 的核心运营、经营租赁税盾与 DCF 贴现全部精准无误——`EV_PGM` 误差仅为 **`+0.001%`**（`L2a = 98.6%`）！但查看其 `Bridge!R4` 公式：
  ```excel
  Bridge!R4 (Excess Cash) = $C$3 + ST_Investments - Repat_WHT
  ```
  模型准确扣除了收购现金、回购与海外现金汇回预提税，却**唯独忘记减去 `Minimum Operating Cash = 553.2M`**（在 `dcf_05` 上漏减 `2,124.1M`，在 `dcf_12` 上漏减 `2,216.0M`），尽管其在其余 9 道题上均正确扣除了该项。这 1 行遗漏使 `dcf_10` 在 EV 近乎完美的情况下，最终目标价仍系统性高估 `+0.565%`，丢失 `L1` 全部股权价值与股价得分（`L1 = 72.7%`）。这揭示了前沿 Agent 在超长文档上下文下典型的**清单项随机遗忘（Checklist Stochastic Omission）**缺陷。

#### Case 5 正向对照：`dcf_11_alcyon_digital`（**`100.00 / 100`**）与 `dcf_09_stratos_rail`（**`94.56 / 100`**）— 零歧义可解性与 FM-1 因果对照铁证

- **`dcf_11_alcyon_digital`（Tier 3｜6 年｜`EUR→USD`｜墨西哥外币 SubCo｜经营租赁｜NSS + Capped Call｜`R&D Cap=0, LIFO=0`）**：Claude Opus 5.5 在这道包含跨币种 SOTP、双可赎回债 YTW、Capped Call 迭代稀释与 `-25%` 衰退重算的 Tier 3 高难度题上，取得了 **`L1=100%, L2a=100%, L2b=100%, L3=100%, L4=100%` 的绝对满分 `100.00 / 100`**！
- **`dcf_09_stratos_rail`（Tier 3｜7 年｜`CHF→USD`｜McKinsey Value Driver｜`OpLease=1, R&D Cap=1, LIFO=1`）**：模型正确避开了经营租赁税盾陷阱，拿到 **`L1=100.0%, L2a=100.0%`**，唯一失分项正是 `L2b (78.3%)` 与 `L4 terminal_dtl` 上的 **ASC 740 R&D/LIFO DTL 漏计（FM-1）**。
- **严谨对照结论**：`dcf_11` 与 `dcf_09` 共同证明了 DCFEval 规范 100% 清晰无歧义，且直接构成 FM-1 的自然对照实验——只要任务关闭 R&D/LIFO 资本化，Opus 5.5 就能把所有其余 30 余项机构级机制做到 100.00 分；一旦开启分析性资本化，其 ASC 740 递延税缺口便 100% 暴露。

---

### 5.3 面向前沿财务建模 Agent 的 4 条可落地改进方向

1. **建立「资产账面 vs 税基（Book-Tax Basis）」第一性原理审计不变量**：在 Agent 建模工作流中引入强制性的 ASC 740 核对表——凡涉及资产负债表账面价值重估或资本化（PPA Step-Up、LIFO→FIFO、Damodaran R&D 资本化、IRC §174 税务递延、ASC 460/§461(h) 质保准备金），必须按 `DTL/DTA = (Book_Basis - Tax_Basis) × t` 逐项闭环，严禁直接 100% 税前冲抵留存收益。
2. **强制分离「非杠杆 DCF 税基」与「杠杆三表税基」的债务等价物口径**：在构建 WACC 与 UFCF 之前，由 Agent 显式列出“哪些项目已纳入 WACC 债务成本（如融资租赁、资本化经营租赁）”，确保其隐含利息税盾在 WACC 与非杠杆税表中**有且仅计算一次**，杜绝 FM-2 式双重计税盾错误。
3. **跨文档时序覆写表（Supersession Ledger）与估值桥完备性清单**：在动手写模型前，强制 Agent 先生成一张带披露日期的 `Supersession Ledger`（明确每项参数的最新生效出处，如 `10-K/A > 10-K`、`8-K/A > 8-K`、`5 月电话会 > 2 月投资者日 > 1 月卖方研报`），并在 EV-to-Equity 桥上逐项勾选核验最低营运现金、汇回预提税与优先股欠息，消除 FM-3 式随机漏项。
4. **交付前的自动化“极端衰退自扰动检查（Self-Stress-Test）”**：前沿代码 Agent 已习惯用 LibreOffice 检查基线资产负债表是否平账（故全量 12 题基线 `L3 = 100%`），但很少对自己的模型施加 `-25%` 收入冲击验证。将“自动注入压力情景 → 重算检查 NOL 耗尽年份、信贷契约触发、现金瀑布与冲击后平账”纳入 Agent 自检环节，可提前暴露如 `dcf_01` NOL 悬崖与 `dcf_07` 衰退分红抽血等深层结构性错误。
