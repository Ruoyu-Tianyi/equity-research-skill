# 自动化估值建模规范（无模型或独立复核路径）

本规范定义当用户**未提供现成 Excel 估值模型**，或希望**独立重建三张表与 DCF 估值模型以交叉复核**时的端到端自动化建模流程。设计吸收了 Anthropic 开源 `financial-services`（`3-statement-model`、`dcf-model`、`comps-analysis`）与主流机构 DCF 建模实践，并按中国企业会计准则（CAS）及 A/H 股口径适配。

> **边界原则**：如果用户已提供自己的 Excel 估值模型，仍严格遵循“原模型只读、保存哈希、不篡改原模型”的规则；本流程仅用于无模型时的从零建模，或生成独立副本用于复核对比。

---

## 端到端四步流水线

### 1. 历史财报拉取、口径归一化与假设播种（`fetch_financials.py`）

- **A 股（Tushare Pro，严格截止日防泄露）**：
  ```bash
  python scripts/fetch_financials.py 688521.SH --end 20261126 \
      --consensus support/consensus.json \
      --raw-out support/financials-raw.json \
      --out support/model-inputs.json
  ```
  脚本按 `f_ann_date / ann_date <= --end` 过滤年报，杜绝历史回测中的未来信息泄露；同步拉取截止日总市值、总股本及近 1 年相对基准的日度收益率，计算 OLS 原始 Beta 与 Blume 调整后 Beta（`0.67×Raw + 0.33×1.0`）。
- **港股 / Wind / iFinD 导出（离线模式）**：
  整理标准化历史财报 JSON 后运行：
  ```bash
  python scripts/fetch_financials.py --from-json support/financials-raw.json --out support/model-inputs.json
  ```
- **假设溯源账本（`assumptions_meta`）**：
  每项驱动假设自动标注来源标签，确保“事实 / 一致预期 / AI 基线 / 用户覆盖”清晰可查：
  - `fact`：历史已披露财报与截止日行情数据；
  - `consensus`：前序预测年优先引用 `consensus.json` 卖方一致预期中位数；
  - `ai_estimate`：后续预测年按平滑衰减至“永续增长率 + 2pp”收敛（避免显性期末年增长断档），毛利率/费用率/周转天数取近 3 年中位数基线；
  - `user_override`：通过 `--overrides overrides.json` 注入用户或研究员独立判断。

### 2. 三张表 + WACC + 双终值 DCF 建模与公式重算（`model_builder.py`）

```bash
python scripts/model_builder.py support/model-inputs.json \
    --out support/估值模型.xlsx \
    --json support/model-values.json \
    --recalc \
    --emit-bridge support/
```

生成的 `.xlsx` 严格遵循机构建模色标与零硬编码规范：
- **色标约定**：蓝字 `#0000FF` = 硬编码输入，黑字 `#000000` = 同表公式，绿字 `#008000` = 跨表链接；
- **工作表结构**：
  1. `假设`：情景开关（1 中性 / 2 乐观 / 3 悲观）驱动全部报表；支持 `DSO/DIO/DPO` 周转天数或 `nwc_ratio` 两种营运资本口径；附假设来源标注表；
  2. `WACC`（配置 `wacc_build` 时生成）：动态 CAPM（$K_e = R_f + \beta \times ERP$）、税后债务成本、市值与有息负债权重，跨表链接至 `假设` 与 `DCF`；
  3. `利润表`、`资产负债表`、`现金流量表`：支持多期历史实际数（`history`）与预测期并排展示；包含现金利息收入、有息负债利息支出（基于期初余额，零循环引用）与少数股东权益；
  4. `DCF`：支持年中折现惯例（`mid_year: true`，首期 0.5 年）；左侧为永续增长法主估值（含隐含退出 EV/EBITDA），右侧并列可选的退出倍数法交叉验证（含隐含永续增长率），下方附动态 `WACC × 永续增长率` 敏感性矩阵；
  5. `检查`：逐年核对资产负债表平衡与期末现金勾稽。

### 3. 自动化审计与 Excel 公式校验（`validate_model` + `--recalc`）

- **`validate_model()`**：自动检查全情景资产负债平衡、`WACC > g`、WACC 合理区间（5%–16%）、永续增长率与无风险利率关系、终值占比（>75% 警告）、末年增长断档（>15pp 警告）、稳态再投资一致性（末年 CapEx 显著低于 D&A 警告）以及永续增长法与退出倍数法的偏离度（>20% 警告）。
- **`--recalc`（Windows Excel COM）**：无头调用 Excel 强制全表重算并保存公式缓存（使后续 `inspect_model.py` 可直接读取缓存值），同时扫描所有工作表确认零 `#REF! / #DIV/0! / #VALUE! / #NAME? / #N/A / #NUM!` 错误，并验证 Excel 重算每股价值与 Python 引擎完全一致。

### 4. 自动桥接 S1 与 S3 研报流水线（`--emit-bridge`）

`--emit-bridge support/` 自动生成：
- `support/model-map.json`：精确映射 `DCF!B18`（每股价值）、`DCF!B17`（股权价值）、`DCF!B15`（企业价值）、`DCF!B19`（终值占比）与总股本单元格，可直接运行 `inspect_model.py` 通过 **S1 关卡**；
- `support/valuation-inputs.draft.json`：预填 DCF 自由现金流、WACC、g、净现金、少数股东权益、股本及三情景/退出倍数交叉验证，补充可比公司与研究理由后即可运行 `valuation_methods.py` 通过 **S3 关卡**。
