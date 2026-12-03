# 同步合规底稿（Excel）工作流与格式规范

合规底稿**不是**报告写完后临时补填的附件，而是贯穿 **S2 研究 → S3 估值 → S4 图表 → S5 成文** 全流程同步沉淀的证据账本。每采集一条公开事实或完成一项模型计算，立即登记到 `support/evidence-log.json`，成文时在 `spec.json` 逐段/逐图表显式绑定 `evidence_ids`，最终由 `scripts/build_compliance_workpaper.py` 一键生成与 Word/PDF **1:1 镜像对照**的四表合规底稿 Excel（`公司简称_证券代码_合规底稿_截止日.xlsx`）。

---

## 一、研究全流程同步准备方式

1. **S2 研究阶段（实时记账）**：阅读年报、季报、官网、公众号或行业研报时，同步把每一条将用于论证的事实写入 `support/evidence-log.json`（可直接编辑 JSON 或运行 `build_compliance_workpaper.py add`）：
   - 必填字段：`id`（如 `E1`、`E2`）、`source_id`（关联 `sources.json`）、`source_name`、`published`（`YYYY-MM-DD`，严格 ≤ 截止日）、`claim`（核心事实/数值）、`quote`（**一手原文摘录或精确计算依据**）、`locator`（页码/章节/接口）、`url`（原始公开链接）、`stage`（`S2`/`S3`/`S4`），可选 `screenshot`（本地截图路径）。
2. **S3 估值 / S4 图表阶段（追加模型与市场证据）**：将 WACC 参数、DCF 输出、可比公司倍数与一致预期核对记录追加至 `evidence-log.json`（如 `E8`、`E9`）。
3. **S5 成文阶段（显式绑定 + 一键导出）**：
   - 在 `spec.json` 的每条 `cover.theses`、每段正文 `p` 及每张 `figure`/`table` 中显式写入 `"evidence_ids": ["E1", "E2"]`；
   - 运行生成合规底稿：
     ```bash
     python scripts/build_compliance_workpaper.py build support/spec.json \
         --evidence support/evidence-log.json \
         --sources support/sources.json \
         --out 公司简称_证券代码_合规底稿_截止日.xlsx
     ```

---

## 二、工作簿结构（4 张连贯工作表，与报告 1:1 清晰对照）

| 工作表 | 用途 | 核心设计 |
|---|---|---|
| **1. `目录与合规总览`** | 报告元数据与质控仪表盘 | 汇总公司代码、截止日、评级/目标价、模型哈希，并以活公式（`COUNTIF`）自动统计段落覆盖率、图表覆盖率、待补证据数（应为 0）、超期信源数（应为 0） |
| **2. `正文逐段对照底稿`** | 与 Word/PDF 正文 1:1 精确镜像 | 按报告真实章节插入**深蓝章节横条**；每段左侧 A–B 列（`报告位置` + **`报告完整原文`**）纵向合并单元格，右侧 C–H 列并排展示支撑该段的每一条 `证据ID与核心事实`、`一手原文摘录/模型依据`、`资料来源`、`发布日期与定位`、`可点击原始链接`、`截图/附件留痕`，消除割裂空行，质控可直接在 Excel 内逐字逐数核对 |
| **3. `图表与模型数据底稿`** | 全部图表与附表溯源 | 按 `图1..N`、`表1..M` 顺序对照每张图表的标题、所在章节、底层模型工作表/行号或 JSON 文件及关联证据 ID |
| **4. `信源清单与合规校验`** | 全量信源注册表 | 列出全部同步证据与公开信源，以活公式 `=IF(OR(D4="",D4<=$B$2),"通过","超期")` 实时核验截止日合规性 |
