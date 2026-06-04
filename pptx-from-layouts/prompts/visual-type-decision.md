# Visual Type 决策详表（供 LLM 选择具体版式时参考）

本文件配合 `prompts/outline-generation.md` 使用，给出每个 visual_type 的**触发信号 / 内容契约 / 容量上限 / 反例**。

> 决策顺序：按下列表格自上而下匹配，找到第一个符合的就用。

---

## 1. `hero-statement`

- **触发信号**：1-2 句话表达核心观点；不带列表
- **必填**：`# Slide N: <标题>` + 正文段落（≤100 字）
- **容量**：标题 ≤30 字；正文 ≤100 字
- **反例**：3 个以上要点 → 改用 `cards-N` 或 `bullets`
- **示例**：
  ```markdown
  # Slide 1: Q2 销售复盘
  **Visual: hero-statement**

  本季度业绩超预期 18%，新签客户数同比 +42%，但渠道结构集中度需要警惕。

  ---
  ```

---

## 2. `process-N-phase` （N=2-5）

- **触发信号**：阶段/流程/方法论，有顺序，"先...后...再..."
- **必填**：N 个 `[Column N: 阶段名]` 块，每块下 2-4 行 bullet
- **容量**：每个 phase bullet ≤50 字；最多 4 个 bullet
- **反例**：4 个并列模块（无先后） → 改用 `cards-4`
- **示例**：
  ```markdown
  **Visual: process-4-phase**

  [Column 1: 调研]
  - 客户访谈 12 家
  - 竞品分析

  [Column 2: 设计]
  - 输出方案
  - 评审

  [Column 3: 实施]
  - MVP 开发
  - 内部灰度

  [Column 4: 上线]
  - 全量发布
  - 复盘
  ```

---

## 3. `timeline-horizontal`

- **触发信号**：日期/周次/季度等时间锚点，里程碑陈列
- **必填**：3-6 个 `[Column N: 时间节点]` 块，节点名带日期/周期
- **容量**：节点标题 ≤18 字；描述 ≤30 字
- **反例**：阶段无明确日期 → 改用 `process-N-phase`
- **示例**：
  ```markdown
  **Visual: timeline-horizontal**

  [Column 1: Q1 启动]
  - 立项与团队组建

  [Column 2: Q2 设计]
  - 完成架构设计

  [Column 3: Q3 开发]
  - 核心功能上线

  [Column 4: Q4 验收]
  - 全量发布
  ```

---

## 4. `comparison-N` （N=2-3）

- **触发信号**：A vs B 同维度对比，方案/产品/市场
- **必填**：N 个 `[Column N: 选项名]` 块
- **容量**：每个 column 2-4 个对比维度
- **反例**：仅 2 个数据的强对比 → 改用 `data-contrast`
- **示例**：
  ```markdown
  **Visual: comparison-2**

  [Column 1: 方案 A]
  - 成本：低
  - 上线时间：2 周
  - 风险：可控

  [Column 2: 方案 B]
  - 成本：中
  - 上线时间：1 周
  - 风险：依赖外部
  ```

---

## 5. `data-contrast`

- **触发信号**：两个数据形成张力，预算 vs 实际、目标 vs 完成、去年 vs 今年
- **必填**：2 个 metric（`label：value` 格式）
- **容量**：value 控制在 8 字内（数字+单位）
- **反例**：3 个以上指标 → 改用 `kpi-dashboard`
- **示例**：
  ```markdown
  **Visual: data-contrast**

  去年同期：1200 万
  今年实际：2580 万
  ```

---

## 6. `cards-N` （N=2-6）

- **触发信号**：并列模块，无先后；发现项/能力/服务
- **必填**：N 个 `[Column N: 卡片名]`
- **容量**：每个卡片 3-5 个 bullet，每条 ≤60 字
- **反例**：有顺序 → `process-N-phase`；可对比 → `comparison-N`

---

## 7. `kpi-dashboard`

- **触发信号**：3-6 个 KPI 指标，无对比意图
- **必填**：每行 `指标名：数值` 格式
- **容量**：3-6 个 metric，数值 ≤8 字
- **示例**：
  ```markdown
  **Visual: kpi-dashboard**

  系统可用性：99.97%
  平均响应：84ms
  P95 延迟：212ms
  工单闭环：92.96%
  ```

---

## 8. `chart-bar` / `chart-line` / `chart-pie`

- **触发信号**：数据可视化，按维度展示趋势/对比
- **必填**：`[Chart]` 块 + `type:` + `categories:` + 多个 series
- **容量**：≤8 categories；≤4 series
- **示例**：
  ```markdown
  **Visual: chart-bar**

  [Chart]
  type: bar
  title: 最近两周事件数量
  categories: [P1, P2, P3, P4]
  - 上周: [1, 3, 8, 21]
  - 本周: [0, 1, 6, 18]
  ```

---

## 9. `table`

- **触发信号**：行列都有意义的表格，状态/责任人/截止
- **必填**：标准 Markdown 表格
- **容量**：≤8 行 ≤6 列
- **示例**：见 outline-generation.md

---

## 10. `image-right` / `image-left`

- **触发信号**：需要截图/架构图/示意图配合文字
- **必填**：`[Image: path]` + `role: left|right` + `caption:`
- **图片路径**：必须真实存在或先让用户上传

---

## 11. `bullets`

- **触发信号**：3+ 个要点，无明显结构特征
- **必填**：3-8 行 `-` 开头的 bullet
- **反例**：要点之间有对比/顺序 → 选更具体的 visual_type

---

## 反模式速查

| 内容 | 错误 | 正确 |
|---|---|---|
| 方法论 4 步 | `table` | `process-4-phase` |
| 市场 A vs 市场 B | 两段 `bullets` | `comparison-2` |
| 项目时间表 | `table` | `timeline-horizontal` |
| 单句结论 | `bullets` 1 条 | `hero-statement` |
| 6 个并列发现 | `bullets` | `cards-6` |
| 同比业绩 1200 vs 2580 | `bullets` | `data-contrast` |
