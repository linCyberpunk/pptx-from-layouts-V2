# PPT 模板目录

本目录存放 Hermes PPT 生成所需的企业模板、模板配置、模板分析结果和自动美化背景素材。

## 可用模板

### 1. `enterprise-blue-20260530`

- 源文件：`enterprise-blue-20260530.pptx`
- PPTX：`${HERMES_SKILL_DIR}/templates/enterprise-blue-20260530.pptx`
- 配置：`${HERMES_SKILL_DIR}/templates/enterprise-blue-20260530-config.json`
- Profile：`${HERMES_SKILL_DIR}/templates/enterprise-blue-20260530-profile.json`
- Digest：`${HERMES_SKILL_DIR}/templates/enterprise-blue-20260530-digest.json`
- 背景素材：`${HERMES_SKILL_DIR}/templates/enterprise-blue-20260530-backgrounds/`
- 策略：标准母版布局 + 自动美化兜底
- 适合：
  - 企业级经营汇报、管理层汇报
  - 运维日报、运维周报、巡检报告
  - 对话查询数据后的 KPI 看板、指标分析、问题闭环
  - 项目进展、风险控制、行动计划
- 推荐视觉类型：
  - `kpi-dashboard`
  - `metric-cards`
  - `cards-3`
  - `process-4-phase`
  - `comparison-2`
  - `timeline-horizontal`
  - `table`

### 2. `chuxin-zhiqixinpian-v1`

- 源文件：`chuxin-zhiqixinpian-v1.pptx`
- PPTX：`${HERMES_SKILL_DIR}/templates/chuxin-zhiqixinpian-v1.pptx`
- 配置：`${HERMES_SKILL_DIR}/templates/chuxin-zhiqixinpian-v1-config.json`
- Profile：`${HERMES_SKILL_DIR}/templates/chuxin-zhiqixinpian-v1-profile.json`
- Digest：`${HERMES_SKILL_DIR}/templates/chuxin-zhiqixinpian-v1-digest.json`
- 背景素材：`${HERMES_SKILL_DIR}/templates/chuxin-zhiqixinpian-v1-backgrounds/`
- 策略：强视觉母版底座 + 自动美化内容层
- 适合：
  - 战略汇报、年度总结、品牌化专题汇报
  - 需要更强视觉冲击的开篇、章节页、总结页
  - 领导汇报、成果展示、愿景规划
- 注意：
  - 该模板 layout 数量少、占位符少，应优先使用自动美化层承载正文内容。
  - 不建议承载高密度表格；表格密集场景优先选择 `enterprise-blue-20260530`。

### 3. `tech-blue-3042`

- 源文件：`tech-blue-3042.pptx`
- PPTX：`${HERMES_SKILL_DIR}/templates/tech-blue-3042.pptx`
- 配置：`${HERMES_SKILL_DIR}/templates/tech-blue-3042-config.json`
- Profile：`${HERMES_SKILL_DIR}/templates/tech-blue-3042-profile.json`
- Digest：`${HERMES_SKILL_DIR}/templates/tech-blue-3042-digest.json`
- 背景素材：`${HERMES_SKILL_DIR}/templates/3042-backgrounds/`
- 策略：科技蓝模板背景 + 自动美化兜底
- 适合：
  - 技术方案、架构方案、平台建设方案
  - AI Agent / Hermes / Kubernetes / MinIO / Prometheus 等技术主题
  - 实施路径、能力架构、流程、模块化方案

## 模板选择规则

优先按用户显式指定的模板生成。

如果用户没有指定模板：

- 经营汇报 / 运维报告 / 巡检报告 / 数据查询汇总 / KPI 看板 / 管理层摘要 → `enterprise-blue-20260530`
- 战略规划 / 年度总结 / 成果展示 / 品牌化专题 / 愿景规划 → `chuxin-zhiqixinpian-v1`
- 技术方案 / 架构方案 / 平台建设 / AI Agent / Hermes / Kubernetes / MinIO / Prometheus → `tech-blue-3042`
- 场景不明确时，默认使用 `enterprise-blue-20260530`

## 对话查询数据转 PPT 建议

从 GLM-5.1 或外部接口查询到数据后，先将结果整理为 Markdown 大纲，再生成 PPTX。

推荐结构：

- 汇总页：`hero-statement`
- 指标页：`kpi-dashboard` 或 `metric-cards`
- 明细页：`table`
- 原因/风险页：`cards-3` 或 `comparison-2`
- 行动计划页：`process-4-phase`
- 时间计划页：`timeline-horizontal`

## 添加新模板流程

1. 将 PPTX 放入本目录。
2. 运行模板分析脚本生成 profile/config。
3. 如母版占位符较少，启用 `auto_beautify.enabled`。
4. 为模板补充背景素材目录。
5. 更新本目录中的模板说明和选择规则。
