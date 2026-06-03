---
name: pptx-from-layouts
description: 根据 Markdown 大纲，使用真实 PowerPoint 母版布局和企业模板生成、编辑、校验专业 PPT/PPTX。适用于企业汇报、技术方案、运维报告、模板分析和 PPT 质量检查。
version: 1.2.0
platforms: [linux]
metadata:
  hermes:
    tags: [pptx, powerpoint, presentation, template, slide-master, enterprise, chinese]
    category: productivity
    requires_toolsets: [terminal]
---

# Hermes PPTX 模板生成 Skill

本 skill 已按 Hermes Agent 的使用方式适配。所有文件路径都应基于 `${HERMES_SKILL_DIR}`，不要使用旧的 Claude-style skill 路径。

## 适用场景

当用户提出以下需求时使用本 skill：

- 生成 PPT / PowerPoint / PPTX
- 美化 PPT、优化 PPT、套用企业模板
- 生成汇报材料、项目方案、实施方案、建设方案、架构方案
- 生成运维日报、运维周报、巡检报告、故障复盘、稳定性汇报
- 读取、编辑、校验、重排已有 PPTX
- 分析新的 PowerPoint 模板并生成模板配置

## 模板目录

企业 PPT 模板统一存放在：

```bash
${HERMES_SKILL_DIR}/templates/
```

生成 PPTX 前，先查看模板目录说明：

```bash
${HERMES_SKILL_DIR}/templates/template_catalog.md
```

当前主力模板：

- `enterprise-blue-20260530`：通用企业汇报、经营/运维数据汇报、KPI 看板。
- `chuxin-zhiqixinpian-v1`：战略规划、年度总结、成果展示、品牌化专题。
- `tech-blue-3042`：技术方案、架构方案、AI Agent / Hermes 等技术主题。

如果用户没有指定模板，先按 `templates/template_catalog.md` 的规则选择；场景不明确时默认使用 `enterprise-blue-20260530`。除非用户明确要求简单空白演示文稿，否则不要脱离企业模板生成 PPTX。

## 核心流程

1. 判断 PPT 场景，并根据 `templates/template_catalog.md` 选择模板。
2. 编写 Markdown 大纲，并为页面声明合适的视觉类型。
3. 使用 `scripts/generate.py` 生成 PPTX。
4. 如果模板母版布局比较泛化，`auto_beautify_layout` 会自动叠加科技蓝商务风布局。
5. 使用 `scripts/validate.py` 校验生成结果。
6. 如果校验结果较差或布局不符合预期，调整大纲、视觉类型或模板映射后重新生成。

## 自动美化兜底

三个主力模板都启用了自动美化兜底。模板母版布局不足或占位符过于通用时，本 skill 会在模板底座上叠加企业级内容布局：

- 使用真实 PPTX 模板作为基础，不从空白页生成。
- 保留安全边距，避免文字或图形贴边。
- 根据模板配置应用企业蓝、品牌视觉或科技蓝主题。
- 自动渲染 `hero-statement`、`kpi-dashboard`、`metric-cards`、`cards-3`、`cards-4`、`process-4-phase`、对比页、框架页和普通内容页。
- 对较长标题和正文自动缩小字号。
- 限制单页内容密度，保障企业汇报观感。
- 表格页使用高对比表头、清晰分隔线和动态字号，保证导出截图后仍可读。
- 支持宽松视觉类型别名，如 `process-4`、`cards`、`kpi`、`指标看板`、`卡片3`、`流程4`、`大观点`。

## 生成 PPTX

命令中的 Python 解释器按运行环境选择：Linux/Hermes 优先使用 `python3`，Windows PowerShell 优先使用 `py`。如果 `python` 已指向真实 Python 3 解释器，也可以继续使用 `python`。

推荐使用显式模板和配置：

```bash
python3 ${HERMES_SKILL_DIR}/scripts/generate.py outline.md \
  -o output.pptx \
  --template ${HERMES_SKILL_DIR}/templates/enterprise-blue-20260530.pptx \
  --config ${HERMES_SKILL_DIR}/templates/enterprise-blue-20260530-config.json \
  --validate
```

也可以只传配置文件。`generate.py` 会自动使用配置同目录下匹配的模板：

```bash
python3 ${HERMES_SKILL_DIR}/scripts/generate.py outline.md \
  -o output.pptx \
  --config ${HERMES_SKILL_DIR}/templates/enterprise-blue-20260530-config.json \
  --validate
```

为稳妥起见，优先使用 `--template` + `--config` 的显式写法。

## 校验 PPTX

```bash
python3 ${HERMES_SKILL_DIR}/scripts/validate.py output.pptx \
  --template ${HERMES_SKILL_DIR}/templates/enterprise-blue-20260530.pptx
```

## 分析新模板

新增企业模板时，先把 PPTX 放入 `${HERMES_SKILL_DIR}/templates/`，再运行：

```bash
python3 ${HERMES_SKILL_DIR}/scripts/profile.py \
  ${HERMES_SKILL_DIR}/templates/<template-name>.pptx \
  --name <template-name> \
  --output-dir ${HERMES_SKILL_DIR}/templates \
  --generate-config
```

预期产物：

- `${HERMES_SKILL_DIR}/templates/<template-name>.pptx`
- `${HERMES_SKILL_DIR}/templates/<template-name>-config.json`
- `${HERMES_SKILL_DIR}/templates/<template-name>-profile.json`
- `${HERMES_SKILL_DIR}/templates/<template-name>-digest.json`

添加新模板后，需要更新 `${HERMES_SKILL_DIR}/templates/template_catalog.md`，补充适用场景和选择规则。

## 编辑已有 PPTX

编辑模式只适合少量文字修改、错别字修正、数值更新或页面重排。如果超过 30% 的页面需要调整，应重新生成，而不是继续局部编辑。

```bash
python3 ${HERMES_SKILL_DIR}/scripts/edit.py deck.pptx --inventory -o inv.json
python3 ${HERMES_SKILL_DIR}/scripts/edit.py deck.pptx --replace inv.json -o edited.pptx
python3 ${HERMES_SKILL_DIR}/scripts/edit.py deck.pptx --reorder "0,2,1,3,4" -o reordered.pptx
```

## 视觉类型

在 Markdown 大纲中使用 `**Visual: type-name**` 声明视觉类型。

推荐视觉类型：

| 类型 | 适用场景 |
|---|---|
| `hero-statement` | 单个强结论、开篇观点或收束观点 |
| `cards-N` | 并列模块、优势、风险、交付物，N 通常为 2-5 |
| `process-N-phase` | 阶段、流程、实施路径，N 通常为 2-5 |
| `comparison-N` | 多方对比、方案对比、现状与目标对比，N 通常为 2-5 |
| `kpi-dashboard` | 对话查询后的核心指标看板、管理层摘要、经营/运维数据总览 |
| `metric-cards` | 多个指标卡片、查询结果摘要、指标解释 |
| `timeline-horizontal` | 里程碑、时间计划、演进路线 |
| `table` | 真实表格数据、查询明细、巡检明细 |
| `data-contrast` | 两组关键指标对比 |
| `quote-hero` | 引用语、原则、强表达 |
| `bullets` | 无更合适视觉结构时的兜底类型 |

视觉类型选择顺序：

查询数据/KPI → 流程/阶段 → 对比 → 并列卡片 → 指标对比 → 引用 → 表格 → 大观点 → 普通要点

## Markdown 大纲示例

```markdown
# Slide 1: Hermes Agent 离线部署与运维方案
**Visual: hero-statement**

以 Hermes Agent 为核心，构建面向内网环境的智能体部署、运维、监控和能力扩展体系。
---

# Slide 2: 建设背景

**Visual: cards-3**

[Column 1: 内网部署要求高]
- 生产环境存在网络隔离要求。
- 需要避免不必要的外部访问和依赖。

[Column 2: 运维复杂度提升]
- Agent、模型、技能、网关和 WebUI 需要统一管理。
- 版本升级和数据迁移需要规范流程。

[Column 3: 能力沉淀不足]
- 技能、提示词、模板和运维经验需要标准化沉淀。
- 需要减少重复配置和人工排查成本。
---

# Slide 3: 实施路径

**Visual: process-4-phase**

[Column 1: 环境准备]
- 准备 Python、Hermes、模型服务和网络策略。

[Column 2: 能力部署]
- 部署 Gateway、WebUI、Skills 和模板资源。

[Column 3: 场景验证]
- 验证对话、PPT 生成、运维问答和脚本执行。

[Column 4: 持续优化]
- 根据使用反馈优化技能、模板和日志策略。
```

## 中文企业 PPT 质量规则

生成中文企业 PPT 时必须遵守：

- 不要生成纯白底项目符号页。
- 不要在装饰背景上随意叠放文本框。
- 优先使用模板真实母版布局和占位符；如果布局过于泛化，使用自动美化兜底。
- 风格保持专业、清爽、稳定，偏科技汇报风。
- 每页只表达一个清晰结论。
- 避免大段文字。
- 单页不要超过 6 条要点。
- 优先使用卡片、流程、对比、时间线、表格、KPI、架构等结构。
- 表格页只承载真实查询明细，建议 4-6 列、3-7 行；字段名用短标题，正文单元格避免长段落。
- 使用简洁中文商务表达，如：建设背景、现状痛点、建设目标、总体架构、核心能力、实施路径、运维保障、风险控制、预期成效、后续规划。

## 截图级视觉复核

结构校验通过后，如运行环境支持 PowerPoint、LibreOffice 或其他渲染工具，应导出逐页截图或缩略总览图进行最终视觉复核。重点检查：

- 是否残留模板样例图、样例文案或旧业务场景。
- 表格、KPI、卡片文字在截图中是否清晰可读。
- 标题、正文、图片、卡片之间是否有遮挡、贴边或层级混乱。
- 背景是否影响文字和表格可读性。

## 模板选择规则

如果存在多个模板，按 `${HERMES_SKILL_DIR}/templates/template_catalog.md` 选择。

默认规则：

- 经营汇报 / 运维报告 / 巡检报告 / 数据查询汇总 / KPI 看板 / 管理层摘要 → `enterprise-blue-20260530`
- 战略规划 / 年度总结 / 成果展示 / 品牌化专题 / 愿景规划 → `chuxin-zhiqixinpian-v1`
- 技术方案 / 架构方案 / 平台建设 / AI Agent / Hermes / Kubernetes / MinIO / Prometheus → `tech-blue-3042`
- 如果没有匹配模板，使用 `enterprise-blue-20260530`，并保持专业企业汇报风格。
- 如果场景不明确且用户对模板风格有明确偏好，先请用户选择。

## 禁止事项

不要：

- 使用旧的 Claude-style skill 路径。
- 在已有企业模板时从空白白底 PPT 生成。
- 生成密集的项目符号页面。
- 用编辑模式处理大范围版式调整。
- 生成后跳过校验。
- 用表格表达方法论或流程。
- 对包含 3 个以上独立事项的内容使用 `hero-statement`。

## 文件说明

| 路径 | 用途 |
|---|---|
| `SKILL.md` | Hermes skill 指令文件 |
| `requirements.txt` | Hermes/offline 安装所需 Python 依赖 |
| `scripts/generate.py` | 从 Markdown 大纲生成 PPTX |
| `scripts/profile.py` | 分析 PPTX 模板并生成配置 |
| `scripts/validate.py` | 校验 PPTX 质量 |
| `scripts/edit.py` | 编辑已有 PPTX 内容或重排页面 |
| `references/enterprise-output-pack.md` | Hermes + GLM-5.1 对话查数转 PPT 的增强包说明 |
| `templates/template_catalog.md` | 模板目录和选择规则 |
| `templates/enterprise-blue-20260530-config.json` | 通用企业汇报增强模板配置 |
| `templates/chuxin-zhiqixinpian-v1-config.json` | 品牌化强视觉模板配置 |
| `templates/tech-blue-3042.pptx` | 默认 3042 科技商务 PPT 母版 |
| `templates/tech-blue-3042-config.json` | 默认 3042 配置，已启用自动美化 |
| `lib/auto_beautify_layout.py` | 科技蓝自动布局兜底引擎 |
| `schemas/layout_plan.py` | 页面布局计划数据结构 |

## 3042 优化说明

默认 `tech-blue-3042` 采用两层策略：

1. 模板背景层：先插入从 3042 模板导出的清理版背景图，避免旧式全屏色块遮挡模板质感。
2. 智能布局层：在背景之上绘制可编辑标题、卡片、流程、时间线、表格和正文内容。

生成默认启用溢出保护。`scripts/generate.py` 会自动向底层生成器传递 `--split-overflow`，除非显式传入 `--no-split-overflow`。

内容保护规则：

- 不要静默截断 6 列及以上内容。
- 对 `cards-6`、`process-6-phase` 和过长卡片/流程页自动拆分续页。
- 对普通长要点页自动拆分续页。
- Markdown 表格应渲染为可编辑 PowerPoint 表格。
- `[Timeline: date | title | description]` 时间线内容应规范化并在必要时拆分。
