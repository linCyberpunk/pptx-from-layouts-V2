---
name: pptx-from-layouts
description: 根据 Markdown 大纲，基于本地企业 PPT 模板包生成、编辑、校验企业 PPT/PPTX。
version: 1.4.0
platforms: [linux, windows]
metadata:
  hermes:
    tags: [pptx, powerpoint, presentation, template, enterprise, chinese]
    category: productivity
    requires_toolsets: [terminal]
---

# PPTX From Layouts

当前 skill 保留三套完整模板包，按风格分类：

- `enterprise-blue-20260530`: 企业汇报、运营周报、KPI 看板、风险治理。默认模板。
- `tech-blue-3042`: 技术方案、平台建设、AI、云与监控架构。
- `chuxin-zhiqixinpian-v1`: 品牌叙事、战略规划、年度总结、成果展示。

每套模板都保留 PPTX、config、profile、digest、backgrounds，不再使用 `template1`。

核心策略是 Gamma-like + PowerPoint-native：

```text
Input Markdown/JSON/images
  -> Content Planner
  -> Content Model
  -> Layout Planner
  -> PPTX Renderer
  -> Quality Gate
```

内容先被拆成 cards、metrics、charts、tables、images，再渲染成可编辑 PowerPoint 原生对象。旧 `ingest.py + generate_pptx.py` 链路保留为 `--engine legacy` fallback（旧 `--legacy` 仍兼容）。

## AI 驱动的 outline 生成（推荐流程）

当用户给出"主题/需求/原始数据"而非现成 outline 时，主 agent 应：

1. 加载 prompt 模板：
   - `prompts/outline-generation.md`（system prompt）
   - `prompts/visual-type-decision.md`（visual_type 决策表）
2. 调用内置 LLM 生成符合 outline 格式的 Markdown
3. 写入临时文件并调用本 skill 渲染

伪代码：

```python
system_prompt = open("prompts/outline-generation.md").read()
visual_decision = open("prompts/visual-type-decision.md").read()
outline_md = llm.invoke(
    system=f"{system_prompt}\n\n# 视觉类型决策详表\n\n{visual_decision}",
    user=user_topic,
)
Path("/tmp/outline.md").write_text(outline_md, encoding="utf-8")
subprocess.run(["py", "scripts/generate.py", "/tmp/outline.md", "-o", "out.pptx", "--validate"])
```

如 LLM 输出含 ``` 代码围栏，应先剥离再写入；如 generate.py 报错，把 stderr 中的 ParseIssue 行号反馈给 LLM 修复。

## 生成 PPTX

默认使用 `enterprise-blue-20260530`：

```bash
python3 scripts/generate.py outline.md \
  -o output.pptx \
  --validate
```

显式选择技术蓝模板：

```bash
python3 scripts/generate.py outline.md \
  -o output.pptx \
  --template templates/tech-blue-3042.pptx \
  --config templates/tech-blue-3042-config.json \
  --validate
```

显式选择品牌叙事模板：

```bash
python3 scripts/generate.py outline.md \
  -o output.pptx \
  --template templates/chuxin-zhiqixinpian-v1.pptx \
  --config templates/chuxin-zhiqixinpian-v1-config.json \
  --validate
```

Windows PowerShell：

```powershell
py scripts\generate.py .\outline.md `
  -o .\output.pptx `
  --validate
```

## 视觉类型

### 自动推断（推荐）

从 P1a 起，`**Visual:**` 标记已变为**可选**。planner 会根据 slide 内容自动推断最合适的版式：

- 含 `[Chart]` → `chart-bar`
- 含 `| 表格` → `table`
- 含 `[Column N: …]`（2-6 个）→ `cards-N`
- 含 ≥3 个 `指标名：数值` 格式 → `kpi-dashboard`
- 首页 → `hero-statement`
- 含要点列表 → `bullets`
- 含段落文本 → `hero-statement`

仍可手动指定 `**Visual:**` 覆盖推断结果。

### 手动指定

在 Markdown 大纲中使用 `**Visual: type-name**` 声明视觉类型，优先级高于自动推断。

| 类型 | 场景 |
|---|---|
| `hero-statement` | 封面、章节页、核心观点 |
| `kpi-dashboard` | 核心指标看板 |
| `metric-cards` | 指标摘要、管理层摘要 |
| `cards-N` | 并列模块、风险、发现、能力项 |
| `process-N-phase` | 阶段、流程、实施路径 |
| `comparison-N` | 方案对比、现状与目标对比 |
| `timeline-horizontal` | 时间计划、里程碑 |
| `table` | 明细数据表 |
| `bullets` | 普通要点页 |

## 原生图表和图片

图表使用 PowerPoint 原生 chart，可编辑：

```md
**Visual: chart-bar**

[Chart]
type: bar
title: 最近两周事件数量
categories: [P1, P2, P3]
- 上周: [1, 3, 8]
- 本周: [0, 1, 6]
```

外部图片使用 `[Image: path]`，路径会被质量门禁校验：

```md
[Image: ./images/architecture.png]
role: right
caption: 核心系统架构
```

## 模板包约束

- 模板包必须成组保留：PPTX、config、profile、digest、backgrounds。
- 默认模板是 `enterprise-blue-20260530`。
- 新模板应按风格命名并放在 `templates/` 下，不要新增 `template1`。
- 背景素材只作为全页底图，内容层统一放在安全区内。
- motif 和图标只放入预设角标、卡片图标、页脚装饰等槽位。

## 校验

```bash
python3 scripts/validate.py output.pptx \
  --template templates/enterprise-blue-20260530.pptx
```

生成后至少检查：

- validation 是否为 0 errors、0 warnings。
- 文本框是否重叠。
- 页面是否引用对应模板包的 backgrounds 或 PPTX 内置素材。

## 自测

Linux / Hermes：

```bash
scripts/hermes_self_test.sh
```

Windows PowerShell：

```powershell
.\scripts\hermes_self_test.ps1
```

## 高级用法（gamma 引擎专有）

### 单页重生成

只重画第 N 页，其它页从上次产物保留原状：

```bash
py scripts/gamma_generate.py outline.md -o out.pptx --regenerate-slide 3
py scripts/gamma_generate.py outline.md -o out.pptx --regenerate-slide 1,3,5-7
```

或让 cache 自动检测内容变化：

```bash
py scripts/gamma_generate.py outline.md -o out.pptx --auto-cache
```

### HTML 分享链接

生成 self-contained HTML 浏览器（缩略图 base64 内嵌，需 LibreOffice）：

```bash
py scripts/gamma_generate.py outline.md -o out.pptx --export-html out.html
```

### 视觉风格切换

```bash
py scripts/gamma_generate.py outline.md -o default.pptx --variant default
py scripts/gamma_generate.py outline.md -o minimal.pptx --variant minimal
py scripts/gamma_generate.py outline.md -o bold.pptx --variant bold
```

- `default` — 沿用模板既有调色板
- `minimal` — 纯白背景，细线条
- `bold` — 高饱和度橙色重点，强对比

