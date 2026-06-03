---
name: pptx-from-layouts
description: 根据 Markdown 大纲，围绕本地 PowerPoint 模板 template1.pptx 抽取母版/示例页素材，并生成、编辑、校验企业 PPT/PPTX。
version: 1.4.0
platforms: [linux, windows]
metadata:
  hermes:
    tags: [pptx, powerpoint, presentation, template, enterprise, chinese]
    category: productivity
    requires_toolsets: [terminal]
---

# PPTX From Layouts

当前 skill 只使用一个中心模板：

```text
templates/template1.pptx
```

核心策略是先从 `template1.pptx` 抽取母版、示例页和媒体素材，生成本地模板素材库，再用这些素材生成更丰富的企业汇报页。不要再引用旧模板、旧 profile/digest 或旧背景目录。

## 模板素材抽取

首次安装或替换 `template1.pptx` 后运行：

```bash
python3 scripts/extract_template_assets.py \
  --template templates/template1.pptx \
  --output assets/template1 \
  --force
```

输出内容：

```text
assets/template1/
  media/                 # 从 template1.pptx 解包出的图片、SVG、WMF/WDP 等媒体
  motifs/                # 从示例页非文本矢量形状生成的 SVG motif
  manifest.json          # 素材、示例页、形状、尺寸、分类清单
  media_contact_sheet.jpg
  template1.config.json  # 默认生成配置，指向抽取出的模板背景和主题
```

`scripts/generate.py` 在未显式传入 `--config` 时，会自动使用 `assets/template1/template1.config.json`。如果该文件不存在，则退回只使用 `templates/template1.pptx`。

## 生成 PPTX

```bash
python3 scripts/generate.py outline.md \
  -o output.pptx \
  --validate
```

Windows PowerShell：

```powershell
py scripts\generate.py .\outline.md `
  -o .\output.pptx `
  --validate
```

也可以显式指定：

```bash
python3 scripts/generate.py outline.md \
  -o output.pptx \
  --template templates/template1.pptx \
  --config assets/template1/template1.config.json \
  --validate
```

## 视觉类型

在 Markdown 大纲中使用 `**Visual: type-name**` 声明视觉类型。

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

## 素材约束

素材接入必须遵守固定槽位、固定尺寸和碰撞检测策略：

- 背景类素材只作为全页底图，内容层统一放在安全区内。
- motif 和图标只放入预设角标、卡片图标、页脚装饰等槽位。
- 如果素材会与文本、图表或关键标题冲突，应跳过素材或改用模板原生形状。
- 不允许在同一页随意堆叠多个大素材。

## 校验

```bash
python3 scripts/validate.py output.pptx \
  --template templates/template1.pptx
```

生成后至少检查：

- validation 是否为 0 errors、0 warnings。
- 文本框是否重叠。
- 页面是否确实引用 `assets/template1/media` 中的模板抽取素材。

## 自测

Linux / Hermes：

```bash
scripts/hermes_self_test.sh
```

Windows PowerShell：

```powershell
.\scripts\hermes_self_test.ps1
```
