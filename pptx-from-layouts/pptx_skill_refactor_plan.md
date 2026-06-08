# pptx-from-layouts 企业级改造方案（给 Codex 执行）

> 目标：在不推倒现有 `pptx-from-layouts` 项目的前提下，把当前“结构化 Markdown/JSON → PPTX”的可用原型，升级为更接近企业级 Gamma-like PPT 生成 Skill 的架构。
>
> 重点改造方向：**LLM Planner、SlideIR、模板深度解析、视觉质检、自动修复、Skill 集成稳定性**。

---

## 0. 当前项目判断

当前项目已经具备以下能力，必须保留：

```text
SKILL.md
scripts/generate.py
scripts/validate.py
scripts/extract_template_assets.py
lib/gamma_pptx/model.py
lib/gamma_pptx/markdown.py
lib/gamma_pptx/planner.py
lib/gamma_pptx/renderer.py
lib/gamma_pptx/quality.py
lib/gamma_pptx/assets.py
templates/*-config.json
templates/*-profile.json
templates/*-digest.json
templates/*-backgrounds/
assets/manifest.json
tests/
```

当前项目优点：

```text
1. 有 SKILL.md，适合 OpenClaw / Hermes 调用。
2. 有独立 CLI，不依赖 Agent 运行时。
3. 有 ContentModel / SlideModel / SlidePlan。
4. 有 planner，可以根据内容推断 visual/layout/background/assets。
5. renderer 已支持背景、卡片、指标、图表、表格、图片、流程、时间轴。
6. quality.py 已有结构级质量检查。
7. 有模板包、背景图、本地 assets、测试用例。
```

当前不足：

```text
1. 缺少真正的 LLM Planner：不能从杂乱材料自动生成企业汇报 DeckPlan。
2. 缺少真正的 SlideIR：renderer 里仍有大量硬编码坐标。
3. 模板解析偏浅：还不能完整识别 slideMaster、slideLayout、logo、装饰、语义 slot、安全区域。
4. 质量检查还是 PPTX 结构级，不是视觉级。
5. 没有 repair engine：发现问题后不能自动修复。
6. 当前 `_limit()` 类截断逻辑有企业汇报风险，需要变成可追踪 warning。
7. 缺少安全沙箱、路径限制、输出中间产物审计。
```

---

## 1. 总体改造目标

改造后的主流程应该变成：

```text
原始材料 / Markdown / JSON / Excel / 图片
   ↓
LLM Planner，可选
   ↓
deck_plan.json
   ↓
SlideIR Builder
   ↓
slide_ir.json
   ↓
Renderer
   ↓
output.pptx
   ↓
validate.py 结构质检
   ↓
visual_lint.py 视觉质检，可选
   ↓
repair.py 自动修复，可选
   ↓
final.pptx + report.json + preview.html
```

核心原则：

```text
1. 不要让 LLM 决定坐标、字号、颜色。
2. LLM 只负责汇报结构、页面类型、标题、摘要、文案压缩、图表意图。
3. Layout Registry / Template Profile 决定版式和样式。
4. Renderer 只执行 SlideIR，不再混合太多决策逻辑。
5. 质量检查必须结构检查 + 视觉检查双层闭环。
6. 自动修复优先级：压缩文案 > 缩小字号 > 换版式 > 拆页 > 截断。
7. 禁止静默截断关键内容。所有截断必须输出 warning。
8. 保持现有 CLI 向后兼容。
```

---

## 2. 改造阶段总览

请按以下阶段顺序执行，不要一次性大重构。

```text
Phase 0：安全护栏与兼容性基线
Phase 1：新增 DeckPlan / LLM Planner
Phase 2：新增 SlideIR 与 Layout Registry
Phase 3：增强 Template Analyzer
Phase 4：增强 Renderer，逐步从硬编码坐标迁移到 SlideIR
Phase 5：新增 Visual Linter
Phase 6：新增 Repair Engine
Phase 7：完善 OpenClaw / Hermes Skill 集成与测试
```

每个阶段必须保证：

```bash
python -m pytest -q
python scripts/generate.py examples/gamma_enterprise_demo.md -o /tmp/test.pptx --verbose
python scripts/validate.py /tmp/test.pptx
```

可以正常通过。

---

## 3. Phase 0：安全护栏与兼容性基线

### 3.1 目标

先建立可回归的基线，保证后续改造不破坏现有功能。

### 3.2 必做事项

新增或增强：

```text
lib/gamma_pptx/runtime.py
lib/gamma_pptx/diagnostics.py
lib/gamma_pptx/paths.py
```

### 3.3 路径安全

新增 `paths.py`：

```python
from pathlib import Path

class PathPolicyError(ValueError):
    pass


def safe_resolve(path: str | Path, allowed_roots: list[Path] | None = None) -> Path:
    """Resolve path and optionally ensure it is under allowed roots."""
    p = Path(path).expanduser().resolve()
    if allowed_roots:
        roots = [r.expanduser().resolve() for r in allowed_roots]
        if not any(p == root or root in p.parents for root in roots):
            raise PathPolicyError(f"Path is outside allowed roots: {p}")
    return p
```

用途：

```text
1. 输入文件路径检查。
2. 输出目录检查。
3. assets/template 路径检查。
4. 防止 Agent 被提示词诱导访问无关路径。
```

### 3.4 诊断报告统一结构

新增 `diagnostics.py`：

```python
from dataclasses import dataclass, field
from typing import Literal

Severity = Literal["info", "warning", "error"]

@dataclass
class Diagnostic:
    severity: Severity
    code: str
    message: str
    slide_index: int | None = None
    element_id: str | None = None
    suggestion: str | None = None

@dataclass
class Diagnostics:
    items: list[Diagnostic] = field(default_factory=list)

    def info(self, code: str, message: str, **kwargs): ...
    def warn(self, code: str, message: str, **kwargs): ...
    def error(self, code: str, message: str, **kwargs): ...
    def to_json(self) -> dict: ...
    def has_errors(self) -> bool: ...
```

后续所有 warning/error 都尽量走这个结构。

### 3.5 保留兼容 CLI

以下命令行为不能破坏：

```bash
python scripts/generate.py input.md -o output.pptx
python scripts/generate.py input.md -o output.pptx --template templates/xxx.pptx --config templates/xxx-config.json
python scripts/validate.py output.pptx
```

新增参数必须是可选项。

---

## 4. Phase 1：新增 DeckPlan / LLM Planner

### 4.1 目标

让 Skill 能从“杂乱材料”或“普通 Markdown”生成企业汇报结构，而不是要求用户提前写好 `**Visual:**`。

### 4.2 新增文件

```text
lib/gamma_pptx/deck_plan.py
lib/gamma_pptx/llm_planner.py
scripts/plan.py
tests/test_llm_planner_schema.py
tests/test_deck_plan_to_document.py
```

### 4.3 DeckPlan 数据结构

在 `lib/gamma_pptx/deck_plan.py` 中新增：

```python
from __future__ import annotations
from dataclasses import dataclass, field
from typing import Any, Literal

Audience = Literal["executive", "technical", "sales", "operation", "general"]
SlideIntent = Literal[
    "cover",
    "agenda",
    "section",
    "executive_summary",
    "key_points",
    "metrics_dashboard",
    "problem_analysis",
    "root_cause",
    "risk_matrix",
    "timeline",
    "roadmap",
    "architecture",
    "process_flow",
    "comparison",
    "data_chart",
    "table_report",
    "resource_request",
    "conclusion",
    "closing",
]

@dataclass
class DeckBlock:
    kind: str
    title: str = ""
    text: str = ""
    bullets: list[str] = field(default_factory=list)
    metrics: list[dict[str, Any]] = field(default_factory=list)
    cards: list[dict[str, Any]] = field(default_factory=list)
    chart: dict[str, Any] | None = None
    table: dict[str, Any] | None = None
    image: dict[str, Any] | None = None

@dataclass
class DeckSlide:
    intent: SlideIntent
    title: str
    key_message: str = ""
    subtitle: str = ""
    blocks: list[DeckBlock] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    constraints: dict[str, Any] = field(default_factory=dict)

@dataclass
class DeckPlan:
    title: str
    audience: Audience = "general"
    tone: str = "enterprise"
    language: str = "zh-CN"
    slides: list[DeckSlide] = field(default_factory=list)
    diagnostics: list[str] = field(default_factory=list)
```

### 4.4 DeckPlan 转 DocumentModel

新增函数：

```python
def deck_plan_to_document(plan: DeckPlan) -> DocumentModel:
    """Convert DeckPlan to existing DocumentModel / SlideModel so old renderer path still works."""
```

映射规则：

```text
cover              -> visual=hero-statement
agenda             -> visual=cards-4
section            -> visual=hero-statement
executive_summary  -> visual=cards-3 或 cards-4
key_points         -> visual=cards-N
metrics_dashboard  -> visual=kpi-dashboard
problem_analysis   -> visual=cards-4 / risk
root_cause         -> visual=process-4-phase
risk_matrix        -> visual=cards-4 / risk
roadmap            -> visual=timeline-horizontal
architecture       -> visual=image-right 或 process
process_flow       -> visual=process-4-phase
comparison         -> visual=data-contrast
conclusion         -> visual=hero-statement
closing            -> visual=closing
```

### 4.5 LLM Planner 实现方式

`llm_planner.py` 不要绑定具体厂商 API。只定义接口与本地 mock：

```python
class PlannerLLM:
    def complete_json(self, prompt: str, schema_hint: dict) -> dict:
        raise NotImplementedError

class HeuristicPlanner:
    """No-LLM fallback. Use current markdown parser + heuristics."""
    def plan(self, text: str, *, audience: str = "general", slides: int | None = None) -> DeckPlan: ...

class JsonLLMPlanner:
    def __init__(self, llm: PlannerLLM): ...
    def plan(self, text: str, *, audience: str = "executive", slides: int | None = None) -> DeckPlan: ...
```

原因：OpenClaw/Hermes 可以在 Agent 层先生成 JSON，再调用本 skill；skill 内部也可以通过环境变量接 OpenAI-compatible API，但不要强依赖。

### 4.6 `scripts/plan.py`

新增命令：

```bash
python scripts/plan.py input.txt --out deck_plan.json --audience executive --slides 12
```

支持参数：

```text
--out deck_plan.json
--audience executive|technical|sales|operation|general
--slides 目标页数，可选
--language zh-CN
--mock 只用 HeuristicPlanner，不调用外部 API
```

### 4.7 `scripts/generate.py` 新增参数

新增但不破坏旧用法：

```bash
python scripts/generate.py input.txt -o output.pptx --llm-plan --audience executive --slides 12
python scripts/generate.py deck_plan.json -o output.pptx --from-deck-plan
```

要求：

```text
1. --llm-plan 时先生成 deck_plan，再转 DocumentModel。
2. --from-deck-plan 时直接读取 DeckPlan。
3. 默认旧逻辑不变。
```

---

## 5. Phase 2：新增 SlideIR 与 Layout Registry

### 5.1 目标

把“布局决策”和“渲染执行”解耦。当前 renderer 中硬编码坐标很多，需要逐步迁移到可配置 layout registry。

### 5.2 新增文件

```text
lib/gamma_pptx/slide_ir.py
lib/gamma_pptx/layout_registry.py
lib/gamma_pptx/ir_builder.py
layouts/default/*.json
tests/test_slide_ir.py
tests/test_layout_registry.py
tests/test_ir_builder.py
```

### 5.3 SlideIR 数据结构

`slide_ir.py`：

```python
from __future__ import annotations
from dataclasses import dataclass, field
from typing import Any

@dataclass
class Rect:
    x: float
    y: float
    w: float
    h: float

@dataclass
class IRElement:
    id: str
    type: str
    slot: str | None = None
    rect: Rect | None = None
    text: str = ""
    data: dict[str, Any] = field(default_factory=dict)
    style: dict[str, Any] = field(default_factory=dict)

@dataclass
class IRSlide:
    slide_no: int
    title: str
    layout_id: str
    background_kind: str = "content"
    elements: list[IRElement] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    diagnostics: list[str] = field(default_factory=list)

@dataclass
class IRDeck:
    title: str
    slides: list[IRSlide] = field(default_factory=list)
    theme: dict[str, Any] = field(default_factory=dict)
    diagnostics: list[str] = field(default_factory=list)
```

### 5.4 Layout Definition 格式

新增 `layouts/default/cards_4.json` 示例：

```json
{
  "layout_id": "cards_4",
  "kind": "cards",
  "description": "2x2 cards layout for key points",
  "page_size": {"w": 13.333, "h": 7.5},
  "safe_margin": {"left": 0.65, "right": 0.65, "top": 0.45, "bottom": 0.45},
  "slots": {
    "title": {"x": 0.72, "y": 0.48, "w": 10.7, "h": 0.62},
    "subtitle": {"x": 0.72, "y": 1.10, "w": 10.7, "h": 0.35},
    "card_1": {"x": 0.74, "y": 1.58, "w": 5.75, "h": 2.25},
    "card_2": {"x": 6.84, "y": 1.58, "w": 5.75, "h": 2.25},
    "card_3": {"x": 0.74, "y": 4.10, "w": 5.75, "h": 2.25},
    "card_4": {"x": 6.84, "y": 4.10, "w": 5.75, "h": 2.25}
  },
  "rules": {
    "max_cards": 4,
    "max_title_chars": 30,
    "max_body_chars_per_card": 64,
    "min_font_size": 10,
    "preferred_font_size": 13
  }
}
```

至少新增这些 layout：

```text
cover_hero.json
agenda_cards.json
section_divider.json
executive_summary_3.json
cards_3.json
cards_4.json
cards_6.json
metrics_4.json
metrics_6.json
chart_full.json
table_report.json
image_right.json
process_4_phase.json
timeline_horizontal.json
comparison_2.json
risk_matrix_4.json
closing.json
```

### 5.5 Layout Registry

`layout_registry.py` 需要支持：

```python
class LayoutRegistry:
    @classmethod
    def from_dirs(cls, dirs: list[Path]) -> "LayoutRegistry": ...
    def get(self, layout_id: str) -> LayoutDefinition: ...
    def choose(self, *, intent: str, content_stats: dict, template_profile: dict | None = None) -> LayoutDefinition: ...
```

### 5.6 IR Builder

`ir_builder.py`：

```python
def build_ir_deck(doc: DocumentModel, plans: list[SlidePlan], registry: LayoutRegistry, template_profile: dict | None = None) -> IRDeck:
    ...
```

职责：

```text
1. 根据 SlidePlan.layout_kind / visual 选择 layout_id。
2. 把 title、subtitle、cards、metrics、chart、table、image 映射到 slots。
3. 估算文本长度，写入 diagnostics。
4. 不直接操作 pptx。
```

### 5.7 generate.py 新增 IR 输出参数

```bash
python scripts/generate.py input.md -o output.pptx --emit-ir slide_ir.json
python scripts/generate.py input.md -o output.pptx --use-ir
python scripts/generate.py slide_ir.json -o output.pptx --from-ir
```

兼容要求：

```text
1. 初期 --use-ir 可默认关闭，避免破坏旧 renderer。
2. 后续逐步让 --use-ir 成为默认。
3. --from-ir 必须能直接从 IRDeck 渲染 PPT。
```

---

## 6. Phase 3：增强 Template Analyzer

### 6.1 目标

把当前 `scripts/extract_template_assets.py` 升级为真正的模板数字化工具。

当前已有 `*-config.json / *-profile.json / *-digest.json / backgrounds/`，继续沿用，不要推翻。

### 6.2 新增/重构文件

```text
lib/gamma_pptx/template_analyzer/__init__.py
lib/gamma_pptx/template_analyzer/pptx_zip.py
lib/gamma_pptx/template_analyzer/theme_parser.py
lib/gamma_pptx/template_analyzer/master_parser.py
lib/gamma_pptx/template_analyzer/layout_parser.py
lib/gamma_pptx/template_analyzer/asset_extractor.py
lib/gamma_pptx/template_analyzer/profile_builder.py
scripts/analyze_template.py
```

保留 `scripts/extract_template_assets.py`，但内部可以调用新模块，作为兼容入口。

### 6.3 输出文件

执行：

```bash
python scripts/analyze_template.py templates/company.pptx --out-dir templates/company_profile
```

输出：

```text
template_profile.json
layout_definition.json
asset_manifest.json
digest.json
backgrounds/*.png
motifs/*.png
preview/contact_sheet.png
```

### 6.4 template_profile.json 建议结构

```json
{
  "template_id": "company-blue-v1",
  "source_pptx": "company.pptx",
  "page_size": {"w": 13.333, "h": 7.5},
  "theme": {
    "fonts": {"latin": "Aptos", "east_asian": "Microsoft YaHei"},
    "colors": {
      "primary": "#4874CB",
      "accent": "#30C0B4",
      "background": "#071A2E",
      "title": "#FFFFFF",
      "body": "#0B1F35"
    }
  },
  "safe_area": {"x": 0.65, "y": 0.45, "w": 12.03, "h": 6.55},
  "logo": {
    "asset_id": "logo_main",
    "bbox": [11.5, 0.35, 1.1, 0.35],
    "fixed": true
  },
  "backgrounds": {
    "cover": "backgrounds/cover.png",
    "content": "backgrounds/content.png",
    "summary": "backgrounds/summary.png",
    "risk": "backgrounds/risk.png",
    "project": "backgrounds/project.png"
  },
  "decorations": [
    {
      "id": "corner_glow_01",
      "kind": "corner",
      "asset": "motifs/corner_glow_01.png",
      "anchor": "bottom_right",
      "bbox": [10.4, 5.8, 2.4, 1.0],
      "repeat_score": 0.8
    }
  ],
  "layouts": [
    {
      "layout_id": "template_layout_01",
      "category": "cover",
      "placeholders": {
        "title": [0.9, 1.3, 9.8, 0.9],
        "subtitle": [0.95, 2.45, 8.0, 0.55]
      }
    }
  ]
}
```

### 6.5 背景识别规则

实现规则：

```text
1. 面积接近整页的图片或 shape 优先判为背景。
2. slideMaster / slideLayout 中的 fill、picture、large shape 优先判为背景。
3. 多页重复出现且位于底层的元素，判为背景候选。
4. 背景候选需要输出 bbox、source、z_order、repeat_score。
```

### 6.6 logo 识别规则

实现规则：

```text
1. 小面积图片。
2. 固定出现在多个页面相同位置。
3. 文件名或 alt/name 包含 logo 优先。
4. 靠近角落或页脚。
5. 输出 fixed=true，不允许 renderer 覆盖。
```

### 6.7 装饰元素识别规则

实现规则：

```text
1. 不含文本。
2. 面积较小。
3. 靠边、靠角、靠标题栏、页脚。
4. 多页重复出现。
5. 透明度较高或颜色来自主题色。
6. 输出 kind：corner / divider / glow / badge / line / pattern。
```

### 6.8 占位符语义识别

实现规则：

```text
1. 根据 placeholder type/name 判断 title/body/footer/date/page/logo。
2. 根据 bbox 判断语义：顶部大框多为 title，中部大框多为 content，左右对称为 comparison。
3. 根据文本样式判断：大字号粗体为 title。
4. layout category 输出 cover/section/content/chart/table/image/comparison/timeline/process。
```

---

## 7. Phase 4：增强 Renderer，支持 SlideIR 渲染

### 7.1 目标

保留当前 renderer 的所有功能，但新增 `render_ir_deck()`，逐步把硬编码布局迁移出去。

### 7.2 修改文件

```text
lib/gamma_pptx/renderer.py
lib/gamma_pptx/text_fit.py
lib/gamma_pptx/style.py
```

新增：

```python
class Renderer:
    def render_document(self, doc: DocumentModel, plans: list[SlidePlan], output: Path) -> Path:
        """现有路径，保留兼容。"""

    def render_ir_deck(self, ir: IRDeck, output: Path) -> Path:
        """新增路径，根据 SlideIR 渲染。"""
```

### 7.3 文本适配策略

新增 `text_fit.py`：

```python
@dataclass
class TextFitResult:
    text: str
    font_size: float
    line_spacing: float
    truncated: bool = False
    warnings: list[str] = field(default_factory=list)


def fit_text(text: str, rect: Rect, *, preferred_size: float, min_size: float, max_chars: int | None = None) -> TextFitResult:
    ...
```

优先级必须是：

```text
1. 原字号。
2. 阶梯降字号。
3. 调整行距。
4. 返回 overflow warning。
5. 只有在明确允许 truncate=true 时才截断。
```

### 7.4 禁止静默截断

当前 renderer 中 `_limit()` 类逻辑必须改造：

```text
1. 默认不静默截断。
2. 如果为了版式安全必须截断，要记录 warning。
3. warning 写入 diagnostics / generation_report.json。
4. CLI 输出中显示：第几页、哪个元素、截断前后长度。
```

### 7.5 主题样式抽象

新增 `style.py`：

```python
class ThemeStyle:
    def color(self, key: str, default: str = "000000") -> RGBColor: ...
    def font(self, role: str = "body") -> str: ...
    def number(self, key: str, default: float) -> float: ...
```

Renderer 中尽量通过 ThemeStyle 读配置，不要到处直接读 dict。

### 7.6 背景安全区域

Renderer 插入背景/装饰时，需要尊重：

```text
1. template_profile.safe_area
2. template_profile.logo.fixed
3. decorations.anchor
4. 内容面板不能压住 logo
5. 正文区域不能被高对比装饰覆盖
```

---

## 8. Phase 5：新增 Visual Linter

### 8.1 目标

当前 `quality.py` 是结构级质检。需要新增视觉级质检：把 PPTX 渲染成图片，再检查视觉问题。

### 8.2 新增文件

```text
lib/gamma_pptx/visual_lint/__init__.py
lib/gamma_pptx/visual_lint/export.py
lib/gamma_pptx/visual_lint/analyzer.py
lib/gamma_pptx/visual_lint/report.py
scripts/visual_lint.py
tests/test_visual_lint_smoke.py
```

### 8.3 外部依赖

`requirements.txt` 增加：

```text
opencv-python-headless>=4.8
```

说明：

```text
1. LibreOffice / soffice 不一定在 Python requirements 中安装，需要 CLI 检查。
2. 如果系统没有 soffice，visual_lint.py 应该输出 warning，不要让 generate.py 默认失败。
3. CI 中可以只跑 smoke test，不强制渲染。
```

### 8.4 渲染流程

`export.py`：

```python
def export_pptx_to_pngs(pptx: Path, out_dir: Path) -> list[Path]:
    """Use LibreOffice headless to convert pptx to pdf, then convert pdf to png if tools exist."""
```

优先支持：

```text
soffice --headless --convert-to pdf
pdftoppm -png
```

如果 `pdftoppm` 不存在，可以只输出 PDF 或跳过图片分析。

### 8.5 视觉检查项

`analyzer.py` 实现：

```text
1. 页面过空：边缘检测/非背景像素比例过低。
2. 页面过满：非背景像素比例过高。
3. 对比度不足：文字区域近似检测 + 背景亮度差过低。
4. 重要区域被遮挡：safe_area 内高复杂度背景过多。
5. 四周贴边：非背景像素过于接近页面边缘。
6. 卡片对齐粗检：矩形边缘分布不均匀。
7. 标题区域缺失粗检：顶部区域没有足够前景像素。
```

注意：没有 OCR，不要依赖识别文字内容。

### 8.6 visual_report.json 格式

```json
{
  "score": 84,
  "ok": true,
  "slides": [
    {
      "slide_no": 2,
      "score": 76,
      "issues": [
        {
          "code": "low_content_density",
          "severity": "warning",
          "message": "页面内容密度偏低，留白过大",
          "suggestion": "放大卡片或切换 summary_3 布局"
        }
      ]
    }
  ]
}
```

### 8.7 CLI

```bash
python scripts/visual_lint.py output.pptx --out visual_report.json --render-dir render/
```

`generate.py` 新增可选参数：

```bash
python scripts/generate.py input.md -o output.pptx --visual-lint
```

默认不启用，避免没有 LibreOffice 的环境失败。

---

## 9. Phase 6：新增 Repair Engine

### 9.1 目标

发现结构或视觉问题后，自动尝试修复，而不是只报错。

### 9.2 新增文件

```text
lib/gamma_pptx/repair.py
scripts/repair.py
tests/test_repair_policy.py
```

### 9.3 修复策略

实现一个策略类：

```python
class RepairEngine:
    def repair_deck_plan(self, plan: DeckPlan, report: dict) -> DeckPlan: ...
    def repair_ir(self, ir: IRDeck, report: dict) -> IRDeck: ...
```

优先级：

```text
1. 文本过多：压缩 bullet，减少每条字符数。
2. 字号太小：切换更宽布局。
3. 页面过满：拆页。
4. 页面过空：提升内容层级，放大 key message，增加卡片/图标/装饰。
5. 对比度不足：增加内容面板不透明度或背景蒙版。
6. 背景干扰：降低背景亮度或减少装饰。
7. 截断 warning：优先拆页或重写短文案。
```

### 9.4 CLI

```bash
python scripts/repair.py output.pptx --ir slide_ir.json --report visual_report.json --out output_fixed.pptx
```

`generate.py` 新增参数：

```bash
python scripts/generate.py input.md -o output.pptx --visual-lint --auto-repair --max-repair-rounds 2
```

### 9.5 生成报告

每次生成输出：

```text
output.pptx
generation_report.json
slide_ir.json，可选
deck_plan.json，可选
visual_report.json，可选
repair_report.json，可选
preview.html，可选
```

`generation_report.json` 建议结构：

```json
{
  "input": "input.md",
  "output": "output.pptx",
  "template": "templates/tech-blue-3042.pptx",
  "config": "templates/tech-blue-3042-config.json",
  "slides": 12,
  "warnings": [],
  "errors": [],
  "quality": {
    "structure_score": 100,
    "visual_score": 84
  },
  "repair_rounds": 1
}
```

---

## 10. Phase 7：OpenClaw / Hermes Skill 集成

### 10.1 SKILL.md 改造目标

当前 `SKILL.md` 需要升级为更清晰的 Agent 调用说明，但不要塞太多实现细节。

OpenClaw / Hermes 的 skill 都是通过 `SKILL.md` 描述 agent 何时、如何调用本地工具；所以 SKILL.md 应该重点写：输入条件、调用命令、参数选择、失败处理、安全边界。

### 10.2 SKILL.md 建议结构

```markdown
---
name: gamma-enterprise-pptx
description: Generate editable enterprise PowerPoint reports from Markdown, JSON, Excel, images, or raw materials using local templates and a deterministic rendering engine.
metadata:
  openclaw:
    requires:
      bins: ["python3"]
      optional_bins: ["soffice", "pdftoppm"]
    emoji: "📊"
---

# When to use
Use this skill when the user asks to generate, beautify, repair, or validate an enterprise PowerPoint report.

# Main commands
...

# Safety
- Do not download external images by default.
- Prefer local assets and templates.
- Do not silently truncate business-critical text.
- Keep generated intermediate JSON next to the output when requested.
```

### 10.3 推荐命令

SKILL.md 中写清楚：

```bash
# Fast path: structured Markdown to PPTX
python scripts/generate.py input.md -o output.pptx --verbose

# Raw material to report deck
python scripts/generate.py input.txt -o output.pptx --llm-plan --audience executive --slides 12 --emit-deck-plan deck_plan.json --emit-ir slide_ir.json

# Validate generated PPTX
python scripts/validate.py output.pptx

# Visual lint if LibreOffice is available
python scripts/visual_lint.py output.pptx --out visual_report.json

# Repair
python scripts/repair.py output.pptx --ir slide_ir.json --report visual_report.json --out output_fixed.pptx

# Analyze imported template
python scripts/analyze_template.py templates/company.pptx --out-dir templates/company_profile
```

### 10.4 Hermes / OpenClaw 安全说明

在 SKILL.md 里明确：

```text
1. 默认不联网。
2. 默认不调用外部图片 API。
3. 默认不读取输入文件父目录之外的无关文件。
4. 对生成文件使用用户指定路径。
5. 如果视觉质检工具不存在，不要失败，降级为结构质检。
```

---

## 11. 测试计划

### 11.1 现有测试必须继续通过

```bash
python -m pytest -q
```

### 11.2 新增测试

```text
tests/test_llm_planner_schema.py
- DeckPlan JSON 能被正确解析。
- 缺字段时有明确 diagnostics。
- HeuristicPlanner 不依赖网络。

tests/test_deck_plan_to_document.py
- executive_summary 能转为 cards-3/cards-4。
- metrics_dashboard 能转为 metric block。
- roadmap 能转为 timeline visual。

tests/test_slide_ir.py
- IRDeck 可序列化/反序列化。
- Rect 坐标单位为 inch。

tests/test_layout_registry.py
- 能加载 layouts/default/*.json。
- choose() 能根据 intent/content_stats 选 layout。

tests/test_ir_builder.py
- DocumentModel + SlidePlan 能生成 IRDeck。
- slot 不存在时产生 warning，而不是崩溃。

tests/test_visual_lint_smoke.py
- 没有 soffice 时返回 warning。
- 有图片输入时 analyzer 能输出 score。

tests/test_repair_policy.py
- text_overflow 优先触发 compact_text。
- low_density 触发 enlarge_content 或 add_visual_weight。
- truncation warning 触发 split_or_rewrite。
```

### 11.3 端到端测试

新增：

```bash
python scripts/generate.py examples/gamma_enterprise_demo.md -o /tmp/gamma_demo.pptx --emit-ir /tmp/gamma_demo_ir.json --verbose
python scripts/validate.py /tmp/gamma_demo.pptx
python scripts/generate.py examples/gamma_enterprise_demo.md -o /tmp/gamma_demo_ir.pptx --use-ir --verbose
python scripts/validate.py /tmp/gamma_demo_ir.pptx
```

如果环境有 LibreOffice：

```bash
python scripts/visual_lint.py /tmp/gamma_demo_ir.pptx --out /tmp/visual_report.json --render-dir /tmp/render
```

---

## 12. 验收标准

### 12.1 基础验收

```text
1. 原有 CLI 不破坏。
2. 原有测试全部通过。
3. 生成 PPTX 可以被 PowerPoint / WPS / LibreOffice 打开。
4. scripts/validate.py 分数不低于现有版本。
5. 不再静默截断长文本，至少有 warning。
```

### 12.2 架构验收

```text
1. 存在 DeckPlan 数据结构。
2. 存在 SlideIR 数据结构。
3. 存在 LayoutRegistry，可从 JSON 加载 layout。
4. generate.py 可以输出 deck_plan.json 和 slide_ir.json。
5. Renderer 支持 render_ir_deck()。
6. analyze_template.py 可以生成 template_profile.json / asset_manifest.json / preview。
```

### 12.3 质量验收

```text
1. validate.py 仍能做结构级检查。
2. visual_lint.py 在无 soffice 时优雅降级。
3. visual_lint.py 在有 soffice 时能输出 visual_report.json。
4. repair.py 能根据 report 对 IR 或 DeckPlan 做至少一类修复。
```

### 12.4 企业级验收

```text
1. 支持领导汇报 audience=executive。
2. 支持从原始材料生成 deck_plan。
3. 支持模板分析与模板 profile。
4. 支持本地 assets，不依赖外网。
5. 支持生成中间产物，方便审计和复现。
```

---

## 13. 推荐实现顺序，给 Codex 使用

请严格按这个顺序改造：

```text
Step 1：跑通现有测试，记录基线。
Step 2：新增 diagnostics.py / paths.py，不改业务逻辑。
Step 3：新增 deck_plan.py，实现 DeckPlan 与 DocumentModel 转换。
Step 4：新增 scripts/plan.py，先实现 HeuristicPlanner mock。
Step 5：修改 generate.py，支持 --from-deck-plan / --emit-deck-plan。
Step 6：新增 slide_ir.py / layout_registry.py / layouts/default/*.json。
Step 7：新增 ir_builder.py，支持 --emit-ir。
Step 8：renderer.py 增加 render_ir_deck()，先支持 title/text/cards/metrics 四类元素。
Step 9：把 cards_4 / metrics_4 / hero 三个 layout 迁到 IR 路径。
Step 10：增强 extract_template_assets.py，新增 scripts/analyze_template.py。
Step 11：新增 visual_lint.py，支持无依赖降级。
Step 12：新增 repair.py，先实现文本过长和页面过满的策略。
Step 13：更新 SKILL.md，补充新命令和安全说明。
Step 14：补测试，保证 pytest 通过。
```

---

## 14. 不要做的事情

```text
1. 不要推倒重写 renderer.py。
2. 不要删除现有 examples 和 tests。
3. 不要强依赖某个云厂商 LLM API。
4. 不要默认联网下载图片。
5. 不要把字体文件打包进仓库，除非确认授权。
6. 不要让 LLM 输出 PPT 坐标。
7. 不要静默截断业务文案。
8. 不要让没有 LibreOffice 的环境无法生成 PPT。
9. 不要把所有配置硬编码在 Python 里。
10. 不要把 SKILL.md 写成超长技术文档。
```

---

## 15. 关键代码修改提醒

### 15.1 `lib/gamma_pptx/model.py`

当前已有：

```python
Metric
Card
ChartSpec
TableSpec
ImageSpec
ContentBlock
SlideModel
DocumentModel
SlidePlan
```

建议：

```text
1. 不要强行塞 DeckPlan 到 model.py，单独放 deck_plan.py。
2. SlideIR 单独放 slide_ir.py。
3. model.py 保持旧模型稳定。
```

### 15.2 `lib/gamma_pptx/planner.py`

当前 planner 继续保留。

建议：

```text
1. 作为 DocumentModel -> SlidePlan 的启发式 planner。
2. 不要混入 LLM 调用。
3. LLM Planner 只输出 DeckPlan，再转 DocumentModel。
```

### 15.3 `lib/gamma_pptx/renderer.py`

当前 renderer 继续保留。

建议：

```text
1. 新增 render_ir_deck，不要先删除旧 render。
2. 把 _grid / _text / _shape / _card_bg 等底层绘制函数复用。
3. 把硬编码坐标逐步迁移到 layouts/*.json。
4. `_limit()` 改成带 diagnostics 的安全截断。
```

### 15.4 `lib/gamma_pptx/quality.py`

保留结构质检。

建议新增：

```text
1. 检查字号低于 min_font_size。
2. 检查疑似截断 warning。
3. 检查 logo 被遮挡，若 template_profile 存在。
4. 检查 shape 是否压住 safe_area。
```

### 15.5 `scripts/generate.py`

需要成为统一 pipeline 控制器，但不要变复杂到无法维护。

建议拆出：

```text
lib/gamma_pptx/pipeline.py
```

提供：

```python
@dataclass
class GenerateOptions:
    input_path: Path
    output_path: Path
    template_path: Path | None = None
    config_path: Path | None = None
    use_llm_plan: bool = False
    from_deck_plan: bool = False
    use_ir: bool = False
    emit_deck_plan: Path | None = None
    emit_ir: Path | None = None
    visual_lint: bool = False
    auto_repair: bool = False
    max_repair_rounds: int = 0


def generate(options: GenerateOptions) -> Path:
    ...
```

`scripts/generate.py` 只负责 argparse。

---

## 16. 交付物清单

改造完成后，仓库至少应该新增：

```text
lib/gamma_pptx/deck_plan.py
lib/gamma_pptx/llm_planner.py
lib/gamma_pptx/slide_ir.py
lib/gamma_pptx/layout_registry.py
lib/gamma_pptx/ir_builder.py
lib/gamma_pptx/text_fit.py
lib/gamma_pptx/style.py
lib/gamma_pptx/diagnostics.py
lib/gamma_pptx/paths.py
lib/gamma_pptx/pipeline.py
lib/gamma_pptx/repair.py
lib/gamma_pptx/visual_lint/export.py
lib/gamma_pptx/visual_lint/analyzer.py
lib/gamma_pptx/visual_lint/report.py
lib/gamma_pptx/template_analyzer/*.py
scripts/plan.py
scripts/analyze_template.py
scripts/visual_lint.py
scripts/repair.py
layouts/default/*.json
tests/test_*deck_plan*.py
tests/test_*slide_ir*.py
tests/test_*layout_registry*.py
tests/test_*visual_lint*.py
tests/test_*repair*.py
```

允许分阶段提交，不要求一次性全部完成。

---

## 17. 最终目标状态

最终用户可以这样使用：

```bash
# 1. 分析企业模板
python scripts/analyze_template.py templates/company.pptx --out-dir templates/company_profile

# 2. 根据原始材料生成领导汇报 PPT
python scripts/generate.py input.txt \
  -o output/report.pptx \
  --llm-plan \
  --audience executive \
  --slides 12 \
  --template templates/company.pptx \
  --config templates/company_profile/template_profile.json \
  --emit-deck-plan output/deck_plan.json \
  --emit-ir output/slide_ir.json \
  --visual-lint \
  --auto-repair \
  --verbose

# 3. 单独质检
python scripts/validate.py output/report.pptx
python scripts/visual_lint.py output/report.pptx --out output/visual_report.json

# 4. 单独修复
python scripts/repair.py output/report.pptx \
  --ir output/slide_ir.json \
  --report output/visual_report.json \
  --out output/report_fixed.pptx
```

最终能力目标：

```text
1. 结构化输入可以稳定生成 PPT。
2. 原始材料可以通过 LLM Planner 生成 DeckPlan。
3. 导入模板可以生成 profile / backgrounds / motifs / layout definitions。
4. 渲染可走 SlideIR，降低硬编码坐标。
5. 生成后能做结构质检和视觉质检。
6. 有自动修复闭环。
7. 适合 OpenClaw / Hermes 调用。
8. 内网环境可用，默认不依赖外网。
```

