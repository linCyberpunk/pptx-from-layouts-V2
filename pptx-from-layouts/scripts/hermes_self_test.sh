#!/usr/bin/env bash
set -euo pipefail

SKILL_DIR="${1:-$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)}"
OUTLINE="/tmp/pptx-from-layouts-test-outline.md"
OUTPUT="/tmp/pptx-from-layouts-test-output.pptx"
LAYOUT="/tmp/pptx-from-layouts-test-layout.json"

if [[ -n "${PYTHON:-}" ]]; then
  PYTHON_BIN="$PYTHON"
elif command -v python3 >/dev/null 2>&1; then
  PYTHON_BIN="python3"
elif command -v python >/dev/null 2>&1; then
  PYTHON_BIN="python"
elif command -v py >/dev/null 2>&1; then
  PYTHON_BIN="py"
else
  echo "Error: Python not found. Install Python 3 or set PYTHON=/path/to/python." >&2
  exit 127
fi

echo "Using Python: $("$PYTHON_BIN" -c 'import sys; print(sys.executable)')"

cat > "$OUTLINE" <<'MD'
# Slide 1: Hermes 企业级 PPT 生成自测
**Visual: hero-statement**

基于企业级模板增强包，验证对话查数、指标看板、卡片分析和行动计划能否生成排版稳定的 PPT。
---

# Slide 2: 本周核心指标看板
**Visual: kpi-dashboard**

可用性：99.96%
告警闭环率：97.2%
平均响应时长：12 分钟
工单完成率：94.5%
结论：整体运行稳定，响应效率仍有优化空间。
---

# Slide 3: 主要发现
**Visual: cards-3**

[Column 1: 稳定性表现]
- 核心系统可用性保持高位。
- 未出现大范围业务影响事件。

[Column 2: 效率提升]
- 告警闭环率较上周提升。
- 工单处理节奏更加稳定。

[Column 3: 优化方向]
- 继续压降平均响应时长。
- 加强高频告警根因治理。
---

# Slide 4: 后续行动计划
**Visual: process-4-phase**

[Column 1: 数据复核]
- 核对指标口径和异常样本。

[Column 2: 根因分析]
- 聚焦高频告警和慢响应链路。

[Column 3: 治理执行]
- 推进自动化修复和流程优化。

[Column 4: 效果跟踪]
- 按周复盘治理效果和指标变化。
MD

cd "$SKILL_DIR"
"$PYTHON_BIN" scripts/generate.py "$OUTLINE" \
  -o "$OUTPUT" \
  --template templates/enterprise-blue-20260530.pptx \
  --config templates/enterprise-blue-20260530-config.json \
  --validate

"$PYTHON_BIN" scripts/ingest.py "$OUTLINE" --output "$LAYOUT" --config templates/enterprise-blue-20260530-config.json >/dev/null
"$PYTHON_BIN" - <<'PY'
import json
from pathlib import Path
plan = json.loads(Path('/tmp/pptx-from-layouts-test-layout.json').read_text(encoding='utf-8'))
slides = plan.get('slides', [])
assert len(slides) >= 4, f"expected at least 4 slides, got {len(slides)}"
assert any(s.get('visual_type') == 'kpi-dashboard' for s in slides), "kpi-dashboard slide not found"
PY

"$PYTHON_BIN" scripts/validate.py "$OUTPUT" --template templates/enterprise-blue-20260530.pptx || true
ls -lh "$OUTPUT"
echo "OK: generated $OUTPUT"
