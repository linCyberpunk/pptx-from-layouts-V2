#!/usr/bin/env bash
set -euo pipefail

SKILL_DIR="${1:-$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)}"
OUTLINE="/tmp/pptx-from-layouts-test-outline.md"
OUTPUT="/tmp/pptx-from-layouts-test-output.pptx"
PLAN="/tmp/pptx-from-layouts-test-plan.json"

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

cat > "$OUTLINE" <<'MD'
# Slide 1: Hermes 企业级 PPT 生成自测
**Visual: hero-statement**

基于企业级模板增强包，验证指标看板、卡片分析和行动计划能否生成排版稳定的 PPT。

---

# Slide 2: 本周核心指标看板
**Visual: kpi-dashboard**

可用性：99.96%
告警闭环率：97.2%
平均响应时长：12 分钟
工单完成率：94.5%

---

# Slide 3: 主要发现
**Visual: cards-3**

[Column 1: 稳定性表现]
- 核心系统可用性保持高位。

[Column 2: 效率提升]
- 告警闭环率较上周提升。

[Column 3: 优化方向]
- 继续压降平均响应时长。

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
echo "Using Python: $("$PYTHON_BIN" -c 'import sys; print(sys.executable)')"
"$PYTHON_BIN" scripts/generate.py "$OUTLINE" -o "$OUTPUT" --layout-plan "$PLAN" --verbose
"$PYTHON_BIN" - "$PLAN" <<'PY'
import json, sys
from pathlib import Path
plans = json.loads(Path(sys.argv[1]).read_text(encoding='utf-8'))
assert len(plans) >= 4
assert any(p.get('layout_kind') == 'metrics' for p in plans)
PY
"$PYTHON_BIN" scripts/validate.py "$OUTPUT"
ls -lh "$OUTPUT"
echo "OK: generated $OUTPUT"
