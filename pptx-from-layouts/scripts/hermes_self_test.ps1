param(
    [string]$SkillDir = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
)

$ErrorActionPreference = "Stop"
$OutputEncoding = [System.Text.UTF8Encoding]::new()
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new()

function Get-PythonCommand {
    if ($env:PYTHON) {
        return @($env:PYTHON)
    }
    $python = Get-Command python -ErrorAction SilentlyContinue
    if ($python -and $python.Source -notlike "*\WindowsApps\python.exe") {
        return @("python")
    }
    if (Get-Command py -ErrorAction SilentlyContinue) {
        return @("py")
    }
    if (Get-Command python3 -ErrorAction SilentlyContinue) {
        return @("python3")
    }
    throw "Python not found. Install Python 3 or set PYTHON to the interpreter path."
}

$py = Get-PythonCommand
$outline = Join-Path $env:TEMP "pptx-from-layouts-test-outline.md"
$output = Join-Path $env:TEMP "pptx-from-layouts-test-output.pptx"
$layout = Join-Path $env:TEMP "pptx-from-layouts-test-layout.json"

@"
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
"@ | Set-Content -Path $outline -Encoding UTF8
Set-Location $SkillDir
Write-Host "Using Python: $(& $py -c 'import sys; print(sys.executable)')"

& $py scripts\generate.py $outline `
    -o $output `
    --template templates\enterprise-blue-20260530.pptx `
    --config templates\enterprise-blue-20260530-config.json `
    --validate

& $py scripts\ingest.py $outline --output $layout --config templates\enterprise-blue-20260530-config.json | Out-Null
& $py -c "import json, pathlib; p=pathlib.Path(r'$layout'); slides=json.loads(p.read_text(encoding='utf-8')).get('slides', []); assert len(slides) >= 4; assert any(s.get('visual_type') == 'kpi-dashboard' for s in slides)"

& $py scripts\validate.py $output --template templates\enterprise-blue-20260530.pptx
Get-Item $output
Write-Host "OK: generated $output"

