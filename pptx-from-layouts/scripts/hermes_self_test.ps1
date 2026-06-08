param(
    [string]$SkillDir = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
)

$ErrorActionPreference = "Stop"
$OutputEncoding = [System.Text.UTF8Encoding]::new()
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new()

function Get-PythonCommand {
    if ($env:PYTHON) { return @($env:PYTHON) }
    $python = Get-Command python -ErrorAction SilentlyContinue
    if ($python -and $python.Source -notlike "*\WindowsApps\python.exe") { return @("python") }
    if (Get-Command py -ErrorAction SilentlyContinue) { return @("py") }
    if (Get-Command python3 -ErrorAction SilentlyContinue) { return @("python3") }
    throw "Python not found. Install Python 3 or set PYTHON."
}

$py = Get-PythonCommand
$outline = Join-Path $env:TEMP "pptx-from-layouts-test-outline.md"
$output = Join-Path $env:TEMP "pptx-from-layouts-test-output.pptx"
$plan = Join-Path $env:TEMP "pptx-from-layouts-test-plan.json"

$outlineText = @"
# Slide 1: Hermes enterprise PPT self test
**Visual: hero-statement**

Validate a stable Gamma-like report generation pipeline.

---

# Slide 2: Weekly KPI dashboard
**Visual: kpi-dashboard**

Availability: 99.96%
Alert closure: 97.2%
Average response: 12 min
Ticket completion: 94.5%

---

# Slide 3: Key findings
**Visual: cards-3**

[Column 1: Stability]
- Core systems remain stable.

[Column 2: Efficiency]
- Alert closure improved from last week.

[Column 3: Next focus]
- Continue reducing response time.

---

# Slide 4: Action plan
**Visual: process-4-phase**

[Column 1: Data review]
- Check metric definitions and abnormal samples.

[Column 2: Root cause]
- Focus on high-frequency alerts.

[Column 3: Execution]
- Push automation and process optimization.

[Column 4: Tracking]
- Review weekly governance impact.
"@

Set-Content -Path $outline -Value $outlineText -Encoding UTF8
Set-Location $SkillDir
Write-Host "Using Python: $(& $py -c 'import sys; print(sys.executable)')"
& $py scripts\generate.py $outline -o $output --layout-plan $plan --verbose
& $py -c "import json, pathlib; p=pathlib.Path(r'$plan'); plans=json.loads(p.read_text(encoding='utf-8')); assert len(plans) >= 4; assert any(p.get('layout_kind') == 'metrics' for p in plans)"
& $py scripts\validate.py $output
Get-Item $output
Write-Host "OK: generated $output"
