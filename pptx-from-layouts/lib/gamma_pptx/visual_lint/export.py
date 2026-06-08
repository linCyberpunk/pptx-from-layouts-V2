from __future__ import annotations

import os
import re
import subprocess
from pathlib import Path


def export_pptx_to_pngs(pptx: Path, out_dir: Path) -> tuple[list[Path], str | None]:
    """Export PPTX to PNGs when LibreOffice/pypdfium2 are available."""

    pptx = Path(pptx).resolve()
    out_dir = Path(out_dir).resolve()
    if not pptx.exists():
        return [], f"PPTX not found: {pptx}"
    errors: list[str] = []
    try:
        from gamma_pptx.thumbnail import generate_thumbnails
    except Exception as exc:
        errors.append(f"thumbnail exporter unavailable: {exc}")
    else:
        paths, error = generate_thumbnails(pptx, out_dir, scale=1.4)
        if paths:
            return paths, None
        if error:
            errors.append(error)

    if os.name == "nt":
        paths, error = _export_with_powerpoint_com(pptx, out_dir)
        if paths:
            return paths, None
        if error:
            errors.append(error)
    return [], "; ".join(errors) if errors else "no PPTX to PNG exporter available"


def _export_with_powerpoint_com(pptx: Path, out_dir: Path) -> tuple[list[Path], str | None]:
    out_dir.mkdir(parents=True, exist_ok=True)
    script = f"""
$ErrorActionPreference = 'Stop'
$pptx = {_ps_literal(str(pptx))}
$out = {_ps_literal(str(out_dir))}
New-Item -ItemType Directory -Force -Path $out | Out-Null
$app = $null
$pres = $null
try {{
  $app = New-Object -ComObject PowerPoint.Application
  $app.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue
  $pres = $app.Presentations.Open($pptx, $true, $false, $false)
  $pres.Export($out, 'PNG', 1600, 900)
  $pres.Close()
  $app.Quit()
  Write-Output 'OK'
}} catch {{
  if ($pres) {{ try {{ $pres.Close() }} catch {{}} }}
  if ($app) {{ try {{ $app.Quit() }} catch {{}} }}
  Write-Error $_.Exception.Message
}}
"""
    try:
        result = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", script], capture_output=True, text=True, timeout=180)
    except Exception as exc:
        return [], f"PowerPoint COM export failed: {exc}"
    if result.returncode != 0:
        detail = (result.stderr or result.stdout).strip().splitlines()
        return [], f"PowerPoint COM export failed: {(detail[-1] if detail else result.returncode)}"
    paths = sorted(out_dir.glob("*.PNG"), key=lambda p: _slide_number(p.name))
    if not paths:
        paths = sorted(out_dir.glob("*.png"), key=lambda p: _slide_number(p.name))
    return paths, None if paths else "PowerPoint COM export produced no PNGs"


def _ps_literal(value: str) -> str:
    return "'" + value.replace("'", "''") + "'"


def _slide_number(name: str) -> int:
    match = re.search(r"(\d+)", name)
    return int(match.group(1)) if match else 0
