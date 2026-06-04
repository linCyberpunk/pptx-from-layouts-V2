"""Slide thumbnail generation via LibreOffice headless conversion.

Tries `soffice` on PATH first, falls back to common Windows install path.
Generates PNG-per-slide into a target directory. If soffice is unavailable,
returns an empty list and a diagnostic message.
"""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path


def _soffice_binary() -> str | None:
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return found
    for candidate in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/usr/bin/soffice",
        "/usr/bin/libreoffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ):
        if Path(candidate).exists():
            return candidate
    return None


def generate_thumbnails(pptx_path: Path, out_dir: Path) -> tuple[list[Path], str | None]:
    """Render each slide of pptx_path to a PNG inside out_dir.

    Returns (png_paths_in_order, error_message_or_None). Pages are named
    `slide-001.png`, `slide-002.png`, etc.
    """
    soffice = _soffice_binary()
    if not soffice:
        return [], "soffice / libreoffice not found on PATH; thumbnail generation skipped"
    out_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        cmd = [
            soffice,
            "--headless",
            "--convert-to",
            "png",
            "--outdir",
            str(tmp_dir),
            str(pptx_path),
        ]
        try:
            subprocess.run(cmd, capture_output=True, check=True, timeout=180)
        except subprocess.TimeoutExpired:
            return [], "soffice conversion timed out (>180s)"
        except subprocess.CalledProcessError as exc:
            return [], f"soffice exited {exc.returncode}: {exc.stderr.decode('utf-8', errors='replace')[:200]}"
        pngs = sorted(tmp_dir.glob("*.png"))
        if not pngs:
            return [], "soffice produced no PNG (LibreOffice exports only the first slide as PNG by default)"
        targets: list[Path] = []
        for i, src in enumerate(pngs, 1):
            dst = out_dir / f"slide-{i:03d}.png"
            shutil.copyfile(src, dst)
            targets.append(dst)
        return targets, None
