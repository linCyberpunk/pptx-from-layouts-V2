"""Visual regression tests for auto_beautify renderers.

These tests are skipped by default. Run with `pytest -m visual` if LibreOffice
(soffice) is installed and on PATH for PPTX→PNG conversion.

First run: use `--update-baseline` env var to record current outputs as the
baseline; subsequent runs diff against the baseline.
"""
from __future__ import annotations

import os
import shutil
import subprocess
from pathlib import Path

import pytest

pytestmark = pytest.mark.visual


def _soffice_available() -> bool:
    return shutil.which("soffice") is not None or shutil.which("libreoffice") is not None


@pytest.fixture
def visuals_dir(skill_dir: Path) -> Path:
    return skill_dir / "tests" / "fixtures" / "outlines"


@pytest.fixture
def baselines_dir(skill_dir: Path) -> Path:
    d = skill_dir / "tests" / "fixtures" / "baselines"
    d.mkdir(parents=True, exist_ok=True)
    return d


@pytest.fixture
def artifacts_dir(skill_dir: Path) -> Path:
    d = skill_dir / "tests" / "artifacts"
    d.mkdir(parents=True, exist_ok=True)
    return d


VISUAL_TYPES = [
    "hero-statement",
    "kpi-dashboard",
    "cards-3",
    "comparison-2",
    "process-4-phase",
    "table",
    "timeline-horizontal",
]


@pytest.mark.parametrize("visual_type", VISUAL_TYPES)
def test_visual_regression(visual_type, visuals_dir, baselines_dir, artifacts_dir, skill_dir, tmp_path):
    if not _soffice_available():
        pytest.skip("LibreOffice (soffice) not on PATH")

    outline_path = visuals_dir / f"{visual_type}.md"
    if not outline_path.exists():
        pytest.skip(f"Missing fixture: {outline_path}")

    pptx_path = tmp_path / f"{visual_type}.pptx"

    cmd = [
        "py",
        str(skill_dir / "scripts" / "generate.py"),
        str(outline_path),
        "-o",
        str(pptx_path),
    ]
    result = subprocess.run(cmd, capture_output=True, text=True, cwd=str(skill_dir))
    assert result.returncode == 0, f"generate.py failed: {result.stderr}"
    assert pptx_path.exists()

    png_path = tmp_path / f"{visual_type}.png"
    try:
        from thumbnail import pptx_to_png

        pptx_to_png(str(pptx_path), str(png_path), slide_index=0)
    except Exception as e:
        pytest.skip(f"PPTX→PNG conversion failed: {e}")

    baseline_path = baselines_dir / f"{visual_type}.png"
    update_baseline = os.environ.get("UPDATE_BASELINE", "").lower() in ("1", "true", "yes")

    if update_baseline or not baseline_path.exists():
        shutil.copy(png_path, baseline_path)
        pytest.skip(f"Baseline {'updated' if update_baseline else 'recorded'}: {baseline_path}")

    try:
        from PIL import Image, ImageChops
    except ImportError:
        pytest.skip("Pillow not installed")

    img_current = Image.open(png_path).convert("RGB")
    img_baseline = Image.open(baseline_path).convert("RGB")

    if img_current.size != img_baseline.size:
        img_current = img_current.resize(img_baseline.size)

    diff = ImageChops.difference(img_current, img_baseline)
    bbox = diff.getbbox()
    if bbox is None:
        return

    pixels = list(diff.getdata())
    diff_count = sum(1 for px in pixels if any(c > 10 for c in px))
    total = len(pixels)
    pct = diff_count / total * 100

    if pct > 1.0:
        diff_artifact = artifacts_dir / f"{visual_type}_diff.png"
        diff.save(diff_artifact)
        pytest.fail(
            f"Visual regression in {visual_type}: {pct:.2f}% pixels differ. "
            f"Diff saved to {diff_artifact}"
        )
