"""Unit tests for quality_check grid-coverage density algorithm."""
from __future__ import annotations

from unittest.mock import MagicMock

import pytest


EMU_PER_INCH = 914400


def _compute_grid_coverage(shape_rects, slide_w_emu, slide_h_emu, grid_w=1000, grid_h=750):
    """Mirror of the grid-sampling logic embedded in QualityChecker._check_slide_density.

    Reproducing it here lets us validate the algorithm in isolation without
    instantiating a full QualityChecker + Presentation.
    """
    covered = bytearray(grid_w * grid_h)
    for left, top, width, height in shape_rects:
        right = min(slide_w_emu, left + width)
        bottom = min(slide_h_emu, top + height)
        if right <= left or bottom <= top:
            continue
        gx0 = max(0, min(grid_w, int(left / slide_w_emu * grid_w)))
        gx1 = max(0, min(grid_w, int(right / slide_w_emu * grid_w)))
        gy0 = max(0, min(grid_h, int(top / slide_h_emu * grid_h)))
        gy1 = max(0, min(grid_h, int(bottom / slide_h_emu * grid_h)))
        if gx1 <= gx0 or gy1 <= gy0:
            continue
        row = b"\x01" * (gx1 - gx0)
        for gy in range(gy0, gy1):
            start = gy * grid_w + gx0
            covered[start:start + (gx1 - gx0)] = row
    return sum(covered) / (grid_w * grid_h) * 100


def test_grid_coverage_overlapping_shapes_count_once():
    """Two identical shapes covering 50% should report ~50%, not ~100% (sum)."""
    slide_w = int(13.333 * EMU_PER_INCH)
    slide_h = int(7.5 * EMU_PER_INCH)
    rects = [
        (0, 0, slide_w // 2, slide_h),
        (0, 0, slide_w // 2, slide_h),
    ]
    pct = _compute_grid_coverage(rects, slide_w, slide_h)
    assert 49 <= pct <= 51, f"Expected ~50% (union), got {pct}%"


def test_grid_coverage_non_overlapping():
    """Two side-by-side quarter-by-half shapes = 2 * 12.5% = 25%."""
    slide_w = int(13.333 * EMU_PER_INCH)
    slide_h = int(7.5 * EMU_PER_INCH)
    quarter_w = slide_w // 4
    half_h = slide_h // 2
    rects = [
        (0, 0, quarter_w, half_h),
        (quarter_w, 0, quarter_w, half_h),
    ]
    pct = _compute_grid_coverage(rects, slide_w, slide_h)
    assert 24 <= pct <= 26, f"Expected ~25%, got {pct}%"


def test_grid_coverage_empty():
    """No shapes should yield 0%."""
    slide_w = int(13.333 * EMU_PER_INCH)
    slide_h = int(7.5 * EMU_PER_INCH)
    pct = _compute_grid_coverage([], slide_w, slide_h)
    assert pct == 0.0


def test_grid_coverage_full_slide():
    """Single shape covering full slide = 100%."""
    slide_w = int(13.333 * EMU_PER_INCH)
    slide_h = int(7.5 * EMU_PER_INCH)
    rects = [(0, 0, slide_w, slide_h)]
    pct = _compute_grid_coverage(rects, slide_w, slide_h)
    assert 99 <= pct <= 100


def test_grid_coverage_six_layered_shapes_below_100():
    """Auto-beautify cards stack 6+ shapes per card. Union should stay under 100%."""
    slide_w = int(13.333 * EMU_PER_INCH)
    slide_h = int(7.5 * EMU_PER_INCH)
    # Simulate one card with 6 stacked decorative shapes occupying ~10% of slide
    rects = [(EMU_PER_INCH, EMU_PER_INCH, EMU_PER_INCH * 2, EMU_PER_INCH * 2) for _ in range(6)]
    pct = _compute_grid_coverage(rects, slide_w, slide_h)
    assert pct < 50, f"6 layered shapes should still report union, got {pct}%"
