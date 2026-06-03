"""Shared pytest fixtures for pptx-from-layouts tests."""
from __future__ import annotations

import sys
from pathlib import Path

import pytest

_SKILL_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(_SKILL_DIR))
sys.path.insert(0, str(_SKILL_DIR / "lib"))
sys.path.insert(0, str(_SKILL_DIR / "scripts"))
sys.path.insert(0, str(_SKILL_DIR / "schemas"))


@pytest.fixture
def skill_dir() -> Path:
    return _SKILL_DIR


@pytest.fixture
def template_path(skill_dir: Path) -> Path:
    return skill_dir / "templates" / "template1.pptx"


@pytest.fixture
def template_config_path(skill_dir: Path) -> Path:
    return skill_dir / "assets" / "template1" / "template1.config.json"


@pytest.fixture
def template_config(template_config_path):
    """Load and return TemplateConfig pydantic model."""
    from template_config import TemplateConfig
    import json

    data = json.loads(template_config_path.read_text(encoding="utf-8"))
    return TemplateConfig.model_validate(data)


@pytest.fixture
def blank_pres():
    """Return a fresh Presentation with one blank slide layout."""
    from pptx import Presentation

    pres = Presentation()
    pres.slide_width = 12192000
    pres.slide_height = 6858000
    return pres


@pytest.fixture
def blank_slide(blank_pres):
    """Add a blank slide to a fresh Presentation and return it."""
    blank_layout = blank_pres.slide_layouts[6]
    return blank_pres.slides.add_slide(blank_layout)
