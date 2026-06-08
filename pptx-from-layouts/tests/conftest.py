from __future__ import annotations

import sys
from pathlib import Path

import pytest


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "lib"))


@pytest.fixture
def skill_dir() -> Path:
    return ROOT


@pytest.fixture
def template_path(skill_dir: Path) -> Path:
    return skill_dir / "templates" / "enterprise-blue-20260530.pptx"


@pytest.fixture
def template_config_path(skill_dir: Path) -> Path:
    return skill_dir / "templates" / "enterprise-blue-20260530-config.json"
