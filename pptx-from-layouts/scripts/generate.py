#!/usr/bin/env python3
from __future__ import annotations

import subprocess
import sys
from pathlib import Path


SCRIPT_DIR = Path(__file__).resolve().parent
GAMMA_GENERATE = SCRIPT_DIR / "gamma_generate.py"


def main() -> int:
    cmd = [sys.executable, str(GAMMA_GENERATE), *sys.argv[1:]]
    result = subprocess.run(cmd)
    return result.returncode


if __name__ == "__main__":
    raise SystemExit(main())
