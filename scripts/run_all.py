from __future__ import annotations

import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
STEPS = [
    "download_data.py",
    "run_eda.py",
    "run_baselines.py",
    "run_transfer.py",
    "run_efficiency.py",
]


def main() -> None:
    for step in STEPS:
        print(f"\n{'=' * 70}\nRunning {step}\n{'=' * 70}", flush=True)
        subprocess.run([sys.executable, str(ROOT / "scripts" / step)], check=True)


if __name__ == "__main__":
    main()
