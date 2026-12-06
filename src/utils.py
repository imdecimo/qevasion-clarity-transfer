from __future__ import annotations

import json
import os
import random
import sys
from datetime import datetime
from pathlib import Path

import numpy as np

ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data"
RAW_DIR = DATA_DIR / "raw"
PROCESSED_DIR = DATA_DIR / "processed"
EMB_DIR = DATA_DIR / "embeddings"
OUT_DIR = ROOT / "outputs"
FIG_DIR = OUT_DIR / "figures"
METRIC_DIR = OUT_DIR / "metrics"
PRED_DIR = OUT_DIR / "predictions"
MODEL_DIR = OUT_DIR / "models"
LOG_DIR = OUT_DIR / "logs"

for _d in (RAW_DIR, PROCESSED_DIR, EMB_DIR, FIG_DIR, METRIC_DIR, PRED_DIR, MODEL_DIR, LOG_DIR):
    _d.mkdir(parents=True, exist_ok=True)

SEED = 42
CLARITY_LABELS = ["Clear Reply", "Ambivalent Reply", "Clear Non-Reply"]
QNLI_LABELS = ["entailment", "not_entailment"]


def set_seed(seed: int = SEED) -> None:
    random.seed(seed)
    np.random.seed(seed)
    os.environ["PYTHONHASHSEED"] = str(seed)
    try:
        import torch

        torch.manual_seed(seed)
        torch.cuda.manual_seed_all(seed)
        torch.backends.cudnn.deterministic = True
        torch.backends.cudnn.benchmark = False
    except Exception:
        pass


def save_json(obj, path: Path) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)


def load_json(path: Path):
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def timestamp() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def run_meta() -> dict:
    meta = {
        "time": timestamp(),
        "python": sys.version.split()[0],
        "platform": sys.platform,
    }
    for pkg in ("numpy", "pandas", "sklearn", "datasets", "transformers", "torch", "sentence_transformers"):
        try:
            mod = __import__(pkg)
            meta[pkg] = getattr(mod, "__version__", "unknown")
        except Exception:
            pass
    try:
        import torch

        meta["cuda_available"] = bool(torch.cuda.is_available())
        meta["cuda_device"] = torch.cuda.get_device_name(0) if torch.cuda.is_available() else None
    except Exception:
        pass
    return meta


class Tee:
    """Write stdout to both terminal and a log file."""

    def __init__(self, path: Path):
        self.path = Path(path)
        self.path.parent.mkdir(parents=True, exist_ok=True)

    def __enter__(self):
        self._stdout = sys.stdout
        self._file = open(self.path, "a", encoding="utf-8")
        sys.stdout = self

        return self

    def write(self, text):
        self._stdout.write(text)
        self._file.write(text)

    def flush(self):
        self._stdout.flush()
        self._file.flush()

    def __exit__(self, *exc):
        sys.stdout = self._stdout
        self._file.close()
        return False
