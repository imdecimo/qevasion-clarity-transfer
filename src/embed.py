from __future__ import annotations

import os
from pathlib import Path
from typing import List, Tuple

os.environ.setdefault("HF_ENDPOINT", "https://hf-mirror.com")
os.environ.setdefault("HF_HUB_DISABLE_SYMLINKS_WARNING", "1")
os.environ.setdefault("TOKENIZERS_PARALLELISM", "false")

import numpy as np
import pandas as pd

from .utils import EMB_DIR

DEFAULT_MODEL = "sentence-transformers/all-MiniLM-L6-v2"
_MODEL = None
_MODEL_NAME = None


def get_device() -> str:
    try:
        import torch

        if torch.cuda.is_available():
            return "cuda"
    except Exception:
        pass
    return "cpu"


def get_model(name: str = DEFAULT_MODEL):
    global _MODEL, _MODEL_NAME
    if _MODEL is None or _MODEL_NAME != name:
        from sentence_transformers import SentenceTransformer

        _MODEL = SentenceTransformer(name, device=get_device())
        _MODEL_NAME = name
    return _MODEL


def _cache_path(name: str, tag: str, col: str) -> Path:
    safe = name.replace("/", "__")
    return EMB_DIR / f"{safe}__{tag}__{col}.npy"


def encode_column(
    texts: List[str],
    name: str = DEFAULT_MODEL,
    tag: str = "data",
    col: str = "text_a",
    batch_size: int = 128,
    force: bool = False,
) -> np.ndarray:
    path = _cache_path(name, tag, col)
    if path.exists() and not force:
        arr = np.load(path)
        if arr.shape[0] == len(texts):
            return arr

    model = get_model(name)
    if get_device() == "cpu":
        batch_size = min(batch_size, 128)
    emb = model.encode(
        texts,
        batch_size=batch_size,
        show_progress_bar=True,
        convert_to_numpy=True,
        normalize_embeddings=True,
    )
    np.save(path, emb)
    return emb


def encode_frame(
    df: pd.DataFrame, tag: str, name: str = DEFAULT_MODEL, force: bool = False
) -> Tuple[np.ndarray, np.ndarray]:
    emb_a = encode_column(
        df["text_a"].astype(str).tolist(), name=name, tag=tag, col="text_a", force=force
    )
    emb_b = encode_column(
        df["text_b"].astype(str).tolist(), name=name, tag=tag, col="text_b", force=force
    )
    return emb_a, emb_b


def pair_features(emb_a: np.ndarray, emb_b: np.ndarray) -> np.ndarray:
    """Symmetric pair representation: a, b, |a-b|, a*b."""
    return np.hstack([emb_a, emb_b, np.abs(emb_a - emb_b), emb_a * emb_b])
