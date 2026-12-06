from __future__ import annotations

import os
from typing import Dict

os.environ.setdefault("HF_ENDPOINT", "https://hf-mirror.com")
os.environ.setdefault("HF_HUB_DISABLE_SYMLINKS_WARNING", "1")
os.environ.setdefault("TOKENIZERS_PARALLELISM", "false")

import numpy as np
import pandas as pd

from .utils import CLARITY_LABELS, PROCESSED_DIR, QNLI_LABELS, SEED

_CLARITY_ALIASES = {
    "clear reply": "Clear Reply",
    "clear_reply": "Clear Reply",
    "clear non-reply": "Clear Non-Reply",
    "clear non reply": "Clear Non-Reply",
    "clear_non-reply": "Clear Non-Reply",
    "clear_non_reply": "Clear Non-Reply",
    "ambivalent reply": "Ambivalent Reply",
    "ambivalent_reply": "Ambivalent Reply",
    "ambivalent": "Ambivalent Reply",
}


def _norm_clarity(value) -> str:
    s = str(value).strip()
    key = s.lower().replace("  ", " ")
    if key in _CLARITY_ALIASES:
        return _CLARITY_ALIASES[key]
    if key.startswith("clear") and "non" in key:
        return "Clear Non-Reply"
    if key.startswith("clear"):
        return "Clear Reply"
    if key.startswith("ambivalent"):
        return "Ambivalent Reply"
    raise ValueError(f"Unknown clarity label: {value!r}")


def load_qevasion() -> Dict[str, pd.DataFrame]:
    """Load QEvasion train/test with cleaned fields and a leakage-safe group id."""
    from datasets import load_dataset

    ds = load_dataset("ailsntua/QEvasion")
    out: Dict[str, pd.DataFrame] = {}
    for split in ("train", "test"):
        df = ds[split].to_pandas().copy()
        df["question"] = df["question"].fillna("").astype(str).str.strip()
        df["interview_answer"] = df["interview_answer"].fillna("").astype(str).str.strip()
        df["clarity_label"] = df["clarity_label"].map(_norm_clarity)
        df["evasion_label"] = df["evasion_label"].fillna("").astype(str).str.strip()
        df["president"] = df["president"].fillna("").astype(str).str.strip()
        df["title"] = df["title"].fillna("").astype(str).str.strip()
        df["date"] = df["date"].fillna("").astype(str).str.strip()

        title = df["title"].where(df["title"] != "", df["president"] + " | " + df["date"])
        title = title.where(title.str.strip(" |") != "", "unknown")
        # Unknown titles are treated as separate groups so that they cannot leak.
        df["group"] = np.where(
            title == "unknown", "unknown_" + df.index.astype(str), title
        )

        df["sample_id"] = [f"{split}_{i}" for i in range(len(df))]
        # Keep only fields used by the unified interface plus analysis fields.
        keep = [
            "sample_id",
            "question",
            "interview_answer",
            "clarity_label",
            "evasion_label",
            "president",
            "title",
            "date",
            "group",
        ]
        out[split] = df[keep]

    out["train"].to_csv(PROCESSED_DIR / "qevasion_train.csv", index=False, encoding="utf-8")
    out["test"].to_csv(PROCESSED_DIR / "qevasion_test.csv", index=False, encoding="utf-8")
    return out


def load_qnli() -> Dict[str, pd.DataFrame]:
    """Load QNLI. GLUE test labels are hidden, so validation is used as the test set."""
    from datasets import load_dataset

    last_err = None
    ds = None
    for repo in ("nyu-mll/glue", "glue"):
        try:
            ds = load_dataset(repo, "qnli")
            break
        except Exception as exc:  # datasets>=4 removed script-based loading
            last_err = exc
    if ds is None:
        raise RuntimeError(
            "Could not load QNLI. Try `pip install -U datasets` or "
            '`load_dataset("nyu-mll/glue", "qnli")`.'
        ) from last_err

    out: Dict[str, pd.DataFrame] = {}
    for split in ("train", "validation"):
        df = ds[split].to_pandas().copy()
        df["question"] = df["question"].fillna("").astype(str).str.strip()
        df["sentence"] = df["sentence"].fillna("").astype(str).str.strip()
        label = df["label"].astype(int)
        df["label_name"] = label.map({0: "entailment", 1: "not_entailment"})
        if df["label_name"].isna().any():
            raise ValueError(f"Unexpected QNLI labels: {sorted(label.unique())}")
        df["sample_id"] = [f"qnli_{split}_{i}" for i in range(len(df))]
        df["president"] = ""
        df["title"] = ""
        df["date"] = ""
        df["group"] = "qnli"
        df["sample_id"] = df["sample_id"].astype(str)
        out[split] = df[
            ["sample_id", "question", "sentence", "label", "label_name", "group"]
        ].rename(columns={"sentence": "sentence"})

    out["train"].to_csv(PROCESSED_DIR / "qnli_train.csv", index=False, encoding="utf-8")
    out["validation"].to_csv(
        PROCESSED_DIR / "qnli_validation.csv", index=False, encoding="utf-8"
    )
    return out


def qevasion_unified(df: pd.DataFrame) -> pd.DataFrame:
    """Map QEvasion to the unified text_a / text_b / label interface."""
    return pd.DataFrame(
        {
            "sample_id": df["sample_id"].astype(str),
            "text_a": df["question"],
            "text_b": df["interview_answer"],
            "label": df["clarity_label"],
            "label_id": df["clarity_label"].map(
                {name: i for i, name in enumerate(CLARITY_LABELS)}
            ),
            "group": df["group"],
            "source": "qevasion",
        }
    )


def qnli_unified(df: pd.DataFrame) -> pd.DataFrame:
    """Map QNLI to the unified interface. Keep its native binary label."""
    return pd.DataFrame(
        {
            "sample_id": df["sample_id"].astype(str),
            "text_a": df["question"],
            "text_b": df["sentence"],
            "label": df["label_name"],
            "label_id": df["label"].astype(int),
            "group": df["group"],
            "source": "qnli",
        }
    )


def grouped_train_dev(
    df: pd.DataFrame, dev_size: float = 0.15, seed: int = SEED
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Split off a dev set without putting the same interview on both sides."""
    from sklearn.model_selection import GroupShuffleSplit

    splitter = GroupShuffleSplit(n_splits=1, test_size=dev_size, random_state=seed)
    train_idx, dev_idx = next(splitter.split(df, groups=df["group"]))
    train_idx = np.sort(train_idx)
    dev_idx = np.sort(dev_idx)
    return df.iloc[train_idx].copy(), df.iloc[dev_idx].copy()


def label_mapping_table() -> pd.DataFrame:
    rows = []
    for name in CLARITY_LABELS:
        rows.append({"dataset": "QEvasion", "raw_label": name, "unified_label": name})
    rows.append({"dataset": "QNLI", "raw_label": "entailment", "unified_label": "Clear Reply"})
    rows.append(
        {"dataset": "QNLI", "raw_label": "not_entailment", "unified_label": "Clear Non-Reply"}
    )
    return pd.DataFrame(rows)
