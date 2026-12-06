from __future__ import annotations

from pathlib import Path
from typing import Iterable, Sequence

import numpy as np
import pandas as pd
from sklearn.metrics import (
    accuracy_score,
    classification_report,
    confusion_matrix,
    f1_score,
    precision_recall_fscore_support,
)

from .utils import FIG_DIR, METRIC_DIR, PRED_DIR, save_json


def macro_f1(y_true, y_pred) -> float:
    return float(f1_score(y_true, y_pred, average="macro", zero_division=0))


def _to_builtin(value):
    if isinstance(value, (np.integer,)):
        return int(value)
    if isinstance(value, (np.floating,)):
        return float(value)
    if isinstance(value, (np.ndarray,)):
        return value.tolist()
    return value


def evaluate_predictions(
    y_true: Sequence[str],
    y_pred: Sequence[str],
    labels: Sequence[str],
    name: str,
    proba: np.ndarray | None = None,
    ids: Sequence[str] | None = None,
    texts: pd.DataFrame | None = None,
) -> dict:
    """Compute the course metrics, save JSON/CSV, and return a dict."""
    y_true = list(y_true)
    y_pred = list(y_pred)
    labels = list(labels)

    report = classification_report(
        y_true, y_pred, labels=labels, output_dict=True, zero_division=0
    )
    cm = confusion_matrix(y_true, y_pred, labels=labels)
    macro_p, macro_r, macro_f1, _ = precision_recall_fscore_support(
        y_true, y_pred, labels=labels, average="macro", zero_division=0
    )
    weighted_f1 = f1_score(y_true, y_pred, labels=labels, average="weighted", zero_division=0)

    per_class = {}
    for label in labels:
        row = report.get(label, {})
        per_class[label] = {
            "precision": float(row.get("precision", 0.0)),
            "recall": float(row.get("recall", 0.0)),
            "f1": float(row.get("f1-score", 0.0)),
            "support": int(row.get("support", 0)),
        }

    result = {
        "name": name,
        "n": len(y_true),
        "labels": labels,
        "accuracy": float(accuracy_score(y_true, y_pred)),
        "macro_precision": float(macro_p),
        "macro_recall": float(macro_r),
        "macro_f1": float(macro_f1),
        "weighted_f1": float(weighted_f1),
        "per_class": per_class,
        "confusion_matrix": cm.tolist(),
    }

    save_json(result, METRIC_DIR / f"{name}.json")
    pd.DataFrame(cm, index=labels, columns=labels).to_csv(
        METRIC_DIR / f"{name}_confusion.csv", encoding="utf-8"
    )

    if ids is not None:
        pred_df = pd.DataFrame(
            {
                "sample_id": list(ids),
                "gold": y_true,
                "pred": y_pred,
            }
        )
        if texts is not None:
            for col in ("text_a", "text_b"):
                if col in texts.columns:
                    pred_df[col] = texts[col].values
        if proba is not None:
            for i, label in enumerate(labels):
                pred_df[f"p_{label}"] = proba[:, i]
        pred_df.to_csv(PRED_DIR / f"{name}_predictions.csv", index=False, encoding="utf-8")

    plot_confusion_matrix(cm, labels, name)
    return result


def plot_confusion_matrix(
    cm: np.ndarray, labels: Sequence[str], name: str, normalize: bool = False
) -> Path:
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    labels = list(labels)
    matrix = cm.astype(float)
    if normalize:
        row_sums = matrix.sum(axis=1, keepdims=True)
        matrix = np.divide(matrix, row_sums, out=np.zeros_like(matrix), where=row_sums != 0)

    fig, ax = plt.subplots(figsize=(5.2, 4.4), dpi=180)
    im = ax.imshow(matrix, cmap="Blues")
    ax.set_xticks(range(len(labels)))
    ax.set_yticks(range(len(labels)))
    ax.set_xticklabels(labels, rotation=20, ha="right", fontsize=8)
    ax.set_yticklabels(labels, fontsize=8)
    ax.set_xlabel("Predicted", fontsize=9)
    ax.set_ylabel("Gold", fontsize=9)
    title_map = {
        "qevasion_tfidf_lr": "QEvasion TF-IDF + LR",
        "qevasion_st_lr": "QEvasion MiniLM + LR",
        "qnli_direct_tfidf": "QNLI Direct (TF-IDF)",
        "qnli_adapted_tfidf": "QNLI Adapted (TF-IDF)",
        "qnli_direct_st_lr": "QNLI Direct (MiniLM)",
        "qnli_adapted_st_lr": "QNLI Adapted (MiniLM)",
    }
    ax.set_title(title_map.get(name, name.replace("_", " ").title()), fontsize=10)
    for i in range(len(labels)):
        for j in range(len(labels)):
            value = matrix[i, j]
            text = f"{value:.2f}" if normalize else f"{int(value)}"
            color = "white" if value > matrix.max() * 0.55 else "black"
            ax.text(j, i, text, ha="center", va="center", fontsize=8, color=color)
    fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
    fig.tight_layout()
    path = FIG_DIR / f"confusion_{name}.png"
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)
    return path


def results_table(results: Iterable[dict]) -> pd.DataFrame:
    rows = []
    for r in results:
        rows.append(
            {
                "model": r["name"],
                "n": r["n"],
                "accuracy": r["accuracy"],
                "macro_p": r["macro_precision"],
                "macro_r": r["macro_recall"],
                "macro_f1": r["macro_f1"],
                "weighted_f1": r["weighted_f1"],
            }
        )
    return pd.DataFrame(rows)
