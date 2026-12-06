from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from sklearn.metrics import accuracy_score, f1_score
from sklearn.model_selection import train_test_split

from src.baselines import fit_lr, fit_tfidf_lr
from src.data import load_qnli, qnli_unified
from src.embed import encode_frame, pair_features
from src.utils import (
    FIG_DIR,
    METRIC_DIR,
    QNLI_LABELS,
    Tee,
    load_json,
    save_json,
    set_seed,
    timestamp,
)

FRACTIONS = [0.1, 0.3, 1.0]
SEEDS = [42, 43, 44]


def simple_metrics(y_true, y_pred) -> dict:
    return {
        "accuracy": float(accuracy_score(y_true, y_pred)),
        "macro_f1": float(f1_score(y_true, y_pred, average="macro", zero_division=0)),
        "f1_entailment": float(
            f1_score(y_true, y_pred, pos_label="entailment", average="binary", zero_division=0)
        ),
        "f1_not_entailment": float(
            f1_score(y_true, y_pred, pos_label="not_entailment", average="binary", zero_division=0)
        ),
    }


def subsample(train_df: pd.DataFrame, fraction: float, seed: int) -> pd.DataFrame:
    if fraction >= 1.0:
        return train_df
    idx = np.arange(len(train_df))
    take, _ = train_test_split(
        idx,
        train_size=fraction,
        random_state=seed,
        stratify=train_df["label"].values,
    )
    return train_df.iloc[np.sort(take)].copy()


def main() -> None:
    set_seed()
    with Tee(Path("outputs/logs/efficiency.log")):
        print(f"[{timestamp()}] data efficiency on QNLI")
        qnli = load_qnli()
        train = qnli_unified(qnli["train"])
        test = qnli_unified(qnli["validation"])

        transfer = load_json(METRIC_DIR / "transfer_summary.json")
        tfidf_C = float(transfer["source_tuned_params"]["tfidf_C"])
        st_C = float(transfer["source_tuned_params"]["st_C"])
        ngram = tuple(transfer["source_tuned_params"]["tfidf_ngram"])

        train_emb = pair_features(*encode_frame(train, tag="qnli_train"))
        test_emb = pair_features(*encode_frame(test, tag="qnli_validation"))
        id_to_pos = {sid: i for i, sid in enumerate(train["sample_id"])}

        runs = []
        for model_name in ("tfidf_lr", "st_lr"):
            for fraction in FRACTIONS:
                for seed in SEEDS:
                    subset = subsample(train, fraction, seed)
                    if model_name == "tfidf_lr":
                        model = fit_tfidf_lr(subset, C=tfidf_C, ngram_range=ngram)
                        pred = model.predict(test)
                    else:
                        X_sub = train_emb[[id_to_pos[s] for s in subset["sample_id"]]]
                        model = fit_lr(X_sub, subset["label"].values, C=st_C)
                        pred = model.predict(test_emb)
                    metrics = simple_metrics(test["label"].values, pred)
                    runs.append(
                        {
                            "model": model_name,
                            "fraction": fraction,
                            "train_size": len(subset),
                            "seed": seed,
                            **metrics,
                        }
                    )
                    print(
                        f"{model_name} {fraction:.0%} seed={seed} "
                        f"n={len(subset)} acc={metrics['accuracy']:.4f} "
                        f"macro-F1={metrics['macro_f1']:.4f}"
                    )

        runs_df = pd.DataFrame(runs)
        runs_df.to_csv(METRIC_DIR / "efficiency_runs.csv", index=False)

        summary = (
            runs_df.groupby(["model", "fraction", "train_size"])
            .agg(
                accuracy_mean=("accuracy", "mean"),
                accuracy_std=("accuracy", "std"),
                macro_f1_mean=("macro_f1", "mean"),
                macro_f1_std=("macro_f1", "std"),
                f1_entailment_mean=("f1_entailment", "mean"),
                f1_not_entailment_mean=("f1_not_entailment", "mean"),
            )
            .reset_index()
        )
        summary.to_csv(METRIC_DIR / "efficiency_summary.csv", index=False)
        save_json(
            {
                "fractions": FRACTIONS,
                "seeds": SEEDS,
                "model_params": {"tfidf_C": tfidf_C, "tfidf_ngram": list(ngram), "st_C": st_C},
                "summary": summary.to_dict(orient="records"),
            },
            METRIC_DIR / "efficiency_summary.json",
        )

        fig, ax = plt.subplots(figsize=(5.6, 3.4))
        for model_name, color, label in [
            ("tfidf_lr", "#2f6f9f", "TF-IDF + LR"),
            ("st_lr", "#b54a4a", "MiniLM + LR"),
        ]:
            sub = summary[summary["model"] == model_name].sort_values("fraction")
            ax.errorbar(
                sub["fraction"] * 100,
                sub["macro_f1_mean"],
                yerr=sub["macro_f1_std"].fillna(0),
                marker="o",
                capsize=3,
                color=color,
                label=label,
            )
        ax.set_xlabel("Labeled training data (%)")
        ax.set_ylabel("Macro-F1 on QNLI validation")
        ax.set_xticks([10, 30, 100])
        lo = summary["macro_f1_mean"].min()
        hi = summary["macro_f1_mean"].max()
        ax.set_ylim(max(0.0, lo - 0.08), min(1.0, hi + 0.05))
        ax.legend(frameon=False, fontsize=8)
        ax.set_title("Data efficiency of cross-scene transfer", fontsize=9)
        fig.tight_layout()
        fig.savefig(FIG_DIR / "fig5_data_efficiency.png", bbox_inches="tight")
        plt.close(fig)

        print("\nSummary")
        print(summary.to_string(index=False))
        print(f"[{timestamp()}] efficiency done")


if __name__ == "__main__":
    main()
