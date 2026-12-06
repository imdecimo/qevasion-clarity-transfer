from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

from src.data import label_mapping_table, load_qevasion, load_qnli
from src.utils import (
    CLARITY_LABELS,
    FIG_DIR,
    METRIC_DIR,
    PROCESSED_DIR,
    Tee,
    save_json,
    timestamp,
)

plt.rcParams.update(
    {
        "figure.dpi": 180,
        "savefig.dpi": 180,
        "font.size": 9,
        "axes.spines.top": False,
        "axes.spines.right": False,
        "axes.grid": True,
        "grid.alpha": 0.25,
        "grid.linestyle": "--",
    }
)


def char_len(series: pd.Series) -> pd.Series:
    return series.fillna("").astype(str).str.len()


def describe_split(name: str, df: pd.DataFrame, q_col: str, a_col: str) -> dict:
    q_len = char_len(df[q_col])
    a_len = char_len(df[a_col])
    return {
        "split": name,
        "n": int(len(df)),
        "missing_question": int((q_len == 0).sum()),
        "missing_answer": int((a_len == 0).sum()),
        "avg_question_len": float(q_len.mean()),
        "median_question_len": float(q_len.median()),
        "avg_answer_len": float(a_len.mean()),
        "median_answer_len": float(a_len.median()),
        "p95_answer_len": float(a_len.quantile(0.95)),
    }


def plot_label_distribution(qev_train: pd.DataFrame, qnli_train: pd.DataFrame) -> None:
    fig, axes = plt.subplots(1, 2, figsize=(7.6, 3.0))
    counts = qev_train["clarity_label"].value_counts().reindex(CLARITY_LABELS)
    colors = ["#2f6f9f", "#d9a441", "#b54a4a"]
    axes[0].bar(range(len(counts)), counts.values, color=colors)
    axes[0].set_xticks(range(len(counts)))
    axes[0].set_xticklabels(["Clear\nReply", "Ambivalent\nReply", "Clear\nNon-Reply"], fontsize=8)
    axes[0].set_ylabel("Count")
    axes[0].set_title("QEvasion clarity labels (train)", fontsize=9)
    for i, v in enumerate(counts.values):
        axes[0].text(i, v + max(counts.values) * 0.02, str(v), ha="center", fontsize=8)

    qnli_counts = qnli_train["label_name"].value_counts().reindex(
        ["entailment", "not_entailment"]
    )
    axes[1].bar(range(len(qnli_counts)), qnli_counts.values, color=["#2f6f9f", "#b54a4a"])
    axes[1].set_xticks(range(len(qnli_counts)))
    axes[1].set_xticklabels(["entailment", "not_entailment"], fontsize=8)
    axes[1].set_ylabel("Count")
    axes[1].set_title("QNLI labels (train)", fontsize=9)
    for i, v in enumerate(qnli_counts.values):
        axes[1].text(i, v + max(qnli_counts.values) * 0.02, f"{v:,}", ha="center", fontsize=8)

    fig.tight_layout()
    fig.savefig(FIG_DIR / "fig1_label_distribution.png", bbox_inches="tight")
    plt.close(fig)


def plot_length_by_clarity(qev_train: pd.DataFrame) -> None:
    answer_len = char_len(qev_train["interview_answer"])
    question_len = char_len(qev_train["question"])
    fig, axes = plt.subplots(1, 2, figsize=(7.6, 3.2))
    for ax, lengths, title in [
        (axes[0], answer_len, "Answer length"),
        (axes[1], question_len, "Question length"),
    ]:
        data = [lengths[qev_train["clarity_label"] == lab].values for lab in CLARITY_LABELS]
        bp = ax.boxplot(
            data,
            tick_labels=["Clear\nReply", "Ambivalent\nReply", "Clear\nNon-Reply"],
            patch_artist=True,
            showfliers=False,
            widths=0.55,
        )
        for patch, color in zip(bp["boxes"], ["#2f6f9f", "#d9a441", "#b54a4a"]):
            patch.set_facecolor(color)
            patch.set_alpha(0.75)
        ax.set_title(f"{title} by clarity label", fontsize=9)
        ax.set_ylabel("Characters")
        ax.tick_params(axis="x", labelsize=7)
    fig.tight_layout()
    fig.savefig(FIG_DIR / "fig2_length_by_clarity.png", bbox_inches="tight")
    plt.close(fig)


def plot_president_distribution(qev_train: pd.DataFrame) -> None:
    counts = qev_train["president"].value_counts().head(12)
    fig, ax = plt.subplots(figsize=(6.8, 3.2))
    ax.barh(range(len(counts)), counts.values, color="#2f6f9f")
    ax.set_yticks(range(len(counts)))
    ax.set_yticklabels([p if p else "(empty)" for p in counts.index], fontsize=7)
    ax.invert_yaxis()
    ax.set_xlabel("QA pairs")
    ax.set_title("Top presidents in QEvasion train", fontsize=9)
    fig.tight_layout()
    fig.savefig(FIG_DIR / "fig3_president_distribution.png", bbox_inches="tight")
    plt.close(fig)


def plot_evasion_distribution(qev_train: pd.DataFrame) -> None:
    counts = qev_train["evasion_label"].value_counts()
    fig, ax = plt.subplots(figsize=(7.2, 3.4))
    ax.bar(range(len(counts)), counts.values, color="#5b8c5a")
    ax.set_xticks(range(len(counts)))
    ax.set_xticklabels(counts.index, rotation=30, ha="right", fontsize=7)
    ax.set_ylabel("Count")
    ax.set_title("Fine-grained evasion labels (QEvasion train)", fontsize=9)
    fig.tight_layout()
    fig.savefig(FIG_DIR / "fig4_evasion_distribution.png", bbox_inches="tight")
    plt.close(fig)


def main() -> None:
    with Tee(Path("outputs/logs/eda.log")):
        print(f"[{timestamp()}] EDA")
        qev = load_qevasion()
        qnli = load_qnli()
        train, test = qev["train"], qev["test"]
        qnli_train, qnli_val = qnli["train"], qnli["validation"]

        stats = [
            describe_split("QEvasion train", train, "question", "interview_answer"),
            describe_split("QEvasion test", test, "question", "interview_answer"),
            describe_split("QNLI train", qnli_train, "question", "sentence"),
            describe_split("QNLI validation", qnli_val, "question", "sentence"),
        ]
        pd.DataFrame(stats).to_csv(METRIC_DIR / "table1_data_stats.csv", index=False)
        save_json(stats, METRIC_DIR / "table1_data_stats.json")

        label_counts = (
            train["clarity_label"]
            .value_counts()
            .reindex(CLARITY_LABELS)
            .rename_axis("label")
            .reset_index(name="count")
        )
        label_counts["ratio"] = label_counts["count"] / label_counts["count"].sum()
        label_counts.to_csv(METRIC_DIR / "label_distribution.csv", index=False)

        evasion_counts = train["evasion_label"].value_counts().reset_index()
        evasion_counts.columns = ["evasion_label", "count"]
        evasion_counts.to_csv(METRIC_DIR / "evasion_distribution.csv", index=False)

        cross = pd.crosstab(train["clarity_label"], train["evasion_label"])
        cross.to_csv(METRIC_DIR / "clarity_evasion_crosstab.csv", encoding="utf-8")

        train_titles = set(train["title"]) - {""}
        test_titles = set(test["title"]) - {""}
        shared_titles = train_titles & test_titles
        leaked_rows = int(test["title"].isin(shared_titles).sum()) if shared_titles else 0

        train_pres = set(train["president"]) - {""}
        test_pres = set(test["president"]) - {""}
        shared_pres = train_pres & test_pres
        leaked_pres_rows = int(test["president"].isin(shared_pres).sum()) if shared_pres else 0

        dup = train.merge(
            test,
            on=["question", "interview_answer"],
            how="inner",
            suffixes=("_train", "_test"),
        )

        leakage = {
            "train_titles": len(train_titles),
            "test_titles": len(test_titles),
            "shared_titles": len(shared_titles),
            "shared_title_examples": sorted(shared_titles)[:10],
            "test_rows_with_seen_title": leaked_rows,
            "test_rows_with_seen_title_ratio": leaked_rows / len(test),
            "shared_presidents": len(shared_pres),
            "shared_president_examples": sorted(shared_pres)[:10],
            "test_rows_with_seen_president_ratio": leaked_pres_rows / len(test),
            "exact_duplicate_qa_pairs": int(len(dup)),
        }
        save_json(leakage, METRIC_DIR / "leakage_check.json")

        mapping = label_mapping_table()
        mapping.to_csv(METRIC_DIR / "label_mapping.csv", index=False, encoding="utf-8")

        plot_label_distribution(train, qnli_train)
        plot_length_by_clarity(train)
        plot_president_distribution(train)
        plot_evasion_distribution(train)

        print(pd.DataFrame(stats).to_string(index=False))
        print("\nclarity distribution\n", label_counts.to_string(index=False))
        print("\nleakage\n", leakage)
        print(f"\nfigures written to {FIG_DIR}")
        print(f"[{timestamp()}] EDA done")


if __name__ == "__main__":
    main()
