from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import joblib
import numpy as np
import pandas as pd

from src.baselines import (
    align_proba,
    fit_lr,
    fit_majority,
    fit_tfidf_lr,
    predict_majority,
    tune_lr,
    tune_tfidf,
)
from src.data import grouped_train_dev, load_qevasion, qevasion_unified
from src.embed import encode_frame, pair_features
from src.evaluate import evaluate_predictions, results_table
from src.utils import (
    CLARITY_LABELS,
    METRIC_DIR,
    MODEL_DIR,
    Tee,
    load_json,
    save_json,
    set_seed,
    timestamp,
)


def main() -> None:
    set_seed()
    with Tee(Path("outputs/logs/baselines.log")):
        print(f"[{timestamp()}] QEvasion baselines")
        qev = load_qevasion()
        train = qevasion_unified(qev["train"])
        test = qevasion_unified(qev["test"])
        train_dev, dev = grouped_train_dev(train, dev_size=0.15)

        print(f"train={len(train_dev)} dev={len(dev)} test={len(test)}")
        print("dev groups:", dev["group"].nunique(), "train groups:", train_dev["group"].nunique())

        results = []

        # 1) Majority class baseline
        maj = fit_majority(train_dev)
        maj_pred = predict_majority(maj, test)
        results.append(
            evaluate_predictions(
                test["label"].values,
                maj_pred,
                CLARITY_LABELS,
                "qevasion_majority",
                ids=test["sample_id"],
                texts=test[["text_a", "text_b"]],
            )
        )

        # 2) TF-IDF + Logistic Regression
        best_C, best_ngram, dev_f1 = tune_tfidf(train_dev, dev)
        print(f"TF-IDF best: C={best_C}, ngram={best_ngram}, dev macro-F1={dev_f1:.4f}")
        tfidf = fit_tfidf_lr(train, C=best_C, ngram_range=best_ngram)
        tfidf_pred = tfidf.predict(test)
        tfidf_proba = align_proba(
            tfidf.classifier, tfidf.predict_proba(test), CLARITY_LABELS
        )
        results.append(
            evaluate_predictions(
                test["label"].values,
                tfidf_pred,
                CLARITY_LABELS,
                "qevasion_tfidf_lr",
                proba=tfidf_proba,
                ids=test["sample_id"],
                texts=test[["text_a", "text_b"]],
            )
        )
        joblib.dump(tfidf, MODEL_DIR / "qevasion_tfidf_lr.joblib")

        # 3) Sentence-Transformer + Logistic Regression
        emb_train = pair_features(*encode_frame(train, tag="qevasion_train"))
        emb_test = pair_features(*encode_frame(test, tag="qevasion_test"))
        id_to_pos = {sid: i for i, sid in enumerate(train["sample_id"])}
        emb_train_dev = emb_train[[id_to_pos[s] for s in train_dev["sample_id"]]]
        emb_dev = emb_train[[id_to_pos[s] for s in dev["sample_id"]]]
        assert len(emb_train_dev) == len(train_dev)
        assert len(emb_dev) == len(dev)

        best_C_st, dev_f1_st = tune_lr(
            emb_train_dev, train_dev["label"].values, emb_dev, dev["label"].values
        )
        print(f"ST+LR best: C={best_C_st}, dev macro-F1={dev_f1_st:.4f}")
        st_clf = fit_lr(emb_train, train["label"].values, C=best_C_st)
        st_pred = st_clf.predict(emb_test)
        st_proba = align_proba(st_clf, st_clf.predict_proba(emb_test), CLARITY_LABELS)
        results.append(
            evaluate_predictions(
                test["label"].values,
                st_pred,
                CLARITY_LABELS,
                "qevasion_st_lr",
                proba=st_proba,
                ids=test["sample_id"],
                texts=test[["text_a", "text_b"]],
            )
        )
        joblib.dump(st_clf, MODEL_DIR / "qevasion_st_lr.joblib")

        summary = results_table(results)
        summary.to_csv(METRIC_DIR / "table3_qevasion_overall.csv", index=False)
        save_json(
            {
                "best_tfidf": {"C": best_C, "ngram_range": list(best_ngram), "dev_macro_f1": dev_f1},
                "best_st_lr": {
                    "C": best_C_st,
                    "dev_macro_f1": dev_f1_st,
                    "model": "sentence-transformers/all-MiniLM-L6-v2",
                },
                "results": results,
            },
            METRIC_DIR / "qevasion_summary.json",
        )

        # Class-level table for the best model
        best = max(results, key=lambda r: r["macro_f1"])
        rows = []
        for label in CLARITY_LABELS:
            row = best["per_class"][label]
            rows.append({"model": best["name"], "label": label, **row})
        pd.DataFrame(rows).to_csv(
            METRIC_DIR / "table4_best_class_level.csv", index=False
        )

        print("\nOverall")
        print(summary.to_string(index=False))
        print(f"\nbest model: {best['name']} (macro-F1={best['macro_f1']:.4f})")
        print(summary.to_string(index=False))
        print(f"[{timestamp()}] baselines done")


if __name__ == "__main__":
    main()
