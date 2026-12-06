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
)
from src.data import load_qevasion, load_qnli, qevasion_unified, qnli_unified
from src.embed import encode_frame, pair_features
from src.evaluate import evaluate_predictions, results_table
from src.utils import (
    CLARITY_LABELS,
    METRIC_DIR,
    MODEL_DIR,
    QNLI_LABELS,
    Tee,
    load_json,
    save_json,
    set_seed,
    timestamp,
)

# QNLI has no Ambivalent class: merge it into non-entailment for direct transfer.
COLLAPSE_MAP = {
    "Clear Reply": "entailment",
    "Ambivalent Reply": "not_entailment",
    "Clear Non-Reply": "not_entailment",
}


def collapse_predictions(pred: np.ndarray) -> np.ndarray:
    return np.array([COLLAPSE_MAP[p] for p in pred])


def main() -> None:
    set_seed()
    with Tee(Path("outputs/logs/transfer.log")):
        print(f"[{timestamp()}] transfer QEvasion -> QNLI")
        qev = load_qevasion()
        qnli = load_qnli()
        src_train = qevasion_unified(qev["train"])
        src_test = qevasion_unified(qev["test"])
        tgt_train = qnli_unified(qnli["train"])
        tgt_test = qnli_unified(qnli["validation"])

        source_summary = load_json(METRIC_DIR / "qevasion_summary.json")
        tfidf_C = float(source_summary["best_tfidf"]["C"])
        st_C = float(source_summary["best_st_lr"]["C"])
        ngram = tuple(source_summary["best_tfidf"]["ngram_range"])
        print(f"using source-tuned params: TF-IDF C={tfidf_C}, ngram={ngram}; ST C={st_C}")

        results = []
        table_rows = []

        # Source reference row
        best_source = max(source_summary["results"], key=lambda r: r["macro_f1"])
        source_display = {
            "qevasion_tfidf_lr": "TF-IDF+LR",
            "qevasion_st_lr": "MiniLM+LR",
            "qevasion_majority": "多数类",
        }.get(best_source["name"], best_source["name"])
        table_rows.append(
            {
                "setting": f"原任务基线（{source_display}）",
                "accuracy": best_source["accuracy"],
                "macro_f1": best_source["macro_f1"],
                "note": "QEvasion test，三分类",
            }
        )

        # Target majority baseline
        maj = fit_majority(tgt_train)
        maj_pred = predict_majority(maj, tgt_test)
        maj_res = evaluate_predictions(
            tgt_test["label"].values,
            maj_pred,
            QNLI_LABELS,
            "qnli_majority",
            ids=tgt_test["sample_id"],
            texts=tgt_test[["text_a", "text_b"]],
        )
        results.append(maj_res)
        table_rows.append(
            {
                "setting": "迁移数据基线（多数类）",
                "accuracy": maj_res["accuracy"],
                "macro_f1": maj_res["macro_f1"],
                "note": "QNLI validation，二分类",
            }
        )

        # ---------- TF-IDF ----------
        tfidf_src = fit_tfidf_lr(src_train, C=tfidf_C, ngram_range=ngram)
        raw_pred = tfidf_src.predict(tgt_test)
        direct_pred = collapse_predictions(raw_pred)
        direct_proba_raw = align_proba(
            tfidf_src.classifier, tfidf_src.predict_proba(tgt_test), CLARITY_LABELS
        )
        direct_proba = np.column_stack(
            [
                direct_proba_raw[:, CLARITY_LABELS.index("Clear Reply")],
                direct_proba_raw[:, CLARITY_LABELS.index("Ambivalent Reply")]
                + direct_proba_raw[:, CLARITY_LABELS.index("Clear Non-Reply")],
            ]
        )
        direct_res = evaluate_predictions(
            tgt_test["label"].values,
            direct_pred,
            QNLI_LABELS,
            "qnli_direct_tfidf",
            proba=direct_proba,
            ids=tgt_test["sample_id"],
            texts=tgt_test[["text_a", "text_b"]],
        )
        results.append(direct_res)
        table_rows.append(
            {
                "setting": "直接迁移（TF-IDF+LR）",
                "accuracy": direct_res["accuracy"],
                "macro_f1": direct_res["macro_f1"],
                "note": "源任务三分类，Ambivalent 合并进 not_entailment",
            }
        )

        tfidf_tgt = fit_tfidf_lr(tgt_train, C=tfidf_C, ngram_range=ngram)
        adapted_pred = tfidf_tgt.predict(tgt_test)
        adapted_proba = align_proba(
            tfidf_tgt.classifier, tfidf_tgt.predict_proba(tgt_test), QNLI_LABELS
        )
        adapted_res = evaluate_predictions(
            tgt_test["label"].values,
            adapted_pred,
            QNLI_LABELS,
            "qnli_adapted_tfidf",
            proba=adapted_proba,
            ids=tgt_test["sample_id"],
            texts=tgt_test[["text_a", "text_b"]],
        )
        results.append(adapted_res)
        table_rows.append(
            {
                "setting": "适配后训练（TF-IDF+LR）",
                "accuracy": adapted_res["accuracy"],
                "macro_f1": adapted_res["macro_f1"],
                "note": "QNLI 训练集重训二分类头",
            }
        )
        joblib.dump(tfidf_tgt, MODEL_DIR / "qnli_tfidf_lr.joblib")

        # ---------- Sentence-Transformer ----------
        src_emb = pair_features(*encode_frame(src_train, tag="qevasion_train"))
        tgt_train_emb = pair_features(*encode_frame(tgt_train, tag="qnli_train"))
        tgt_test_emb = pair_features(*encode_frame(tgt_test, tag="qnli_validation"))

        st_src = fit_lr(src_emb, src_train["label"].values, C=st_C)
        raw_pred = st_src.predict(tgt_test_emb)
        direct_pred = collapse_predictions(raw_pred)
        direct_proba_raw = align_proba(st_src, st_src.predict_proba(tgt_test_emb), CLARITY_LABELS)
        direct_proba = np.column_stack(
            [
                direct_proba_raw[:, CLARITY_LABELS.index("Clear Reply")],
                direct_proba_raw[:, CLARITY_LABELS.index("Ambivalent Reply")]
                + direct_proba_raw[:, CLARITY_LABELS.index("Clear Non-Reply")],
            ]
        )
        direct_res = evaluate_predictions(
            tgt_test["label"].values,
            direct_pred,
            QNLI_LABELS,
            "qnli_direct_st_lr",
            proba=direct_proba,
            ids=tgt_test["sample_id"],
            texts=tgt_test[["text_a", "text_b"]],
        )
        results.append(direct_res)
        table_rows.append(
            {
                "setting": "直接迁移（ST+LR）",
                "accuracy": direct_res["accuracy"],
                "macro_f1": direct_res["macro_f1"],
                "note": "冻结句向量，源任务分类器直接使用",
            }
        )

        st_tgt = fit_lr(tgt_train_emb, tgt_train["label"].values, C=st_C)
        adapted_pred = st_tgt.predict(tgt_test_emb)
        adapted_proba = align_proba(st_tgt, st_tgt.predict_proba(tgt_test_emb), QNLI_LABELS)
        adapted_res = evaluate_predictions(
            tgt_test["label"].values,
            adapted_pred,
            QNLI_LABELS,
            "qnli_adapted_st_lr",
            proba=adapted_proba,
            ids=tgt_test["sample_id"],
            texts=tgt_test[["text_a", "text_b"]],
        )
        results.append(adapted_res)
        table_rows.append(
            {
                "setting": "适配后训练（ST+LR）",
                "accuracy": adapted_res["accuracy"],
                "macro_f1": adapted_res["macro_f1"],
                "note": "冻结句向量，QNLI 二分类头重训",
            }
        )
        joblib.dump(st_tgt, MODEL_DIR / "qnli_st_lr.joblib")

        pd.DataFrame(table_rows).to_csv(METRIC_DIR / "table7_transfer.csv", index=False)
        pd.DataFrame(results_table(results)).to_csv(
            METRIC_DIR / "transfer_overall.csv", index=False
        )
        save_json(
            {
                "collapse_map": COLLAPSE_MAP,
                "source_task": "QEvasion clarity (3 classes)",
                "target_task": "QNLI entailment (2 classes)",
                "source_tuned_params": {
                    "tfidf_C": tfidf_C,
                    "tfidf_ngram": list(ngram),
                    "st_C": st_C,
                },
                "results": results,
            },
            METRIC_DIR / "transfer_summary.json",
        )

        print("\nTransfer results")
        print(pd.DataFrame(table_rows).to_string(index=False))
        print(f"[{timestamp()}] transfer done")


if __name__ == "__main__":
    main()
