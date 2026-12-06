from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from src.data import load_qevasion, load_qnli
from src.embed import DEFAULT_MODEL, get_device, get_model
from src.utils import PROCESSED_DIR, Tee, run_meta, save_json, timestamp


def main() -> None:
    with Tee(Path("outputs/logs/download.log")):
        print(f"[{timestamp()}] downloading datasets")
        qev = load_qevasion()
        qnli = load_qnli()

        for name, df in [
            ("QEvasion train", qev["train"]),
            ("QEvasion test", qev["test"]),
            ("QNLI train", qnli["train"]),
            ("QNLI validation", qnli["validation"]),
        ]:
            print(f"\n=== {name}: {len(df)} rows")
            if "clarity_label" in df.columns:
                print(df["clarity_label"].value_counts().to_string())
            if "label_name" in df.columns:
                print(df["label_name"].value_counts().to_string())
            print(
                "missing question/answer:",
                int((df["question"].str.len() == 0).sum()),
                int(
                    (
                        (df.get("interview_answer", df.get("sentence", "")).astype(str).str.len())
                        == 0
                    ).sum()
                ),
            )

        print(f"\n[model] {DEFAULT_MODEL} on {get_device()}")
        get_model(DEFAULT_MODEL)
        print("[model] ready")

        meta = run_meta()
        meta["processed_files"] = sorted(p.name for p in PROCESSED_DIR.glob("*.csv"))
        save_json(meta, Path("outputs/metrics/run_meta.json"))
        print(f"[{timestamp()}] done")


if __name__ == "__main__":
    main()
