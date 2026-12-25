from __future__ import annotations

import hashlib
import json
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
DATA_PATH = ROOT / "data" / "adf_fp.csv"
MANIFEST_PATH = ROOT / "data" / "manifest.json"
EDA_SUMMARY_PATH = ROOT / "results" / "eda_summary.json"


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def main() -> None:
    df = pd.read_csv(DATA_PATH, keep_default_na=False)
    checksum = sha256_file(DATA_PATH)
    size_bytes = DATA_PATH.stat().st_size

    # Parse timestamps for chronological range & ordering audit
    ts_parsed = pd.to_datetime(df["Timestamp"], format="%m/%d/%Y %H:%M", errors="coerce")
    exact_duplicates = int(df.duplicated().sum())
    missing_cells = int((df == "").sum().sum())

    # Check direct label-feature leakage correlation on binary indicators
    binary_cols = [
        "Registry_Modified",
        "Log_Cleared",
        "Timestomped",
        "Encoded_Payload",
        "Encrypted_Channel",
    ]
    leakage_audit = {}
    y = df["Uses_Anti_Forensics"].astype(int)
    for col in binary_cols:
        x = df[col].astype(int)
        p_y1_given_x1 = float(y[x == 1].mean()) if (x == 1).any() else 0.0
        p_y1_given_x0 = float(y[x == 0].mean()) if (x == 0).any() else 0.0
        leakage_audit[col] = {
            "count_1": int((x == 1).sum()),
            "P(Uses_AF=1 | col=1)": round(p_y1_given_x1, 4),
            "P(Uses_AF=1 | col=0)": round(p_y1_given_x0, 4),
        }

    manifest = {
        "dataset_file": "data/adf_fp.csv",
        "source_note": "User-supplied Anti-Forensics / Digital Forensics event log dataset (adf_fp.csv); course rubric: No mandatory dataset.",
        "license_and_terms": "Academic/coursework experimental evaluation only (local snapshot verified by SHA-256).",
        "recorded_utc": datetime.now(timezone.utc).isoformat(),
        "file_size_bytes": size_bytes,
        "sha256_checksum": checksum,
        "num_rows": int(len(df)),
        "num_columns": int(df.shape[1]),
        "columns": list(df.columns),
        "exact_duplicate_rows": exact_duplicates,
        "empty_cells": missing_cells,
        "time_range": {
            "min": str(ts_parsed.min()),
            "max": str(ts_parsed.max()),
            "unparsed_timestamps": int(ts_parsed.isna().sum()),
        },
    }
    MANIFEST_PATH.write_text(json.dumps(manifest, indent=2, ensure_ascii=False), encoding="utf-8")

    eda_summary = {
        "manifest": manifest,
        "class_balance_Uses_Anti_Forensics": {
            str(k): int(v) for k, v in df["Uses_Anti_Forensics"].value_counts().items()
        },
        "class_ratio_positive": round(float(y.mean()), 4),
        "action_distribution": {str(k): int(v) for k, v in df["Action"].value_counts().items()},
        "user_distribution": {str(k): int(v) for k, v in df["User"].value_counts().items()},
        "process_distribution": {str(k): int(v) for k, v in df["Process_Name"].value_counts().items()},
        "persistence_distribution": {
            str(k): int(v) for k, v in df["Persistence_Technique"].value_counts().items()
        },
        "leakage_audit_binary_flags": leakage_audit,
    }
    EDA_SUMMARY_PATH.parent.mkdir(parents=True, exist_ok=True)
    EDA_SUMMARY_PATH.write_text(
        json.dumps(eda_summary, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    print(f"Manifest written to {MANIFEST_PATH}")
    print(f"EDA summary written to {EDA_SUMMARY_PATH}")
    print(f"Rows={len(df)}, SHA256={checksum[:16]}..., PosRatio={eda_summary['class_ratio_positive']}")


if __name__ == "__main__":
    main()
