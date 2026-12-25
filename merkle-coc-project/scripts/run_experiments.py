from __future__ import annotations

import json
import platform
import random
import statistics
import sys
import tempfile
import time
from pathlib import Path
from typing import Any, Dict, List

import numpy as np
import pandas as pd
from sklearn.compose import ColumnTransformer
from sklearn.ensemble import RandomForestClassifier
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import (
    accuracy_score,
    average_precision_score,
    brier_score_loss,
    f1_score,
    precision_score,
    recall_score,
    roc_auc_score,
)
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import OneHotEncoder

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from src.access_control import AccessDeniedError, Role
from src.baseline_store import BaselineCoCStore
from src.crypto_utils import ActorKeyPair, sha256_hex
from src.merkle_coc_store import MerkleCoCStore
from src.schema import EventType

CONFIG_PATH = ROOT / "config.json"
DATA_PATH = ROOT / "data" / "adf_fp.csv"
RESULTS_DIR = ROOT / "results"


def map_row_to_custody_step(row: Dict[str, Any], idx: int) -> tuple[str, str]:
    """Map an adf_fp.csv event row to a Chain-of-Custody event type and actor role."""
    if int(row["Log_Cleared"]) == 1 or int(row["Timestomped"]) == 1:
        return EventType.NEAR_MISS_ALERT.value, Role.ANALYST.value
    mod = idx % 4
    if mod == 0:
        return EventType.RECEIVE.value, Role.COLLECTOR.value
    if mod == 1:
        return EventType.HANDOVER.value, Role.CUSTODIAN.value
    if mod == 2:
        return EventType.ANALYZE.value, Role.ANALYST.value
    return EventType.ARCHIVE.value, Role.CUSTODIAN.value


def run_scale_benchmarks(df: pd.DataFrame, seeds: List[int], scales: List[int]) -> List[Dict[str, Any]]:
    records = df.to_dict(orient="records")
    raw_runs: List[Dict[str, Any]] = []

    for scale in scales:
        subset = records[:scale]
        for seed in seeds:
            rng = random.Random(seed)
            with tempfile.TemporaryDirectory() as tmp:
                tmp_path = Path(tmp)
                # Generate deterministic actor keys per seed
                keys = {
                    Role.COLLECTOR.value: ActorKeyPair.generate(
                        "collector_01", Role.COLLECTOR.value, f"col-{seed}".encode()
                    ),
                    Role.CUSTODIAN.value: ActorKeyPair.generate(
                        "custodian_01", Role.CUSTODIAN.value, f"cus-{seed}".encode()
                    ),
                    Role.ANALYST.value: ActorKeyPair.generate(
                        "analyst_01", Role.ANALYST.value, f"ana-{seed}".encode()
                    ),
                    Role.AUDITOR.value: ActorKeyPair.generate(
                        "auditor_01", Role.AUDITOR.value, f"aud-{seed}".encode()
                    ),
                }

                # Precompute payload hashes deterministically
                prepared = []
                for idx, row in enumerate(subset):
                    ev_type, role = map_row_to_custody_step(row, idx)
                    ev_id = f"EV-{idx // 4:05d}"
                    p_hash = sha256_hex(
                        f"{row['Timestamp']}|{row['File_Involved']}|{row['Process_Name']}|{idx}".encode()
                    )
                    meta = {
                        "user": row["User"],
                        "action": row["Action"],
                        "file": row["File_Involved"],
                        "ip": row["Network_IP"],
                        "process": row["Process_Name"],
                    }
                    prepared.append((ev_id, ev_type, role, row["Timestamp"], p_hash, meta))

                # --- 1. Baseline benchmark ---
                base_db = tmp_path / "baseline.db"
                base = BaselineCoCStore(base_db)
                t0 = time.perf_counter()
                for ev_id, ev_type, role, ts, p_hash, meta in prepared:
                    base.record_event(
                        ev_id, ev_type, keys[role].actor_id, role, ts, p_hash, meta, commit=False
                    )
                base.commit()
                base_ingest_s = time.perf_counter() - t0

                t0 = time.perf_counter()
                base_ok, _ = base.verify_all()
                base_full_verify_s = time.perf_counter() - t0

                sample_indices = [rng.randint(1, scale) for _ in range(50)]
                t0 = time.perf_counter()
                for s_idx in sample_indices:
                    assert base.verify_single_event(s_idx)
                base_single_ms = (time.perf_counter() - t0) * 1000.0 / len(sample_indices)
                base.close()
                base_size_kb = base_db.stat().st_size / 1024.0

                # --- 2. Merkle-CoC benchmark ---
                merkle_db = tmp_path / "merkle_coc.db"
                merkle = MerkleCoCStore(merkle_db, auditor_key=keys[Role.AUDITOR.value])
                for kp in keys.values():
                    merkle.register_actor(kp)

                t0 = time.perf_counter()
                for ev_id, ev_type, role, ts, p_hash, meta in prepared:
                    merkle.record_event(
                        keys[role], ev_id, ev_type, ts, p_hash, meta, commit=False
                    )
                merkle.commit()
                cp = merkle.create_checkpoint()
                merkle_ingest_s = time.perf_counter() - t0

                t0 = time.perf_counter()
                merkle_ok, _ = merkle.verify_full_log(trusted_checkpoint=cp)
                merkle_full_verify_s = time.perf_counter() - t0

                sample_seq = [rng.randint(0, scale - 1) for _ in range(50)]
                t0 = time.perf_counter()
                proof_len = 0
                for s_idx in sample_seq:
                    ok_inc, _ = merkle.verify_inclusion(s_idx, trusted_root=cp["merkle_root"])
                    assert ok_inc
                merkle_single_ms = (time.perf_counter() - t0) * 1000.0 / len(sample_seq)
                _, sample_proof, _ = merkle.get_inclusion_proof(sample_seq[0])
                proof_len = len(sample_proof)
                proof_bytes = proof_len * 32
                merkle.close()
                merkle_size_kb = merkle_db.stat().st_size / 1024.0

                assert base_ok and merkle_ok
                raw_runs.append(
                    {
                        "scale": scale,
                        "seed": seed,
                        "baseline_ingest_s": round(base_ingest_s, 4),
                        "baseline_throughput_eps": round(scale / base_ingest_s, 1),
                        "baseline_full_verify_s": round(base_full_verify_s, 4),
                        "baseline_single_verify_ms": round(base_single_ms, 4),
                        "baseline_db_kb": round(base_size_kb, 1),
                        "merkle_ingest_s": round(merkle_ingest_s, 4),
                        "merkle_throughput_eps": round(scale / merkle_ingest_s, 1),
                        "merkle_full_verify_s": round(merkle_full_verify_s, 4),
                        "merkle_single_verify_ms": round(merkle_single_ms, 4),
                        "merkle_proof_hashes": proof_len,
                        "merkle_proof_bytes": proof_bytes,
                        "merkle_db_kb": round(merkle_size_kb, 1),
                    }
                )
    return raw_runs


def run_tamper_matrix(seeds: List[int]) -> List[Dict[str, Any]]:
    """Run 6 adversarial tamper/negative tests across 3 seeds on Baseline vs. Merkle-CoC."""
    scenarios = [
        "A1_FieldModification",
        "A2_RehashForgery",
        "A3_RowDeletion",
        "A4_EventReordering",
        "A5_UnauthorizedRBAC",
        "A6_SignatureForgery",
    ]
    results: List[Dict[str, Any]] = []

    for scenario in scenarios:
        base_detected = 0
        merkle_detected = 0
        for seed in seeds:
            with tempfile.TemporaryDirectory() as tmp:
                tmp_path = Path(tmp)
                collector = ActorKeyPair.generate("col", Role.COLLECTOR.value, f"c-{seed}".encode())
                custodian = ActorKeyPair.generate("cus", Role.CUSTODIAN.value, f"u-{seed}".encode())
                auditor = ActorKeyPair.generate("aud", Role.AUDITOR.value, f"a-{seed}".encode())

                base = BaselineCoCStore(tmp_path / "base.db")
                merkle = MerkleCoCStore(tmp_path / "merkle.db", auditor_key=auditor)
                for kp in (collector, custodian, auditor):
                    merkle.register_actor(kp)

                for i in range(20):
                    p_hash = sha256_hex(f"payload-{seed}-{i}".encode())
                    ts = f"2025-04-10T08:{i:02d}:00Z"
                    base.record_event(f"EV-{i}", EventType.RECEIVE.value, "col", Role.COLLECTOR.value, ts, p_hash, {"i": i})
                    merkle.record_event(collector, f"EV-{i}", EventType.RECEIVE.value, ts, p_hash, {"i": i})
                cp = merkle.create_checkpoint()

                if scenario == "A1_FieldModification":
                    base.conn.execute("UPDATE baseline_events SET timestamp='2020-01-01T00:00:00Z' WHERE seq_id=10")
                    base.conn.commit()
                    b_ok, _ = base.verify_all()
                    base_detected += int(not b_ok)

                    merkle.conn.execute("UPDATE custody_events SET timestamp='2020-01-01T00:00:00Z' WHERE seq_id=10")
                    merkle.conn.commit()
                    m_ok, _ = merkle.verify_full_log(trusted_checkpoint=cp)
                    merkle_detected += int(not m_ok)

                elif scenario == "A2_RehashForgery":
                    # Attacker edits timestamp AND recomputes row's stored SHA-256 hash
                    row = base.conn.execute(
                        "SELECT evidence_id, event_type, actor_id, actor_role, payload_hash, metadata_json FROM baseline_events WHERE seq_id=10"
                    ).fetchone()
                    new_ts = "2020-01-01T00:00:00Z"
                    new_h = BaselineCoCStore._compute_record_hash(row[0], row[1], row[2], row[3], new_ts, row[4], row[5])
                    base.conn.execute("UPDATE baseline_events SET timestamp=?, record_hash=? WHERE seq_id=10", (new_ts, new_h))
                    base.conn.commit()
                    b_ok, _ = base.verify_all()
                    base_detected += int(not b_ok)

                    # Same attempt on Merkle-CoC (attacker cannot forge Ed25519 signature or checkpoint root)
                    merkle.conn.execute(
                        "UPDATE custody_events SET timestamp='2020-01-01T00:00:00Z', leaf_hash=? WHERE seq_id=10",
                        (sha256_hex(b"forged"),),
                    )
                    merkle.conn.commit()
                    m_ok, _ = merkle.verify_full_log(trusted_checkpoint=cp)
                    merkle_detected += int(not m_ok)

                elif scenario == "A3_RowDeletion":
                    base.conn.execute("DELETE FROM baseline_events WHERE seq_id=20")
                    base.conn.commit()
                    b_ok, _ = base.verify_all()
                    base_detected += int(not b_ok)

                    merkle.conn.execute("DELETE FROM custody_events WHERE seq_id=19")
                    merkle.conn.commit()
                    m_ok, _ = merkle.verify_full_log(trusted_checkpoint=cp)
                    merkle_detected += int(not m_ok)

                elif scenario == "A4_EventReordering":
                    r5 = base.conn.execute(
                        "SELECT evidence_id, event_type, actor_id, actor_role, timestamp, payload_hash, metadata_json, record_hash FROM baseline_events WHERE seq_id=5"
                    ).fetchone()
                    r6 = base.conn.execute(
                        "SELECT evidence_id, event_type, actor_id, actor_role, timestamp, payload_hash, metadata_json, record_hash FROM baseline_events WHERE seq_id=6"
                    ).fetchone()
                    base.conn.execute(
                        "UPDATE baseline_events SET evidence_id=?, event_type=?, actor_id=?, actor_role=?, timestamp=?, payload_hash=?, metadata_json=?, record_hash=? WHERE seq_id=5",
                        r6,
                    )
                    base.conn.execute(
                        "UPDATE baseline_events SET evidence_id=?, event_type=?, actor_id=?, actor_role=?, timestamp=?, payload_hash=?, metadata_json=?, record_hash=? WHERE seq_id=6",
                        r5,
                    )
                    base.conn.commit()
                    b_ok, _ = base.verify_all()
                    base_detected += int(not b_ok)

                    m5 = merkle.conn.execute(
                        "SELECT canonical_json, leaf_hash, signature_hex FROM custody_events WHERE seq_id=5"
                    ).fetchone()
                    m6 = merkle.conn.execute(
                        "SELECT canonical_json, leaf_hash, signature_hex FROM custody_events WHERE seq_id=6"
                    ).fetchone()
                    merkle.conn.execute(
                        "UPDATE custody_events SET canonical_json=?, leaf_hash=?, signature_hex=? WHERE seq_id=5",
                        m6,
                    )
                    merkle.conn.execute(
                        "UPDATE custody_events SET canonical_json=?, leaf_hash=?, signature_hex=? WHERE seq_id=6",
                        m5,
                    )
                    merkle.conn.commit()
                    m_ok, _ = merkle.verify_full_log(trusted_checkpoint=cp)
                    merkle_detected += int(not m_ok)

                elif scenario == "A5_UnauthorizedRBAC":
                    # Auditor attempts to append a RECEIVE event
                    try:
                        base.record_event("EV-BAD", EventType.RECEIVE.value, "aud", Role.AUDITOR.value, "2025-04-10T09:00:00Z", "abc", {})
                        base_detected += 0  # Baseline allowed it
                    except PermissionError:
                        base_detected += 1

                    try:
                        merkle.record_event(auditor, "EV-BAD", EventType.RECEIVE.value, "2025-04-10T09:00:00Z", "abc", {})
                        merkle_detected += 0
                    except AccessDeniedError:
                        merkle_detected += 1

                elif scenario == "A6_SignatureForgery":
                    # Baseline has no signatures -> cannot verify non-repudiation
                    base_detected += 0
                    merkle.conn.execute(
                        "UPDATE custody_events SET signature_hex=? WHERE seq_id=3",
                        ("ff" * 64,),
                    )
                    merkle.conn.commit()
                    m_ok, _ = merkle.verify_full_log(trusted_checkpoint=cp)
                    merkle_detected += int(not m_ok)

                base.close()
                merkle.close()

        results.append(
            {
                "scenario": scenario,
                "trials": len(seeds),
                "baseline_detected": base_detected,
                "baseline_tdr": round(base_detected / len(seeds), 4),
                "merkle_detected": merkle_detected,
                "merkle_tdr": round(merkle_detected / len(seeds), 4),
            }
        )
    return results


def run_antiforensics_triage_eval(df: pd.DataFrame, seeds: List[int]) -> Dict[str, Any]:
    """Auxiliary NEAR_MISS_ALERT triage evaluation with strict chronological split
    (70% Train / 15% Val / 15% Test), validation-locked threshold, and leakage audit."""
    work = df.copy()
    work["_ts"] = pd.to_datetime(work["Timestamp"], format="%m/%d/%Y %H:%M")
    work = work.sort_values("_ts").reset_index(drop=True)

    n = len(work)
    n_train = int(0.70 * n)
    n_val = int(0.15 * n)
    train_df = work.iloc[:n_train]
    val_df = work.iloc[n_train : n_train + n_val]
    test_df = work.iloc[n_train + n_val :]

    clean_cat = ["User", "Action", "File_Involved", "Network_IP", "Process_Name", "Persistence_Technique"]
    clean_num = ["Registry_Modified"]
    leak_num = ["Registry_Modified", "Log_Cleared", "Timestomped", "Encoded_Payload", "Encrypted_Channel"]

    y_train = train_df["Uses_Anti_Forensics"].astype(int).values
    y_val = val_df["Uses_Anti_Forensics"].astype(int).values
    y_test = test_df["Uses_Anti_Forensics"].astype(int).values

    eval_rows: List[Dict[str, Any]] = []
    for feature_mode, num_cols in [("Clean_NoLeakage", clean_num), ("With_ProxyFlags_Leakage", leak_num)]:
        for model_name in ["LogisticRegression", "RandomForest"]:
            for seed in seeds:
                pre = ColumnTransformer(
                    [
                        ("cat", OneHotEncoder(handle_unknown="ignore"), clean_cat),
                        ("num", "passthrough", num_cols),
                    ]
                )
                if model_name == "LogisticRegression":
                    clf = LogisticRegression(max_iter=500, random_state=seed)
                else:
                    clf = RandomForestClassifier(n_estimators=100, max_depth=10, random_state=seed, n_jobs=-1)

                pipe = Pipeline([("pre", pre), ("clf", clf)])
                cols = clean_cat + num_cols
                pipe.fit(train_df[cols], y_train)

                # Lock decision threshold on Validation set (maximize F1)
                val_probs = pipe.predict_proba(val_df[cols])[:, 1]
                best_th, best_f1 = 0.5, -1.0
                for th in np.linspace(0.2, 0.8, 61):
                    f1_v = f1_score(y_val, (val_probs >= th).astype(int), zero_division=0)
                    if f1_v > best_f1:
                        best_f1 = f1_v
                        best_th = float(th)

                # Evaluate frozen model & locked threshold on Test set
                test_probs = pipe.predict_proba(test_df[cols])[:, 1]
                test_preds = (test_probs >= best_th).astype(int)

                eval_rows.append(
                    {
                        "feature_mode": feature_mode,
                        "model": model_name,
                        "seed": seed,
                        "val_locked_threshold": round(best_th, 3),
                        "test_accuracy": round(float(accuracy_score(y_test, test_preds)), 4),
                        "test_precision": round(float(precision_score(y_test, test_preds, zero_division=0)), 4),
                        "test_recall": round(float(recall_score(y_test, test_preds, zero_division=0)), 4),
                        "test_f1": round(float(f1_score(y_test, test_preds, zero_division=0)), 4),
                        "test_auroc": round(float(roc_auc_score(y_test, test_probs)), 4),
                        "test_auprc": round(float(average_precision_score(y_test, test_probs)), 4),
                        "test_brier": round(float(brier_score_loss(y_test, test_probs)), 4),
                    }
                )

    return {
        "split_protocol": {
            "method": "Chronological split by Timestamp (anti-leakage)",
            "train_rows": len(train_df),
            "val_rows": len(val_df),
            "test_rows": len(test_df),
            "train_time_max": str(train_df["_ts"].max()),
            "val_time_min": str(val_df["_ts"].min()),
            "test_time_min": str(test_df["_ts"].min()),
        },
        "runs": eval_rows,
    }


def main() -> None:
    cfg = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    df = pd.read_csv(DATA_PATH, keep_default_na=False)
    seeds = cfg["seeds"]
    scales = cfg["benchmark_scales"]

    print("1/3 Running Baseline vs. Merkle-CoC scale benchmarks (3 seeds x 3 scales)...")
    bench_runs = run_scale_benchmarks(df, seeds, scales)

    print("2/3 Running Tamper & Negative Test matrix (6 attacks x 3 seeds)...")
    tamper_results = run_tamper_matrix(seeds)

    print("3/3 Running Anti-Forensics Triage evaluation (chronological split, 3 seeds)...")
    ml_eval = run_antiforensics_triage_eval(df, seeds)

    # Aggregate benchmark summary per scale
    bench_summary = []
    for sc in scales:
        sub = [r for r in bench_runs if r["scale"] == sc]
        bench_summary.append(
            {
                "scale": sc,
                "baseline_ingest_s_mean": round(statistics.mean(r["baseline_ingest_s"] for r in sub), 4),
                "baseline_ingest_s_std": round(statistics.stdev(r["baseline_ingest_s"] for r in sub), 4),
                "merkle_ingest_s_mean": round(statistics.mean(r["merkle_ingest_s"] for r in sub), 4),
                "merkle_ingest_s_std": round(statistics.stdev(r["merkle_ingest_s"] for r in sub), 4),
                "baseline_full_verify_s_mean": round(statistics.mean(r["baseline_full_verify_s"] for r in sub), 4),
                "merkle_full_verify_s_mean": round(statistics.mean(r["merkle_full_verify_s"] for r in sub), 4),
                "baseline_single_verify_ms_mean": round(statistics.mean(r["baseline_single_verify_ms"] for r in sub), 4),
                "merkle_single_verify_ms_mean": round(statistics.mean(r["merkle_single_verify_ms"] for r in sub), 4),
                "merkle_proof_hashes": sub[0]["merkle_proof_hashes"],
                "merkle_proof_bytes": sub[0]["merkle_proof_bytes"],
                "baseline_db_kb": sub[0]["baseline_db_kb"],
                "merkle_db_kb": sub[0]["merkle_db_kb"],
            }
        )

    full_output = {
        "environment": {
            "python": sys.version.split()[0],
            "platform": platform.platform(),
            "processor": platform.processor(),
            "seeds": seeds,
            "scales": scales,
        },
        "benchmark_raw": bench_runs,
        "benchmark_summary": bench_summary,
        "tamper_matrix": tamper_results,
        "antiforensics_triage": ml_eval,
    }

    RESULTS_DIR.mkdir(parents=True, exist_ok=True)
    out_json = RESULTS_DIR / "experiment_results.json"
    out_json.write_text(json.dumps(full_output, indent=2, ensure_ascii=False), encoding="utf-8")
    pd.DataFrame(bench_runs).to_csv(RESULTS_DIR / "benchmark_runs.csv", index=False)
    pd.DataFrame(tamper_results).to_csv(RESULTS_DIR / "tamper_matrix.csv", index=False)
    pd.DataFrame(ml_eval["runs"]).to_csv(RESULTS_DIR / "antiforensics_triage.csv", index=False)

    print(f"\nAll experiments completed! Results saved to {out_json}")
    for row in bench_summary:
        print(
            f"  Scale={row['scale']:>5} | Base ingest={row['baseline_ingest_s_mean']:.3f}s | "
            f"Merkle ingest={row['merkle_ingest_s_mean']:.3f}s | "
            f"Merkle proof={row['merkle_proof_hashes']} hashes ({row['merkle_proof_bytes']} B) | "
            f"Single verify={row['merkle_single_verify_ms_mean']:.3f}ms"
        )
    print("\nTamper Detection Rate (Baseline vs. Merkle-CoC):")
    for t in tamper_results:
        print(
            f"  {t['scenario']:<22} | Baseline={t['baseline_tdr']*100:5.1f}% | Merkle-CoC={t['merkle_tdr']*100:5.1f}%"
        )


if __name__ == "__main__":
    main()
