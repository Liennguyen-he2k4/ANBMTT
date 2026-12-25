from __future__ import annotations

import json
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
RESULTS_DIR = ROOT / "results"
FIG_DIR = ROOT / "figures"
FIG_DIR.mkdir(parents=True, exist_ok=True)

plt.rcParams.update(
    {
        "font.size": 10,
        "axes.titlesize": 11,
        "axes.labelsize": 10,
        "figure.dpi": 180,
        "axes.grid": True,
        "grid.alpha": 0.3,
    }
)


def make_fig1_eda(eda: dict) -> None:
    fig, axes = plt.subplots(1, 3, figsize=(14.5, 4.2))

    # Panel A: Class balance
    cb = eda["class_balance_Uses_Anti_Forensics"]
    labels = ["Non-AF (0)", "Anti-Forensics (1)"]
    vals = [cb["0"], cb["1"]]
    colors = ["#4C78A8", "#E45756"]
    bars = axes[0].bar(labels, vals, color=colors, width=0.55)
    axes[0].set_title("(a) Class Distribution (N = 9,721)")
    axes[0].set_ylabel("Event Count")
    for b, v in zip(bars, vals):
        axes[0].text(b.get_x() + b.get_width() / 2, v + 120, f"{v:,}\n({v/sum(vals)*100:.1f}%)", ha="center", va="bottom", fontsize=9)
    axes[0].set_ylim(0, max(vals) * 1.18)

    # Panel B: Action distribution
    actions = eda["action_distribution"]
    a_keys = list(actions.keys())
    a_vals = [actions[k] for k in a_keys]
    y_pos = np.arange(len(a_keys))
    bar_colors = [
        "#E45756" if k in {"ClearLogs", "TimestampChange", "ObfuscateCode"} else "#4C78A8"
        for k in a_keys
    ]
    axes[1].barh(y_pos, a_vals, color=bar_colors)
    axes[1].set_yticks(y_pos)
    axes[1].set_yticklabels(a_keys, fontsize=8.5)
    axes[1].invert_yaxis()
    axes[1].set_title("(b) Event Action Distribution")
    axes[1].set_xlabel("Count")

    # Panel C: Leakage audit P(Uses_AF=1 | flag=1)
    leak = eda["leakage_audit_binary_flags"]
    l_keys = list(leak.keys())
    p1 = [leak[k]["P(Uses_AF=1 | col=1)"] for k in l_keys]
    p0 = [leak[k]["P(Uses_AF=1 | col=0)"] for k in l_keys]
    x = np.arange(len(l_keys))
    w = 0.36
    axes[2].bar(x - w / 2, p1, w, label="P(AF=1 | flag=1)", color="#E45756")
    axes[2].bar(x + w / 2, p0, w, label="P(AF=1 | flag=0)", color="#72B7B2")
    axes[2].set_xticks(x)
    axes[2].set_xticklabels([k.replace("_", "\n") for k in l_keys], fontsize=8)
    axes[2].set_ylim(0, 1.15)
    axes[2].set_ylabel("Conditional Probability")
    axes[2].set_title("(c) Label-Proxy Leakage Audit")
    axes[2].legend(fontsize=8, loc="lower right")

    fig.tight_layout()
    fig.savefig(FIG_DIR / "fig1_eda_dataset.png", bbox_inches="tight")
    plt.close(fig)


def make_fig2_tamper(exp: dict) -> None:
    tamper = exp["tamper_matrix"]
    labels = [
        "A1: Field\nModification",
        "A2: Rehash\nForgery",
        "A3: Row\nDeletion",
        "A4: Event\nReordering",
        "A5: RBAC\nViolation",
        "A6: Signature\nForgery",
    ]
    base_tdr = [t["baseline_tdr"] * 100 for t in tamper]
    merkle_tdr = [t["merkle_tdr"] * 100 for t in tamper]

    x = np.arange(len(labels))
    w = 0.36
    fig, ax = plt.subplots(figsize=(9.5, 4.4))
    b1 = ax.bar(x - w / 2, base_tdr, w, label="Baseline (Flat SHA-256 SQLite)", color="#9E9E9E")
    b2 = ax.bar(x + w / 2, merkle_tdr, w, label="Proposed Merkle-CoC (Ed25519 + Merkle + RBAC)", color="#2E7D32")

    for bars in (b1, b2):
        for bar in bars:
            h = bar.get_height()
            ax.text(bar.get_x() + bar.get_width() / 2, h + 2, f"{h:.0f}%", ha="center", va="bottom", fontsize=9, fontweight="bold")

    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=9)
    ax.set_ylabel("Tamper / Attack Detection Rate (%)")
    ax.set_ylim(0, 118)
    ax.set_title("Security Evaluation Across 6 Adversarial Scenarios (Mean of 3 Seeds)")
    ax.legend(loc="upper right")
    fig.tight_layout()
    fig.savefig(FIG_DIR / "fig2_tamper_detection.png", bbox_inches="tight")
    plt.close(fig)


def make_fig3_scalability(exp: dict) -> None:
    summary = exp["benchmark_summary"]
    scales = [r["scale"] for r in summary]
    b_ing = [r["baseline_ingest_s_mean"] for r in summary]
    m_ing = [r["merkle_ingest_s_mean"] for r in summary]
    b_ver = [r["baseline_full_verify_s_mean"] for r in summary]
    m_ver = [r["merkle_full_verify_s_mean"] for r in summary]
    m_single = [r["merkle_single_verify_ms_mean"] for r in summary]
    proof_hashes = [r["merkle_proof_hashes"] for r in summary]

    fig, axes = plt.subplots(1, 3, figsize=(14.0, 4.1))

    axes[0].plot(scales, b_ing, marker="o", linewidth=2, label="Baseline", color="#757575")
    axes[0].plot(scales, m_ing, marker="s", linewidth=2, label="Merkle-CoC", color="#1565C0")
    axes[0].set_title("(a) Event Ingestion Time")
    axes[0].set_xlabel("Number of Custody Events (N)")
    axes[0].set_ylabel("Time (seconds)")
    axes[0].legend()

    axes[1].plot(scales, b_ver, marker="o", linewidth=2, label="Baseline Full Re-hash", color="#757575")
    axes[1].plot(scales, m_ver, marker="s", linewidth=2, label="Merkle-CoC Full Audit", color="#1565C0")
    axes[1].set_title("(b) Full Log Verification Time")
    axes[1].set_xlabel("Number of Custody Events (N)")
    axes[1].set_ylabel("Time (seconds)")
    axes[1].legend()

    ax2 = axes[2]
    ax2.plot(scales, m_single, marker="D", linewidth=2, color="#2E7D32", label="Single-Event Inclusion Verify (ms)")
    ax2.set_title("(c) O(log N) Inclusion Verification")
    ax2.set_xlabel("Number of Custody Events (N)")
    ax2.set_ylabel("Latency (ms)", color="#2E7D32")
    ax2.tick_params(axis="y", labelcolor="#2E7D32")
    for x_v, y_v, h_v in zip(scales, m_single, proof_hashes):
        ax2.annotate(f"{y_v:.2f} ms\n({h_v} hashes)", (x_v, y_v), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8.5)
    ax2.set_ylim(0, max(m_single) * 1.45)

    fig.tight_layout()
    fig.savefig(FIG_DIR / "fig3_scalability_benchmark.png", bbox_inches="tight")
    plt.close(fig)


def make_fig4_triage_ml(exp: dict) -> None:
    df = pd.DataFrame(exp["antiforensics_triage"]["runs"])
    agg = df.groupby(["feature_mode", "model"], as_index=False)[
        ["test_accuracy", "test_f1", "test_auroc", "test_auprc"]
    ].mean()

    labels = [f"{r['model']}\n({'Clean' if 'Clean' in r['feature_mode'] else 'With Proxy Flags'})" for _, r in agg.iterrows()]
    metrics = ["test_accuracy", "test_f1", "test_auroc", "test_auprc"]
    m_names = ["Accuracy", "F1-Score", "AUROC", "AUPRC"]
    colors = ["#4C78A8", "#F58518", "#54A24B", "#B279A2"]

    x = np.arange(len(labels))
    w = 0.18
    fig, ax = plt.subplots(figsize=(10.5, 4.4))
    for i, (m, name, col) in enumerate(zip(metrics, m_names, colors)):
        offset = (i - 1.5) * w
        vals = agg[m].values
        bars = ax.bar(x + offset, vals, w, label=name, color=col)
        for b, v in zip(bars, vals):
            ax.text(b.get_x() + b.get_width() / 2, v + 0.012, f"{v:.2f}", ha="center", va="bottom", fontsize=7.5)

    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=9)
    ax.set_ylim(0, 1.12)
    ax.set_ylabel("Test Score (Chronological Split, Mean of 3 Seeds)")
    ax.set_title("Anti-Forensics Triage Module: Clean vs. Proxy-Flag Leakage Comparison")
    ax.legend(ncol=4, loc="upper center")
    fig.tight_layout()
    fig.savefig(FIG_DIR / "fig4_triage_ml_metrics.png", bbox_inches="tight")
    plt.close(fig)


def main() -> None:
    eda = json.loads((RESULTS_DIR / "eda_summary.json").read_text(encoding="utf-8"))
    exp = json.loads((RESULTS_DIR / "experiment_results.json").read_text(encoding="utf-8"))
    make_fig1_eda(eda)
    make_fig2_tamper(exp)
    make_fig3_scalability(exp)
    make_fig4_triage_ml(exp)
    print(f"Generated 4 publication figures in {FIG_DIR}")


if __name__ == "__main__":
    main()
