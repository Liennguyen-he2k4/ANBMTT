from __future__ import annotations

import json
import sqlite3
from pathlib import Path
from typing import Any, Dict, List, Tuple

from .crypto_utils import sha256_hex


class BaselineCoCStore:
    """Baseline Chain-of-Custody store: flat SQLite table with per-record SHA-256 only.

    Intentionally lacks:
    - Cryptographic chaining / Merkle log root commitment
    - Asymmetric digital signatures (Ed25519)
    - Role-Based Access Control (RBAC) enforcement
    """

    def __init__(self, db_path: str | Path) -> None:
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.conn = sqlite3.connect(str(self.db_path))
        self._init_schema()

    def _init_schema(self) -> None:
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS baseline_events (
                seq_id INTEGER PRIMARY KEY AUTOINCREMENT,
                evidence_id TEXT NOT NULL,
                event_type TEXT NOT NULL,
                actor_id TEXT NOT NULL,
                actor_role TEXT NOT NULL,
                timestamp TEXT NOT NULL,
                payload_hash TEXT NOT NULL,
                metadata_json TEXT NOT NULL,
                record_hash TEXT NOT NULL
            )
            """
        )
        self.conn.commit()

    @staticmethod
    def _compute_record_hash(
        evidence_id: str,
        event_type: str,
        actor_id: str,
        actor_role: str,
        timestamp: str,
        payload_hash: str,
        metadata_json: str,
    ) -> str:
        raw = json.dumps(
            {
                "evidence_id": evidence_id,
                "event_type": event_type,
                "actor_id": actor_id,
                "actor_role": actor_role,
                "timestamp": timestamp,
                "payload_hash": payload_hash,
                "metadata_json": metadata_json,
            },
            sort_keys=True,
            separators=(",", ":"),
        ).encode("utf-8")
        return sha256_hex(raw)

    def record_event(
        self,
        evidence_id: str,
        event_type: str,
        actor_id: str,
        actor_role: str,
        timestamp: str,
        payload_hash: str,
        metadata: Dict[str, Any],
        commit: bool = True,
    ) -> int:
        metadata_json = json.dumps(metadata, sort_keys=True, separators=(",", ":"))
        rec_hash = self._compute_record_hash(
            evidence_id, event_type, actor_id, actor_role, timestamp, payload_hash, metadata_json
        )
        cur = self.conn.execute(
            """
            INSERT INTO baseline_events
            (evidence_id, event_type, actor_id, actor_role, timestamp, payload_hash, metadata_json, record_hash)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                evidence_id,
                event_type,
                actor_id,
                actor_role,
                timestamp,
                payload_hash,
                metadata_json,
                rec_hash,
            ),
        )
        if commit:
            self.conn.commit()
        return int(cur.lastrowid)

    def commit(self) -> None:
        self.conn.commit()

    def count(self) -> int:
        return int(self.conn.execute("SELECT COUNT(*) FROM baseline_events").fetchone()[0])

    def verify_all(self) -> Tuple[bool, List[str]]:
        """Re-hashes every row independently. Cannot detect row deletion, reordering, or re-hashed forgery."""
        errors: List[str] = []
        rows = self.conn.execute(
            """
            SELECT seq_id, evidence_id, event_type, actor_id, actor_role,
                   timestamp, payload_hash, metadata_json, record_hash
            FROM baseline_events
            ORDER BY seq_id ASC
            """
        ).fetchall()
        for row in rows:
            seq_id, ev_id, ev_type, actor_id, role, ts, p_hash, meta_json, stored_hash = row
            expected = self._compute_record_hash(
                ev_id, ev_type, actor_id, role, ts, p_hash, meta_json
            )
            if expected != stored_hash:
                errors.append(f"Row seq_id={seq_id}: record_hash mismatch")
        return len(errors) == 0, errors

    def verify_single_event(self, seq_id: int) -> bool:
        row = self.conn.execute(
            """
            SELECT evidence_id, event_type, actor_id, actor_role,
                   timestamp, payload_hash, metadata_json, record_hash
            FROM baseline_events WHERE seq_id = ?
            """,
            (seq_id,),
        ).fetchone()
        if row is None:
            return False
        ev_id, ev_type, actor_id, role, ts, p_hash, meta_json, stored_hash = row
        expected = self._compute_record_hash(
            ev_id, ev_type, actor_id, role, ts, p_hash, meta_json
        )
        return expected == stored_hash

    def close(self) -> None:
        self.conn.close()
