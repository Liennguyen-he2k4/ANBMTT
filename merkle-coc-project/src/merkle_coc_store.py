from __future__ import annotations

import json
import sqlite3
from pathlib import Path
from typing import Any, Dict, List, Tuple

from .access_control import authorize_action
from .crypto_utils import ActorKeyPair, verify_signature
from .merkle import EMPTY_ROOT, MerkleTree, hash_leaf
from .schema import EvidenceEvent


class MerkleCoCStore:
    """Proposed Merkle-CoC System:
    - Canonical EvidenceEvent schema (aligned with Ebert et al., 2025 taxonomy)
    - Strict Role-Based Access Control (RBAC)
    - Ed25519 digital signatures per custody event
    - Append-only RFC 6962 Merkle Log with O(log N) inclusion proofs
    - Signed external checkpoint anchor (Merkle root + tree size)
    """

    def __init__(self, db_path: str | Path, auditor_key: ActorKeyPair | None = None) -> None:
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.conn = sqlite3.connect(str(self.db_path))
        self.auditor_key = auditor_key
        self._init_schema()
        self.tree = MerkleTree()
        self._load_tree_from_db()

    def _init_schema(self) -> None:
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS actors (
                actor_id TEXT PRIMARY KEY,
                role TEXT NOT NULL,
                public_key_hex TEXT NOT NULL
            )
            """
        )
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS custody_events (
                seq_id INTEGER PRIMARY KEY,
                evidence_id TEXT NOT NULL,
                event_type TEXT NOT NULL,
                actor_id TEXT NOT NULL,
                actor_role TEXT NOT NULL,
                timestamp TEXT NOT NULL,
                payload_hash TEXT NOT NULL,
                metadata_json TEXT NOT NULL,
                prev_root TEXT NOT NULL,
                canonical_json TEXT NOT NULL,
                leaf_hash TEXT NOT NULL,
                signature_hex TEXT NOT NULL,
                merkle_root_after TEXT NOT NULL,
                FOREIGN KEY(actor_id) REFERENCES actors(actor_id)
            )
            """
        )
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS checkpoints (
                checkpoint_id INTEGER PRIMARY KEY AUTOINCREMENT,
                tree_size INTEGER NOT NULL,
                merkle_root TEXT NOT NULL,
                auditor_id TEXT,
                auditor_signature TEXT
            )
            """
        )
        self.conn.commit()

    def _load_tree_from_db(self) -> None:
        rows = self.conn.execute(
            "SELECT leaf_hash FROM custody_events ORDER BY seq_id ASC"
        ).fetchall()
        if rows:
            self.tree = MerkleTree([bytes.fromhex(r[0]) for r in rows])

    def register_actor(self, keypair: ActorKeyPair) -> None:
        self.conn.execute(
            """
            INSERT OR REPLACE INTO actors (actor_id, role, public_key_hex)
            VALUES (?, ?, ?)
            """,
            (keypair.actor_id, keypair.role, keypair.public_key_hex),
        )
        self.conn.commit()

    def get_actor(self, actor_id: str) -> Tuple[str, str] | None:
        row = self.conn.execute(
            "SELECT role, public_key_hex FROM actors WHERE actor_id = ?", (actor_id,)
        ).fetchone()
        return (row[0], row[1]) if row else None

    def record_event(
        self,
        actor_key: ActorKeyPair,
        evidence_id: str,
        event_type: str,
        timestamp: str,
        payload_hash: str,
        metadata: Dict[str, Any],
        commit: bool = True,
    ) -> Tuple[int, str]:
        registered = self.get_actor(actor_key.actor_id)
        if registered is None:
            raise ValueError(f"Unregistered actor: {actor_key.actor_id}")
        reg_role, reg_pub = registered
        if reg_pub != actor_key.public_key_hex or reg_role != actor_key.role:
            raise PermissionError(f"Actor identity/role mismatch for '{actor_key.actor_id}'")

        # Enforce RBAC before signing or writing
        authorize_action(reg_role, event_type)

        seq_id = self.tree.size
        prev_root = self.tree.root()

        event = EvidenceEvent(
            seq_id=seq_id,
            evidence_id=evidence_id,
            event_type=event_type,
            actor_id=actor_key.actor_id,
            actor_role=reg_role,
            timestamp=timestamp,
            payload_hash=payload_hash,
            metadata=metadata,
            prev_root=prev_root,
        )
        canonical_bytes = event.canonical_bytes()
        signature_hex = actor_key.sign(canonical_bytes)
        leaf_bytes = hash_leaf(canonical_bytes)
        self.tree.append_leaf_hash(leaf_bytes)
        new_root = self.tree.root()

        self.conn.execute(
            """
            INSERT INTO custody_events (
                seq_id, evidence_id, event_type, actor_id, actor_role,
                timestamp, payload_hash, metadata_json, prev_root,
                canonical_json, leaf_hash, signature_hex, merkle_root_after
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                seq_id,
                evidence_id,
                event_type,
                actor_key.actor_id,
                reg_role,
                timestamp,
                payload_hash,
                json.dumps(metadata, sort_keys=True, separators=(",", ":")),
                prev_root,
                canonical_bytes.decode("utf-8"),
                leaf_bytes.hex(),
                signature_hex,
                new_root,
            ),
        )
        if commit:
            self.conn.commit()
        return seq_id, new_root

    def commit(self) -> None:
        self.conn.commit()

    def create_checkpoint(self) -> Dict[str, Any]:
        """Anchor the current Merkle root + tree size (optionally signed by Auditor)."""
        tree_size = self.tree.size
        root = self.tree.root()
        auditor_id = None
        auditor_sig = None
        if self.auditor_key is not None:
            auditor_id = self.auditor_key.actor_id
            msg = f"{tree_size}:{root}".encode("utf-8")
            auditor_sig = self.auditor_key.sign(msg)
        self.conn.execute(
            """
            INSERT INTO checkpoints (tree_size, merkle_root, auditor_id, auditor_signature)
            VALUES (?, ?, ?, ?)
            """,
            (tree_size, root, auditor_id, auditor_sig),
        )
        self.conn.commit()
        return {
            "tree_size": tree_size,
            "merkle_root": root,
            "auditor_id": auditor_id,
            "auditor_signature": auditor_sig,
        }

    def get_inclusion_proof(self, seq_id: int) -> Tuple[bytes, List[Tuple[str, str]], str]:
        row = self.conn.execute(
            "SELECT canonical_json FROM custody_events WHERE seq_id = ?", (seq_id,)
        ).fetchone()
        if row is None:
            raise KeyError(f"Event seq_id={seq_id} not found")
        proof = self.tree.get_inclusion_proof(seq_id)
        return row[0].encode("utf-8"), proof, self.tree.root()

    def verify_inclusion(
        self,
        seq_id: int,
        trusted_root: str | None = None,
    ) -> Tuple[bool, str]:
        """O(log N) verification of a single event's signature, schema, and Merkle inclusion."""
        row = self.conn.execute(
            """
            SELECT seq_id, evidence_id, event_type, actor_id, actor_role,
                   timestamp, payload_hash, metadata_json, prev_root,
                   canonical_json, signature_hex
            FROM custody_events WHERE seq_id = ?
            """,
            (seq_id,),
        ).fetchone()
        if row is None:
            return False, f"Event seq_id={seq_id} missing"

        (
            r_seq,
            ev_id,
            ev_type,
            actor_id,
            role,
            ts,
            p_hash,
            meta_json,
            prev_root,
            canonical_json,
            sig_hex,
        ) = row

        rebuilt = EvidenceEvent(
            seq_id=r_seq,
            evidence_id=ev_id,
            event_type=ev_type,
            actor_id=actor_id,
            actor_role=role,
            timestamp=ts,
            payload_hash=p_hash,
            metadata=json.loads(meta_json),
            prev_root=prev_root,
        ).canonical_bytes()

        if rebuilt != canonical_json.encode("utf-8"):
            return False, f"Event seq_id={seq_id}: field/canonical mismatch"

        actor = self.get_actor(actor_id)
        if actor is None:
            return False, f"Event seq_id={seq_id}: unknown actor '{actor_id}'"
        reg_role, pub_hex = actor
        if reg_role != role:
            return False, f"Event seq_id={seq_id}: actor role mismatch"

        try:
            authorize_action(reg_role, ev_type)
        except PermissionError as exc:
            return False, f"Event seq_id={seq_id}: {exc}"

        if not verify_signature(pub_hex, rebuilt, sig_hex):
            return False, f"Event seq_id={seq_id}: invalid Ed25519 signature"

        root_to_check = trusted_root if trusted_root is not None else self.tree.root()
        if seq_id >= self.tree.size:
            return False, f"Event seq_id={seq_id}: index out of Merkle tree range"
        proof = self.tree.get_inclusion_proof(seq_id)
        if not MerkleTree.verify_inclusion_proof(rebuilt, proof, root_to_check):
            return False, f"Event seq_id={seq_id}: Merkle inclusion proof failed"

        return True, "OK"

    def verify_full_log(
        self, trusted_checkpoint: Dict[str, Any] | None = None
    ) -> Tuple[bool, List[str]]:
        """Full cryptographic audit: sequence continuity, RBAC, Ed25519 signatures,
        prev_root chaining, Merkle tree recomputation, and checkpoint anchor."""
        errors: List[str] = []
        rows = self.conn.execute(
            """
            SELECT seq_id, evidence_id, event_type, actor_id, actor_role,
                   timestamp, payload_hash, metadata_json, prev_root,
                   canonical_json, leaf_hash, signature_hex, merkle_root_after
            FROM custody_events ORDER BY seq_id ASC
            """
        ).fetchall()

        actors = {
            r[0]: (r[1], r[2])
            for r in self.conn.execute("SELECT actor_id, role, public_key_hex FROM actors").fetchall()
        }

        rebuilt_tree = MerkleTree()
        expected_prev_root = EMPTY_ROOT

        for expected_seq, row in enumerate(rows):
            (
                seq_id,
                ev_id,
                ev_type,
                actor_id,
                role,
                ts,
                p_hash,
                meta_json,
                prev_root,
                canonical_json,
                stored_leaf_hex,
                sig_hex,
                stored_root_after,
            ) = row

            if seq_id != expected_seq:
                errors.append(
                    f"Sequence gap/reorder: expected seq_id={expected_seq}, got {seq_id}"
                )

            if prev_root != expected_prev_root:
                errors.append(
                    f"Chain break at seq_id={seq_id}: prev_root mismatch"
                )

            rebuilt_event = EvidenceEvent(
                seq_id=seq_id,
                evidence_id=ev_id,
                event_type=ev_type,
                actor_id=actor_id,
                actor_role=role,
                timestamp=ts,
                payload_hash=p_hash,
                metadata=json.loads(meta_json),
                prev_root=prev_root,
            )
            canonical_bytes = rebuilt_event.canonical_bytes()
            if canonical_bytes != canonical_json.encode("utf-8"):
                errors.append(f"Row seq_id={seq_id}: stored fields diverge from canonical_json")

            if actor_id not in actors:
                errors.append(f"Row seq_id={seq_id}: unregistered actor '{actor_id}'")
            else:
                reg_role, pub_hex = actors[actor_id]
                if reg_role != role:
                    errors.append(f"Row seq_id={seq_id}: role mismatch")
                try:
                    authorize_action(reg_role, ev_type)
                except PermissionError as exc:
                    errors.append(f"Row seq_id={seq_id}: {exc}")
                if not verify_signature(pub_hex, canonical_bytes, sig_hex):
                    errors.append(f"Row seq_id={seq_id}: invalid Ed25519 signature")

            leaf_bytes = hash_leaf(canonical_bytes)
            if leaf_bytes.hex() != stored_leaf_hex:
                errors.append(f"Row seq_id={seq_id}: leaf_hash mismatch")

            rebuilt_tree.append_leaf_hash(leaf_bytes)
            cur_root = rebuilt_tree.root()
            if cur_root != stored_root_after:
                errors.append(f"Row seq_id={seq_id}: merkle_root_after mismatch")
            expected_prev_root = cur_root

        if trusted_checkpoint is not None:
            cp_size = trusted_checkpoint["tree_size"]
            cp_root = trusted_checkpoint["merkle_root"]
            if len(rows) != cp_size:
                errors.append(
                    f"Checkpoint size mismatch: expected {cp_size}, actual {len(rows)} (deletion/truncation)"
                )
            if rebuilt_tree.root() != cp_root:
                errors.append(
                    f"Checkpoint Merkle root mismatch: expected {cp_root[:16]}..., actual {rebuilt_tree.root()[:16]}..."
                )
            if (
                trusted_checkpoint.get("auditor_signature")
                and self.auditor_key is not None
            ):
                msg = f"{cp_size}:{cp_root}".encode("utf-8")
                if not verify_signature(
                    self.auditor_key.public_key_hex,
                    msg,
                    trusted_checkpoint["auditor_signature"],
                ):
                    errors.append("Checkpoint auditor signature invalid")

        return len(errors) == 0, errors

    def count(self) -> int:
        return int(self.conn.execute("SELECT COUNT(*) FROM custody_events").fetchone()[0])

    def close(self) -> None:
        self.conn.close()
