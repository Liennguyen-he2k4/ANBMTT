from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from src.access_control import AccessDeniedError, Role
from src.baseline_store import BaselineCoCStore
from src.crypto_utils import ActorKeyPair, sha256_hex
from src.merkle import MerkleTree
from src.merkle_coc_store import MerkleCoCStore
from src.schema import EventType


class TestMerkleTree(unittest.TestCase):
    def test_incremental_matches_full_rebuild(self) -> None:
        items = [f"event-{i}".encode("utf-8") for i in range(1, 35)]
        inc = MerkleTree()
        for idx, item in enumerate(items):
            inc.append_data(item)
            rebuilt = MerkleTree.from_raw_items(items[: idx + 1])
            self.assertEqual(inc.root(), rebuilt.root())

    def test_inclusion_proof_valid_and_tamper_rejected(self) -> None:
        items = [f"leaf-{i}".encode("utf-8") for i in range(17)]
        tree = MerkleTree.from_raw_items(items)
        root = tree.root()
        for i, item in enumerate(items):
            proof = tree.get_inclusion_proof(i)
            self.assertTrue(MerkleTree.verify_inclusion_proof(item, proof, root))
            self.assertFalse(
                MerkleTree.verify_inclusion_proof(item + b"-tampered", proof, root)
            )


class TestMerkleCoCWorkflowAndSecurity(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.tmp_path = Path(self.tmp.name)
        self.collector = ActorKeyPair.generate("collector_01", Role.COLLECTOR.value, b"seed-c")
        self.custodian = ActorKeyPair.generate("custodian_01", Role.CUSTODIAN.value, b"seed-u")
        self.analyst = ActorKeyPair.generate("analyst_01", Role.ANALYST.value, b"seed-a")
        self.auditor = ActorKeyPair.generate("auditor_01", Role.AUDITOR.value, b"seed-aud")

        self.store = MerkleCoCStore(self.tmp_path / "coc.db", auditor_key=self.auditor)
        for kp in (self.collector, self.custodian, self.analyst, self.auditor):
            self.store.register_actor(kp)

    def tearDown(self) -> None:
        self.store.close()
        self.tmp.cleanup()

    def _populate_sample_lifecycle(self) -> dict:
        p_hash = sha256_hex(b"disk-image-chunk-01")
        self.store.record_event(
            self.collector, "EV-001", EventType.RECEIVE.value, "2025-04-10T08:00:00Z", p_hash, {"action": "Logon"}
        )
        self.store.record_event(
            self.collector, "EV-001", EventType.HANDOVER.value, "2025-04-10T08:05:00Z", p_hash, {"to": "custodian_01"}
        )
        self.store.record_event(
            self.custodian, "EV-001", EventType.HANDOVER.value, "2025-04-10T08:10:00Z", p_hash, {"to": "analyst_01"}
        )
        self.store.record_event(
            self.analyst, "EV-001", EventType.ANALYZE.value, "2025-04-10T09:00:00Z", p_hash, {"tool": "volatility"}
        )
        self.store.record_event(
            self.analyst,
            "EV-001",
            EventType.NEAR_MISS_ALERT.value,
            "2025-04-10T09:05:00Z",
            p_hash,
            {"anti_forensics": "Timestomped"},
        )
        return self.store.create_checkpoint()

    def test_integration_full_lifecycle_and_inclusion_proof(self) -> None:
        cp = self._populate_sample_lifecycle()
        ok, errors = self.store.verify_full_log(trusted_checkpoint=cp)
        self.assertTrue(ok, f"Unexpected errors: {errors}")
        for seq in range(5):
            ok_inc, msg = self.store.verify_inclusion(seq, trusted_root=cp["merkle_root"])
            self.assertTrue(ok_inc, msg)

    def test_negative_rbac_unauthorized_actions(self) -> None:
        p_hash = sha256_hex(b"sample")
        # Auditor is read-only
        with self.assertRaises(AccessDeniedError):
            self.store.record_event(
                self.auditor, "EV-002", EventType.RECEIVE.value, "2025-04-10T10:00:00Z", p_hash, {}
            )
        # Analyst cannot RECEIVE raw evidence
        with self.assertRaises(AccessDeniedError):
            self.store.record_event(
                self.analyst, "EV-002", EventType.RECEIVE.value, "2025-04-10T10:00:00Z", p_hash, {}
            )
        # Collector cannot ARCHIVE
        with self.assertRaises(AccessDeniedError):
            self.store.record_event(
                self.collector, "EV-002", EventType.ARCHIVE.value, "2025-04-10T10:00:00Z", p_hash, {}
            )

    def test_tamper_field_modification(self) -> None:
        cp = self._populate_sample_lifecycle()
        self.store.conn.execute(
            "UPDATE custody_events SET timestamp = '2025-04-01T00:00:00Z' WHERE seq_id = 2"
        )
        self.store.conn.commit()
        ok, errors = self.store.verify_full_log(trusted_checkpoint=cp)
        self.assertFalse(ok)
        self.assertTrue(any("diverge" in e or "signature" in e for e in errors))

    def test_tamper_row_deletion_detected_by_merkle_missed_by_baseline(self) -> None:
        cp = self._populate_sample_lifecycle()
        # Delete last row in Merkle-CoC
        self.store.conn.execute("DELETE FROM custody_events WHERE seq_id = 4")
        self.store.conn.commit()
        ok_merkle, _ = self.store.verify_full_log(trusted_checkpoint=cp)
        self.assertFalse(ok_merkle)

        # Baseline store misses silent deletion
        base = BaselineCoCStore(self.tmp_path / "base.db")
        for i in range(5):
            base.record_event("EV-001", "RECEIVE", "u1", "COLLECTOR", f"2025-04-10T08:0{i}:00Z", "abc", {})
        base.conn.execute("DELETE FROM baseline_events WHERE seq_id = 5")
        base.conn.commit()
        ok_base, _ = base.verify_all()
        self.assertTrue(ok_base, "Baseline cannot detect silent row deletion")
        base.close()

    def test_tamper_reordering_and_rehash_forgery(self) -> None:
        cp = self._populate_sample_lifecycle()
        # Swap timestamps/metadata or swap two events' canonical content
        r1 = self.store.conn.execute(
            "SELECT canonical_json, leaf_hash, signature_hex FROM custody_events WHERE seq_id = 1"
        ).fetchone()
        r2 = self.store.conn.execute(
            "SELECT canonical_json, leaf_hash, signature_hex FROM custody_events WHERE seq_id = 2"
        ).fetchone()
        self.store.conn.execute(
            "UPDATE custody_events SET canonical_json=?, leaf_hash=?, signature_hex=? WHERE seq_id = 1",
            r2,
        )
        self.store.conn.execute(
            "UPDATE custody_events SET canonical_json=?, leaf_hash=?, signature_hex=? WHERE seq_id = 2",
            r1,
        )
        self.store.conn.commit()
        ok, _ = self.store.verify_full_log(trusted_checkpoint=cp)
        self.assertFalse(ok)

    def test_tamper_forged_signature(self) -> None:
        cp = self._populate_sample_lifecycle()
        self.store.conn.execute(
            "UPDATE custody_events SET signature_hex = ? WHERE seq_id = 0",
            ("00" * 64,),
        )
        self.store.conn.commit()
        ok, errors = self.store.verify_full_log(trusted_checkpoint=cp)
        self.assertFalse(ok)
        self.assertTrue(any("invalid Ed25519 signature" in e for e in errors))


if __name__ == "__main__":
    unittest.main(verbosity=2)
