from __future__ import annotations

import json
from dataclasses import asdict, dataclass
from enum import Enum
from typing import Any, Dict


class EventType(str, Enum):
    """Custody & incident reporting event taxonomy.

    Maps forensic chain-of-custody stages (RECEIVE, HANDOVER, ANALYZE, ARCHIVE)
    with safety-science proactive reporting (NEAR_MISS_ALERT) inspired by
    Ebert et al. (2025), DOI: 10.1093/cybsec/tyaf019.
    """

    RECEIVE = "RECEIVE"
    HANDOVER = "HANDOVER"
    ANALYZE = "ANALYZE"
    NEAR_MISS_ALERT = "NEAR_MISS_ALERT"
    ARCHIVE = "ARCHIVE"


@dataclass(frozen=True)
class EvidenceEvent:
    """Canonical schema for a single Chain-of-Custody event."""

    seq_id: int
    evidence_id: str
    event_type: str
    actor_id: str
    actor_role: str
    timestamp: str
    payload_hash: str
    metadata: Dict[str, Any]
    prev_root: str

    def canonical_dict(self) -> Dict[str, Any]:
        return {
            "seq_id": self.seq_id,
            "evidence_id": self.evidence_id,
            "event_type": self.event_type,
            "actor_id": self.actor_id,
            "actor_role": self.actor_role,
            "timestamp": self.timestamp,
            "payload_hash": self.payload_hash,
            "metadata": self.metadata,
            "prev_root": self.prev_root,
        }

    def canonical_bytes(self) -> bytes:
        return json.dumps(
            self.canonical_dict(), sort_keys=True, separators=(",", ":"), ensure_ascii=False
        ).encode("utf-8")

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)
