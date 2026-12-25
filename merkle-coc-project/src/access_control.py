from __future__ import annotations

from enum import Enum
from typing import Dict, Set

from .schema import EventType


class Role(str, Enum):
    COLLECTOR = "COLLECTOR"
    CUSTODIAN = "CUSTODIAN"
    ANALYST = "ANALYST"
    AUDITOR = "AUDITOR"


ROLE_PERMISSIONS: Dict[str, Set[str]] = {
    Role.COLLECTOR.value: {
        EventType.RECEIVE.value,
        EventType.HANDOVER.value,
        EventType.NEAR_MISS_ALERT.value,
    },
    Role.CUSTODIAN.value: {
        EventType.HANDOVER.value,
        EventType.ARCHIVE.value,
        EventType.NEAR_MISS_ALERT.value,
    },
    Role.ANALYST.value: {
        EventType.ANALYZE.value,
        EventType.HANDOVER.value,
        EventType.NEAR_MISS_ALERT.value,
    },
    Role.AUDITOR.value: set(),  # Read-only verification role
}


class AccessDeniedError(PermissionError):
    """Raised when an actor attempts an unauthorized Chain-of-Custody action."""


def authorize_action(role: str, event_type: str) -> None:
    allowed = ROLE_PERMISSIONS.get(role)
    if allowed is None or event_type not in allowed:
        raise AccessDeniedError(
            f"RBAC denied: role '{role}' is not permitted to record event '{event_type}'."
        )
