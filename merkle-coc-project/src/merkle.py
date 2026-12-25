from __future__ import annotations

from typing import List, Tuple

from .crypto_utils import sha256_bytes

LEAF_PREFIX = b"\x00"
NODE_PREFIX = b"\x01"
EMPTY_ROOT = sha256_bytes(b"").hex()


def hash_leaf(data: bytes) -> bytes:
    """RFC 6962 domain-separated leaf hash."""
    return sha256_bytes(LEAF_PREFIX + data)


def hash_internal(left: bytes, right: bytes) -> bytes:
    """RFC 6962 domain-separated internal node hash."""
    return sha256_bytes(NODE_PREFIX + left + right)


class MerkleTree:
    """Append-only binary Merkle Tree supporting O(log N) inclusion proofs."""

    def __init__(self, leaf_hashes: List[bytes] | None = None) -> None:
        self.leaves: List[bytes] = list(leaf_hashes) if leaf_hashes else []
        self._levels: List[List[bytes]] = []
        self._rebuild()

    def _rebuild(self) -> None:
        if not self.leaves:
            self._levels = []
            return
        levels: List[List[bytes]] = [list(self.leaves)]
        cur = levels[0]
        while len(cur) > 1:
            nxt: List[bytes] = []
            for i in range(0, len(cur), 2):
                left = cur[i]
                right = cur[i + 1] if i + 1 < len(cur) else cur[i]
                nxt.append(hash_internal(left, right))
            levels.append(nxt)
            cur = nxt
        self._levels = levels

    def _append_incremental(self, leaf: bytes) -> int:
        self.leaves.append(leaf)
        if not self._levels:
            self._levels = [[leaf]]
            return 0
        self._levels[0].append(leaf)
        idx = len(self._levels[0]) - 1
        lvl = 0
        while len(self._levels[lvl]) > 1:
            parent_idx = idx // 2
            left = self._levels[lvl][parent_idx * 2]
            right_pos = parent_idx * 2 + 1
            right = self._levels[lvl][right_pos] if right_pos < len(self._levels[lvl]) else left
            parent_hash = hash_internal(left, right)
            if lvl + 1 == len(self._levels):
                self._levels.append([parent_hash])
            elif parent_idx == len(self._levels[lvl + 1]):
                self._levels[lvl + 1].append(parent_hash)
            else:
                self._levels[lvl + 1][parent_idx] = parent_hash
            idx = parent_idx
            lvl += 1
        return len(self.leaves) - 1

    def append_data(self, raw_data: bytes) -> int:
        return self._append_incremental(hash_leaf(raw_data))

    def append_leaf_hash(self, leaf_hash: bytes) -> int:
        return self._append_incremental(leaf_hash)

    @classmethod
    def from_raw_items(cls, items: List[bytes]) -> "MerkleTree":
        return cls([hash_leaf(item) for item in items])

    @property
    def size(self) -> int:
        return len(self.leaves)

    def root(self) -> str:
        if not self._levels:
            return EMPTY_ROOT
        return self._levels[-1][0].hex()

    def get_inclusion_proof(self, index: int) -> List[Tuple[str, str]]:
        """Return sibling hashes as list of ('L'|'R', hex_digest)."""
        if index < 0 or index >= len(self.leaves):
            raise IndexError(f"Leaf index {index} out of range (size={len(self.leaves)})")
        proof: List[Tuple[str, str]] = []
        idx = index
        for level in self._levels[:-1]:
            if idx % 2 == 0:
                sibling_idx = idx + 1 if idx + 1 < len(level) else idx
                proof.append(("R", level[sibling_idx].hex()))
            else:
                sibling_idx = idx - 1
                proof.append(("L", level[sibling_idx].hex()))
            idx //= 2
        return proof

    @staticmethod
    def verify_inclusion_proof(
        raw_data: bytes, proof: List[Tuple[str, str]], expected_root: str
    ) -> bool:
        cur = hash_leaf(raw_data)
        for direction, sibling_hex in proof:
            sibling = bytes.fromhex(sibling_hex)
            if direction == "L":
                cur = hash_internal(sibling, cur)
            elif direction == "R":
                cur = hash_internal(cur, sibling)
            else:
                return False
        return cur.hex() == expected_root
