from __future__ import annotations

import hashlib
from dataclasses import dataclass

from cryptography.exceptions import InvalidSignature
from cryptography.hazmat.primitives import serialization
from cryptography.hazmat.primitives.asymmetric.ed25519 import (
    Ed25519PrivateKey,
    Ed25519PublicKey,
)


def sha256_bytes(data: bytes) -> bytes:
    return hashlib.sha256(data).digest()


def sha256_hex(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


@dataclass
class ActorKeyPair:
    actor_id: str
    role: str
    private_key: Ed25519PrivateKey
    public_key_hex: str

    @classmethod
    def generate(cls, actor_id: str, role: str, seed_bytes: bytes | None = None) -> "ActorKeyPair":
        if seed_bytes is not None:
            raw_seed = hashlib.sha256(seed_bytes).digest()
            priv = Ed25519PrivateKey.from_private_bytes(raw_seed)
        else:
            priv = Ed25519PrivateKey.generate()
        pub_bytes = priv.public_key().public_bytes(
            encoding=serialization.Encoding.Raw,
            format=serialization.PublicFormat.Raw,
        )
        return cls(
            actor_id=actor_id,
            role=role,
            private_key=priv,
            public_key_hex=pub_bytes.hex(),
        )

    def sign(self, message: bytes) -> str:
        return self.private_key.sign(message).hex()


def verify_signature(public_key_hex: str, message: bytes, signature_hex: str) -> bool:
    try:
        pub = Ed25519PublicKey.from_public_bytes(bytes.fromhex(public_key_hex))
        pub.verify(bytes.fromhex(signature_hex), message)
        return True
    except (ValueError, InvalidSignature):
        return False
