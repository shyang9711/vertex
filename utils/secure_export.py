from __future__ import annotations

import json
import os
import tempfile

from pathlib import Path
from typing import Any

from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.scrypt import Scrypt
from cryptography.exceptions import InvalidTag


MAGIC = b"VERTEXEXPORT\x01"

SALT_SIZE = 16
NONCE_SIZE = 12
KEY_SIZE = 32

MIN_EXPORT_PASSWORD_LEN = 12
MAX_EXPORT_SIZE = 256 * 1024 * 1024

EXPORT_EXTENSION = ".vertexexport"


class SecureExportError(RuntimeError):
    pass


def _derive_key(password: str, salt: bytes) -> bytes:
    if not isinstance(password, str) or not password:
        raise SecureExportError(
            "An export password is required."
        )

    kdf = Scrypt(
        salt=salt,
        length=KEY_SIZE,
        n=2**17,
        r=8,
        p=1,
    )

    return kdf.derive(password.encode("utf-8"))


def encrypt_payload(
    payload: dict[str, Any],
    password: str,
) -> bytes:

    if len(password) < MIN_EXPORT_PASSWORD_LEN:
        raise SecureExportError(
            f"Use at least {MIN_EXPORT_PASSWORD_LEN} "
            "characters for the export password."
        )

    plaintext = json.dumps(
        payload,
        ensure_ascii=False,
        separators=(",", ":"),
        allow_nan=False,
    ).encode("utf-8")

    if len(plaintext) > MAX_EXPORT_SIZE:
        raise SecureExportError(
            "Export exceeds the supported size limit."
        )

    salt = os.urandom(SALT_SIZE)
    nonce = os.urandom(NONCE_SIZE)

    header = MAGIC + salt + nonce

    key = _derive_key(password, salt)

    encrypted = AESGCM(key).encrypt(
        nonce,
        plaintext,
        header,
    )

    return header + encrypted


def decrypt_payload(
    encrypted_data: bytes,
    password: str,
) -> dict[str, Any]:

    header_size = len(MAGIC) + SALT_SIZE + NONCE_SIZE

    if len(encrypted_data) < header_size + 16:
        raise SecureExportError(
            "Invalid Vertex export file."
        )

    if len(encrypted_data) > MAX_EXPORT_SIZE + header_size + 16:
        raise SecureExportError(
            "Export file exceeds the supported size limit."
        )

    if not encrypted_data.startswith(MAGIC):
        raise SecureExportError(
            "Unsupported or unencrypted export file."
        )

    salt_start = len(MAGIC)
    salt_end = salt_start + SALT_SIZE

    salt = encrypted_data[salt_start:salt_end]
    nonce = encrypted_data[salt_end:header_size]

    header = encrypted_data[:header_size]
    ciphertext = encrypted_data[header_size:]

    key = _derive_key(password, salt)

    try:
        plaintext = AESGCM(key).decrypt(
            nonce,
            ciphertext,
            header,
        )

    except InvalidTag as exc:
        raise SecureExportError(
            "Incorrect password or damaged export file."
        ) from exc

    try:
        payload = json.loads(
            plaintext.decode("utf-8")
        )

    except (UnicodeDecodeError, ValueError) as exc:
        raise SecureExportError(
            "Invalid export contents."
        ) from exc

    if not isinstance(payload, dict):
        raise SecureExportError(
            "Invalid export structure."
        )

    if payload.get("version") != 1:
        raise SecureExportError(
            "Unsupported export data version."
        )

    return payload


def write_secure_export(
    out_path: Path,
    payload: dict[str, Any],
    password: str,
) -> Path:

    out_path = Path(out_path)

    if out_path.suffix.lower() != EXPORT_EXTENSION:
        raise SecureExportError(
            f"Export files must use {EXPORT_EXTENSION}."
        )

    encrypted = encrypt_payload(
        payload,
        password,
    )

    out_path.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    temp_path = None

    try:
        with tempfile.NamedTemporaryFile(
            mode="wb",
            prefix=".vertex_export_",
            suffix=".tmp",
            dir=out_path.parent,
            delete=False,
        ) as f:

            temp_path = Path(f.name)

            f.write(encrypted)
            f.flush()
            os.fsync(f.fileno())

        os.replace(temp_path, out_path)

        return out_path

    finally:
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)


def read_secure_export(
    in_path: Path,
    password: str,
) -> dict[str, Any]:

    in_path = Path(in_path)

    if in_path.suffix.lower() != EXPORT_EXTENSION:
        raise SecureExportError(
            "Only encrypted Vertex export files "
            "are supported."
        )

    header_size = len(MAGIC) + SALT_SIZE + NONCE_SIZE
    limit = MAX_EXPORT_SIZE + header_size + 16

    with in_path.open("rb") as f:
        data = f.read(limit + 1)

    if len(data) > limit:
        raise SecureExportError(
            "Export file is too large."
        )

    return decrypt_payload(
        data,
        password,
    )