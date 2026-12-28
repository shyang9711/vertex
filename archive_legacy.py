from __future__ import annotations

import base64
import hashlib
import getpass
import json
import sys
import uuid

from datetime import datetime, timezone
from pathlib import Path


ROOT = Path(__file__).resolve().parent

if str(ROOT.parent) not in sys.path:
    sys.path.insert(0, str(ROOT.parent))

if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))


try:
    from vertex.utils.secure_export import (
        write_secure_export,
        read_secure_export,
    )

except ModuleNotFoundError as exc:

    if exc.name not in (
        "vertex",
        "vertex.utils",
        "vertex.utils.secure_export",
    ):
        raise

    from utils.secure_export import (
        write_secure_export,
        read_secure_export,
    )


DATA_ROOT = ROOT / "data"

ARCHIVE_ROOT = ROOT / "legacy_archives"

MAX_FILE_SIZE = 32 * 1024 * 1024

LEGACY_FILES = [
    "clients/clients.json.bak",
    "personnels/personnel.json",
]


def sha256_bytes(raw: bytes) -> str:

    return hashlib.sha256(raw).hexdigest()


def read_source(relative_path: str):

    path = DATA_ROOT / relative_path

    if not path.exists():

        raise FileNotFoundError(
            f"Legacy file missing: {relative_path}"
        )

    if not path.is_file():

        raise RuntimeError(
            "Invalid legacy file."
        )

    if not path.resolve().is_relative_to(
        DATA_ROOT.resolve()
    ):

        raise RuntimeError(
            "Invalid legacy file location."
        )

    current = path

    while current != DATA_ROOT:

        if current.is_symlink():

            raise RuntimeError(
                "Symbolic links are not supported."
            )

        current = current.parent

    with path.open("rb") as file:

        raw = file.read(MAX_FILE_SIZE + 1)

    if len(raw) > MAX_FILE_SIZE:

        raise RuntimeError(
            "Legacy file exceeds size limit."
        )

    if not raw:

        raise RuntimeError(
            "Legacy file is empty."
        )

    metadata = path.stat()

    return {
        "relative_path": relative_path,
        "size": len(raw),
        "sha256": sha256_bytes(raw),
        "modified_at": datetime.fromtimestamp(
            metadata.st_mtime,
            timezone.utc,
        ).isoformat(),
        "content_base64": base64.b64encode(
            raw
        ).decode("ascii"),
    }


def inspect_json(record: dict):

    raw = base64.b64decode(
        record["content_base64"],
        validate=True,
    )

    try:

        parsed = json.loads(
            raw.decode("utf-8-sig")
        )

    except (UnicodeDecodeError, json.JSONDecodeError):

        print("  JSON structure: Invalid or unsupported")
        print("  Original bytes will still be preserved.")

        return

    if isinstance(parsed, list):

        print("  JSON structure: List")
        print(f"  Records: {len(parsed)}")

    elif isinstance(parsed, dict):

        print("  JSON structure: Dictionary")
        print(f"  Root entries: {len(parsed)}")

    else:

        print(
            "  JSON structure:",
            type(parsed).__name__,
        )


def collect_sources():

    records = {}

    for relative_path in LEGACY_FILES:

        record = read_source(relative_path)

        records[relative_path] = record

    return records


def verify_archive(
    path: Path,
    password: str,
    expected_payload: dict,
):

    recovered = read_secure_export(
        path,
        password,
    )

    if recovered != expected_payload:

        raise RuntimeError(
            "Archive payload verification failed."
        )

    if recovered.get("archive_type") != (
        "vertex_retired_legacy_archive"
    ):

        raise RuntimeError(
            "Incorrect archive type."
        )

    for relative_path, record in (
        recovered["source_files"].items()
    ):

        raw = base64.b64decode(
            record["content_base64"],
            validate=True,
        )

        if len(raw) != record["size"]:

            raise RuntimeError(
                "Archived file size mismatch."
            )

        if sha256_bytes(raw) != record["sha256"]:

            raise RuntimeError(
                "Archived file checksum mismatch."
            )

        print(f"  Verified: {relative_path}")


def verify_sources(records: dict):

    for relative_path, original in records.items():

        current = read_source(relative_path)

        if (
            current["sha256"] != original["sha256"]
            or current["size"] != original["size"]
        ):

            raise RuntimeError(
                f"Original source changed: {relative_path}"
            )

        print(f"  Unchanged: {relative_path}")


def main():

    print("=" * 55)
    print("VERTEX — ENCRYPTED LEGACY ARCHIVE")
    print("=" * 55)

    records = collect_sources()

    print("\nLegacy files discovered:\n")

    for relative_path, record in records.items():

        print(relative_path)
        print(f"  Size: {record['size']:,} bytes")
        print(f"  Modified: {record['modified_at']}")

        inspect_json(record)

        print()

    print(
        "Total bytes:",
        f"{sum(r['size'] for r in records.values()):,}",
    )

    print(
        "\nThis operation will not modify vertex.db."
        "\nOriginal files will not be deleted."
    )

    confirmation = input(
        "\nType ARCHIVE to continue: "
    ).strip()

    if confirmation != "ARCHIVE":

        print("Operation cancelled.")
        return

    password = getpass.getpass(
        "\nArchive password (minimum 12 characters): "
    )

    if len(password) < 12:

        raise RuntimeError(
            "Archive password is too short."
        )

    confirm_password = getpass.getpass(
        "Confirm archive password: "
    )

    if password != confirm_password:

        raise RuntimeError(
            "Passwords do not match."
        )

    verify_sources(records)

    ARCHIVE_ROOT.mkdir(
        parents=True,
        exist_ok=True,
    )

    timestamp = datetime.now().strftime(
        "%Y%m%d_%H%M%S"
    )

    token = uuid.uuid4().hex[:12]

    destination = ARCHIVE_ROOT / (
        f"Vertex_Retired_Legacy_"
        f"{timestamp}_{token}.vertexexport"
    )

    if destination.exists():

        raise RuntimeError(
            "Archive destination already exists."
        )

    payload = {
        "version": 1,
        "archive_type": "vertex_retired_legacy_archive",
        "created_at": datetime.now(
            timezone.utc
        ).isoformat(),
        "source_files": records,
    }

    print("\nCreating encrypted archive...")

    write_secure_export(
        destination,
        payload,
        password,
    )

    print("\nVerifying encrypted archive...")

    verify_archive(
        destination,
        password,
        payload,
    )

    print("\nVerifying original source files...")

    verify_sources(records)

    print("\n" + "=" * 55)
    print("LEGACY ARCHIVE CREATED AND VERIFIED")
    print("=" * 55)

    print(f"\nArchive: {destination}")

    print(
        f"Archive size: "
        f"{destination.stat().st_size:,} bytes"
    )

    print(
        "\nAll original bytes have been preserved."
        "\nAll original files remain unchanged."
        "\nNo database records were modified."
        "\nNo plaintext files were deleted."
        "\nDo not import this archive through Vertex."
    )


if __name__ == "__main__":

    try:

        main()

    except KeyboardInterrupt:

        print("\nOperation cancelled.")
        sys.exit(1)

    except Exception as exc:

        print(
            "\nArchive creation failed:",
            type(exc).__name__,
        )

        print(
            "Original source files were not deleted."
        )

        sys.exit(1)