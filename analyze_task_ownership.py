from __future__ import annotations

import getpass
import re
import sys

from collections import Counter, defaultdict
from pathlib import Path


ROOT = Path(__file__).resolve().parent

if str(ROOT.parent) not in sys.path:
    sys.path.insert(0, str(ROOT.parent))

if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))


try:
    from vertex.utils.sql_store import (
        db_path,
        import_transaction,
        read_import_snapshot,
    )

    from vertex.utils.db_crypto import (
        verify_open,
        set_session_key,
    )

    from vertex.utils.helpers import (
        validate_client_uid,
        validate_client_uids,
    )

except ModuleNotFoundError:

    from utils.sql_store import (
        db_path,
        import_transaction,
        read_import_snapshot,
    )

    from utils.db_crypto import (
        verify_open,
        set_session_key,
    )

    from utils.helpers import (
        validate_client_uid,
        validate_client_uids,
    )


def normalize_name(value) -> str:

    return " ".join(
        str(value or "").strip().casefold().split()
    )


def parse_tax_id(value):

    raw = str(value or "").strip().casefold()

    if not raw:
        return None

    prefix = None

    if raw.startswith(("ein:", "ssn:")):

        prefix, raw = raw.split(":", 1)

    if not re.fullmatch(r"[0-9 -]+", raw):

        return None

    digits = re.sub(r"[^0-9]", "", raw)

    if len(digits) != 9:

        return None

    return prefix, digits


def client_tax_keys(client: dict) -> set:

    keys = set()

    is_individual = (
        bool(client.get("is_individual"))
        or normalize_name(
            client.get("entity_type")
        ) == "individual"
    )

    kind = "ssn" if is_individual else "ein"

    value = (
        client.get("ssn")
        if is_individual
        else client.get("ein")
    )

    parsed = parse_tax_id(value)

    if parsed:

        prefix, digits = parsed

        if prefix is None or prefix == kind:

            keys.add((kind, digits))

    return keys


def build_indexes(clients: list):

    validate_client_uids(clients)

    uid_index = {}

    tax_index = defaultdict(set)

    id_index = defaultdict(set)

    name_index = defaultdict(set)

    tax_conflicts = set()

    for client in clients:

        uid = client["uid"]

        uid_index[uid] = client

        tax_keys = client_tax_keys(client)

        for kind, digits in tax_keys:

            tax_index[(kind, digits)].add(uid)

            tax_index[(None, digits)].add(uid)

        legacy_id = str(
            client.get("id") or ""
        ).strip().casefold()

        if legacy_id:

            id_index[legacy_id].add(uid)

            parsed_id = parse_tax_id(legacy_id)

            if parsed_id:

                prefix, digits = parsed_id

                compatible = any(
                    value == digits
                    and (
                        prefix is None
                        or prefix == kind
                    )
                    for kind, value in tax_keys
                )

                if not compatible:

                    tax_conflicts.add(uid)

        for field in ("name", "dba"):

            name = normalize_name(
                client.get(field)
            )

            if name:

                name_index[name].add(uid)

    return {
        "uid": uid_index,
        "tax": tax_index,
        "id": id_index,
        "name": name_index,
        "tax_conflicts": tax_conflicts,
    }


def classify_task(task: dict, indexes: dict):

    association = task.get("association_type")

    client_uid = task.get("client_uid")

    # Previously migrated associations must never
    # fall back to a name, index or tax identifier.

    if association == "standalone":

        if client_uid:

            return "invalid_association", None

        return "existing_standalone", None

    if association == "orphaned":

        if client_uid:

            try:

                validate_client_uid(client_uid)

            except ValueError:

                return "invalid_uuid", None

        return "existing_orphaned", client_uid

    if association not in (None, "", "client"):

        return "invalid_association", None

    if client_uid:

        try:

            client_uid = validate_client_uid(
                client_uid
            )

        except ValueError:

            return "invalid_uuid", None

        if client_uid not in indexes["uid"]:

            return "missing_uuid_owner", client_uid

        return "existing_uuid_match", client_uid

    if association == "client":

        return "invalid_association", None

    # Legacy task information.

    raw_id = str(
        task.get("client_id") or ""
    ).strip().casefold()

    if raw_id.startswith("client:"):

        raw_id = raw_id.split(":", 1)[1]

    raw_name = (
        task.get("client_name")
        or task.get("company_name")
        or ""
    )

    name = normalize_name(raw_name)

    stored_index = task.get("client_idx")

    if stored_index is None:

        stored_index = task.get("company_idx")

    name_matches = indexes["name"].get(
        name, set()
    )

    stable_matches = set()

    if raw_id:

        parsed = parse_tax_id(raw_id)

        if parsed:

            stable_matches.update(
                indexes["tax"].get(
                    parsed, set()
                )
            )

        stable_matches.update(
            indexes["id"].get(
                raw_id, set()
            )
        )

    # Stored list indices are deliberately excluded
    # from candidate ownership matching.

    if len(stable_matches) > 1:

        return "ambiguous_identifier", None

    if len(stable_matches) == 1:

        uid = next(iter(stable_matches))

        if uid in indexes["tax_conflicts"]:

            return "client_identifier_conflict", None

        if not name:

            return "identifier_without_name", uid

        if uid not in name_matches:

            return "identifier_name_conflict", None

        return "legacy_identifier_match", uid

    if raw_id:

        return "unresolved_identifier", None

    if stored_index is not None:

        return "index_only", None

    if name_matches:

        return "name_only", None

    return "standalone_candidate", None


def analyze(clients: list, tasks: list):

    indexes = build_indexes(clients)

    counts = Counter()

    task_ids = set()

    completed_total = 0

    cancelled_total = 0

    recurring_total = 0

    details = defaultdict(list)

    for index, task in enumerate(tasks):

        if not isinstance(task, dict):

            raise ValueError(
                f"Invalid task record at index {index}."
            )

        task_id = str(
            task.get("id") or ""
        ).strip()

        if not task_id:

            counts["missing_task_id"] += 1

        elif task_id in task_ids:

            counts["duplicate_task_id"] += 1

        else:

            task_ids.add(task_id)

        completed = task.get("completed", [])

        cancelled = task.get("cancelled", [])

        if not isinstance(completed, list):

            raise ValueError(
                f"Invalid completion history at task {index}."
            )

        if not isinstance(cancelled, list):

            raise ValueError(
                f"Invalid cancellation history at task {index}."
            )

        completed_total += len(completed)

        cancelled_total += len(cancelled)

        recurrence = task.get("recurrence") or {}

        if not isinstance(recurrence, dict):

            raise ValueError(
                f"Invalid recurrence at task {index}."
            )

        if str(
            recurrence.get("freq") or "one-off"
        ).lower() != "one-off":

            recurring_total += 1

        status, candidate_uid = classify_task(
            task,
            indexes,
        )

        counts[status] += 1

        details[status].append(index + 1)

    return {
        "clients": len(clients),
        "tasks": len(tasks),
        "unique_client_uids": len(indexes["uid"]),
        "unique_task_ids": len(task_ids),
        "recurring_tasks": recurring_total,
        "completion_entries": completed_total,
        "cancellation_entries": cancelled_total,
        "client_identifier_conflicts": len(
            indexes["tax_conflicts"]
        ),
        "counts": counts,
        "details": details,
    }


def main():

    print("=" * 60)
    print("VERTEX — TASK OWNERSHIP ANALYSIS")
    print("=" * 60)

    path = db_path()

    print(f"\nDatabase: {path.resolve()}")

    if not path.is_file():

        raise FileNotFoundError(
            "Encrypted database does not exist."
        )

    password = getpass.getpass(
        "\nCurrent database password: "
    )

    if not verify_open(path, password):

        raise PermissionError(
            "Database password verification failed."
        )

    set_session_key(password)

    try:

        with import_transaction() as conn:

            snapshot = read_import_snapshot(conn)

        result = analyze(
            snapshot["clients"],
            snapshot["tasks"],
        )

        print("\nDATABASE INVENTORY")
        print("-" * 60)

        print(
            "Total clients:",
            result["clients"],
        )

        print(
            "Unique client UUIDs:",
            result["unique_client_uids"],
        )

        print(
            "Total tasks:",
            result["tasks"],
        )

        print(
            "Unique task IDs:",
            result["unique_task_ids"],
        )

        print(
            "Recurring tasks:",
            result["recurring_tasks"],
        )

        print(
            "Completion history entries:",
            result["completion_entries"],
        )

        print(
            "Cancellation history entries:",
            result["cancellation_entries"],
        )

        print(
            "Clients with conflicting identifiers:",
            result["client_identifier_conflicts"],
        )

        print("\nTASK OWNERSHIP ANALYSIS")
        print("-" * 60)

        categories = [
            "existing_uuid_match",
            "existing_standalone",
            "existing_orphaned",
            "legacy_identifier_match",
            "identifier_without_name",
            "identifier_name_conflict",
            "client_identifier_conflict",
            "ambiguous_identifier",
            "unresolved_identifier",
            "missing_uuid_owner",
            "index_only",
            "name_only",
            "standalone_candidate",
            "invalid_uuid",
            "invalid_association",
            "missing_task_id",
            "duplicate_task_id",
        ]

        for category in categories:

            count = result["counts"].get(
                category, 0
            )

            print(
                f"{category:<38} {count:>5}"
            )

        review_categories = [
            "identifier_without_name",
            "identifier_name_conflict",
            "client_identifier_conflict",
            "ambiguous_identifier",
            "unresolved_identifier",
            "missing_uuid_owner",
            "index_only",
            "name_only",
            "invalid_uuid",
            "invalid_association",
        ]

        review_count = sum(
            result["counts"].get(category, 0)
            for category in review_categories
        )

        print("\nMIGRATION SUMMARY")
        print("-" * 60)

        print(
            "Legacy identifier match candidates:",
            result["counts"].get(
                "legacy_identifier_match", 0
            ),
        )

        print(
            "Standalone candidates:",
            result["counts"].get(
                "standalone_candidate", 0
            ),
        )

        print(
            "Tasks requiring manual review:",
            review_count,
        )

        print("\n" + "=" * 60)
        print("TASK OWNERSHIP ANALYSIS COMPLETE")
        print("=" * 60)

        print(
            "\nNo client records were modified."
            "\nNo task records were modified."
            "\nNo UUIDs were generated."
            "\nNo ownership was reassigned."
            "\nNo plaintext exports were created."
        )

    finally:

        set_session_key(None)


if __name__ == "__main__":

    try:

        main()

    except KeyboardInterrupt:

        print("\nAnalysis cancelled.")

        sys.exit(1)

    except Exception as exc:

        print(
            "\nAnalysis failed:",
            type(exc).__name__,
        )

        print("Error:", str(exc))

        sys.exit(1)