from __future__ import annotations

import copy
import getpass
import sys

from collections import Counter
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
        write_import_snapshot,
        backup_db,
    )

    from vertex.utils.db_crypto import (
        verify_open,
        set_session_key,
    )

    from vertex.utils.helpers import (
        validate_client_uids,
        validate_client_uid,
    )

except ModuleNotFoundError:

    from utils.sql_store import (
        db_path,
        import_transaction,
        read_import_snapshot,
        write_import_snapshot,
        backup_db,
    )

    from utils.db_crypto import (
        verify_open,
        set_session_key,
    )

    from utils.helpers import (
        validate_client_uids,
        validate_client_uid,
    )


from analyze_task_ownership import (
    analyze,
    build_indexes,
    classify_task,
)


ASSOCIATION_FIELDS = {
    "client_uid",
    "association_type",
}


# Keep disabled until all application ownership
# paths have been migrated to permanent UUIDs.
ALLOW_COMMIT = False


def validate_task_ids(tasks: list):

    seen = set()

    for task in tasks:

        if not isinstance(task, dict):

            raise ValueError(
                "Invalid task record."
            )

        task_id = task.get("id")

        if (
            not isinstance(task_id, str)
            or not task_id.strip()
        ):

            raise ValueError(
                "A task has no valid identifier."
            )

        if task_id in seen:

            raise ValueError(
                "Duplicate task identifier."
            )

        seen.add(task_id)

    return seen


def validate_task_associations(
    tasks: list,
    clients: list,
):

    valid_uids = validate_client_uids(
        clients
    )

    validate_task_ids(tasks)

    counts = Counter()

    for task in tasks:

        association = task.get(
            "association_type"
        )

        uid = task.get("client_uid")

        if association == "client":

            uid = validate_client_uid(uid)

            if uid not in valid_uids:

                raise RuntimeError(
                    "Task references an unavailable client."
                )

        elif association == "standalone":

            if uid is not None:

                raise RuntimeError(
                    "Standalone task has a client UUID."
                )

        elif association == "orphaned":

            if uid is not None:

                validate_client_uid(uid)

        else:

            raise RuntimeError(
                "Invalid task association type."
            )

        counts[association] += 1

    return counts


def build_migrated_tasks(
    clients: list,
    tasks: list,
):

    validate_client_uids(clients)

    validate_task_ids(tasks)

    indexes = build_indexes(clients)

    updated_tasks = []

    counts = Counter()

    unresolved = Counter()

    for original in tasks:

        task = copy.deepcopy(original)

        status, candidate_uid = classify_task(
            task,
            indexes,
        )

        if status in (
            "existing_uuid_match",
            "legacy_identifier_match",
        ):

            task["association_type"] = "client"

            task["client_uid"] = (
                validate_client_uid(
                    candidate_uid
                )
            )

        elif status in (
            "standalone_candidate",
            "existing_standalone",
        ):

            task["association_type"] = (
                "standalone"
            )

            task["client_uid"] = None

        elif status in (
            "existing_orphaned",
            "missing_uuid_owner",
        ):

            task["association_type"] = (
                "orphaned"
            )

            task["client_uid"] = (
                candidate_uid
                if candidate_uid
                else None
            )

        else:

            # Do not guess historical ownership.
            unresolved[status] += 1

            continue

        counts[status] += 1

        updated_tasks.append(task)

    if unresolved:

        print("\nUnresolved task associations:")

        for status, count in sorted(
            unresolved.items()
        ):

            print(f"  {status}: {count}")

        raise RuntimeError(
            "Migration requires manual review."
        )

    validate_task_associations(
        updated_tasks,
        clients,
    )

    return updated_tasks, counts


def without_association_fields(
    task: dict,
) -> dict:

    return {
        key: value
        for key, value in task.items()
        if key not in ASSOCIATION_FIELDS
    }


def verify_preserved_task_data(
    original_tasks: list,
    updated_tasks: list,
):

    if len(original_tasks) != len(
        updated_tasks
    ):

        raise RuntimeError(
            "Task count changed."
        )

    original_ids = validate_task_ids(
        original_tasks
    )

    updated_ids = validate_task_ids(
        updated_tasks
    )

    if original_ids != updated_ids:

        raise RuntimeError(
            "Task identifiers changed."
        )

    for original, updated in zip(
        original_tasks,
        updated_tasks,
    ):

        if (
            without_association_fields(
                original
            )
            != without_association_fields(
                updated
            )
        ):

            raise RuntimeError(
                "Unexpected task data modification."
            )

        previous_uid = original.get(
            "client_uid"
        )

        if (
            previous_uid
            and previous_uid
            != updated.get("client_uid")
        ):

            raise RuntimeError(
                "Existing task client UUID changed."
            )


def migrate_task_ownership(
    *,
    dry_run: bool = True,
    expected_snapshot: dict | None = None,
):

    if not dry_run and not ALLOW_COMMIT:

        raise PermissionError(
            "Task ownership commit is disabled. "
            "Complete application integration first."
        )

    result = {
        "clients": 0,
        "tasks": 0,
        "client_tasks": 0,
        "standalone_tasks": 0,
        "orphaned_tasks": 0,
        "changed_tasks": 0,
        "recurring_tasks": 0,
        "completion_entries": 0,
        "cancellation_entries": 0,
        "backup_created": False,
        "committed": False,
    }

    with import_transaction() as conn:

        before = read_import_snapshot(
            conn
        )

        if (
            expected_snapshot is not None
            and before != expected_snapshot
        ):

            raise RuntimeError(
                "Database changed after preview. "
                "Run the preview again."
            )

        clients = before["clients"]

        original_tasks = before["tasks"]

        inventory = analyze(
            clients,
            original_tasks,
        )

        updated_tasks, _ = (
            build_migrated_tasks(
                clients,
                original_tasks,
            )
        )

        verify_preserved_task_data(
            original_tasks,
            updated_tasks,
        )

        associations = (
            validate_task_associations(
                updated_tasks,
                clients,
            )
        )

        result["clients"] = len(
            clients
        )

        result["tasks"] = len(
            original_tasks
        )

        result["client_tasks"] = (
            associations.get("client", 0)
        )

        result["standalone_tasks"] = (
            associations.get("standalone", 0)
        )

        result["orphaned_tasks"] = (
            associations.get("orphaned", 0)
        )

        result["recurring_tasks"] = (
            inventory["recurring_tasks"]
        )

        result["completion_entries"] = (
            inventory["completion_entries"]
        )

        result["cancellation_entries"] = (
            inventory["cancellation_entries"]
        )

        result["changed_tasks"] = sum(
            original != updated
            for original, updated in zip(
                original_tasks,
                updated_tasks,
            )
        )

        if dry_run:

            return result

        if result["changed_tasks"] == 0:

            return result

        backup = backup_db(
            force=True,
            protected=True,
        )

        if backup is None:

            raise RuntimeError(
                "Protected database backup failed."
            )

        result["backup_created"] = True

        expected = copy.deepcopy(before)

        expected["tasks"] = updated_tasks

        write_import_snapshot(
            conn,
            expected,
            {"tasks"},
        )

        after = read_import_snapshot(
            conn
        )

        if after != expected:

            raise RuntimeError(
                "Database verification failed."
            )

        verify_preserved_task_data(
            original_tasks,
            after["tasks"],
        )

        validate_task_associations(
            after["tasks"],
            after["clients"],
        )

    result["committed"] = True

    return result


def print_summary(result: dict):

    print("\nTASK UUID MIGRATION PREVIEW")

    print("-" * 55)

    labels = [
        ("Total clients", "clients"),
        ("Total tasks", "tasks"),
        ("Client-associated tasks", "client_tasks"),
        ("Standalone tasks", "standalone_tasks"),
        ("Orphaned tasks", "orphaned_tasks"),
        ("Tasks requiring changes", "changed_tasks"),
        ("Recurring tasks", "recurring_tasks"),
        ("Completion history entries", "completion_entries"),
        ("Cancellation history entries", "cancellation_entries"),
    ]

    for label, key in labels:

        print(
            f"{label:<38}"
            f"{result[key]:>6}"
        )

    print("-" * 55)


def main():

    print("=" * 60)

    print(
        "VERTEX — PERMANENT TASK OWNERSHIP MIGRATION"
    )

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

            baseline = read_import_snapshot(
                conn
            )

        preview = migrate_task_ownership(
            dry_run=True,
            expected_snapshot=baseline,
        )

        print_summary(preview)

        if not ALLOW_COMMIT:

            print(
                "\nPREVIEW VALIDATION PASSED"
                "\nCommit is intentionally disabled."
                "\nNo database records were modified."
            )

            return

        if preview["changed_tasks"] == 0:

            print(
                "\nAll task associations are valid."
                "\nNo database changes were necessary."
            )

            return

        confirmation = input(
            "\nType MIGRATE to continue: "
        ).strip()

        if confirmation != "MIGRATE":

            print("Migration cancelled.")

            return

        result = migrate_task_ownership(
            dry_run=False,
            expected_snapshot=baseline,
        )

        # Independently reopen the database.
        with import_transaction() as conn:

            persisted = read_import_snapshot(
                conn
            )

        expected_tasks, _ = (
            build_migrated_tasks(
                baseline["clients"],
                baseline["tasks"],
            )
        )

        expected = copy.deepcopy(
            baseline
        )

        expected["tasks"] = (
            expected_tasks
        )

        if persisted != expected:

            raise RuntimeError(
                "Persisted database differs from "
                "the expected migration result."
            )

        validate_task_associations(
            persisted["tasks"],
            persisted["clients"],
        )

        print("\n" + "=" * 60)

        print(
            "TASK OWNERSHIP MIGRATION VERIFIED"
        )

        print("=" * 60)

        print_summary(result)

        print(
            "Protected backup:",
            "Created"
            if result["backup_created"]
            else "Not required",
        )

        print(
            "Transaction:",
            "Committed"
            if result["committed"]
            else "No changes required",
        )

    finally:

        set_session_key(None)


if __name__ == "__main__":

    try:

        main()

    except KeyboardInterrupt:

        print("\nOperation cancelled.")

        sys.exit(1)

    except Exception as exc:

        print(
            "\nOperation failed:",
            type(exc).__name__,
        )

        print("Error:", str(exc))

        print(
            "\nPreserve the database and "
            "any protected backups."
        )

        sys.exit(1)