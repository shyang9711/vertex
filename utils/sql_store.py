"""
SQLCipher persistence for Vertex.

All normal application data operations require
an encrypted SQLCipher database.

Legacy JSON migration and automatic retirement
are temporarily disabled pending verified
transactional migration support.
"""

from __future__ import annotations

import json
import time
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
from typing import Any, Iterator

SCHEMA_VERSION = 1

try:
    from vertex.utils.app_logging import get_logger
    from vertex.utils.db_crypto import (
        DatabaseLockedError,
        apply_key,
        apply_rekey,
        current_key,
        get_sqlite,
        is_plaintext_sqlite,
        purge_plaintext_db_copies,
        set_session_key,
        try_unlock_from_keyring,
        verify_open,
        sqlite_file_uri,
    )
except ModuleNotFoundError:
    from utils.app_logging import get_logger
    from utils.db_crypto import (
        DatabaseLockedError,
        apply_key,
        apply_rekey,
        current_key,
        get_sqlite,
        is_plaintext_sqlite,
        purge_plaintext_db_copies,
        set_session_key,
        try_unlock_from_keyring,
        verify_open,
        sqlite_file_uri,
    )

LOG = get_logger("sql_store")

_LIST_TABLES = {
    "clients": "client_id",
    "account_managers": "manager_id",
    "tasks": "task_id",
}

_MISSING_JSON_MIGRATED = False
_MISSING_JSON_MIGRATING = False
_READY_CACHE: bool | None = None
_SKIP_DB_BACKUP = False
_LAST_BACKUP_MONO = 0.0
_BACKUP_DEBOUNCE_SEC = 2.0
BACKUP_KEEP = 7


def _io():
    try:
        from vertex.utils import io as m
    except ModuleNotFoundError:
        from utils import io as m
    return m


def db_path() -> Path:
    return _io().DATA_ROOT / "vertex.db"


def sql_db_ready() -> bool:

    global _READY_CACHE

    _READY_CACHE = False

    try:

        path = db_path()

        if not path.is_file():
            return False

        if path.stat().st_size < 64:
            return False

        if is_plaintext_sqlite(path):
            return False

        key = current_key()

        if not key:
            return False

        with _connect() as conn:

            row = conn.execute(
                """
                SELECT value
                FROM meta
                WHERE key = 'schema_version'
                """
            ).fetchone()

            if row is None:
                return False

            if int(row[0]) != SCHEMA_VERSION:
                return False

            tables = {
                row[0]
                for row in conn.execute(
                    """
                    SELECT name
                    FROM sqlite_master
                    WHERE type = 'table'
                    """
                ).fetchall()
            }

            required_tables = {
                "meta",
                "clients",
                "account_managers",
                "tasks",
                "monthly_state",
                "json_files",
            }

            if not required_tables.issubset(tables):
                return False

        _READY_CACHE = True

        return True

    except Exception:

        _READY_CACHE = False

        return False


def _require_key(path: Path, *, creating: bool) -> str:
    path = Path(path)

    if path.exists() and is_plaintext_sqlite(path):
        raise DatabaseLockedError(
            "Plaintext databases are prohibited. "
            "Complete database encryption before continuing."
        )

    key = current_key()

    if key:
        return key

    if creating and not path.exists():
        raise DatabaseLockedError(
            "Set a database password before creating vertex.db."
        )

    if path.exists():
        try_unlock_from_keyring(path)
        key = current_key()

        if key:
            return key

    raise DatabaseLockedError(
        "The encrypted database is locked."
    )


@contextmanager
def _connect(
    *,
    create: bool = False,
) -> Iterator[Any]:

    path = db_path()

    if create:
        path.parent.mkdir(
            parents=True,
            exist_ok=True,
        )

    elif not path.is_file():
        raise FileNotFoundError(
            "The encrypted Vertex database is missing."
        )

    key = _require_key(
        path,
        creating=create,
    )

    sqlite = get_sqlite()

    mode = "rwc" if create else "rw"

    conn = sqlite.connect(
        sqlite_file_uri(path, mode=mode),
        uri=True,
        timeout=30.0,
    )

    try:
        apply_key(conn, key)

        cipher_info = conn.execute(
            "PRAGMA cipher_version"
        ).fetchone()

        if not cipher_info or not cipher_info[0]:
            raise RuntimeError(
                "SQLCipher encryption is unavailable."
            )

        conn.execute(
            "SELECT count(*) FROM sqlite_master"
        ).fetchone()

        conn.execute("PRAGMA foreign_keys = ON")
        conn.execute("PRAGMA journal_mode = DELETE")
        conn.execute("PRAGMA synchronous = FULL")
        conn.execute("PRAGMA temp_store = MEMORY")
        conn.execute("PRAGMA secure_delete = ON")

        yield conn

        conn.commit()

    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass

        raise

    finally:
        conn.close()

@contextmanager
def import_transaction() -> Iterator[Any]:
    """
    Perform an atomic import using one SQLCipher connection.

    All database reads and writes during the import must use
    this connection.

    _connect() handles commit, rollback and connection cleanup.
    """

    with _connect() as conn:

        conn.execute("BEGIN IMMEDIATE")

        yield conn

def read_import_snapshot(conn: Any) -> dict:
    """
    Read all importable SQL data using the active transaction.
    """

    monthly_row = conn.execute(
        """
        SELECT payload
        FROM monthly_state
        WHERE id = 1
        """
    ).fetchone()

    monthly_state = (
        _loads(monthly_row[0])
        if monthly_row
        else {}
    )

    if not isinstance(monthly_state, dict):
        raise RuntimeError(
            "Invalid monthly state in database."
        )

    match_rule_rows = conn.execute(
        """
        SELECT name, payload
        FROM json_files
        WHERE kind = ?
        ORDER BY name
        """,
        ("match_rules",),
    ).fetchall()

    match_rules = {
        str(name): _loads(payload)
        for name, payload in match_rule_rows
    }

    return {
        "clients": _load_list(
            conn, "clients"
        ),
        "account_managers": _load_list(
            conn, "account_managers"
        ),
        "tasks": _load_list(
            conn, "tasks"
        ),
        "monthly_state": monthly_state,
        "match_rules": match_rules,
    }


def write_import_snapshot(
    conn: Any,
    snapshot: dict,
    changed_sections: set[str],
) -> None:
    """
    Write imported records using the existing transaction.

    This function never commits, opens another connection,
    or creates additional backups.
    """

    if "clients" in changed_sections:

        _replace_list(
            conn,
            "clients",
            "client_id",
            snapshot["clients"],
        )

    if "account_managers" in changed_sections:

        _replace_list(
            conn,
            "account_managers",
            "manager_id",
            snapshot["account_managers"],
        )

    if "tasks" in changed_sections:

        _replace_list(
            conn,
            "tasks",
            "task_id",
            snapshot["tasks"],
        )

    if "monthly_state" in changed_sections:

        conn.execute(
            """
            INSERT OR REPLACE INTO monthly_state
                (id, payload)
            VALUES (1, ?)
            """,
            (
                _dumps(
                    snapshot["monthly_state"]
                ),
            ),
        )

    if "match_rules" in changed_sections:

        for filename, contents in (
            snapshot["match_rules"].items()
        ):

            conn.execute(
                """
                INSERT INTO json_files
                    (kind, name, payload)
                VALUES (?, ?, ?)
                ON CONFLICT(kind, name) DO NOTHING
                """,
                (
                    "match_rules",
                    filename,
                    _dumps(contents),
                ),
            )

def migrate_client_uids(
    *,
    dry_run: bool = True,
) -> dict:
    """
    Assign permanent UUIDs to existing encrypted client records.

    Creates a protected backup before making changes.

    Does not modify tasks, account managers, monthly state,
    match rules, or existing client attributes.
    """

    import copy

    try:
        from vertex.utils.helpers import (
            assign_missing_client_uids,
            validate_client_uids,
        )
    except ModuleNotFoundError:
        from utils.helpers import (
            assign_missing_client_uids,
            validate_client_uids,
        )

    if not sql_db_ready():
        raise DatabaseLockedError(
            "The encrypted database is unavailable."
        )

    stats = {
        "total_clients": 0,
        "existing_uids": 0,
        "assigned_uids": 0,
        "backup_created": False,
        "dry_run": dry_run,
        "committed": False,
    }

    with import_transaction() as conn:

        before = read_import_snapshot(conn)

        original_clients = before["clients"]

        updated_clients = copy.deepcopy(
            original_clients
        )

        existing = validate_client_uids(
            original_clients,
            allow_missing=True,
        )

        assigned = assign_missing_client_uids(
            updated_clients
        )

        stats["total_clients"] = len(
            original_clients
        )

        stats["existing_uids"] = len(existing)

        stats["assigned_uids"] = assigned

        # Verify that UUID assignment is the only change.
        for original, updated in zip(
            original_clients,
            updated_clients,
        ):

            original_data = dict(original)
            updated_data = dict(updated)

            original_uid = original_data.pop(
                "uid", None
            )

            updated_uid = updated_data.pop(
                "uid", None
            )

            if original_data != updated_data:
                raise RuntimeError(
                    "Unexpected client data modification."
                )

            if original_uid and original_uid != updated_uid:
                raise RuntimeError(
                    "An existing client UUID was changed."
                )

        if dry_run:
            return stats

        if assigned == 0:
            return stats

        backup = backup_db(
            force=True,
            protected=True,
        )

        if backup is None:
            raise RuntimeError(
                "Could not create protected migration backup."
            )

        stats["backup_created"] = True

        expected = copy.deepcopy(before)

        expected["clients"] = updated_clients

        write_import_snapshot(
            conn,
            expected,
            {"clients"},
        )

        # Verify all sections before committing.
        after = read_import_snapshot(conn)

        if after != expected:
            raise RuntimeError(
                "Client UUID migration verification failed."
            )

        validate_client_uids(
            after["clients"]
        )

    stats["committed"] = True

    LOG.info(
        "Client UUID migration committed: "
        "total=%s existing=%s assigned=%s",
        stats["total_clients"],
        stats["existing_uids"],
        stats["assigned_uids"],
    )

    return stats

def _init_schema(conn: Any) -> None:
    conn.executescript(
        """
        CREATE TABLE IF NOT EXISTS meta (
            key TEXT PRIMARY KEY,
            value TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS clients (
            sort_idx INTEGER PRIMARY KEY,
            client_id TEXT,
            payload TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS account_managers (
            sort_idx INTEGER PRIMARY KEY,
            manager_id TEXT,
            payload TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS tasks (
            sort_idx INTEGER PRIMARY KEY,
            task_id TEXT,
            payload TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS monthly_state (
            id INTEGER PRIMARY KEY CHECK (id = 1),
            payload TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS json_files (
            kind TEXT NOT NULL,
            name TEXT NOT NULL,
            payload TEXT NOT NULL,
            PRIMARY KEY (kind, name)
        );
        """
    )


def _dumps(obj: Any) -> str:
    return json.dumps(obj, ensure_ascii=False, default=str)


def _loads(
    text: str,
    default: Any = None,
) -> Any:

    try:
        return json.loads(text)

    except (ValueError, TypeError) as exc:
        raise RuntimeError(
            "Invalid stored database payload."
        ) from exc


def _replace_list(
    conn: Any,
    table: str,
    id_field: str,
    rows: list,
) -> int:

    if (
        table not in _LIST_TABLES
        or _LIST_TABLES[table] != id_field
    ):
        raise ValueError(
            "Unsupported database table."
        )

    if not isinstance(rows, list):
        raise TypeError(
            "Database records must be a list."
        )

    prepared = []

    # Validate all records before deleting existing data.
    for i, obj in enumerate(rows):

        if not isinstance(obj, dict):
            raise ValueError(
                f"Invalid record at index {i}."
            )

        prepared.append(
            (
                i,
                str(obj.get("id") or ""),
                _dumps(obj),
            )
        )

    conn.execute(
        f"DELETE FROM {table}"
    )

    conn.executemany(
        f"""
        INSERT INTO {table}
            (sort_idx, {id_field}, payload)
        VALUES (?, ?, ?)
        """,
        prepared,
    )

    return len(prepared)


def _load_list(
    conn: Any,
    table: str,
) -> list:

    if table not in _LIST_TABLES:
        raise ValueError(
            "Unsupported database table."
        )

    rows = conn.execute(
        f"""
        SELECT payload
        FROM {table}
        ORDER BY sort_idx
        """
    ).fetchall()

    out = []

    for (payload,) in rows:

        obj = _loads(payload)

        if not isinstance(obj, dict):
            raise RuntimeError(
                "Invalid record in database table."
            )

        out.append(obj)

    return out


def load_clients_payloads() -> list:
    with _connect() as conn:
        return _load_list(conn, "clients")


def save_clients_payloads(clients: list) -> None:

    try:
        from vertex.utils.helpers import (
            validate_client_uids,
        )
    except ModuleNotFoundError:
        from utils.helpers import (
            validate_client_uids,
        )

    validate_client_uids(clients)

    backup_db()

    with _connect() as conn:

        _replace_list(
            conn,
            "clients",
            "client_id",
            clients,
        )


def load_account_managers_payloads() -> list:
    with _connect() as conn:
        return _load_list(conn, "account_managers")


def save_account_managers_payloads(managers: list) -> None:
    backup_db()
    with _connect() as conn:
        _replace_list(conn, "account_managers", "manager_id", managers)


def load_tasks_payloads() -> list:
    with _connect() as conn:
        return _load_list(conn, "tasks")


def save_tasks_payloads(tasks: list) -> None:
    backup_db()
    with _connect() as conn:
        _replace_list(conn, "tasks", "task_id", tasks)


def load_monthly_state_payload() -> dict:
    with _connect() as conn:
        row = conn.execute(
            """
            SELECT payload
            FROM monthly_state
            WHERE id = 1
            """
        ).fetchone()

    if row is None:
        return {}

    data = _loads(row[0])

    if not isinstance(data, dict):
        raise RuntimeError(
            "Invalid monthly state in encrypted database."
        )

    return data


def save_monthly_state_payload(blob: dict) -> None:
    if not isinstance(blob, dict):
        raise TypeError(
            "Monthly state must be a dictionary."
        )

    payload = _dumps(blob)

    backup_db()

    with _connect() as conn:
        conn.execute(
            """
            INSERT OR REPLACE INTO monthly_state
                (id, payload)
            VALUES (1, ?)
            """,
            (payload,),
        )


def load_json_file(kind: str, name: str) -> Any | None:
    with _connect() as conn:
        row = conn.execute(
            "SELECT payload FROM json_files WHERE kind = ? AND name = ?",
            (kind, name),
        ).fetchone()
    if not row:
        return None
    return _loads(row[0], default=None)


def save_json_file(kind: str, name: str, obj: Any) -> None:
    payload = _dumps(obj)
    backup_db()
    with _connect() as conn:
        conn.execute(
            """
            INSERT INTO json_files (kind, name, payload)
            VALUES (?, ?, ?)
            ON CONFLICT(kind, name) DO UPDATE SET payload = excluded.payload
            """,
            (kind, name, payload),
        )


def load_json_files(kind: str) -> dict[str, Any]:
    with _connect() as conn:
        rows = conn.execute(
            "SELECT name, payload FROM json_files WHERE kind = ? ORDER BY name",
            (kind,),
        ).fetchall()
    out: dict[str, Any] = {}
    for name, payload in rows:
        out[str(name)] = _loads(payload, default={})
    return out


def save_json_files(kind: str, files: dict[str, Any]) -> int:
    if not isinstance(files, dict):
        raise TypeError(
            "Files must be a dictionary."
        )

    prepared = []

    for name, obj in files.items():

        if not isinstance(name, str) or not name:
            raise ValueError(
                "Invalid stored filename."
            )

        prepared.append(
            (kind, name, _dumps(obj))
        )
    backup_db()
    with _connect() as conn:
        
        conn.execute("DELETE FROM json_files WHERE kind = ?", (kind,))
        conn.executemany(
            """
            INSERT INTO json_files (kind, name, payload) VALUES (?, ?, ?)
            """,
            prepared,
        )
        return len(prepared)


def json_file_exists(kind: str, name: str) -> bool:
    with _connect() as conn:
        row = conn.execute(
            "SELECT 1 FROM json_files WHERE kind = ? AND name = ?",
            (kind, name),
        ).fetchone()
    return row is not None


def backup_db(
    *,
    keep: int | None = None,
    force: bool = False,
    protected: bool = False,
) -> Path | None:

    import os
    import uuid

    global _LAST_BACKUP_MONO

    if _SKIP_DB_BACKUP and not force:
        return None

    now = time.monotonic()

    if (
        not force
        and (now - _LAST_BACKUP_MONO)
        < _BACKUP_DEBOUNCE_SEC
    ):
        return None

    path = db_path()
    temp_path = None

    try:

        if not path.exists():
            if force:
                raise FileNotFoundError(
                    "Database does not exist."
                )
            return None

        if not path.is_file() or path.stat().st_size < 64:
            raise RuntimeError(
                "Invalid source database."
            )

        if is_plaintext_sqlite(path):
            raise DatabaseLockedError(
                "Plaintext database backups are prohibited."
            )

        key = _require_key(
            path,
            creating=False,
        )

        if not verify_open(path, key):
            raise DatabaseLockedError(
                "Cannot verify the source database."
            )

        keep_n = max(
            1,
            int(
                keep if keep is not None else
                getattr(_io(), "BACKUP_KEEP", BACKUP_KEEP)
            ),
        )

        backups_dir = path.parent / "backups"

        backups_dir.mkdir(
            parents=True,
            exist_ok=True,
        )

        ts = datetime.now().strftime(
            "%Y%m%d_%H%M%S_%f"
        )

        if protected:
            protected_dir = backups_dir / "protected"

            protected_dir.mkdir(
                parents=True,
                exist_ok=True,
            )

            dest = protected_dir / f"pre_import_{ts}.db"

        else:
            dest = backups_dir / f"vertex_{ts}.db"

        temp_path = backups_dir / (
            f".vertex_{uuid.uuid4().hex}.tmp"
        )

        sqlite = get_sqlite()

        src = sqlite.connect(
            sqlite_file_uri(path, mode="ro"),
            uri=True,
            timeout=30.0,
        )

        try:
            apply_key(src, key)

            src.execute(
                "SELECT count(*) FROM sqlite_master"
            ).fetchone()

            src.execute("PRAGMA temp_store = MEMORY")

            dst = sqlite.connect(
                sqlite_file_uri(temp_path, mode="rwc"),
                uri=True,
                timeout=30.0,
            )

            try:
                apply_key(dst, key)

                cipher = dst.execute(
                    "PRAGMA cipher_version"
                ).fetchone()

                if not cipher or not cipher[0]:
                    raise RuntimeError(
                        "SQLCipher is unavailable."
                    )

                dst.execute(
                    "PRAGMA temp_store = MEMORY"
                )

                src.backup(dst)
                dst.commit()

            finally:
                dst.close()

        finally:
            src.close()

        if not temp_path.is_file():
            raise RuntimeError(
                "Backup was not created."
            )

        if is_plaintext_sqlite(temp_path):
            raise RuntimeError(
                "Backup encryption verification failed."
            )

        if not verify_open(temp_path, key):
            raise RuntimeError(
                "Encrypted backup cannot be reopened."
            )

        # Verify structural integrity before publishing.
        check = sqlite.connect(
            sqlite_file_uri(temp_path, mode="ro"),
            uri=True,
            timeout=30.0,
        )

        try:
            apply_key(check, key)

            rows = check.execute(
                "PRAGMA integrity_check"
            ).fetchall()

            if rows != [("ok",)]:
                raise RuntimeError(
                    "Backup integrity verification failed."
                )

        finally:
            check.close()

        with temp_path.open("r+b") as f:
            os.fsync(f.fileno())

        os.replace(temp_path, dest)

        _LAST_BACKUP_MONO = time.monotonic()

        if not protected:

            existing = sorted(
                backups_dir.glob("vertex_*.db"),
                key=lambda p: p.stat().st_mtime,
                reverse=True,
            )

            for old in existing[keep_n:]:
                try:
                    old.unlink()

                except OSError:
                    LOG.warning(
                        "Could not remove an expired backup."
                    )

        LOG.info(
            "Verified encrypted database backup created."
        )

        return dest

    except Exception as exc:

        LOG.error(
            "Database backup failed: %s",
            type(exc).__name__,
        )

        if force:
            raise

        return None

    finally:

        if temp_path is not None:

            for suffix in (
                "",
                "-journal",
                "-wal",
                "-shm",
            ):
                try:
                    Path(
                        str(temp_path) + suffix
                    ).unlink(missing_ok=True)

                except OSError:
                    LOG.warning(
                        "Could not remove temporary backup artifact."
                    )


def purge_plaintext_backups() -> int:
    """Remove unencrypted vertex_*.db copies left over from before SQLCipher."""
    path = db_path()
    n = purge_plaintext_db_copies(path.parent / "backups")
    n += purge_plaintext_db_copies(path.parent)
    leftover = path.with_name(path.name + ".plain.bak")
    if leftover.exists() and is_plaintext_sqlite(leftover):
        try:
            leftover.unlink()
            n += 1
        except Exception:
            pass
    if n:
        LOG.info("Removed %s plaintext database leftover(s)", n)
    return n


def change_db_password(old: str, new: str) -> None:
    global _READY_CACHE

    path = db_path()

    if not path.is_file():
        raise FileNotFoundError(str(path))

    if not verify_open(path, old):
        raise PermissionError(
            "Current database password is incorrect."
        )

    if not isinstance(new, str) or len(new) < 8:
        raise ValueError(
            "New password must contain at least 8 characters."
        )

    if old == new:
        raise ValueError(
            "The new password must be different."
        )

    # Establish a verified session before creating a backup.
    set_session_key(old)

    pre_backup = backup_db(force=True)

    if pre_backup is None:
        raise RuntimeError(
            "Could not create the pre-change backup."
        )

    sqlite = get_sqlite()

    conn = sqlite.connect(
        sqlite_file_uri(path, mode="rw"),
        uri=True,
        timeout=30.0,
    )

    try:
        apply_key(conn, old)

        conn.execute(
            "SELECT count(*) FROM sqlite_master"
        ).fetchone()

        apply_rekey(conn, new)

        conn.commit()

    finally:
        conn.close()

    _READY_CACHE = False

    if not verify_open(path, new):

        if verify_open(path, old):
            set_session_key(old)
        else:
            set_session_key(None)

        raise RuntimeError(
            "Database password change could not be verified. "
            "The pre-change backup has been preserved."
        )

    set_session_key(new)

    if not sql_db_ready():
        raise RuntimeError(
            "The database password changed, but the "
            "database schema could not be verified."
        )

    try:
        post_backup = backup_db(force=True)

        if post_backup is None:
            raise RuntimeError(
                "Post-change backup was not created."
            )

    except Exception:
        LOG.error(
            "Database password changed, but the "
            "post-change backup failed."
        )

        raise RuntimeError(
            "The database password was changed successfully, "
            "but a new backup could not be created. "
            "Use the new password when reopening Vertex."
        )

    LOG.info(
        "Database password changed and new backup verified."
    )


@contextmanager
def _no_db_backup() -> Iterator[None]:
    global _SKIP_DB_BACKUP
    prev = _SKIP_DB_BACKUP
    _SKIP_DB_BACKUP = True
    try:
        yield
    finally:
        _SKIP_DB_BACKUP = prev


def ensure_schema() -> None:
    global _READY_CACHE
    now = datetime.now().isoformat(timespec="seconds")
    with _connect(create=True) as conn:
        _init_schema(conn)
        conn.execute(
            "INSERT OR IGNORE INTO meta (key, value) VALUES (?, ?)",
            ("schema_version", str(SCHEMA_VERSION)),
        )
        conn.execute(
            "INSERT OR IGNORE INTO meta (key, value) VALUES (?, ?)",
            ("migrated_at", now),
        )
    _READY_CACHE = True


def sql_has_list(table: str) -> bool:
    """True when that SQL table already has at least one row."""
    if table not in _LIST_TABLES or not sql_db_ready():
        return False
    try:
        with _connect() as conn:
            row = conn.execute(f"SELECT 1 FROM {table} LIMIT 1").fetchone()
        return row is not None
    except Exception:
        return False


def sql_has_monthly_state() -> bool:
    if not sql_db_ready():
        return False
    try:
        with _connect() as conn:
            row = conn.execute("SELECT 1 FROM monthly_state WHERE id = 1 LIMIT 1").fetchone()
        return row is not None
    except Exception:
        return False


def sql_has_any_match_rules() -> bool:
    if not sql_db_ready():
        return False
    try:
        with _connect() as conn:
            row = conn.execute(
                "SELECT 1 FROM json_files WHERE kind = ? LIMIT 1",
                ("match_rules",),
            ).fetchone()
        return row is not None
    except Exception:
        return False


def _json_file_present(path: Path) -> bool:
    try:
        p = Path(path)
        return p.exists() and p.stat().st_size > 0
    except Exception:
        return False


def _json_still_needed() -> bool:
    """True when a live JSON file still holds data that SQL does not."""
    if not sql_db_ready():
        return True
    io = _io()

    def _list_pending(path: Path, table: str) -> bool:
        if sql_has_list(table) or not _json_file_present(path):
            return False
        raw = io._read_json_file(path, [])
        return isinstance(raw, list) and len(raw) > 0

    if _list_pending(io.DATA_FILE, "clients"):
        return True
    if _list_pending(io.ACCOUNT_MANAGERS_FILE, "account_managers"):
        return True
    if _list_pending(io.TASKS_FILE, "tasks"):
        return True
    if _json_file_present(io.MONTHLY_STATE_FILE) and not sql_has_monthly_state():
        raw = io._read_json_file(io.MONTHLY_STATE_FILE, {})
        if isinstance(raw, dict) and raw:
            return True
    if io.MATCH_RULES_DIR.exists() and any(io.MATCH_RULES_DIR.glob("*.json")) and not sql_has_any_match_rules():
        return True
    return False


def _retire_json_if_safe() -> None:
    """
    Automatic legacy data deletion is disabled.

    Preserve legacy files until migration has been
    completed and independently verified.
    """
    return


def migrate_missing_json_to_sql() -> dict:
    """
    Automatic legacy migration is temporarily disabled.
    """

    return {
        "clients": 0,
        "account_managers": 0,
        "tasks": 0,
        "monthly_state": 0,
        "match_rules": 0,
    }


def migrate_json_to_sql(
    *,
    clients: list | None = None,
    account_managers: list | None = None,
    tasks: list | None = None,
    overwrite: bool = False,
) -> dict:
    """
    Legacy migration is temporarily disabled until
    verified transactional migration is implemented.
    """

    raise PermissionError(
        "Legacy database migration is temporarily disabled "
        "pending verified transactional migration support."
    )