"""
Data IO functions for loading, saving, and importing/exporting client data.
"""

from __future__ import annotations

import json
import os
import sys
import copy
import shutil
from pathlib import Path
from typing import List, Dict, Any
from datetime import datetime

# Import path handling
try:
    from vertex.utils.app_logging import get_logger
    from vertex.utils.helpers import (
        ensure_relation_dict,
        ensure_relation_link,
        normalize_logs,
        normalize_ein_digits,
        normalize_ssn_digits,
        normalize_phone_digits,
        tokenize,
        _account_manager_key,
        _account_manager_id_from_key,
        remove_stale_back_links,
    )
except ModuleNotFoundError:
    from utils.app_logging import get_logger
    from utils.helpers import (
        ensure_relation_dict,
        ensure_relation_link,
        normalize_logs,
        normalize_ein_digits,
        normalize_ssn_digits,
        normalize_phone_digits,
        tokenize,
        _account_manager_key,
        _account_manager_id_from_key,
        remove_stale_back_links,
    )

try:
    from tkinter import messagebox
except ImportError:
    messagebox = None

LOG = get_logger("io")

class TransactionalImportError(RuntimeError):
    """An import cannot be completed safely."""

    pass

# Data directory setup (same as client_manager.py)
def portable_root() -> Path:
    """For EXE: folder that contains vertex.exe (NOT _MEI). For source run: script directory."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    try:
        return Path(__file__).resolve().parent.parent
    except NameError:
        return Path(os.getcwd()).resolve()


def appdata_root() -> Path:
    """Get AppData directory for Vertex."""
    base = os.environ.get("LOCALAPPDATA") or os.environ.get("APPDATA") or str(Path.home())
    return Path(base) / "Vertex"


# Prefer a sibling "data" folder next to the EXE (portable install),
# but if it doesn't exist and can't be created, fall back to AppData.
_PORTABLE = portable_root() / "data"
try:
    _PORTABLE.mkdir(parents=True, exist_ok=True)
    DATA_ROOT = _PORTABLE
except Exception:
    DATA_ROOT = appdata_root() / "data"
    DATA_ROOT.mkdir(parents=True, exist_ok=True)

CLIENTS_DIR      = DATA_ROOT / "clients"
TASKS_DIR        = DATA_ROOT / "tasks"
MATCH_RULES_DIR  = DATA_ROOT / "match_rules"
MONTHLY_DATA_DIR = DATA_ROOT / "monthly_data"
VENDOR_LISTS_DIR = DATA_ROOT / "vendor_lists"

# Log folder at same level as data folder (e.g. .../log next to .../data)
LOG_DIR = DATA_ROOT.parent / "log"
LOG_DIR.mkdir(parents=True, exist_ok=True)

for _p in (CLIENTS_DIR, TASKS_DIR, MATCH_RULES_DIR, MONTHLY_DATA_DIR, VENDOR_LISTS_DIR):
    _p.mkdir(parents=True, exist_ok=True)

DATA_DIR  = CLIENTS_DIR
DATA_FILE = CLIENTS_DIR / "clients.json"

ACCOUNT_MANAGERS_FILE = CLIENTS_DIR / "account_managers.json"
TASKS_FILE            = TASKS_DIR / "tasks.json"
MONTHLY_STATE_FILE    = MONTHLY_DATA_DIR / "monthly_state.json"
MIGRATIONS_FILE       = DATA_ROOT / "migrations.json"
DB_FILE               = DATA_ROOT / "vertex.db"

# Export _read_json_file and _write_json_file for use by other modules if needed
# (They're used internally but may be needed elsewhere)


def _read_json_file(path: Path, default):
    """Read JSON file, return default on error."""
    try:
        if not path.exists():
            return default
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return default


def _write_json_file(path: Path, obj) -> None:
    """Write JSON file, creating parent directories if needed."""
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(obj, indent=2, ensure_ascii=False), encoding="utf-8")


# -------------------- Backups --------------------
# Number of timestamped copies to retain per file (clients.json, tasks.json).
BACKUP_KEEP = 7


def backup_file(path: Path, keep: int = BACKUP_KEEP) -> Path | None:
    """
    Snapshot the current on-disk file into a sibling ``backups/`` folder using a
    timestamped name, then prune to the newest ``keep`` copies.

    Only an existing, non-empty file is backed up, so we never overwrite good
    history with an empty/half-written file. Returns the backup path on success,
    otherwise None. Never raises.
    """
    try:
        path = Path(path)
        if not path.exists() or path.stat().st_size == 0:
            return None
        backups_dir = path.parent / "backups"
        backups_dir.mkdir(parents=True, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        dest = backups_dir / f"{path.stem}_{ts}{path.suffix}"
        n = 1
        while dest.exists():
            dest = backups_dir / f"{path.stem}_{ts}_{n}{path.suffix}"
            n += 1
        shutil.copy2(path, dest)
        # Keep only the newest `keep` snapshots for this file.
        existing = sorted(
            backups_dir.glob(f"{path.stem}_*{path.suffix}"),
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        )
        for old in existing[keep:]:
            try:
                old.unlink()
            except Exception:
                pass
        return dest
    except Exception as e:
        LOG.warning("backup_file failed for %s: %s", path, e)
        return None


def latest_valid_backup(path: Path) -> Path | None:
    """
    Return the newest snapshot in the sibling ``backups/`` folder that contains
    parseable JSON, or None if there is none. Never raises.
    """
    try:
        path = Path(path)
        backups_dir = path.parent / "backups"
        if not backups_dir.exists():
            return None
        candidates = sorted(
            backups_dir.glob(f"{path.stem}_*{path.suffix}"),
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        )
        for c in candidates:
            try:
                json.loads(c.read_text(encoding="utf-8"))
                return c
            except Exception:
                continue
        return None
    except Exception as e:
        LOG.warning("latest_valid_backup failed for %s: %s", path, e)
        return None


def _sql():
    try:
        from vertex.utils import sql_store as m
    except ModuleNotFoundError:
        from utils import sql_store as m
    return m


def sql_db_ready() -> bool:
    try:
        return bool(_sql().sql_db_ready())
    except Exception:
        return False

def require_encrypted_database():
    try:
        from vertex.utils.db_crypto import DatabaseLockedError
    except ModuleNotFoundError:
        from utils.db_crypto import DatabaseLockedError

    if not sql_db_ready():
        LOG.warning(
            "Storage operation blocked: encrypted database unavailable"
        )

        raise DatabaseLockedError(
            "The encrypted database is unavailable. "
            "Plaintext storage is prohibited."
        )

    return _sql()

def migrate_json_to_sql(**kwargs):
    return _sql().migrate_json_to_sql(**kwargs)


def backup_db(**kwargs):
    return _sql().backup_db(**kwargs)


def ensure_json_migrated_to_sql() -> dict:
    """
    Automatic legacy migration is disabled.

    Normal application operations must use the
    encrypted database exclusively.
    """

    return {}


def retire_json_artifacts() -> dict:
    """
    Automatic deletion of legacy data is disabled.

    Legacy files and backups must remain intact
    until migration has been verified.
    """

    LOG.warning(
        "Automatic legacy data retirement is disabled."
    )

    return {
        "removed": [],
        "errors": [],
    }

def _is_primary_clients_path(path: Path | None) -> bool:
    if path is None:
        return True

    try:
        return Path(path).resolve() == DATA_FILE.resolve()

    except Exception:
        return False

def load_account_managers() -> list:
    sql = require_encrypted_database()

    data = sql.load_account_managers_payloads()

    if not isinstance(data, list):
        raise RuntimeError(
            "Invalid account manager data in encrypted database."
        )

    return data


def save_account_managers(managers: list) -> None:
    if not isinstance(managers, list):
        raise TypeError(
            "Account managers must be a list."
        )

    sql = require_encrypted_database()
    sql.save_account_managers_payloads(managers)


def load_tasks_list(path: Path | None = None) -> list:
    sql = require_encrypted_database()

    if path is not None:
        if Path(path).resolve() != TASKS_FILE.resolve():
            raise PermissionError(
                "Loading tasks from external plaintext files "
                "is prohibited."
            )

    data = sql.load_tasks_payloads()

    if not isinstance(data, list):
        raise RuntimeError(
            "Invalid task data in encrypted database."
        )

    return data


def save_tasks_list(
    tasks: list,
    path: Path | None = None,
) -> None:

    if not isinstance(tasks, list):
        raise TypeError("Tasks must be a list.")

    if path is not None:
        if Path(path).resolve() != TASKS_FILE.resolve():
            raise PermissionError(
                "Saving tasks to external plaintext "
                "files is prohibited."
            )

    sql = require_encrypted_database()

    sql.save_tasks_payloads(tasks)


def load_monthly_state() -> dict:
    sql = require_encrypted_database()

    data = sql.load_monthly_state_payload()

    if not isinstance(data, dict):
        raise RuntimeError(
            "Invalid monthly state in encrypted database."
        )

    return data


def save_monthly_state(blob: dict) -> None:
    if not isinstance(blob, dict):
        raise TypeError(
            "Monthly state must be a dictionary."
        )

    sql = require_encrypted_database()
    sql.save_monthly_state_payload(blob)


def load_match_rules_map() -> dict:
    sql = require_encrypted_database()

    data = sql.load_json_files("match_rules")

    if not isinstance(data, dict):
        raise RuntimeError(
            "Invalid match rules in encrypted database."
        )

    return data


def save_match_rule(filename: str, contents) -> None:
    filename = validate_import_filename(
        filename,
        ".json",
    )

    sql = require_encrypted_database()

    sql.save_json_file(
        "match_rules",
        filename,
        contents,
    )


def match_rule_exists(filename: str) -> bool:
    filename = validate_import_filename(
        filename,
        ".json",
    )

    sql = require_encrypted_database()

    return bool(
        sql.json_file_exists(
            "match_rules",
            filename,
        )
    )


def _clients_from_raw_list(data) -> List[Dict[str, Any]]:
    if not isinstance(data, list):
        return []
    out = []
    for c in data:
        c = dict(c) if isinstance(c, dict) else {}

        # Core
        c.setdefault("name","")
        c.setdefault("dba","")
        c.setdefault("ein","")
        c.setdefault("ssn","")
        c.setdefault("file_location","")
        c.setdefault("memo","")

        # client extended fields
        c.setdefault("addr1","")
        c.setdefault("addr2","")
        c.setdefault("city","")
        c.setdefault("state","")
        c.setdefault("zip","")
        c.setdefault("acct_mgr","")
        c.setdefault("edd_number","")
        c.setdefault("sales_tax_account","")
        c.setdefault("entity_type","")

        # Tax rates
        c.setdefault("ui_rate","")
        c.setdefault("sales_tax_rate","")
        c.setdefault("other_tax_rates","")
        c.setdefault("tax_rates_last_checked","")

        # Personnel - migrate officers to relations if present
        relations = c.get("relations")
        if relations is None:
            legacy = c.get("owner","")
            relations = [legacy] if legacy else []
        norm_offs: List[Dict[str,str]] = []
        if isinstance(relations, list):
            for x in relations:
                norm_offs.append(ensure_relation_dict(x))
        elif isinstance(relations, dict):
            norm_offs.append(ensure_relation_dict(relations))
        else:
            norm_offs = [ensure_relation_dict(relations)] if relations else []

        # Migrate any remaining officers to relations
        officers = c.get("officers", []) or []
        if officers:
            for o in officers:
                if isinstance(o, dict):
                    norm_offs.append(ensure_relation_dict(o))
            c.pop("officers", None)

        normalized_relations = []
        for rel in norm_offs:
            rel_link = ensure_relation_link(rel)
            if rel_link.get("id"):
                normalized_relations.append(rel_link)
            else:
                normalized_relations.append(ensure_relation_dict(rel))

        c["relations"] = normalized_relations
        c.pop("owner", None)
        c.pop("post_save_links", None)

        emps = c.get("employees", [])
        if isinstance(emps, list):
            c["employees"] = [ensure_relation_dict(x) for x in emps]
        elif isinstance(emps, dict):
            c["employees"] = [ensure_relation_dict(emps)]
        else:
            c["employees"] = []

        c.setdefault("logs", [])
        c["logs"] = normalize_logs(c.get("logs", []))
        c.setdefault("work_items", [])
        if not isinstance(c.get("work_items"), list):
            c["work_items"] = []
        c.setdefault("active_work", {})
        if not isinstance(c.get("active_work"), dict):
            c["active_work"] = {}

        out.append(c)
    return out


def load_clients(
    path: Path | None = None,
    _from_backup: bool = False,
) -> List[Dict[str, Any]]:

    if _from_backup:
        raise PermissionError(
            "Plaintext backup recovery is prohibited "
            "during normal application operation."
        )

    if not _is_primary_clients_path(path):
        raise PermissionError(
            "Loading clients from external plaintext "
            "files is prohibited."
        )

    sql = require_encrypted_database()

    data = sql.load_clients_payloads()

    if not isinstance(data, list):
        raise RuntimeError(
            "Invalid client data in encrypted database."
        )

    return _clients_from_raw_list(data)


def _normalize_clients_for_io(items: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    Create a clean list of client dicts ready to be written to JSON.
    Used by both save_clients() and Export All.
    """
    out: List[Dict[str, Any]] = []
    for c in items:
        cc = dict(c)

        # Normalize relations/employees
        # For relations, preserve id format for entity links, but also keep all data fields
        normalized_relations = []
        for o in cc.get("relations", []):
            # Check if it's an entity link (has id)
            rel_link = ensure_relation_link(o)  # This now preserves all fields
            if rel_link.get("id"):
                # Entity link - ensure_relation_link already preserves all fields
                normalized_relations.append(rel_link)
            else:
                # Person relation (no link) - just normalize
                normalized_relations.append(ensure_relation_dict(o))
        cc["relations"] = normalized_relations
        cc["employees"] = [ensure_relation_dict(o) for o in cc.get("employees", [])]
        
        # Ensure officers field is removed (migrated to relations)
        cc.pop("officers", None)
        
        # Remove post_save_links - it should not be saved to JSON
        cc.pop("post_save_links", None)

        # Ensure keys exist
        for k, v in {
            "name":"", "dba":"", "ein":"", "ssn":"", "file_location":"", "memo":"",
            "addr1":"", "addr2":"", "city":"", "state":"", "zip":"",
            "acct_mgr":"", "edd_number":"", "sales_tax_account":"", "entity_type":"",
            "ui_rate":"", "sales_tax_rate":"", "other_tax_rates":"",
            "tax_rates_last_checked":"", "logs":[], "work_items":[], "active_work":{}
        }.items():

            if k not in cc:
                cc[k] = v

        # Drop derived fields
        cc.pop("emails", None)
        cc.pop("phones", None)

        out.append(cc)
    return out


def save_clients(
    items: List[Dict[str, Any]],
    path: Path | None = None,
) -> None:

    if not isinstance(items, list):
        raise TypeError("Clients must be a list.")

    sql = require_encrypted_database()

    if path is not None:
        if Path(path).resolve() != DATA_FILE.resolve():
            raise PermissionError(
                "Saving client data to external plaintext "
                "files is prohibited."
            )

    remove_stale_back_links(
        items,
        log=LOG,
    )

    to_save = _normalize_clients_for_io(items)

    sql.save_clients_payloads(to_save)

    LOG.info(
        "save_clients: wrote %s clients to encrypted database",
        len(to_save),
    )


def migrate_tasks_client_to_client(tasks_path: Path, remove_old_keys: bool = True) -> dict:
    """
    Convert tasks.json:
      company_idx  -> client_idx
      company_name -> client_name

    remove_old_keys=True will remove company_* fields after copying.
    """
    tasks = load_tasks_list(tasks_path)
    if not isinstance(tasks, list):
        return {"updated": 0, "skipped": 0, "error": "tasks.json is not a list"}

    updated = 0
    skipped = 0

    for t in tasks:
        if not isinstance(t, dict):
            skipped += 1
            continue

        changed = False

        # idx
        if "client_idx" not in t and "company_idx" in t:
            t["client_idx"] = t.get("company_idx")
            changed = True
        if remove_old_keys and "company_idx" in t:
            t.pop("company_idx")
            changed = True

        # name
        if "client_name" not in t and "company_name" in t:
            t["client_name"] = t.get("company_name")
            changed = True
        if remove_old_keys and "company_name" in t:
            t.pop("company_name")
            changed = True

        if changed:
            updated += 1

    if updated > 0:
        save_tasks_list(tasks, tasks_path)

    return {"updated": updated, "skipped": skipped}


def migrate_tasks_client_id_to_ein_ssn(tasks_path: Path, clients: List[Dict[str, Any]]) -> dict:
    """
    Migrate tasks: update client_id to match the EIN or SSN of the entity it belongs to.
    
    For each task, finds the entity by:
    1. client_idx (if available)
    2. client_name (if available) 
    3. existing client_id (if available)
    
    Then updates the task's client_id to the entity's EIN (preferred) or SSN.
    """
    tasks = load_tasks_list(tasks_path)
    if not isinstance(tasks, list):
        return {"updated": 0, "skipped": 0, "error": "tasks.json is not a list"}
    
    if not isinstance(clients, list):
        return {"updated": 0, "skipped": 0, "error": "clients is not a list"}

    updated = 0
    skipped = 0
    not_found = 0
    
    # Build lookup maps for efficient matching
    clients_by_idx = {i: c for i, c in enumerate(clients) if isinstance(c, dict)}
    clients_by_name = {}
    clients_by_id = {}
    clients_by_ein = {}
    clients_by_ssn = {}
    
    for i, c in enumerate(clients):
        if not isinstance(c, dict):
            continue
        
        # Index map (already done above, but for clarity)
        clients_by_idx[i] = c
        
        # Name map (case-insensitive)
        name = (c.get("name") or "").strip()
        if name:
            clients_by_name[name.casefold()] = c
        
        # ID map
        cid = str(c.get("id", "") or "").strip()
        if cid:
            clients_by_id[cid] = c
        
        # EIN map (normalized)
        ein = normalize_ein_digits(c.get("ein", "") or "")
        if ein:
            clients_by_ein[ein] = c
        
        # SSN map (normalized)
        ssn = normalize_ssn_digits(c.get("ssn", "") or "")
        if ssn:
            clients_by_ssn[ssn] = c

    for t in tasks:
        if not isinstance(t, dict):
            skipped += 1
            continue
        
        # Find the entity this task belongs to
        entity = None
        
        # 1) Try by client_idx
        t_idx = t.get("client_idx")
        if isinstance(t_idx, int) and t_idx in clients_by_idx:
            entity = clients_by_idx[t_idx]
        
        # 2) Try by client_name
        if entity is None:
            t_name = (t.get("client_name") or "").strip()
            if t_name:
                entity = clients_by_name.get(t_name.casefold())
        
        # 3) Try by existing client_id
        if entity is None:
            t_cid = str(t.get("client_id", "") or "").strip()
            if t_cid:
                # Try direct match
                entity = clients_by_id.get(t_cid)
                # Try EIN match
                if entity is None:
                    ein_normalized = normalize_ein_digits(t_cid)
                    if ein_normalized:
                        entity = clients_by_ein.get(ein_normalized)
                # Try SSN match
                if entity is None:
                    ssn_normalized = normalize_ssn_digits(t_cid)
                    if ssn_normalized:
                        entity = clients_by_ssn.get(ssn_normalized)
        
        if entity is None:
            not_found += 1
            skipped += 1
            continue
        
        # Get EIN or SSN from entity (prefer EIN)
        ein = normalize_ein_digits(entity.get("ein", "") or "")
        ssn = normalize_ssn_digits(entity.get("ssn", "") or "")
        
        # Determine new client_id value
        new_client_id = None
        if ein:
            new_client_id = ein
        elif ssn:
            new_client_id = ssn
        
        if not new_client_id:
            # Entity has no EIN or SSN, skip
            skipped += 1
            continue
        
        # Update client_id if it's different (normalize current for comparison)
        current_client_id = str(t.get("client_id", "") or "").strip()
        current_normalized = normalize_ein_digits(current_client_id) or normalize_ssn_digits(current_client_id)
        
        # Update if different or if current is not normalized
        if current_normalized != new_client_id or current_client_id != new_client_id:
            t["client_id"] = new_client_id
            updated += 1
        else:
            skipped += 1

    if updated > 0:
        save_tasks_list(tasks, tasks_path)

    return {
        "updated": updated,
        "skipped": skipped,
        "not_found": not_found
    }


def migrate_officers_to_relations(clients: List[Dict[str, Any]], remove_old_key: bool = True) -> dict:
    """
    Migrate per-client 'officers' -> 'relations', then optionally remove 'officers'.

    Rules:
      - Officers are normalized with ensure_relation_dict
      - Officers are appended into relations if not a duplicate
      - Deduping prefers id if present; else uses (name/email/phone) case-insensitive
      - Returns stats for UI reporting
    """
    updated_clients = 0
    moved = 0
    skipped_dupes = 0
    removed_keys = 0

    def _norm(s: str) -> str:
        return (s or "").strip().casefold()

    def _dedupe_key(o: dict) -> str:
        o = ensure_relation_dict(o)
        lid = str(o.get("id") or o.get("linked_client_id") or "").strip()
        if lid:
            return f"link:{lid}"
        email = _norm(str(o.get("email") or ""))
        phone = normalize_phone_digits(str(o.get("phone") or ""))
        name = _norm(str(o.get("name") or ""))
        return f"p:{name}|{email}|{phone}"

    for c in clients or []:
        if not isinstance(c, dict):
            continue

        if "officers" not in c:
            continue

        officers = c.get("officers")
        if officers is None:
            officers_list = []
        elif isinstance(officers, list):
            officers_list = officers
        elif isinstance(officers, dict):
            officers_list = [officers]
        else:
            # string/other legacy
            officers_list = [officers]

        # Ensure relations exists + normalized
        rels = c.get("relations")
        if rels is None:
            rels_list: List[Dict[str, Any]] = []
        elif isinstance(rels, list):
            rels_list = rels
        elif isinstance(rels, dict):
            rels_list = [rels]
        else:
            rels_list = [rels] if rels else []

        rels_list = [ensure_relation_dict(x) for x in rels_list]

        existing = set()
        for r in rels_list:
            existing.add(_dedupe_key(r))

        did_change = False
        for off in officers_list:
            od = ensure_relation_dict(off)
            k = _dedupe_key(od)
            if k in existing:
                skipped_dupes += 1
                continue
            rels_list.append(od)
            existing.add(k)
            moved += 1
            did_change = True

        # Write back normalized relations
        c["relations"] = rels_list

        # Remove officers key
        if remove_old_key and "officers" in c:
            c.pop("officers", None)
            removed_keys += 1
            did_change = True

        if did_change:
            updated_clients += 1

    return {
        "clients_touched": updated_clients,
        "officers_moved": moved,
        "officer_dupes_skipped": skipped_dupes,
        "officers_keys_removed": removed_keys,
    }


def _deep_merge_no_overwrite(dst, src):
    """
    Merge src into dst WITHOUT overwriting existing values.
    - dict: recurse; only fill missing keys
    - list: if both lists, append items that aren't already present (simple equality)
    - other: keep dst as-is
    """
    if isinstance(dst, dict) and isinstance(src, dict):
        for k, v in src.items():
            if k not in dst:
                dst[k] = v
            else:
                _deep_merge_no_overwrite(dst[k], v)
    elif isinstance(dst, list) and isinstance(src, list):
        for item in src:
            if item not in dst:
                dst.append(item)
    # else: keep dst unchanged

def require_export_authorization(
    database_password: str,
) -> None:

    try:
        from vertex.utils.db_crypto import verify_open
    except ModuleNotFoundError:
        from utils.db_crypto import verify_open

    if not verify_open(DB_FILE, database_password):
        LOG.warning("Export authorization failed")

        raise PermissionError(
            "Database password verification failed."
        )

def export_all_to_json(
    out_path: Path,
    clients: list[dict],
    *,
    database_password: str,
    export_password: str,
):
    return export_selected_to_json(
        out_path,
        clients,
        {
            "clients": True,
            "include_logs": True,
            "include_trackers": True,
            "match_rules": True,
            "monthly_data": True,
            "tasks": True,
            "vendor_lists": True,
        },
        database_password=database_password,
        export_password=export_password,
    )


def export_selected_to_json(
    out_path: Path,
    clients: list[dict],
    selections: dict,
    *,
    database_password: str,
    export_password: str,
):
    try:
        from vertex.utils.secure_export import (
            write_secure_export,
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
        )

    require_export_authorization(
        database_password
    )

    sql = _sql()

    categories = (
        "clients",
        "tasks",
        "monthly_data",
        "match_rules",
        "vendor_lists",
    )

    if not any(selections.get(k) for k in categories):
        raise ValueError(
            "Select at least one data category."
        )

    payload = {
        "version": 1,
        "exported_at": datetime.now().isoformat(
            timespec="seconds"
        ),
        "includes": {
            k: bool(v)
            for k, v in selections.items()
        },
    }

    if selections.get("clients"):
        cleaned = copy.deepcopy(clients)

        for c in cleaned:
            if not isinstance(c, dict):
                continue

            if not selections.get("include_logs", False):
                c["logs"] = []

            if not selections.get("include_trackers", False):
                c["file_requests"] = []
                c["annual_reminders"] = []
                c["client_issues"] = []

        payload["clients"] = cleaned

        payload["account_managers"] = (
            sql.load_account_managers_payloads()
        )

    if selections.get("tasks"):
        payload["tasks"] = sql.load_tasks_payloads()

    if selections.get("monthly_data"):
        payload["monthly_state"] = (
            sql.load_monthly_state_payload()
        )

    if selections.get("match_rules"):
        payload["match_rules"] = sql.load_json_files(
            "match_rules"
        )

    if selections.get("vendor_lists"):
        vendor_lists = {}

        if VENDOR_LISTS_DIR.exists():
            for p in sorted(VENDOR_LISTS_DIR.iterdir()):

                if not p.is_file():
                    continue

                if p.is_symlink():
                    continue

                if p.suffix.lower() != ".csv":
                    continue

                filename = validate_import_filename(
                    p.name,
                    ".csv",
                )

                vendor_lists[filename] = read_vendor_csv_text(p)

        payload["vendor_lists"] = vendor_lists

    result = write_secure_export(
        out_path,
        payload,
        export_password,
    )

    LOG.info(
        "Encrypted export completed: categories=%s",
        [
            k for k in categories
            if selections.get(k)
        ],
    )

    return result


def validate_import_filename(
    filename: str,
    extension: str,
) -> str:
    from pathlib import PureWindowsPath

    if not isinstance(filename, str):
        raise ValueError("Invalid imported filename.")

    if not filename or filename != filename.strip():
        raise ValueError("Invalid imported filename.")

    if filename in (".", ".."):
        raise ValueError("Invalid imported filename.")

    if any(ch in filename for ch in '<>:"/\\|?*'):
        raise ValueError(
            "Imported filename contains prohibited characters."
        )

    if any(ord(ch) < 32 for ch in filename):
        raise ValueError(
            "Imported filename contains control characters."
        )

    if filename.endswith((".", " ")):
        raise ValueError("Invalid filename ending.")

    path = PureWindowsPath(filename)

    if path.is_absolute() or path.drive:
        raise ValueError(
            "Absolute import paths are prohibited."
        )

    if path.is_reserved():
        raise ValueError(
            "Reserved filenames are prohibited."
        )

    if path.suffix.lower() != extension.lower():
        raise ValueError(
            "Unexpected imported file extension."
        )

    return filename


def validate_import_payload(data: dict) -> None:
    if not isinstance(data, dict):
        raise ValueError("Invalid export contents.")

    if data.get("version") != 1:
        raise ValueError("Unsupported export version.")

    for key in (
        "clients",
        "account_managers",
        "tasks",
    ):
        if key not in data:
            continue

        records = data[key]

        if not isinstance(records, list):
            raise ValueError(
                f"Invalid record collection: {key}"
            )

        if any(
            not isinstance(record, dict)
            for record in records
        ):
            raise ValueError(
                f"Invalid record in collection: {key}"
            )

    for key in (
        "monthly_state",
        "match_rules",
        "vendor_lists",
    ):
        if key in data and not isinstance(
            data[key], dict
        ):
            raise ValueError(
                f"Invalid data section: {key}"
            )

    for filename in data.get("match_rules", {}):
        validate_import_filename(filename, ".json")

    for filename, content in data.get(
        "vendor_lists", {}
    ).items():
        validate_import_filename(filename, ".csv")

        if not isinstance(content, str):
            raise ValueError(
                "Invalid vendor list contents."
            )

        destination = VENDOR_LISTS_DIR / filename

        if destination.is_symlink():
            raise ValueError(
                "Import into symbolic links is prohibited."
            )

        if (
            destination.resolve().parent
            != VENDOR_LISTS_DIR.resolve()
        ):
            raise ValueError(
                "Invalid vendor list destination."
            )

def read_vendor_csv_text(path: Path) -> str:
    """
    Read vendor CSV files using supported encodings.

    Never silently discard or replace characters.
    """

    path = Path(path)
    raw = path.read_bytes()

    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16")

    encodings = (
        "utf-8-sig",
        "cp949",
        "cp1252",
    )

    for encoding in encodings:
        try:
            contents = raw.decode(encoding)

            LOG.info(
                "Vendor CSV decoded successfully: encoding=%s",
                encoding,
            )

            return contents

        except UnicodeDecodeError:
            continue

    LOG.error(
        "Vendor CSV could not be decoded using supported encodings."
    )

    raise ValueError(
        "A vendor CSV file uses an unsupported encoding. "
        "Convert the file to UTF-8 before exporting."
    )

def _import_normalize_name(value) -> str:
    return " ".join(
        str(value or "").strip().casefold().split()
    )


def _import_client_identity(
    client: dict,
) -> set[str]:
    """
    Return client identity keys.

    Permanent UUIDs are independent of legacy IDs
    and business tax identifiers.
    """

    try:
        from vertex.utils.helpers import (
            validate_client_uid,
        )
    except ModuleNotFoundError:
        from utils.helpers import (
            validate_client_uid,
        )

    keys = set()

    uid = client.get("uid")

    if uid is not None and uid != "":

        try:
            uid = validate_client_uid(uid)

        except ValueError as exc:

            raise TransactionalImportError(
                "An imported client has an invalid UUID."
            ) from exc

        keys.add(f"uid:{uid}")

    client_id = str(
        client.get("id") or ""
    ).strip()

    if client_id:
        keys.add(f"id:{client_id}")

    entity_type = str(
        client.get("entity_type") or ""
    ).strip().casefold()

    is_individual = (
        bool(client.get("is_individual"))
        or entity_type == "individual"
    )

    if is_individual:

        ssn = normalize_ssn_digits(
            str(
                client.get("ssn")
                or client.get("ein")
                or ""
            )
        )

        if ssn and len(ssn) == 9:
            keys.add(f"ssn:{ssn}")

    else:

        ein = normalize_ein_digits(
            str(client.get("ein") or "")
        )

        if ein and len(ein) == 9:
            keys.add(f"ein:{ein}")

    return keys


def _build_import_client_indexes(
    clients: list[dict],
) -> tuple[dict, dict]:

    identity_index = {}
    name_index = {}

    for idx, client in enumerate(clients):

        for key in _import_client_identity(client):

            identity_index.setdefault(
                key, set()
            ).add(idx)

        name = _import_normalize_name(
            client.get("name")
        )

        if name:

            name_index.setdefault(
                name, set()
            ).add(idx)

    return identity_index, name_index

def _is_standalone_import_task(task: dict) -> bool:
    """
    A standalone task has no explicit client ID
    or client index.

    client_name may still contain a descriptive label
    for an external organization or personal task.
    """

    client_id = str(
        task.get("client_id") or ""
    ).strip()

    client_idx = task.get("client_idx")

    return (
        not client_id
        and client_idx is None
    )

def _resolve_import_task_client(
    task: dict,
    clients: list[dict],
    identity_index: dict,
    name_index: dict,
) -> int | None:
    """
    Resolve a task to a registered client.

    Returns:
        int:
            Verified client index.

        None:
            Standalone task without a registered client.

    Raises:
        TransactionalImportError:
            Invalid or ambiguous client association.
    """

    client_id = str(
        task.get("client_id") or ""
    ).strip()

    matches = set()

    if client_id:

        if client_id.startswith(
            ("ein:", "ssn:")
        ):

            prefix, value = client_id.split(
                ":", 1
            )

            digits = (
                normalize_ein_digits(value)
                if prefix == "ein"
                else normalize_ssn_digits(value)
            )

            if digits and len(digits) == 9:

                matches.update(
                    identity_index.get(
                        f"{prefix}:{digits}",
                        set(),
                    )
                )

        else:

            raw_id = client_id

            if raw_id.startswith("client:"):
                raw_id = raw_id.split(
                    ":", 1
                )[1]

            matches.update(
                identity_index.get(
                    f"id:{raw_id}",
                    set(),
                )
            )

            if not matches:

                digits = "".join(
                    ch for ch in raw_id
                    if ch.isdigit()
                )

                valid_tax_format = all(
                    ch.isdigit()
                    or ch in "- "
                    for ch in raw_id
                )

                if (
                    valid_tax_format
                    and len(digits) == 9
                ):

                    matches.update(
                        identity_index.get(
                            f"ein:{digits}",
                            set(),
                        )
                    )

                    matches.update(
                        identity_index.get(
                            f"ssn:{digits}",
                            set(),
                        )
                    )

        if not matches:

            raise TransactionalImportError(
                "An imported task references "
                "an unknown client identifier."
            )

    else:

        client_name = _import_normalize_name(
            task.get("client_name")
        )

        if client_name:

            matches.update(
                name_index.get(
                    client_name,
                    set(),
                )
            )

        # No registered client association:
        # preserve standalone tasks.

        if (
            not matches
            and _is_standalone_import_task(task)
        ):

            return None

    if len(matches) != 1:

        raise TransactionalImportError(
            "An imported task could not be "
            "associated with exactly one client."
        )

    return next(iter(matches))

def _merge_import_clients(
    existing: list[dict],
    incoming: list[dict],
    stats: dict,
) -> list[dict]:

    try:
        from vertex.utils.helpers import (
            generate_client_uid,
            validate_client_uids,
        )
    except ModuleNotFoundError:
        from utils.helpers import (
            generate_client_uid,
            validate_client_uids,
        )

    result = copy.deepcopy(existing)

    validate_client_uids(result)

    validate_client_uids(
        incoming,
        allow_missing=True,
    )

    identity_index, _ = (
        _build_import_client_indexes(result)
    )

    for source in incoming:

        client = copy.deepcopy(source)

        keys = _import_client_identity(client)

        if not keys:

            raise TransactionalImportError(
                "An imported client has no stable "
                "identifier. Legacy records without "
                "identifiers require manual review."
            )

        matches = set()

        for key in keys:

            matches.update(
                identity_index.get(
                    key,
                    set(),
                )
            )

        if len(matches) > 1:

            raise TransactionalImportError(
                "Conflicting client identifiers "
                "were detected."
            )

        if matches:

            idx = next(iter(matches))

            existing_client = result[idx]

            existing_keys = (
                _import_client_identity(
                    existing_client
                )
            )

            for prefix in (
                "uid:",
                "id:",
                "ein:",
                "ssn:",
            ):

                old_values = {
                    key
                    for key in existing_keys
                    if key.startswith(prefix)
                }

                new_values = {
                    key
                    for key in keys
                    if key.startswith(prefix)
                }

                if (
                    old_values
                    and new_values
                    and old_values != new_values
                ):

                    raise TransactionalImportError(
                        "Conflicting identifiers "
                        "for an existing client."
                    )

            stats[
                "clients_skipped_duplicates"
            ] += 1

            continue

        # An older export may not contain UUIDs.
        # Assign a permanent UUID only when adding
        # a verified new record.

        if not client.get("uid"):

            uid = generate_client_uid()

            while f"uid:{uid}" in identity_index:
                uid = generate_client_uid()

            client["uid"] = uid

        keys = _import_client_identity(client)

        idx = len(result)

        result.append(client)

        for key in keys:

            identity_index.setdefault(
                key,
                set(),
            ).add(idx)

        stats["clients_added"] += 1

    validate_client_uids(result)

    return result

def _merge_import_tasks(
    existing: list[dict],
    incoming: list[dict],
    clients: list[dict],
    stats: dict,
) -> list[dict]:

    result = copy.deepcopy(existing)

    identity_index, name_index = (
        _build_import_client_indexes(clients)
    )

    existing_tasks = {}

    stats.setdefault(
        "standalone_tasks_added",
        0,
    )

    for task in result:

        tid = str(
            task.get("id") or ""
        ).strip()

        if not tid:
            continue

        if tid in existing_tasks:

            raise TransactionalImportError(
                "Duplicate task identifiers "
                "exist in the database."
            )

        existing_tasks[tid] = task

    for source in incoming:

        task = copy.deepcopy(source)

        tid = str(
            task.get("id") or ""
        ).strip()

        if not tid:

            raise TransactionalImportError(
                "An imported task has no "
                "stable task identifier."
            )

        completed = task.get(
            "completed", []
        )

        if not isinstance(completed, list):

            raise TransactionalImportError(
                "Invalid task completion history."
            )

        idx = _resolve_import_task_client(
            task,
            clients,
            identity_index,
            name_index,
        )

        is_standalone = idx is None

        if is_standalone:

            # Preserve the original descriptive
            # client_name without creating a
            # fake registered client.

            task["client_idx"] = None

            task.pop(
                "client_id",
                None,
            )

        else:

            client = clients[idx]

            task["client_idx"] = idx

            task["client_name"] = str(
                client.get("name") or ""
            )

            identity = _import_client_identity(
                client
            )

            tax_ids = sorted(
                k.split(":", 1)[1]
                for k in identity
                if k.startswith(
                    ("ein:", "ssn:")
                )
            )

            if tax_ids:

                task["client_id"] = tax_ids[0]

            elif client.get("id"):

                task["client_id"] = str(
                    client["id"]
                )

        if tid in existing_tasks:

            old_task = existing_tasks[tid]

            old_idx = _resolve_import_task_client(
                old_task,
                clients,
                identity_index,
                name_index,
            )

            if old_idx != idx:

                raise TransactionalImportError(
                    "A duplicate task identifier "
                    "references a different client."
                )

            old_comparable = copy.deepcopy(
                old_task
            )

            new_comparable = copy.deepcopy(
                task
            )

            for record in (
                old_comparable,
                new_comparable,
            ):

                record.pop(
                    "client_idx",
                    None,
                )

                record.pop(
                    "client_id",
                    None,
                )

                # For registered clients, the name
                # is derived from the client record.
                #
                # For standalone tasks, client_name
                # is meaningful descriptive data
                # and must be preserved.

                if not is_standalone:

                    record.pop(
                        "client_name",
                        None,
                    )

            if old_comparable != new_comparable:

                raise TransactionalImportError(
                    "An existing task differs from "
                    "the imported task. Import "
                    "cancelled to protect task history."
                )

            stats[
                "tasks_skipped_duplicates"
            ] += 1

            continue

        result.append(task)

        existing_tasks[tid] = task

        stats["tasks_added"] += 1

        if is_standalone:

            stats[
                "standalone_tasks_added"
            ] += 1

    return result

def _merge_import_account_managers(
    existing: list[dict],
    incoming: list[dict],
    stats: dict,
) -> list[dict]:

    result = copy.deepcopy(existing)

    existing_keys = {
        _account_manager_key(am)
        for am in result
    }

    existing_ids = {
        str(am.get("id") or "").strip():
            _account_manager_key(am)
        for am in result
        if am.get("id")
    }

    for source in incoming:

        manager = copy.deepcopy(source)

        key = _account_manager_key(
            manager
        )

        manager_id = str(
            manager.get("id") or ""
        ).strip()

        if not manager_id:

            manager_id = (
                _account_manager_id_from_key(
                    key
                )
            )

        if (
            manager_id in existing_ids
            and existing_ids[manager_id] != key
        ):

            raise TransactionalImportError(
                "Conflicting account manager "
                "identifiers were detected."
            )

        if key in existing_keys:

            stats[
                "account_managers_skipped"
            ] += 1

            continue

        manager["id"] = manager_id

        result.append(manager)

        existing_keys.add(key)
        existing_ids[manager_id] = key

        stats[
            "account_managers_added"
        ] += 1

    return result

def import_all_from_json(
    in_path: Path,
    clients: list[dict],
    *,
    database_password: str,
    export_password: str,
    confirm_import=None,
) -> dict | None:
    """
    Import encrypted Vertex data atomically.

    Guarantees:
    - Authenticate before creating a backup.
    - Decrypt the export only once.
    - Prepare imported records in memory.
    - Use a single SQLCipher transaction.
    - Never overwrite existing client records.
    - Update application memory only after commit.
    """

    try:

        from vertex.utils.secure_export import (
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
            read_secure_export,
        )

    # 1. Authenticate the destination database.

    require_export_authorization(
        database_password
    )

    sql = require_encrypted_database()

    # 2. Authenticate and decrypt the export.

    data = read_secure_export(
        Path(in_path),
        export_password,
    )

    validate_import_payload(data)

    # Vendor files are not yet part of the SQL database.
    # Never perform a partially transactional import.

    if data.get("vendor_lists"):

        raise TransactionalImportError(
            "This export contains vendor lists.\n\n"
            "Transactional vendor imports are "
            "not supported yet.\n\n"
            "Create an export without vendor lists "
            "and try again. No records were imported."
        )

    supported_sections = {
        "clients",
        "account_managers",
        "tasks",
        "monthly_state",
        "match_rules",
    }

    if not supported_sections.intersection(
        data.keys()
    ):

        raise TransactionalImportError(
            "The export contains no supported "
            "data categories."
        )

    # 3. Preview the authenticated contents.

    preview = {
        "clients": len(
            data.get("clients", [])
        ),
        "account_managers": len(
            data.get("account_managers", [])
        ),
        "tasks": len(
            data.get("tasks", [])
        ),
        "monthly_state": bool(
            data.get("monthly_state")
        ),
        "match_rules": len(
            data.get("match_rules", {})
        ),
    }

    if confirm_import is not None:

        if not confirm_import(preview):
            return None

    stats = {
        "clients_added": 0,
        "clients_skipped_duplicates": 0,
        "account_managers_added": 0,
        "account_managers_skipped": 0,
        "tasks_added": 0,
        "tasks_skipped_duplicates": 0,
        "monthly_state_imported": False,
        "monthly_state_skipped": False,
        "match_rules_added": 0,
        "match_rules_skipped": 0,
        "vendor_lists_written": 0,
        "backup_created": False,
    }

    changed_sections = set()

    committed_clients = None

    # 4. Acquire one write transaction.

    with sql.import_transaction() as conn:

        snapshot = sql.read_import_snapshot(
            conn
        )

        # 5. Prepare merged clients.

        if "clients" in data:

            snapshot["clients"] = (
                _merge_import_clients(
                    snapshot["clients"],
                    data["clients"],
                    stats,
                )
            )

            if stats["clients_added"]:

                changed_sections.add(
                    "clients"
                )

        # 6. Prepare account managers.

        if "account_managers" in data:

            snapshot["account_managers"] = (
                _merge_import_account_managers(
                    snapshot[
                        "account_managers"
                    ],
                    data[
                        "account_managers"
                    ],
                    stats,
                )
            )

            if stats[
                "account_managers_added"
            ]:

                changed_sections.add(
                    "account_managers"
                )

        # 7. Prepare tasks.

        if "tasks" in data:

            snapshot["tasks"] = (
                _merge_import_tasks(
                    snapshot["tasks"],
                    data["tasks"],
                    snapshot["clients"],
                    stats,
                )
            )

            if stats["tasks_added"]:

                changed_sections.add(
                    "tasks"
                )

        # 8. Prepare monthly data.

        incoming_monthly = data.get(
            "monthly_state"
        )

        if incoming_monthly:

            if not snapshot["monthly_state"]:

                snapshot["monthly_state"] = (
                    copy.deepcopy(
                        incoming_monthly
                    )
                )

                changed_sections.add(
                    "monthly_state"
                )

                stats[
                    "monthly_state_imported"
                ] = True

            else:

                stats[
                    "monthly_state_skipped"
                ] = True

        # 9. Prepare match rules.

        existing_rule_names = {
            name.casefold()
            for name in snapshot[
                "match_rules"
            ]
        }

        for filename, contents in (
            data.get(
                "match_rules", {}
            ).items()
        ):

            filename = (
                validate_import_filename(
                    filename,
                    ".json",
                )
            )

            normalized_name = (
                filename.casefold()
            )

            if normalized_name in (
                existing_rule_names
            ):

                stats[
                    "match_rules_skipped"
                ] += 1

                continue

            snapshot["match_rules"][
                filename
            ] = copy.deepcopy(contents)

            existing_rule_names.add(
                normalized_name
            )

            stats[
                "match_rules_added"
            ] += 1

        if stats["match_rules_added"]:

            changed_sections.add(
                "match_rules"
            )

        # Prepare UI data before committing.
        # If normalization fails, nothing is saved.

        committed_clients = (
            _clients_from_raw_list(
                copy.deepcopy(
                    snapshot["clients"]
                )
            )
        )

        # 10. Only create a backup if something
        # will actually change.

        if changed_sections:

            backup = sql.backup_db(
                force=True,
                protected=True,
            )

            if backup is None:

                raise TransactionalImportError(
                    "Could not create a verified "
                    "pre-import backup."
                )

            stats["backup_created"] = True

            # 11. Write all changed categories
            # through the SAME connection.

            sql.write_import_snapshot(
                conn,
                snapshot,
                changed_sections,
            )

        # _connect() commits when this block
        # exits successfully.
        #
        # Any exception triggers rollback.

    # 12. Update UI memory only after commit.

    clients[:] = committed_clients

    LOG.info(
        "Transactional import committed: "
        "clients=%s managers=%s tasks=%s "
        "match_rules=%s monthly=%s",
        stats["clients_added"],
        stats["account_managers_added"],
        stats["tasks_added"],
        stats["match_rules_added"],
        stats["monthly_state_imported"],
    )

    return stats
