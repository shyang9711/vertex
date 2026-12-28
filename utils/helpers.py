
from __future__ import annotations

import re
import json
import os
import hashlib
import ssl
import urllib.request
import urllib.parse
from pathlib import Path
from typing import Dict, Any, Optional, List
import datetime as dt

def _get_sync_logger():
    try:
        from vertex.utils.app_logging import get_logger
        return get_logger("sync")
    except Exception:
        try:
            from utils.app_logging import get_logger
            return get_logger("sync")
        except Exception:
            return None

_LOG_SYNC = _get_sync_logger()

_PHONE_DIGITS_RE = re.compile(r"\d")
PHONE_DIGITS_RE = _PHONE_DIGITS_RE  # Alias for backward compatibility
_AM_WS_RE = re.compile(r"\s+")

def compose_person_name(first: str, middle: str, last: str, nickname: str) -> str:
    parts = [first.strip(), middle.strip(), last.strip()]
    base = " ".join([p for p in parts if p])
    if nickname.strip():
        return f'{base} ("{nickname.strip()}")' if base else nickname.strip()
    return base

def ensure_relation_dict(x) -> Dict[str, str]:
    """
    Normalize personnel dict.
    If only 'name' exists, move it to first_name (migration) and compose display 'name'.
    Preserves id if present (for entity links).
    """
    if not isinstance(x, dict):
        x = {"name": str(x).strip()}

    o = {
        "name":        str(x.get("name","")).strip(),
        "first_name":  str(x.get("first_name","")).strip(),
        "middle_name": str(x.get("middle_name","")).strip(),
        "last_name":   str(x.get("last_name","")).strip(),
        "nickname":    str(x.get("nickname","")).strip(),
        "email":       str(x.get("email","")).strip(),
        "phone":       str(x.get("phone","")).strip(),
        "addr1":       str(x.get("addr1","")).strip(),
        "addr2":       str(x.get("addr2","")).strip(),
        "city":        str(x.get("city","")).strip(),
        "state":       str(x.get("state","")).strip(),
        "zip":         str(x.get("zip","")).strip(),
        "dob":         str(x.get("dob","")).strip(),
        "role":                (str(x.get("role","")) or "officer").strip().lower() or "officer",
        "linked_client_id":    str(x.get("linked_client_id","") or "").strip(),
        "linked_client_label": str(x.get("linked_client_label","") or "").strip(),
    }
    
    # Preserve id if present (for entity links) - this is the primary field now
    # Check id first, then other_id, then linked_client_id for backward compatibility
    link_id = str(x.get("id") or x.get("other_id") or x.get("linked_client_id") or "").strip()
    if link_id:
        o["id"] = link_id
    
    # Also preserve other_id for backward compatibility (if different from id)
    other_id = str(x.get("other_id") or "").strip()
    if other_id and other_id != link_id:
        o["other_id"] = other_id
    other_label = str(x.get("other_label") or "").strip()
    if other_label:
        o["other_label"] = other_label
    
    if o["name"] and not (o["first_name"] or o["middle_name"] or o["last_name"] or o["nickname"]):
        o["first_name"] = o["name"]
    composed = compose_person_name(o["first_name"], o["middle_name"], o["last_name"], o["nickname"])
    if composed:
        o["name"] = composed
    return o

def display_relation_name(o: Dict[str, str]) -> str:
    o = ensure_relation_dict(o)
    return o.get("name","").strip()


# Normalization functions
def normalize_phone_digits(s: str) -> str:
    """Extract phone digits, return last 10 digits."""
    digits = "".join(PHONE_DIGITS_RE.findall(s or ""))
    return digits[-10:] if len(digits) >= 10 else digits


def normalize_ein_digits(s: str) -> str:
    """Extract EIN digits, return last 9 digits."""
    return "".join(PHONE_DIGITS_RE.findall(s or ""))[-9:]


def normalize_ssn_digits(s: str) -> str:
    """Extract SSN digits, return last 9 digits."""
    return "".join(PHONE_DIGITS_RE.findall(s or ""))[-9:]

def generate_client_uid() -> str:
    """Generate a permanent internal client identity."""
    import uuid

    return str(uuid.uuid4())


def validate_client_uid(value) -> str:
    """Validate an existing canonical UUID without changing it."""
    import uuid

    if not isinstance(value, str):
        raise ValueError("Client UUID must be a string.")

    try:
        parsed = uuid.UUID(value)
    except (ValueError, TypeError, AttributeError) as exc:
        raise ValueError("Invalid client UUID.") from exc

    if parsed.int == 0 or str(parsed) != value:
        raise ValueError("Invalid canonical client UUID.")

    return value


def validate_client_uids(
    clients: list,
    *,
    allow_missing: bool = False,
) -> set[str]:
    """Validate client identities and reject duplicate UUIDs."""

    if not isinstance(clients, list):
        raise TypeError("Clients must be a list.")

    seen = set()

    for index, client in enumerate(clients):

        if not isinstance(client, dict):
            raise ValueError(
                f"Invalid client record at index {index}."
            )

        uid = client.get("uid")

        if uid is None or uid == "":
            if allow_missing:
                continue

            raise ValueError(
                f"Client at index {index} has no UUID."
            )

        uid = validate_client_uid(uid)

        if uid in seen:
            raise ValueError(
                f"Duplicate client UUID at index {index}."
            )

        seen.add(uid)

    return seen


def assign_missing_client_uids(clients: list) -> int:
    """
    Assign UUIDs only to records without an existing UUID.

    Existing identities are never regenerated.
    """

    used = validate_client_uids(
        clients,
        allow_missing=True,
    )

    assigned = 0

    for client in clients:

        if client.get("uid"):
            continue

        uid = generate_client_uid()

        while uid in used:
            uid = generate_client_uid()

        client["uid"] = uid

        used.add(uid)

        assigned += 1

    validate_client_uids(clients)

    return assigned

def get_permanent_client_uid(client: dict) -> str:
    """Return the client's validated permanent UUID."""

    if not isinstance(client, dict):
        raise TypeError("Invalid client record.")

    return validate_client_uid(
        client.get("uid")
    )


def resolve_client_idx_by_permanent_uid(
    uid: str,
    clients: list,
) -> int | None:
    """
    Resolve a permanent UUID to the client's current list index.

    Never falls back to names, EINs, SSNs or stored indices.
    """

    try:
        uid = validate_client_uid(uid)

    except ValueError:
        return None

    matches = [
        index
        for index, client in enumerate(clients or [])
        if isinstance(client, dict)
        and client.get("uid") == uid
    ]

    if len(matches) != 1:
        return None

    return matches[0]


def task_belongs_to_client_uid(
    task: dict,
    client: dict,
) -> bool:
    """Check permanent task ownership exclusively by UUID."""

    if not isinstance(task, dict):
        return False

    if not isinstance(client, dict):
        return False

    if task.get("association_type") != "client":
        return False

    try:

        task_uid = validate_client_uid(
            task.get("client_uid")
        )

        client_uid = validate_client_uid(
            client.get("uid")
        )

    except ValueError:

        return False

    return task_uid == client_uid


def resolve_task_owner_idx(
    task: dict,
    clients: list,
) -> int | None:
    """Resolve the current client index from task ownership."""

    if not isinstance(task, dict):
        return None

    if task.get("association_type") != "client":
        return None

    return resolve_client_idx_by_permanent_uid(
        task.get("client_uid"),
        clients,
    )


def resolve_task_owner(
    task: dict,
    clients: list,
) -> dict | None:
    """Return the registered client that owns this task."""

    idx = resolve_task_owner_idx(
        task,
        clients,
    )

    if idx is None:
        return None

    return clients[idx]


def effective_task_association(
    task: dict,
    clients: list,
) -> str:
    """
    Determine the effective association without modifying
    the task or automatically repairing its ownership.
    """

    if not isinstance(task, dict):
        return "invalid"

    association = task.get("association_type")
    uid = task.get("client_uid")

    if association == "standalone":

        return (
            "standalone"
            if uid is None
            else "invalid"
        )

    if association == "orphaned":

        if uid is not None:

            try:
                validate_client_uid(uid)

            except ValueError:
                return "invalid"

        return "orphaned"

    if association == "client":

        try:
            validate_client_uid(uid)

        except ValueError:
            return "invalid"

        owner = resolve_task_owner(
            task,
            clients,
        )

        return (
            "client"
            if owner is not None
            else "orphaned"
        )

    if (
        "association_type" not in task
        and "client_uid" not in task
    ):
        return "legacy"

    return "invalid"


def make_task_client_association(
    client: dict,
) -> dict:
    """
    Construct ownership fields following an explicit
    selection of a registered client.
    """

    uid = get_permanent_client_uid(client)

    return {
        "association_type": "client",
        "client_uid": uid,
    }


def make_standalone_task_association() -> dict:
    """Construct an intentionally independent association."""

    return {
        "association_type": "standalone",
        "client_uid": None,
    }


def task_owner_display_name(
    task: dict,
    clients: list,
) -> str:
    """
    Display the current owner's name when available.

    Historical names are display information only.
    """

    owner = resolve_task_owner(
        task,
        clients,
    )

    if owner is not None:

        name = str(
            owner.get("name") or ""
        ).strip()

        if name:
            return name

    return str(
        task.get("client_name")
        or task.get("company_name")
        or ""
    ).strip()

def canonical_client_id(client: dict) -> str:
    """Stable task ownership key: ein:<9> or ssn:<9>. Empty if unavailable."""
    if not isinstance(client, dict):
        return ""
    existing = str(client.get("id") or "").strip()
    if existing.lower().startswith(("ein:", "ssn:")):
        kind, _, rest = existing.partition(":")
        digits = normalize_ein_digits(rest) if kind.lower() == "ein" else normalize_ssn_digits(rest)
        if digits and len(digits) == 9:
            return f"{kind.lower()}:{digits}"
    is_individual = bool(client.get("is_individual")) or (
        (client.get("entity_type") or "").strip().casefold() == "individual"
    )
    if is_individual:
        ssn9 = normalize_ssn_digits(client.get("ssn", "") or "")
        return f"ssn:{ssn9}" if ssn9 else ""
    ein9 = normalize_ein_digits(client.get("ein", "") or "")
    return f"ein:{ein9}" if ein9 else ""


def _split_task_client_id(raw: str):
    """Return (prefix, digits). prefix is 'ein'/'ssn' or None. Digits are not truncated."""
    s = (raw or "").strip()
    low = s.lower()
    if low.startswith("ein:") or low.startswith("ssn:"):
        kind, _, rest = s.partition(":")
        return kind.lower(), "".join(PHONE_DIGITS_RE.findall(rest))
    return None, "".join(PHONE_DIGITS_RE.findall(s))


def task_belongs_to_client(task: dict, client: dict) -> bool:
    """True only when stable ids match. Ignores client_idx and name.

    Prefixed ids (ein:/ssn:) must share that prefix and a 9-digit body.
    Bare values match only when the whole digit string is exactly 9 digits.
    """
    if not isinstance(task, dict) or not isinstance(client, dict):
        return False
    want = canonical_client_id(client)
    if not want:
        return False
    raw = str(task.get("client_id") or "").strip()
    if not raw:
        return False
    if raw.casefold() == want.casefold():
        return True
    want_kind, _, want_digits = want.partition(":")
    prefix, digits = _split_task_client_id(raw)
    if len(digits) != 9 or digits != want_digits:
        return False
    if prefix is not None and prefix != want_kind:
        return False
    return True


def _unique_client_canon_by_name(task: dict, clients: list) -> str:
    name = (task.get("client_name") or task.get("company_name") or "").strip().casefold()
    if not name:
        return ""
    hits = [c for c in clients if (c.get("name") or "").strip().casefold() == name]
    if len(hits) != 1:
        return ""
    return canonical_client_id(hits[0])


def heal_task_client_id(task: dict, clients: list) -> bool:
    """
    Fill/fix task['client_id'] from client_name when ownership id is missing
    or matches no client. Never uses client_idx. Returns True if mutated.

    A unique client_name wins over a bare digit id that resolves to a different
    client. A prefixed ein:/ssn: id that already matches one client is only
    normalized to that client's canonical id.
    """
    if not isinstance(task, dict):
        return False
    clients = [c for c in (clients or []) if isinstance(c, dict)]

    raw = str(task.get("client_id") or "").strip()
    matches = [c for c in clients if task_belongs_to_client(task, c)]
    name_canon = _unique_client_canon_by_name(task, clients)
    prefix, _digits = _split_task_client_id(raw)
    digit_only = bool(raw) and prefix is None

    def _write(canon: str) -> bool:
        if not canon or raw == canon:
            return False
        task["client_id"] = canon
        return True

    # Bare digit hit must not be persisted when the name names someone else.
    if digit_only and name_canon and matches:
        return _write(name_canon)

    if len(matches) == 1:
        return _write(canonical_client_id(matches[0]))
    if len(matches) > 1:
        return False

    return _write(name_canon)


def client_id_for_save(client_name, live_client_id, init_client_name="", init_client_id="") -> str:
    """client_id to persist from the task dialog.

    An empty client name clears ownership. A resolved live id is kept.
    init_client_id is kept only when the dialog still shows that same client
    and live resolution did not produce an id.
    """
    name = str(client_name or "").strip()
    if not name:
        return ""
    live = str(live_client_id or "").strip()
    if live:
        return live
    init_name = str(init_client_name or "").strip()
    init_id = str(init_client_id or "").strip()
    if init_id and name.casefold() == init_name.casefold():
        return init_id
    return ""


def resolve_client_idx_for_task(task: dict, clients: list) -> int | None:
    """Index of the client that owns this task. Stable id first, then name. Never trusts client_idx."""
    if not isinstance(task, dict):
        return None
    clients = clients or []
    for i, c in enumerate(clients):
        if isinstance(c, dict) and task_belongs_to_client(task, c):
            return i
    name = (task.get("client_name") or task.get("company_name") or "").strip().casefold()
    if not name:
        return None
    hits = [
        i for i, c in enumerate(clients)
        if isinstance(c, dict) and (c.get("name") or "").strip().casefold() == name
    ]
    return hits[0] if len(hits) == 1 else None


def normalize_logs(logs):
    """Normalize log entries to standard format."""
    out = []
    for x in logs or []:
        if isinstance(x, dict):
            out.append({
                "ts":   str(x.get("ts","")).strip(),
                "user": str(x.get("user","")).strip(),
                "text": str(x.get("text","")).strip(),
                "done": bool(x.get("done", False)),
                # Distinguish lightweight memo logs from task/audit history
                "log_type": str(x.get("log_type", "memo") or "memo").strip().lower(),
            })
        else:
            out.append({"ts":"", "user":"", "text":str(x), "done": False, "log_type": "memo"})
    return out


# Text processing
def tokenize(s: str) -> List[str]:
    """Tokenize string into words (lowercase, alphanumeric + @._-&)."""
    if s is None:
        return []
    s = str(s).lower().strip()
    parts = re.split(r"[^a-z0-9@._\-&]+", s)
    return [p for p in parts if p]


def norm_text(s: str) -> str:
    """Normalize text by tokenizing and rejoining."""
    return " ".join(tokenize(s))


# Relations helpers
def relations_to_display_lines(relations: List[Dict[str,str]]) -> List[str]:
    """Convert relations list to display name strings."""
    return [display_relation_name(o) for o in (relations or []) if display_relation_name(o)]


def parse_emails_from_field(email_field: str) -> List[str]:
    """Parse comma-, semicolon-, and newline-separated email string into list of trimmed, non-empty emails."""
    if not email_field:
        return []
    s = str(email_field).strip()
    out = []
    for part in re.split(r"[,;\n]", s):
        e = part.strip()
        if e:
            out.append(e)
    return out


def email_display_string(email_field: str) -> str:
    """Format email field for display: multiple emails shown one per line (\\n)."""
    emails = parse_emails_from_field(email_field)
    return "\n".join(emails) if emails else ""


def relations_to_flat_emails(relations: List[Dict[str,str]]) -> List[str]:
    """Extract unique emails from relations list. Treats each relation's email as comma/semicolon-separated (multiple)."""
    seen, out = set(), []
    for o in relations or []:
        raw = str(ensure_relation_dict(o).get("email","")).strip()
        for e in parse_emails_from_field(raw):
            if e and e not in seen:
                seen.add(e)
                out.append(e)
    return out


def relations_to_flat_phones(relations: List[Dict[str,str]]) -> List[str]:
    """Extract unique phones from relations list."""
    seen, out = set(), []
    for o in relations or []:
        p = str(ensure_relation_dict(o).get("phone","")).strip()
        if p and p not in seen:
            seen.add(p)
            out.append(p)
    return out


def is_valid_person_payload(data):
    """Check if data is a valid person payload tuple/list."""
    return isinstance(data, (tuple, list)) and len(data) == 3 and data[0] is not None


# Account manager helpers
def _account_manager_key(am: dict) -> str:
    """Stable, case-insensitive key for deduping account managers."""
    if not isinstance(am, dict):
        am = {"name": str(am)}
    name  = _AM_WS_RE.sub(" ", str(am.get("name", "") or "").strip()).casefold()
    email = str(am.get("email", "") or "").strip().casefold()
    phone = normalize_phone_digits(str(am.get("phone", "") or "").strip())
    return f"{name}|{email}|{phone}"


def _account_manager_id_from_key(key: str) -> str:
    """Deterministic short id from key (so imports don't create duplicates)."""
    h = hashlib.sha1((key or "").encode("utf-8", errors="ignore")).hexdigest()
    return f"am_{h[:12]}"


# Date/Quarter helpers
def today_date() -> dt.date:
    """Get today's date."""
    return dt.date.today()


def quarter_start(d: dt.date) -> dt.date:
    """Get the start date of the quarter containing d."""
    q = (d.month - 1) // 3
    first_month = q * 3 + 1
    return dt.date(d.year, first_month, 1)


def new_quarter_started(last_checked_iso: str | None) -> bool:
    """Check if a new quarter has started since last_checked_iso."""
    try:
        if not last_checked_iso:
            return True
        last = dt.date.fromisoformat(last_checked_iso)
    except Exception:
        return True
    start_now = quarter_start(today_date())
    return last < start_now


def safe_fetch_sales_tax_rate(state: str, city: str) -> Optional[float]:
    """
    Optional API call to fetch a sales tax rate by state/city.
    Configure env var TAX_API_URL like:
      https://example.com/tax?state={state}&city={city}
    Returns None on failure/offline.
    """
    state = (state or "").strip()
    city  = (city or "").strip()
    if not state:
        return None
    tmpl = os.environ.get("TAX_API_URL", "")
    if not tmpl:
        return None
    url = tmpl.format(state=state, city=urllib.parse.quote(city))
    try:
        ctx = ssl.create_default_context()
        with urllib.request.urlopen(url, timeout=5, context=ctx) as resp:
            if resp.status != 200:
                return None
            data = resp.read().decode("utf-8", errors="ignore")
            m = re.search(r"(\d+(?:\.\d+)?)", data)
            if not m:
                return None
            val = float(m.group(1))
            if val <= 0.2:  # treat as fraction
                val *= 100.0
            return round(val, 4)
    except Exception:
        return None

def _digits(s: str) -> str:
    return re.sub(r"\D+", "", s or "")

def get_client_uid(client: Dict[str, Any]) -> str:
    # Prefer explicit id if you already store it
    cid = (client.get("id") or "").strip()
    if cid:
        return cid

    if client.get("is_individual"):
        ssn = _digits(client.get("ssn", "")) or _digits(client.get("ein", ""))
        return f"ssn:{ssn}" if ssn else ""
    else:
        ein = _digits(client.get("ein", ""))
        return f"ein:{ein}" if ein else ""


def _client_matches_uid(client: Dict[str, Any], uid: str) -> bool:
    """
    Return True if this client is the one referred to by uid.
    uid can be: get_client_uid(client), or "ein:<9>", "ssn:<9>", "client:<id>", or raw id.
    Ensures linking works when clients have id stored as UUID but link dialog uses ein:/ssn:.
    """
    if not isinstance(client, dict) or not uid:
        return False
    uid = uid.strip()
    # Exact match with canonical get_client_uid
    if get_client_uid(client) == uid:
        return True
    # ein:<digits> -> match by EIN
    if uid.lower().startswith("ein:"):
        want = normalize_ein_digits(uid.split(":", 1)[1])
        if want and normalize_ein_digits(client.get("ein", "")) == want:
            return True
    # ssn:<digits> -> match by SSN (or EIN for individuals that use EIN field)
    if uid.lower().startswith("ssn:"):
        want = normalize_ssn_digits(uid.split(":", 1)[1])
        have = normalize_ssn_digits(client.get("ssn", "") or client.get("ein", ""))
        if want and have == want:
            return True
    # client:<id> or raw id
    raw_id = str(client.get("id") or "").strip()
    if uid.lower().startswith("client:"):
        want = (uid.split(":", 1)[1] or "").strip()
        return want and raw_id == want
    return raw_id == uid


def find_client_by_uid(clients: List[Dict[str, Any]], uid: str) -> Optional[Dict[str, Any]]:
    """
    Find a client by uid in any supported form: get_client_uid(c), ein:<9>, ssn:<9>, client:<id>, or raw id.
    This makes business-business and spouse-spouse (and all) linking work even when client['id']
    is stored as a UUID while the link dialog passes ein:/ssn: from candidates.
    """
    uid = (uid or "").strip()
    if not uid:
        return None
    for c in clients:
        if _client_matches_uid(c, uid):
            return c
    return None


def _client_lookup_keys(client: Dict[str, Any]) -> List[str]:
    """All uid forms that `_client_matches_uid` would accept for this client."""
    keys: List[str] = []
    uid = get_client_uid(client)
    if uid:
        keys.append(uid)
    raw = str(client.get("id") or "").strip()
    if raw:
        keys.append(raw)
        keys.append(f"client:{raw}")
    ein = normalize_ein_digits(client.get("ein", ""))
    if ein:
        keys.append(ein)
        keys.append(f"ein:{ein}")
    # Same as _client_matches_uid: ssn: matches ssn or ein for every client.
    ssn_or_ein = normalize_ssn_digits(client.get("ssn", "") or client.get("ein", ""))
    if ssn_or_ein:
        keys.append(ssn_or_ein)
        keys.append(f"ssn:{ssn_or_ein}")
    seen = set()
    out: List[str] = []
    for k in keys:
        if k and k not in seen:
            seen.add(k)
            out.append(k)
    return out


def build_client_index(clients: List[Dict[str, Any]]) -> Dict[str, Dict[str, Any]]:
    """O(n) map of every supported uid form → client, for fast relation lookups."""
    index: Dict[str, Dict[str, Any]] = {}
    for c in clients or []:
        if not isinstance(c, dict):
            continue
        for key in _client_lookup_keys(c):
            index.setdefault(key, c)
    return index


def find_client_in_index(index: Dict[str, Dict[str, Any]], uid: str) -> Optional[Dict[str, Any]]:
    uid = (uid or "").strip()
    if not uid or not index:
        return None
    hit = index.get(uid)
    if hit is not None:
        return hit
    low = uid.lower()
    if low.startswith("ein:"):
        return index.get(f"ein:{normalize_ein_digits(uid.split(':', 1)[1])}")
    if low.startswith("ssn:"):
        return index.get(f"ssn:{normalize_ssn_digits(uid.split(':', 1)[1])}")
    if low.startswith("client:"):
        raw = (uid.split(":", 1)[1] or "").strip()
        return index.get(raw) or index.get(uid)
    return index.get(normalize_ein_digits(uid)) or index.get(normalize_ssn_digits(uid))

def _normalize_phone(x: str) -> str:
    return "".join(ch for ch in (x or "") if ch.isdigit())

def _safe_lower(x: str) -> str:
    return (x or "").strip().lower()

def _client_ref_for(app, client_idx: int) -> str:
    items = getattr(app, "items", []) or []
    if 0 <= client_idx < len(items):
        c = items[client_idx]
        cid = str(c.get("id") or "").strip()
        if cid:
            # IMPORTANT: in your app id is already like "ein:#########" or "ssn:#########"
            return cid
        # fallback if id missing
        return get_client_uid(c)
    return ""

def ensure_relation_link(x) -> Dict[str, str]:
    """
    Normalize a relation link dict.
    Canonical shape:
      { "id": "ein:#########", "role": "...", ...all other fields... }
    Uses "id" instead of "other_id", and does not save "other_label" (name is saved instead).
    Preserves all fields from the input dict, ensuring id and role are set.
    """
    if not isinstance(x, dict):
        x = {"id": str(x).strip()}

    # Extract link-specific fields - use "id" instead of "other_id"
    link_id = str(x.get("id") or x.get("other_id") or x.get("linked_client_id") or "").strip()
    role = (str(x.get("role") or "") or "").strip().lower()

    # Start with all fields from the input dict
    result = dict(x)
    
    # Ensure link fields are set correctly - use "id" instead of "other_id"
    result["id"] = link_id
    result["role"] = role
    
    # Remove deprecated fields
    result.pop("other_id", None)
    result.pop("other_label", None)
    result.pop("linked_client_id", None)
    result.pop("linked_client_label", None)
    
    return result


def merge_relations(existing: List[Dict[str, Any]], incoming: List[Dict[str, Any]]) -> List[Dict[str, str]]:
    """
    Merge/dedupe relations by id. Prefer non-empty fields from incoming.
    Preserves all relation fields (name, first_name, last_name, email, phone, address, etc.)
    Uses "id" instead of "other_id".
    IMPORTANT: Also includes relations without id (person relations, not entity links).
    """
    out: Dict[str, Dict[str, Any]] = {}
    relations_without_id: List[Dict[str, Any]] = []  # Store relations without id separately

    # First, add all existing relations (including those without id)
    for r in (existing or []):
        # Use ensure_relation_link which now preserves all fields
        rr = ensure_relation_link(r)
        link_id = rr.get("id") or ""
        
        if link_id:
            # Has id - store with all fields
            out[link_id] = dict(rr)
        else:
            # No id - treat as person relation (not entity link)
            # Store separately to preserve them
            relations_without_id.append(dict(rr))

    # Then, merge incoming relations (prefer incoming data)
    for r in (incoming or []):
        # Use ensure_relation_link which now preserves all fields
        rr = ensure_relation_link(r)
        link_id = rr.get("id") or ""
        
        if not link_id:
            # Incoming relation without id - add to relations_without_id if not duplicate
            # Check for duplicates by comparing key fields
            is_duplicate = False
            for existing_no_id in relations_without_id:
                if (existing_no_id.get("first_name") == rr.get("first_name") and
                    existing_no_id.get("last_name") == rr.get("last_name") and
                    existing_no_id.get("email") == rr.get("email")):
                    is_duplicate = True
                    break
            if not is_duplicate:
                relations_without_id.append(dict(rr))
            continue
        
        # If existing, prefer incoming non-empty fields (especially data fields)
        if link_id in out:
            cur = out[link_id]
            for key, value in rr.items():
                # Always update role from incoming
                if key == "role":
                    cur[key] = value
                # For data fields, prefer incoming if it's non-empty
                elif value and (not cur.get(key) or key in ("name", "first_name", "last_name", "email", "phone", "addr1", "addr2", "city", "state", "zip", "dob")):
                    cur[key] = value
            out[link_id] = cur
        else:
            out[link_id] = dict(rr)

    # Return relations with id first, then relations without id
    return list(out.values()) + relations_without_id


def migrate_officer_business_links_to_relations(client: Dict[str, Any]) -> Dict[str, Any]:
    """
    Legacy migration:
    - If client.officers contains rows that represent linked *entities* (role == "business" AND linked_client_id),
      move/merge them into client.relations.
    - Return the updated client dict (modifies in place).
    """
    if not isinstance(client, dict):
        return client

    officers = client.get("officers", []) or []
    relations = client.get("relations", []) or []

    rel_add: List[Dict[str, Any]] = []
    cleaned_officers: List[Any] = []

    for o in officers:
        if not isinstance(o, dict):
            cleaned_officers.append(o)
            continue

        role = (str(o.get("role") or "") or "").strip().lower()
        lid = str(o.get("linked_client_id") or "").strip()
        lab = str(o.get("linked_client_label") or "").strip()

        # "business link row" heuristic: role business + has linked_client_id
        if role == "business" and lid:
            rel_add.append({"other_id": lid, "other_label": lab, "role": role})
            # drop it from officers (so officers remains real people)
            continue

        cleaned_officers.append(o)

    client["officers"] = cleaned_officers
    client["relations"] = merge_relations(relations, rel_add)
    return client

def _migrations_file(data_root: Path) -> Path:
    return Path(data_root) / "migrations.json"

def load_migration_flags(data_root: Path) -> Dict[str, Any]:
    p = _migrations_file(data_root)
    try:
        if p.exists():
            with p.open("r", encoding="utf-8") as f:
                d = json.load(f)
                return d if isinstance(d, dict) else {}
    except Exception:
        pass
    return {}

def save_migration_flags(data_root: Path, flags: Dict[str, Any]) -> None:
    p = _migrations_file(data_root)
    try:
        p.parent.mkdir(parents=True, exist_ok=True)
        with p.open("w", encoding="utf-8") as f:
            json.dump(flags or {}, f, ensure_ascii=False, indent=2)
    except Exception:
        # migrations must never crash the app
        pass

def is_migration_done(data_root: Path, key: str) -> bool:
    flags = load_migration_flags(data_root)
    val = flags.get(key)
    if isinstance(val, dict):
        return bool(val.get("done"))
    return bool(val)

def mark_migration_done(data_root: Path, key: str, meta: Dict[str, Any] | None = None) -> None:
    flags = load_migration_flags(data_root)
    flags[key] = {"done": True, **(meta or {})}
    save_migration_flags(data_root, flags)

def _build_full_relation_from_client(src_client: dict, src_id: str, role_value: str) -> dict:
    """
    Build a full relation record from a client with all data fields.
    Returns a relation dict with other_id, other_label, role, and all client data.
    """
    src_label = str(src_client.get("name") or "").strip() or src_id
    is_ind = bool(src_client.get("is_individual")) or ((src_client.get("entity_type") or "").strip().casefold() == "individual")
    
    # Get contact info
    email = str(src_client.get("email") or "").strip()
    phone = str(src_client.get("phone") or "").strip()
    
    # Get name fields
    first_name = str(src_client.get("first_name") or "").strip()
    middle_name = str(src_client.get("middle_name") or "").strip()
    last_name = str(src_client.get("last_name") or "").strip()
    nickname = str(src_client.get("nickname") or "").strip()
    
    # For individuals, try to split name if first/last not available
    if is_ind and not first_name and not last_name:
        name_parts = [p for p in re.split(r"\s+", src_label) if p]
        if len(name_parts) >= 2:
            first_name = name_parts[0]
            last_name = " ".join(name_parts[1:])
        elif len(name_parts) == 1:
            first_name = name_parts[0]
    
    # Build full relation record
    rel_record = {
        "name": src_label,
        "first_name": first_name,
        "middle_name": middle_name,
        "last_name": last_name,
        "nickname": nickname,
        "email": email,
        "phone": phone,
        "addr1": str(src_client.get("addr1") or "").strip(),
        "addr2": str(src_client.get("addr2") or "").strip(),
        "city": str(src_client.get("city") or "").strip(),
        "state": str(src_client.get("state") or "").strip(),
        "zip": str(src_client.get("zip") or "").strip(),
        "dob": str(src_client.get("dob") or "").strip() if isinstance(src_client.get("dob"), str) else "",
        "role": (role_value or "").strip().lower(),
        "id": src_id,  # Use "id" instead of "other_id"
    }
    
    return ensure_relation_link(rel_record)


def _inverse_role(role: str) -> str:
    """Return the role for the reverse direction of a relation (e.g. parent <-> child)."""
    r = (role or "").strip().lower()
    if r == "child":
        return "parent"
    if r == "parent":
        return "child"
    if r == "owner":
        return "business"
    if r == "business":
        return "owner"
    return r


def sync_inverse_relations(clients: List[Dict[str, Any]], log=None) -> int:
    """
    Ensure every client has back-links for relations pointing to them.
    If entity D has Chris Lim in its relations, Chris Lim will get D in its relations.
    Uses an index so relation ids in any format (ein:/ssn:/raw) match in O(n) time.
    Mutates clients in place. Returns the number of back-links that were added.
    If log is provided (e.g. from client_manager), sync debug lines are written there so
    they appear in the main app log file when running as .exe.
    """
    _log = log or _LOG_SYNC
    if _log:
        _log.info("sync_inverse_relations: start, clients_count=%s", len(clients or []))
    if not clients:
        return 0

    index = build_client_index(clients)

    def _has_relation_to(rels: list, target: Dict[str, Any]) -> bool:
        for r in rels or []:
            rid = (ensure_relation_link(r).get("id") or "").strip()
            if rid and find_client_in_index(index, rid) is target:
                return True
        return False

    updated = 0
    for other in clients:
        other_id = get_client_uid(other)
        if not other_id:
            continue
        other_name = (other.get("name") or "").strip() or other_id
        for rel in other.get("relations", []) or []:
            rr = ensure_relation_link(rel)
            rel_id = (rr.get("id") or "").strip()
            c = find_client_in_index(index, rel_id) if rel_id else None
            if c is None or c is other:
                continue
            c_rels = c.get("relations", []) or []
            if _has_relation_to(c_rels, other):
                continue
            forward_role = (rr.get("role") or "").strip().lower()
            back_role = _inverse_role(forward_role)
            back_rel = _build_full_relation_from_client(other, other_id, back_role)
            c["relations"] = merge_relations(c.get("relations", []) or [], [back_rel])
            updated += 1
            if _log:
                c_id = get_client_uid(c)
                c_name = (c.get("name") or "").strip() or c_id
                _log.info(
                    "sync_inverse_relations: added back-link from %s (%s) to %s (%s), role=%s",
                    c_name, c_id, other_name, other_id, back_role,
                )

    if _log:
        _log.info("sync_inverse_relations: done, updated_count=%s", updated)
    return updated


def remove_stale_back_links(clients: List[Dict[str, Any]], log=None) -> int:
    """
    Remove back-links when the forward link no longer exists (e.g. user removed B from A's
    relations but A was still in B's relations). So if D has C in its relations but C does
    not have D, remove C from D's relations. Mutates clients in place. Returns number of
    clients that were updated.
    """
    _log = log
    if not clients:
        return 0

    index = build_client_index(clients)

    def _has_relation_to(rels: list, target: Dict[str, Any]) -> bool:
        for r in rels or []:
            rid = (ensure_relation_link(r).get("id") or "").strip()
            if rid and find_client_in_index(index, rid) is target:
                return True
        return False

    updated = 0
    for c in clients:
        c_id = get_client_uid(c)
        if not c_id:
            continue
        c_rels = c.get("relations", []) or []
        c_name = (c.get("name") or "").strip() or c_id
        new_rels = []
        for rel in c_rels:
            rr = ensure_relation_link(rel)
            rel_id = (rr.get("id") or "").strip()
            other = find_client_in_index(index, rel_id) if rel_id else None
            if not other or other is c:
                new_rels.append(rr)
                continue
            # other exists; does other have a relation back to c?
            if _has_relation_to(other.get("relations", []) or [], c):
                new_rels.append(rr)
            else:
                updated += 1
                other_name = (other.get("name") or "").strip() or rel_id
                if _log:
                    _log.info(
                        "relation stale back-link removed: %s had %s in relations but %s did not have %s",
                        c_name, other_name, other_name, c_name,
                    )
        if len(new_rels) != len(c_rels):
            c["relations"] = new_rels

    if _log and updated:
        _log.info("remove_stale_back_links: done, updated_count=%s", updated)
    return updated


def link_clients_relations(app, this_id: str, other_id: str, link: bool = True, role: str = "", other_label: str = "", this_label: str = ""):
    """
    Symmetric link/unlink using client['relations'] (NOT officers).
    Expects app.items to be a list[dict] of clients and app.save_clients_data() exists (optional).
    Creates full relation records with all client data fields.
    If app has a .log (e.g. client_manager), relation add/remove is logged to the app log file.
    """
    _log = getattr(app, "log", None)
    print(f"[helpers][LINK] link_clients_relations: this_id='{this_id}', other_id='{other_id}', link={link}, role='{role}'")
    this_id = (this_id or "").strip()
    other_id = (other_id or "").strip()
    if not this_id or not other_id:
        if _log:
            _log.info("relation: skip (missing id) this_id=%s other_id=%s", this_id or "(empty)", other_id or "(empty)")
        print(f"[helpers][LINK] link_clients_relations: Missing IDs - this_id='{this_id}', other_id='{other_id}'")
        return

    items = getattr(app, "items", []) or []
    print(f"[helpers][LINK] link_clients_relations: Found {len(items)} items")
    a = find_client_by_uid(items, this_id)
    b = find_client_by_uid(items, other_id)
    print(f"[helpers][LINK] link_clients_relations: Client A: {a is not None}, Client B: {b is not None}")
    if not isinstance(a, dict) or not isinstance(b, dict):
        if _log:
            _log.info("relation: skip (client not found) this_id=%s other_id=%s", this_id, other_id)
        print(f"[helpers][LINK] link_clients_relations: One or both clients not found or invalid")
        return

    # default labels if not provided
    if not other_label:
        other_label = str(b.get("name") or "").strip()
    if not this_label:
        this_label = str(a.get("name") or "").strip()

    a_rels = a.get("relations", []) or []
    b_rels = b.get("relations", []) or []

    if link:
        # Determine roles based on client types and provided role
        a_is_ind = bool(a.get("is_individual")) or ((a.get("entity_type") or "").strip().casefold() == "individual")
        b_is_ind = bool(b.get("is_individual")) or ((b.get("entity_type") or "").strip().casefold() == "individual")
        
        role_lower = (role or "").strip().lower()
        
        # Determine roles based on relationship type
        if not a_is_ind and b_is_ind:
            # Business → Individual
            # A (business) sees B (individual) with role: business owner, employee, or officer
            # B (individual) sees A (business) with role: business
            if role_lower in ("business owner", "businessowner", "employee", "officer"):
                role_a_to_b = role_lower
                role_b_to_a = "business"
            else:
                # Default to business owner if invalid role
                role_a_to_b = "business owner"
                role_b_to_a = "business"
        elif a_is_ind and not b_is_ind:
            # Individual → Business
            # A (individual) sees B (business) with role: business
            # B (business) sees A (individual) with role: owner
            role_a_to_b = "business"
            role_b_to_a = "owner"
        elif a_is_ind and b_is_ind:
            # Individual → Individual
            # Handle bidirectional roles: spouse, parent/child, relative
            if role_lower == "parent":
                role_a_to_b = "parent"
                role_b_to_a = "child"
            elif role_lower == "child":
                role_a_to_b = "child"
                role_b_to_a = "parent"
            elif role_lower in ("spouse", "relative"):
                # Symmetric roles
                role_a_to_b = role_lower
                role_b_to_a = role_lower
            else:
                # Default to relative if invalid
                role_a_to_b = "relative"
                role_b_to_a = "relative"
        else:
            # Business → Business (both are businesses)
            role_a_to_b = role_lower or "business"
            role_b_to_a = role_lower or "business"
        
        # Build full relation records with all client data
        print(f"[helpers][LINK] link_clients_relations: Building relations - role_a_to_b='{role_a_to_b}', role_b_to_a='{role_b_to_a}'")
        a_new = [_build_full_relation_from_client(b, other_id, role_a_to_b)]
        b_new = [_build_full_relation_from_client(a, this_id, role_b_to_a)]
        print(f"[helpers][LINK] link_clients_relations: a_new: {a_new}")
        print(f"[helpers][LINK] link_clients_relations: b_new: {b_new}")
        a["relations"] = merge_relations(a_rels, a_new)
        b["relations"] = merge_relations(b_rels, b_new)
        if _log:
            _log.info(
                "relation added: %s (%s) <-> %s (%s), role=%s",
                this_label, this_id, other_label, other_id, role_lower or "(default)",
            )
        print(f"[helpers][LINK] link_clients_relations: After merge - a relations: {len(a.get('relations', []))}, b relations: {len(b.get('relations', []))}")
        print(f"[helpers][LINK] link_clients_relations: a relations data: {a.get('relations', [])}")
        print(f"[helpers][LINK] link_clients_relations: b relations data: {b.get('relations', [])}")
    else:
        print(f"[helpers][LINK] link_clients_relations: Unlinking this_id='{this_id}' from other_id='{other_id}'")
        def _relation_points_to_client(rel_id: str, target_uid: str) -> bool:
            """True if the relation id refers to the same client as target_uid (handles ein:/ssn:/raw formats)."""
            if not (rel_id and target_uid):
                return False
            if rel_id.strip() == target_uid.strip():
                return True
            client_rel = find_client_by_uid(items, rel_id)
            client_tgt = find_client_by_uid(items, target_uid)
            return client_rel is not None and client_tgt is not None and client_rel is client_tgt

        def _drop(rels, oid):
            out = []
            print(f"[helpers][LINK] link_clients_relations: _drop: Processing {len(rels or [])} relations, removing oid='{oid}'")
            for i, r in enumerate(rels or []):
                rr = ensure_relation_link(r)
                rel_id = (rr.get("id") or "").strip()
                match = _relation_points_to_client(rel_id, oid)
                print(f"[helpers][LINK] link_clients_relations: _drop: Relation {i} - id='{rel_id}', oid='{oid}', match={match}")
                if not match:
                    out.append(rr)
                    print(f"[helpers][LINK] link_clients_relations: _drop: Keeping relation {i}")
                else:
                    print(f"[helpers][LINK] link_clients_relations: _drop: Removing relation {i}")
            print(f"[helpers][LINK] link_clients_relations: _drop: Returning {len(out)} relations (removed {len(rels or []) - len(out)})")
            return out

        a_relations_before = len(a_rels)
        b_relations_before = len(b_rels)
        a["relations"] = _drop(a_rels, other_id)
        b["relations"] = _drop(b_rels, this_id)
        a_relations_after = len(a.get("relations", []))
        b_relations_after = len(b.get("relations", []))
        if _log:
            _log.info(
                "relation removed: %s (%s) <-> %s (%s)",
                this_label, this_id, other_label, other_id,
            )
        print(f"[helpers][LINK] link_clients_relations: After unlink - a relations: {a_relations_before} -> {a_relations_after}, b relations: {b_relations_before} -> {b_relations_after}")

    # Persist if available
    if hasattr(app, "save_clients_data"):
        try:
            print(f"[helpers][LINK] link_clients_relations: Calling save_clients_data")
            app.save_clients_data()
            print(f"[helpers][LINK] link_clients_relations: save_clients_data completed")
        except Exception as e:
            print(f"[helpers][LINK] link_clients_relations: Error saving: {e}")
            import traceback
            traceback.print_exc()


def _linked_id_to_client_idx(app, link_id: str):
    link_id = (link_id or "").strip()
    if not link_id or ":" not in link_id:
        return None
    kind, val = link_id.split(":", 1)
    kind = (kind or "").strip().lower()
    val = (val or "").strip()

    items = getattr(app, "items", []) or []

    # direct id match (if link_id is exactly stored id)
    for i, c in enumerate(items):
        if str(c.get("id") or "").strip() == link_id:
            return i

    if kind == "idx":
        try:
            i = int(val)
            return i if 0 <= i < len(items) else None
        except Exception:
            return None

    if kind == "client":
        for i, c in enumerate(items):
            if str(c.get("id", "") or "").strip() == val:
                return i
        return None

    if kind in ("ein", "ssn"):
        target = "".join(ch for ch in val if ch.isdigit())[:9]
        if not target:
            return None

        for i, c in enumerate(items):
            if kind == "ein":
                got = "".join(ch for ch in (c.get("ein","") or "") if ch.isdigit())[:9]
            else:
                got = "".join(ch for ch in (c.get("ssn","") or "") if ch.isdigit())[:9]
                if not got:
                    # (optional) if some individuals store SSN in ein field
                    got = "".join(ch for ch in (c.get("ein","") or "") if ch.isdigit())[:9]

            if got == target:
                return i
        return None

    return None


def _find_matching_person_index(client_dict: dict, src_person: dict):
    """
    Returns (role_key, index) in linkee client where the person matches.
    Match order: email, phone, then first+last.
    """
    src = ensure_relation_dict(src_person)

    src_email = _safe_lower(src.get("email"))
    src_phone = _normalize_phone(src.get("phone"))
    src_first = (src.get("first_name") or "").strip()
    src_last  = (src.get("last_name") or "").strip()

    for rk in ("officers", "employees", "spouses"):
        arr = client_dict.get(rk, []) or []
        for j, p in enumerate(arr):
            if not isinstance(p, dict):
                continue

            p2 = ensure_relation_dict(p)

            if src_email and _safe_lower(p2.get("email")) == src_email:
                return rk, j
            if src_phone and _normalize_phone(p2.get("phone")) == src_phone:
                return rk, j
            if src_first and src_last and (
                (p2.get("first_name","").strip() == src_first) and
                (p2.get("last_name","").strip() == src_last)
            ):
                return rk, j

    return (None, None)


def apply_reciprocal_link(app, linker_client_idx: int, linker_role_key: str, linker_person_idx: int):
    """
    Reads linker person's linked_client_id, finds that linkee client,
    then writes reciprocal linked_client_id onto the matching person in linkee.
    """
    items = getattr(app, "items", []) or []
    if not (0 <= linker_client_idx < len(items)):
        return

    linker_client = items[linker_client_idx]
    arr = linker_client.get(linker_role_key, []) or []
    if not (0 <= linker_person_idx < len(arr)):
        return

    linker_person = arr[linker_person_idx]
    if not isinstance(linker_person, dict):
        return

    link_id = (linker_person.get("linked_client_id") or "").strip()
    if not link_id:
        return

    linkee_idx = _linked_id_to_client_idx(app, link_id)
    if linkee_idx is None or not (0 <= linkee_idx < len(items)):
        return

    linkee_client = items[linkee_idx]
    rk2, pidx2 = _find_matching_person_index(linkee_client, linker_person)
    if rk2 is None:
        # If your “auto-bidirectional” expects a person to exist on linkee side,
        # then this is why you "don't see" the link back.
        return

    backref = _client_ref_for(app, linker_client_idx)
    if not backref:
        return

    linkee_arr = linkee_client.get(rk2, []) or []
    linkee_person = linkee_arr[pidx2]
    if isinstance(linkee_person, dict):
        linkee_person["linked_client_id"] = backref

def normalize_client_schema(client: Dict[str, Any]) -> Dict[str, Any]:
    """
    One-stop schema normalization for a client dict:
    - Ensure relations exists and is normalized.
    - Migrate legacy officer 'business link rows' into relations.
    - Keep officers as real people only.
    """
    if not isinstance(client, dict):
        return client

    # Ensure list fields exist
    if not isinstance(client.get("officers"), list):
        client["officers"] = []
    if not isinstance(client.get("relations"), list):
        client["relations"] = []

    # Normalize existing relations entries
    client["relations"] = [ensure_relation_link(r) for r in (client.get("relations") or []) if isinstance(r, dict)]

    # Migrate legacy officer->relations
    migrate_officer_business_links_to_relations(client)

    # Final normalize/dedupe
    client["relations"] = merge_relations(client.get("relations") or [], [])
    return client


def merge_client_update(existing: Dict[str, Any], incoming: Dict[str, Any]) -> Dict[str, Any]:
    """
    Merge incoming client payload into existing client dict, *and* merge officers->relations migration.

    Key behavior:
    - officers: merged (append) and normalized as people (does NOT keep legacy business-link rows)
    - relations: merged/deduped by other_id
    - also migrates any legacy business-link rows found in either officers list into relations
    """
    if not isinstance(existing, dict):
        existing = {}
    if not isinstance(incoming, dict):
        incoming = {}

    # Start from existing, overwrite simple fields from incoming
    out = dict(existing)
    for k, v in incoming.items():
        if k in ("officers", "relations"):
            continue
        out[k] = v

    # Merge officers (people)
    ex_off = existing.get("officers", []) or []
    in_off = incoming.get("officers", []) or []
    merged_officers_raw = []
    for x in (ex_off + in_off):
        if isinstance(x, dict):
            merged_officers_raw.append(ensure_relation_dict(x))
        else:
            merged_officers_raw.append(x)

    out["officers"] = merged_officers_raw

    # Merge relations (entity links)
    ex_rel = existing.get("relations", []) or []
    in_rel = incoming.get("relations", []) or []
    out["relations"] = merge_relations(ex_rel, in_rel)

    # IMPORTANT: migrate any legacy officer business-link rows into relations (and remove them from officers)
    normalize_client_schema(out)

    return out