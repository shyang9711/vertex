### Task 1: Ownership helpers + failing checks

**Files:**
- Modify: `utils/helpers.py` (append near other normalize helpers ~line 108)
- Create: `tests/test_task_client_ownership.py`

**Interfaces:**
- Produces:
  - `canonical_client_id(client: dict) -> str`
  - `normalize_task_client_id(raw: str) -> str` — turns `ein:…`, `ssn:…`, or bare 9 digits into canonical form when unambiguous (bare digits → `ein:` only if caller already knows; prefer: if raw starts with `ein:`/`ssn:` keep prefix; if raw is 9 digits leave as digits-only sentinel handled inside match)
  - `task_belongs_to_client(task: dict, client: dict) -> bool`
  - `heal_task_client_id(task: dict, clients: list) -> bool` — returns True if task was mutated

**Match rules (exact):**
1. `want = canonical_client_id(client)`; if empty → False
2. `raw = str(task.get("client_id") or "").strip()`
3. If `raw` equals `want` (casefold) → True
4. Else strip digits from `raw`; if 9 digits and they equal the EIN/SSN digits inside `want` → True
5. Else False (ignore idx/name)

**Heal rules (exact):**
1. If `task_belongs_to_client(task, c)` for some `c` in `clients` → return False (already good; optionally rewrite `client_id` to `canonical_client_id(c)` if spelling differs — only when unique match)
2. Else look up client by `client_name` (casefold exact); if found and `canonical_client_id` non-empty → set `task["client_id"]` and return True
3. Else return False — do **not** use `client_idx`

- [ ] **Step 1: Write the failing test file**

```python
# tests/test_task_client_ownership.py
from __future__ import annotations

def _helpers():
    try:
        from utils.helpers import (
            canonical_client_id,
            task_belongs_to_client,
            heal_task_client_id,
        )
    except ModuleNotFoundError:
        from vertex.utils.helpers import (
            canonical_client_id,
            task_belongs_to_client,
            heal_task_client_id,
        )
    return canonical_client_id, task_belongs_to_client, heal_task_client_id


def test_wrong_idx_correct_id_does_not_match_wrong_client():
    canonical_client_id, task_belongs_to_client, _ = _helpers()
    sk = {"name": "SK Artisan Foods LLC", "ein": "39-5072275", "id": "ein:395072275", "is_individual": False}
    genesis = {"name": "GENESIS AUTO", "ein": "26-4012846", "id": "ein:264012846", "is_individual": False}
    assert canonical_client_id(sk) == "ein:395072275"
    task = {
        "title": "PAYROLL GENESIS",
        "client_name": "GENESIS AUTO",
        "client_id": "ein:264012846",
        "client_idx": 391,  # SK's index — stale
    }
    assert task_belongs_to_client(task, genesis) is True
    assert task_belongs_to_client(task, sk) is False


def test_heal_fills_client_id_from_name_not_idx():
    _, task_belongs_to_client, heal_task_client_id = _helpers()
    clients = [
        {"name": "Fairway Pizza Inc", "ein": "41-4196063", "id": "ein:414196063", "is_individual": False},
        {"name": "New Insight Wealth Advisors", "ein": "87-4215565", "id": "ein:874215565", "is_individual": False},
    ]
    task = {
        "title": "PAYROLL FAIRWAY",
        "client_name": "Fairway Pizza Inc",
        "client_idx": 1,  # points at New Insight — stale
        # no client_id
    }
    assert heal_task_client_id(task, clients) is True
    assert task["client_id"] == "ein:414196063"
    assert task_belongs_to_client(task, clients[0]) is True
    assert task_belongs_to_client(task, clients[1]) is False


if __name__ == "__main__":
    test_wrong_idx_correct_id_does_not_match_wrong_client()
    test_heal_fills_client_id_from_name_not_idx()
    print("OK")
```

- [ ] **Step 2: Run tests — expect fail (helpers missing)**

Run from repo root:

```bash
python tests/test_task_client_ownership.py
```

Expected: `ImportError` / `cannot import name 'canonical_client_id'` (or similar).

- [ ] **Step 3: Implement helpers in `utils/helpers.py`**

Append after `normalize_ssn_digits`:

```python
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


def _task_id_digits(raw: str) -> str:
    return "".join(PHONE_DIGITS_RE.findall(raw or ""))[-9:]


def task_belongs_to_client(task: dict, client: dict) -> bool:
    """True only when stable ids match. Ignores client_idx and name."""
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
    want_digits = want.split(":", 1)[-1]
    got = _task_id_digits(raw)
    return bool(got and want_digits and got == want_digits)


def heal_task_client_id(task: dict, clients: list) -> bool:
    """
    Fill/fix task['client_id'] from client_name when ownership id is missing
    or matches no client. Never uses client_idx. Returns True if mutated.
    """
    if not isinstance(task, dict):
        return False
    clients = [c for c in (clients or []) if isinstance(c, dict)]

    # Already matches exactly one client by id → normalize spelling if needed
    matches = [c for c in clients if task_belongs_to_client(task, c)]
    if len(matches) == 1:
        canon = canonical_client_id(matches[0])
        if canon and str(task.get("client_id") or "").strip() != canon:
            task["client_id"] = canon
            return True
        return False
    if len(matches) > 1:
        return False

    name = (task.get("client_name") or task.get("company_name") or "").strip().casefold()
    if not name:
        return False
    hits = [c for c in clients if (c.get("name") or "").strip().casefold() == name]
    if len(hits) != 1:
        return False
    canon = canonical_client_id(hits[0])
    if not canon:
        return False
    if str(task.get("client_id") or "").strip() == canon:
        return False
    task["client_id"] = canon
    return True
```

- [ ] **Step 4: Re-run tests — expect pass**

```bash
python tests/test_task_client_ownership.py
```

Expected: `OK`

- [ ] **Step 5: Commit (only if user asked)**

```bash
git add utils/helpers.py tests/test_task_client_ownership.py
git commit -m "feat: stable client_id helpers for task ownership"
```

---
