# Task ↔ client stable ID Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Profile (and task save/load) own tasks by canonical `client_id` (`ein:…` / `ssn:…`) so list-index drift never shows or deletes another client’s tasks.

**Architecture:** Add shared helpers for canonical id + ownership match + heal-from-name. Wire Profile filters and Dashboard task save to those helpers. On `TasksStore.load`, heal missing/unresolvable `client_id` from `client_name` and persist once. Never use `client_idx` for ownership.

**Tech Stack:** Python 3, Tkinter app, task payloads in encrypted SQLite (`vertex.db`) via existing `utils/io` / `utils/sql_store`.

**Spec:** `docs/superpowers/specs/2026-11-05-task-client-stable-id-design.md`

## Global Constraints

- Ownership = stable id only; never `client_idx` / `company_idx` / name alone for matching.
- Heal must not assign ownership from stale `client_idx`.
- Keep `client_idx` / `client_name` as display fields only.
- No new SQL schema; payload JSON already has `client_id`.
- Do not commit unless the user explicitly asks (repo git rule).
- Prefer existing `normalize_ein_digits` / `normalize_ssn_digits` in `utils/helpers.py`.

## File map

| File | Responsibility |
|------|----------------|
| `utils/helpers.py` | `canonical_client_id`, `normalize_task_client_id`, `task_belongs_to_client`, `heal_task_client_id` |
| `tests/test_task_client_ownership.py` | Assert-based checks for match + heal (no pytest required) |
| `pages/profile_tab.py` | Filter tasks via `task_belongs_to_client`; init add-task with `client_id` |
| `pages/dashboard_page.py` | `_task_dialog` `_ok` always writes `client_id`; refuse if no id |
| `models/tasks_model.py` | Heal on load; optional save if dirty |

---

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

### Task 2: Profile filters use stable id only

**Files:**
- Modify: `pages/profile_tab.py` — `_client_tasks_source` (~809–882), `_client_tasks_all_source` (~884–917), `_open_add_task_dialog` init (~734–745)

**Interfaces:**
- Consumes: `task_belongs_to_client`, `canonical_client_id` from helpers
- Produces: Profile task lists filtered by id only; add-task init includes `client_id`

- [ ] **Step 1: Replace `_client_tasks_source` body matching with helper**

Import at top of the match section (inside function to match local import style if needed):

```python
try:
    from utils.helpers import task_belongs_to_client, canonical_client_id
except ModuleNotFoundError:
    from vertex.utils.helpers import task_belongs_to_client, canonical_client_id
```

Replace the OR-chain with:

```python
def _client_tasks_source():
    """Return enabled tasks that belong to this client (stable client_id only)."""
    live = client
    idx = _resolve_client_idx_from_client()
    items = getattr(app, "items", []) or []
    if isinstance(idx, int) and 0 <= idx < len(items):
        live = items[idx]

    dash = getattr(app, "dashboard", None)
    store = getattr(dash, "store", None) if dash else None
    tasks = getattr(store, "tasks", None) if store else None
    if not isinstance(tasks, list):
        print("[PROFILE] _client_tasks_source: no dash/store/tasks list available")
        return []

    out = []
    for t in tasks:
        if not isinstance(t, dict):
            continue
        if not t.get("is_enabled", True):
            continue
        if task_belongs_to_client(t, live):
            out.append(t)

    print(f"[PROFILE] _client_tasks_source: matched={len(out)} id={canonical_client_id(live)!r}")
    return out
```

- [ ] **Step 2: Replace `_client_tasks_all_source` the same way**

```python
def _client_tasks_all_source():
    """All tasks for this client including disabled. Returns list of (task, global_index)."""
    live = client
    idx = _resolve_client_idx_from_client()
    items = getattr(app, "items", []) or []
    if isinstance(idx, int) and 0 <= idx < len(items):
        live = items[idx]

    dash = getattr(app, "dashboard", None)
    store = getattr(dash, "store", None) if dash else None
    tasks = getattr(store, "tasks", None) if store else None
    if not isinstance(tasks, list):
        return []

    out = []
    for i, t in enumerate(tasks):
        if isinstance(t, dict) and task_belongs_to_client(t, live):
            out.append((t, i))
    return out
```

- [ ] **Step 3: Prefill `client_id` in `_open_add_task_dialog`**

In `init = { ... }` add:

```python
"client_id": canonical_client_id(client),
```

(ensure `canonical_client_id` imported in that function scope)

- [ ] **Step 4: Sanity — re-run unit tests**

```bash
python tests/test_task_client_ownership.py
```

Expected: `OK`

Manual (when app available): open SK Artisan → Tasks must not list Genesis; open Genesis → must not list New Insight.

- [ ] **Step 5: Commit (only if user asked)**

```bash
git add pages/profile_tab.py
git commit -m "fix: Profile tasks filter by stable client_id only"
```

---

### Task 3: Dashboard task save always writes `client_id`

**Files:**
- Modify: `pages/dashboard_page.py` — `_task_dialog` inner `_ok` (~1800–1912)

**Interfaces:**
- Consumes: `canonical_client_id`
- Produces: saved task dict always includes `client_id` when a client is selected; blocks save if client selected but has no EIN/SSN id

- [ ] **Step 1: In `_ok`, after resolving `client_name` / `client_idx`, set canonical id**

After:

```python
client_name = v_client_name.get().strip() or None
client_idx = next((i for i,c in enumerate(getattr(self.app, "items", [])) if c.get("name") == client_name), None)
```

Add:

```python
try:
    from utils.helpers import canonical_client_id
except ModuleNotFoundError:
    from vertex.utils.helpers import canonical_client_id

client_id = ""
if isinstance(client_idx, int) and 0 <= client_idx < len(getattr(self.app, "items", []) or []):
    client_id = canonical_client_id(self.app.items[client_idx])
elif client_name:
    # name matched nothing → still refuse orphan link
    pass

if client_name and not client_id:
    messagebox.showerror(
        "Validation",
        "Selected client has no EIN/SSN id; cannot save task ownership.",
    )
    return
```

- [ ] **Step 2: Include `client_id` in `out.update({...})`**

```python
"client_idx": client_idx,
"client_name": client_name,
"client_id": client_id or init.get("client_id", ""),
```

- [ ] **Step 3: Manual check**

Edit any payroll task → Save → reopen: payload/`client_id` is `ein:…` or `ssn:…`.

- [ ] **Step 4: Commit (only if user asked)**

```bash
git add pages/dashboard_page.py
git commit -m "fix: persist canonical client_id on task save"
```

---

### Task 4: Heal on TasksStore.load

**Files:**
- Modify: `models/tasks_model.py` — `load()` (~183–221)

**Interfaces:**
- Consumes: `heal_task_client_id(task, clients)`
- Produces: tasks with filled `client_id`; one `save()` if any heal occurred

- [ ] **Step 1: After normalize loop, heal and optionally save**

Replace the `if t.get("client_idx") is None and t.get("client_name"):` block’s ownership role — keep optional idx fill for display, but add heal:

```python
try:
    from utils.helpers import heal_task_client_id
except ModuleNotFoundError:
    from vertex.utils.helpers import heal_task_client_id

clients = list(getattr(self.app, "items", []) or []) if self.app else []
healed = False
for t in data:
    # ... existing setdefault / kind normalize ...
    if t.get("client_idx") is None and t.get("client_name"):
        t["client_idx"] = name_to_idx.get((t.get("client_name") or "").strip())
    if clients and heal_task_client_id(t, clients):
        healed = True

self.tasks = data
if healed:
    try:
        self.save()
    except Exception:
        LOG.exception("failed to persist healed task client_id values")
```

Keep existing setdefaults; only add heal + conditional save.

- [ ] **Step 2: Run unit tests again**

```bash
python tests/test_task_client_ownership.py
```

Expected: `OK`

- [ ] **Step 3: Manual / DB check (optional)**

After app start against OneDrive `vertex.db`, Profile for SK Artisan / Genesis / New Insight should show only own payroll rows. Stale-idx foreign tasks disappear from wrong profiles (still exist under the correct client).

- [ ] **Step 4: Commit (only if user asked)**

```bash
git add models/tasks_model.py
git commit -m "fix: heal task client_id from name on load"
```

---

## Self-review

| Spec requirement | Task |
|------------------|------|
| Match by canonical id only | Task 1 + 2 |
| Write `client_id` on save; refuse without EIN/SSN | Task 3 |
| Heal from name, never from stale idx | Task 1 + 4 |
| Profile filters | Task 2 |
| Skip removing idx / schema bump | Out of scope — no tasks |
| Verification checks | Task 1 tests |

No TBD placeholders. Helper names consistent across tasks: `canonical_client_id`, `task_belongs_to_client`, `heal_task_client_id`.
