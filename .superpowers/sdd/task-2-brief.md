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
