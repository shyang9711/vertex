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
