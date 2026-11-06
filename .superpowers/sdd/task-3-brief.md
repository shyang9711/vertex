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
