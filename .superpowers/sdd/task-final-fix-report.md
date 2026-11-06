# Final-fix report: task client ownership

## Status

**DONE_WITH_CONCERNS**

## What changed

### Important 1 — clear client on save
- `utils/helpers.py`: added `client_id_for_save`. Empty/blank `client_name` returns `""`. A resolved live id is kept. `init_client_id` is kept only when the current name still matches the name the dialog opened with and live resolution produced no id.
- `pages/dashboard_page.py` `_task_dialog` `_ok`: uses that helper and writes `"client_id": client_id`. Clearing the client field no longer falls back to `init["client_id"]`. A different unresolved name still fails validation and does not keep the old id.

### Important 2 — digit match and heal
- `utils/helpers.py` `task_belongs_to_client`: `ein:` / `ssn:` values must share that prefix and an exact 9-digit body. They no longer match the other kind on digits alone. Unprefixed values match only when the whole digit string is exactly 9 digits (no last-9 truncation).
- `heal_task_client_id`: a unique `client_name` wins over a bare digit hit, including when that hit is a different client. The digit-only id is not persisted in that case. A prefixed id that already matches one client is only normalized to that client's canonical id.

### Important 3 — reload passes app
- `pages/dashboard_page.py` `reload_from_disk`: `TasksStore(self._data_dir, app=self.app)` so `load()` has the client list and can heal.

### Important 4 — tests
- `tests/test_task_client_ownership.py`: inserts the repo root on `sys.path` before imports (same pattern as `pages/profile_tab.py`).
- Added: name disagrees with a bare digit hit → heal uses the name; agreeing bare digits still canonicalize; a prefixed id is not replaced by a different name; `ein:` does not match `ssn:` with the same digits; longer-than-9 digit strings do not match; bare 9 digits that hit both kinds are disambiguated by name; cleared / same-client / different-unresolved save rules via `client_id_for_save`.

### Minors touched
- `pages/profile_tab.py` add-task: `canonical_client_id` (and the prefilled name) come from the same live `items[idx]` record the task filters use.
- Repeated inner imports of `canonical_client_id` / `task_belongs_to_client` removed; those names are imported once at module level. `ensure_relation_link` stays a local import (not imported at module level).

No commit.

## Test command + output

From `T:\SEUNG HYUN\Scripts\vertex`, `PYTHONPATH` unset:

```
PYTHONPATH=[]
python tests/test_task_client_ownership.py
OK
```

`python -m py_compile` on `utils/helpers.py`, `pages/dashboard_page.py`, `pages/profile_tab.py`, and the test file also exited 0.

## Leftover concerns

1. Cleared-client behavior is covered by `client_id_for_save`, not by driving the Tk `_ok` handler.
2. A well-formed `ein:` / `ssn:` id that already resolves to one client is not rewritten when `client_name` names someone else. That is the digit-only rule from the review. A wrong but valid prefixed id stays until the task is edited.
3. Bare 9-digit ids still match every client with those digits. Heal prefers a unique name, so that case is not persisted onto the other client. If the name is missing and exactly one client has those digits, heal still canonicalizes that digit hit. If two clients share the digits and the name is missing or not unique, the id is left unchanged.
4. `TasksStore.load` heal-and-save is still not covered by an automated test. `reload_from_disk` now supplies `app`, so the next import / SQL migrate / Update Data can heal and write `tasks.json`.
5. Empty Profile-list retry (~3s) was not changed. No GUI pass on a copy of `vertex.db`.
