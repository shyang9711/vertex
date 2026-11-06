# Final review: stable task ↔ client ownership

**Base:** `29999ac76325c71736882ea8b7a057b27d09b356`  
**Head:** uncommitted working tree on `fix/task-client-stable-id`  
**Spec:** `docs/superpowers/specs/2026-11-05-task-client-stable-id-design.md`  
**Plan:** `docs/superpowers/plans/2026-11-05-task-client-stable-id.md`  
**Scope:** read-only. Packaged diff plus `utils/helpers.py`, `pages/profile_tab.py`, `pages/dashboard_page.py`, `models/tasks_model.py`, `tests/test_task_client_ownership.py`.

### Strengths

- Profile task lists and delete/edit indexes no longer treat `client_idx`, `company_idx`, or name as ownership. `_client_tasks_source` and `_client_tasks_all_source` keep a task only when `task_belongs_to_client` is true (`pages/profile_tab.py:840-841`, `867-868`). Delete still uses the global task index stored from the task id (`pages/profile_tab.py:1367-1385`, `1238-1248`), so a row that is not on the list cannot be deleted from Profile.
- `heal_task_client_id` never reads `client_idx`. A missing id is filled from a unique case-folded `client_name` / `company_name`, and a non-unique name is left unchanged (`utils/helpers.py:171-175`). That matches the spec and the plan’s heal rules.
- Save refuses a named client that has no canonical id (`pages/dashboard_page.py:1820-1825`). New and edited tasks with a resolved client persist `client_id` (`pages/dashboard_page.py:1914`).
- Normal startup can heal. Clients are loaded (`client_manager.py:351`) before `DashboardPage` constructs `TasksStore(..., app=self.app)` (`client_manager.py:498`, `pages/dashboard_page.py:205`), and `load()` heals then saves once (`models/tasks_model.py:211-235`).
- No SQL schema change. `client_idx` / `client_name` remain on the payload as display cache. The load path still fills a missing `client_idx` from name for labels only (`models/tasks_model.py:226-227`).
- The two planned assertions pass when the repo root is on `PYTHONPATH`: wrong `client_idx` with a correct `client_id` does not match the other client, and heal fills Fairway’s id from the name while `client_idx` points at New Insight.

### Issues

#### Critical (Must Fix)

None. The reported failure (Profile shows or deletes another client’s task because of a stale list index) is closed when `client_id` is already a canonical `ein:` / `ssn:` id.

#### Important (Should Fix)

1. **Clearing the client on save keeps the previous owner**
   - File: `pages/dashboard_page.py:1914` (set up at `1806-1825`)
   - What’s wrong: `"client_id": client_id or init.get("client_id", "")` runs when the client field is emptied. `client_name` becomes `None`, so the “no EIN/SSN” guard does not run, `client_id` stays `""`, and the old `init["client_id"]` is written back. `client_name` is cleared; ownership is not.
   - Why it matters: Profile matches on `client_id` only. The task still lists on the old client and Del still removes that shared task. This is the same user-visible leak on the edit path.
   - The plan’s snippet includes this fallback. The spec says the saved id comes from the chosen client. An empty choice should store an empty `client_id`.
   - Fix: if `client_name` is empty, set `client_id` to `""`. Use `init["client_id"]` only when the dialog still shows that same client and live resolution failed for a reason other than “user cleared it.”

2. **Digit fallback can bind a task to the wrong client, and heal persists it**
   - File: `utils/helpers.py:130-148` and `160-167`
   - What’s wrong: after the full-string compare fails, `_task_id_digits` keeps the last 9 digits of any string and compares them to the client’s digits with no `ein:` / `ssn:` check. A unique hit is treated as “already owned,” and heal rewrites `task["client_id"]` to that client’s canonical id and `TasksStore.load` saves the list (`models/tasks_model.py:228-233`).
   - Why it matters: `utils/io.py:745-800` (`migrate_tasks_client_id_to_ein_ssn`, manual Update Data) writes a bare 9-digit id taken from `client_idx` first. On the next load, heal will canonicalize that bare id onto whoever those digits hit, including when `client_name` names a different client. A prefixed id whose digits equal another client’s EIN or SSN also matches both profiles, so Del on either profile deletes one task. Startup is the write: one heal pass makes the assignment durable.
   - The plan’s sample uses this last-9 compare. The spec’s extra acceptance is a raw 9-digit EIN/SSN equal to that client’s own number, and only when the id is missing or does not resolve.
   - Fix: if `raw` already has an `ein:` or `ssn:` prefix, require that prefix and the full 9-digit body. If it is bare, require the whole digit string to be length 9. In heal, when a unique `client_name` resolves to a different canonical id than the digit hit, keep the name result (or leave the task unchanged). Do not persist a digit-only hit that disagrees with the name.

3. **`reload_from_disk` loads with no client list, so heal does not run**
   - File: `pages/dashboard_page.py:322-324`
   - What’s wrong: `TasksStore(self._data_dir)` omits `app`. `load()` then sets `clients` to `[]` and skips heal (`models/tasks_model.py:211-228`).
   - Why it matters: import, SQL migrate, and Update Data all call `reload_from_disk` (`client_manager.py:1088-1089`, `2704-2705`, `2750`). Tasks that only have `client_name` stay invisible on Profile for the rest of the session. The first process start still heals, because that constructor receives `app`.
   - Fix: `TasksStore(self._data_dir, app=self.app)`.

4. **The planned test command fails**
   - File: `tests/test_task_client_ownership.py:5-16`
   - What’s wrong: `python tests/test_task_client_ownership.py` from the repo root raises `ModuleNotFoundError` for `utils` and then `vertex`. `sys.path[0]` is the `tests/` directory. With `PYTHONPATH` set to the repo root, the file prints `OK`.
   - Why it matters: this is the only automated check in the plan, and it does not pass as written. There is still no test that `TasksStore.load` heals and saves, that a bare or wrong id is not rewritten onto another client, or that a cleared client saves `client_id == ""`.
   - Fix: insert the repo root on `sys.path` before importing (same pattern as `pages/profile_tab.py:4-7`). Add the heal-disagreement and empty-client save cases above.

#### Minor (Nice to Have)

1. **Add-task prefills `client`, filters use `items[idx]`**
   - File: `pages/profile_tab.py:734-743` vs `814-825` and `846-857`
   - `_open_add_task_dialog` sets `client_id` from the closed-over `client`. The list replaces that dict with `items[_resolve_client_idx_from_client()]` whenever `_current_detail_idx` is in range (`pages/profile_tab.py:98-100`). At detail build those are the same object (`client_manager.py:1608-1615`). Save also recomputes `client_id` from the name. They diverge only if the list shifts while this profile stays open. Prefer `canonical_client_id` on the same record the filter uses.

2. **Repeated helper imports**
   - File: `pages/profile_tab.py:730-733`, `816-819`, `849-851`
   - Three inner `try/except` imports of helpers that are already imported at module level for other symbols (`pages/profile_tab.py:26` and `39`). One module-level import is enough.

3. **Empty Profile list retries for up to ~3 seconds**
   - File: `pages/profile_tab.py:1271-1279`
   - A correct empty match still retries while the global store has any tasks. The tree stays blank until 15 passes finish. Gate the retry on “store not loaded yet,” and treat a loaded store with zero matches as the empty state.

4. **Heal save persists every in-loop normalize**
   - File: `models/tasks_model.py:214-233`
   - One healed row saves the whole list, including new uuids from `setdefault("id", ...)` and `client_idx` filled from the first exact name. That matches “persist once,” and it also writes display-cache edits the user did not make. Acceptable if the heal guard in Important #2 is in place.

5. **Tests are untracked**
   - `tests/test_task_client_ownership.py` is not in the packaged `git diff` (untracked). Commit it with the four code files.

6. **No GUI pass**
   - Plan’s manual check (SK Artisan / Genesis / New Insight after a real load) was not run in this review. Worth doing once on a copy of `vertex.db` before trusting heal’s write.

### Recommendations

- Tighten match and heal before the first real launch. `load()` will rewrite `vertex.db` on the first heal.
- Pass `app` into every `TasksStore` constructor.
- Make `python tests/test_task_client_ownership.py` succeed with no extra `PYTHONPATH`, and cover “name disagrees with digit hit” plus “cleared client stores an empty id.”
- Leave dashboard / held / tracker index fields as display-only. That remains out of scope and is still index-based (`pages/dashboard_page.py:1949-1959`, `models/tasks_model.py:455-549`).

### Assessment

**Ready to merge?** Needs work.

**Reasoning:** Filtering by canonical id fixes the stale-index Profile bug, and the two unit checks pass once imported. Merge is blocked by write paths that still assign ownership incorrectly: save keeps a cleared client’s id, digit-only match plus heal can stamp and save the wrong canonical id (including bare ids previously taken from `client_idx`), and `reload_from_disk` skips heal entirely. Those are local fixes; the design itself holds.
