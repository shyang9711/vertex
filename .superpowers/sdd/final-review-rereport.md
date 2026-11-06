# Final re-review: stable task ↔ client ownership

**Base:** `29999ac76325c71736882ea8b7a057b27d09b356`  
**Head:** uncommitted working tree on `fix/task-client-stable-id`  
**Spec:** `docs/superpowers/specs/2026-11-05-task-client-stable-id-design.md`  
**Plan:** `docs/superpowers/plans/2026-11-05-task-client-stable-id.md` (Global Constraints)  
**Prior review:** `.superpowers/sdd/final-review-report.md` Important 1–4  
**Fix report:** `.superpowers/sdd/task-final-fix-report.md`  
**Scope:** read-only. Packaged diff plus current `utils/helpers.py`, `pages/dashboard_page.py` (`_ok`, `reload_from_disk`), `pages/profile_tab.py` (filters, add-task), `models/tasks_model.py` `load`, `tests/test_task_client_ownership.py`. Git state was not changed.

## Verdict

| Prior finding | Status |
|---|---|
| Important 1 — clearing the client on save keeps the previous owner | **Fixed** |
| Important 2 — digit fallback can bind the wrong client, and heal persists it | **Fixed** |
| Important 3 — `reload_from_disk` loads with no client list, so heal does not run | **Fixed** |
| Important 4 — `python tests/test_task_client_ownership.py` fails | **Fixed** |

**Spec:** ✅  
**Quality:** Approved

## Prior Important findings

### 1. Fixed — empty client clears ownership

`pages/dashboard_page.py` `_ok` no longer writes `client_id or init.get("client_id", "")`. It resolves a live id from the current name, then passes that through `client_id_for_save` and stores the result (`pages/dashboard_page.py:1806-1828`, `1916-1918`).

`client_id_for_save` returns `""` when the name is empty or blank, before any fallback (`utils/helpers.py:219-221`). The dialog turns a cleared field into `None` (`v_client_name.get().strip() or None`), so the “no EIN/SSN” guard does not fire and the saved `client_id` is empty. `out` is a new dict (`pages/dashboard_page.py:1780`), so a cleared save does not keep a previous `company_name` that heal could later turn back into an owner.

The fallback the previous review asked for is the only one left: `init_client_id` is kept only when the name still casefolds to the name the dialog opened with and live resolution produced no id (`utils/helpers.py:225-228`). A different unresolved name returns `""`, and `_ok` then refuses the save (`pages/dashboard_page.py:1824-1828`).

`test_cleared_client_name_clears_client_id` covers clear, same-client fallback, and a different unresolved name. It does not drive the Tk handler. The handler’s argument order matches the helper, and the old `or init.get("client_id")` expression is gone.

### 2. Fixed — digit match is exact, and a disagreeing bare hit is not what heal saves

`task_belongs_to_client` no longer takes the last 9 digits of an arbitrary string (`utils/helpers.py:130-162`):

- `ein:` / `ssn:` must share that prefix and a body of exactly 9 digits. `ein:` does not match an `ssn:` client with the same digits, so the old “both profiles, one Del” case for a prefixed id is closed.
- An unprefixed value matches only when the extracted digit string is length 9. `1234567890` and `ein:1234567890` do not match.

`heal_task_client_id` still never reads `client_idx` (`utils/helpers.py:175-209`). A bare id whose digits hit a client is not canonicalized onto that client when a unique `client_name` / `company_name` resolves to a different id: that branch writes the name’s canonical id (`utils/helpers.py:200-202`). Agreeing bare digits are still rewritten to `ein:` / `ssn:` form. A prefixed id that already matches one client is only normalized to that client’s canonical id, including when the name names someone else (`utils/helpers.py:204-205`). That matches the spec (a resolvable id is not replaced from the name) and the previous review (the name override is for a digit-only disagreement).

`test_heal_prefers_name_when_digit_hit_disagrees` and `test_ein_prefix_does_not_match_ssn_with_same_digits` cover the disagreeing bare id, the agreeing bare id, the prefixed id left in place, cross-prefix rejection, last-9 rejection, and a bare id that hits both an EIN and an SSN and is then healed from the unique name.

Residual, not a reopen: a bare 9-digit id still matches every client with those digits until heal runs. That is the spec’s raw-EIN/SSN acceptance. If the name is missing and more than one client shares the digits, heal leaves the id unchanged (`utils/helpers.py:206-207`), so it does not stamp one of them. If the name is missing and exactly one client has those digits, heal canonicalizes that hit. The id already belonged to that client under the match rule.

### 3. Fixed — reload has the client list

`reload_from_disk` is `TasksStore(self._data_dir, app=self.app)` (`pages/dashboard_page.py:322-324`). `DashboardPage.__init__` sets `self.app` before the startup store (`pages/dashboard_page.py:135-136`, `205`). `TasksStore.load` builds `clients` from `self.app.items` and skips heal only when that list is empty (`models/tasks_model.py:211-228`). Import, SQL migrate, and Update Data call `reload_from_disk` after clients exist (`client_manager.py:1088-1089`, `2696-2705`, `2749-2750`), so those paths can heal.

Both `TasksStore` constructions in `pages/dashboard_page.py` pass `app`.

### 4. Fixed — the planned command passes

`tests/test_task_client_ownership.py` inserts the repo root on `sys.path` before importing (`tests/test_task_client_ownership.py:7-10`). The file lives in `tests/`, so `parents[1]` is the repo root. The same pattern as `pages/profile_tab.py` is the right depth here.

Re-ran from `T:\SEUNG HYUN\Scripts\vertex` with `PYTHONPATH` unset:

```
python tests/test_task_client_ownership.py
OK
```

Exit code 0. The file runs the original two assertions plus name-versus-bare-digit heal, prefix and length guards, and `client_id_for_save` clear / keep / reject cases.

`TasksStore.load` heal-and-save is still not executed by this file. The previous “Fix” line asked for the path insert and the two helper cases, which are present. The missing load test is a leftover, not an open failure of the command.

## Strengths

- Profile lists still keep a task only when `task_belongs_to_client` is true, using the live `items[idx]` record (`pages/profile_tab.py:824-868`). Delete still uses the global index stored from the task id (`pages/profile_tab.py:1367-1385`, `1238-1248`).
- Add-task prefills `client_id` and the name from that same live record (`pages/profile_tab.py:741-753`). `canonical_client_id` and `task_belongs_to_client` are imported once at module level (`pages/profile_tab.py:26-48`).
- Save refuses a named client that resolves to no id, and writes whatever `client_id_for_save` returned, including `""`.
- Heal’s name-over-bare-digit rule is the one the previous review required, and a second load does not keep rewriting: after the write, the id is prefixed and equals the canonical form, so `_write` returns false.
- No SQL schema change. `client_idx` / `client_name` stay on the payload as display cache. `load` still fills a missing `client_idx` from the name for labels only (`models/tasks_model.py:226-227`).

## Issues

### Critical

None.

### Important

None of the prior Important items remain open. No new Important defect in the fix.

### Minor

1. **Empty Profile list still retries for up to ~3 seconds**  
   `pages/profile_tab.py:1271-1279`. Unchanged. A loaded store with zero matches still waits out 15 passes while any global task exists.

2. **`TasksStore.load` is not in the automated check**  
   Heal-and-save, and `reload_from_disk` supplying `app`, are visible in code and not executed by `tests/test_task_client_ownership.py`. The cleared-client case is the helper, not the Tk `_ok` handler.

3. **A wrong but valid prefixed id stays until edit**  
   `utils/helpers.py:204-205`. Spec-correct. A bare id with no unique name is the only form that can still appear on two profiles (shared EIN and SSN digits).

4. **Heal save still persists in-loop display edits**  
   `models/tasks_model.py:214-235`. One healed row saves new uuids from `setdefault("id", ...)` and a `client_idx` filled from the first exact name. Ownership is not taken from that index.

5. **Tests are still untracked**  
   Include `tests/test_task_client_ownership.py` when this work is committed. This review did not commit it.

6. **No GUI pass**  
   The plan’s manual check on a copy of `vertex.db` (SK Artisan / Genesis / New Insight after a real load) was not run.

## Spec and plan

Global constraints hold. Profile ownership is `task_belongs_to_client` only. Heal does not read `client_idx`. Display fields remain. There is no new SQL schema. The test command from the plan succeeds with no extra `PYTHONPATH`.

Acceptance checks in the spec are met: a wrong `client_idx` with a correct `client_id` does not match the other client, and a missing `client_id` with a unique `client_name` is healed to that client’s canonical id.

Justified deviation, already required by Important 2: the spec says to fill `client_id` from the name when the id is missing or not resolvable. Heal also replaces a resolvable bare 9-digit id when a unique name points at a different client. A prefixed id that already matches one client is not replaced. That is stricter than “leave every resolvable id alone,” and it is what stops a bare id taken from a stale `client_idx` from being saved onto the wrong client. Profile matching still does not use the name.

The plan’s save snippet (`client_id or init.get("client_id", "")`) is intentionally not what `_ok` does. The plan’s last-9 digit compare is intentionally not what `task_belongs_to_client` does. Both departures are the Important fixes.

## Assessment

**Ready to merge?** Yes.

**Reasoning:** The four Important defects are closed in the current tree, the ownership script prints `OK` with `PYTHONPATH` unset, and the spec’s ownership rule still holds. Commit the untracked test file with the four code files. The leftover minors (empty-list retry, no `TasksStore.load` test, no GUI pass) do not reopen the write-path bugs.
