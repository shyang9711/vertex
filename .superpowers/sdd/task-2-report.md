# Task 2 Report: Profile filters use stable id only

## Status

**DONE_WITH_CONCERNS**

## Summary

Wired Profile task list filters to `task_belongs_to_client` only (no client_idx/name/EIN OR-chain). Add-task dialog init now prefills stable `client_id` via `canonical_client_id`. No git commit (global override).

## What changed

### Modified
- `pages/profile_tab.py`
  - `_open_add_task_dialog`: import `canonical_client_id`; add `"client_id": canonical_client_id(client)` to `init`
  - `_client_tasks_source`: replace idx/name/EIN OR matching with `task_belongs_to_client(t, live)`; log uses `canonical_client_id(live)`
  - `_client_tasks_all_source`: same id-only filter via `task_belongs_to_client`; returns `(task, global_index)` including disabled

## Spec compliance self-review

| Requirement | Result |
|-------------|--------|
| `_client_tasks_source` uses helper only (no idx/name OR) | Met — verbatim from brief |
| `_client_tasks_all_source` same way | Met — verbatim from brief |
| Add-task init includes `client_id` | Met — `canonical_client_id(client)` |
| Import try/except for helpers | Met — local imports inside each function |
| Unit tests still OK | Met — see Test evidence |
| Commit | Skipped per global override / user instruction |

### Code review notes
- Filter paths no longer call `_normalize_ein_9` or compare `client_idx` / `client_name` for task ownership.
- Live client still resolved via `_resolve_client_idx_from_client()` + `app.items` so canonical id comes from the current store row when available.
- Add-task still sets `client_idx` / `client_name` for dialog UX; ownership key is now also written as `client_id`.

## Test evidence

```
$ $env:PYTHONPATH = "."; python tests/test_task_client_ownership.py
OK
```

(PowerShell; `PYTHONPATH=. python ...` is not valid on this shell.)

Manual Profile UI check (SK Artisan / Genesis cross-leak) not run in this session.

## Concerns

1. **Tasks missing `client_id` disappear from Profile until heal runs.** Id-only filtering is intentional; legacy tasks that only have idx/name will not match until `heal_task_client_id` (later task) or new creates with prefilled `client_id`. Expected empty lists for unhealed data.

2. **Manual UI verification not performed** — brief’s SK Artisan / Genesis cross-check requires a running app.

3. **Helper import duplicated** in three nested functions — matches brief’s local-import style; could be consolidated later without behavior change.

## Commits

none

## Files touched (uncommitted this task)

- `pages/profile_tab.py`
