# Task 4 Report: Heal on TasksStore.load

## Status

**DONE_WITH_CONCERNS**

## Summary

`TasksStore.load()` now heals missing/wrong `client_id` via `heal_task_client_id` (from `client_name`, never `client_idx`) after the existing normalize / display idx fill, and calls `save()` once if any heal occurred. No git commit (binding override).

## What changed

### Modified
- `models/tasks_model.py`
  - `load()`: import `heal_task_client_id`; build `clients` from `self.app.items`; after setdefaults + optional `client_idx` fill, call heal per task; if any mutation, `self.save()` with logged exception on persist failure

## Spec compliance self-review

| Requirement | Result |
|-------------|--------|
| Heal missing/wrong `client_id` from name | Met — `heal_task_client_id(t, clients)` |
| Never heal from `client_idx` | Met — helper never uses idx |
| Keep setdefault / idx-from-name display fill | Met — unchanged before heal |
| Persist with `save()` if any heal | Met — conditional after `self.tasks = data` |
| Unit tests OK | Met — see Test evidence |
| Commit | Skipped per binding override |

## Test evidence

```
$ $env:PYTHONPATH = "."; python tests/test_task_client_ownership.py
OK
```

(PowerShell; `PYTHONPATH=. python ...` is not valid on this shell.)

## Concerns

1. **No automated coverage of `TasksStore.load` heal path** — existing tests cover helpers only; load→heal→save is untested here.
2. **Heal skipped when `self.app` is None or `items` empty** — intentional (`if clients and …`); standalone load without app context will not persist ids.
3. **Manual / DB check not run** — brief Step 3 (Profile payroll ownership after OneDrive load) needs a running app.

## Commits

none

## Files touched (uncommitted this task)

- `models/tasks_model.py`
