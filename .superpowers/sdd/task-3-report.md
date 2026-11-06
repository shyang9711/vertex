# Task 3 Report: Dashboard task save always writes `client_id`

## Status

**DONE_WITH_CONCERNS**

## Summary

Dashboard `_task_dialog` `_ok` now computes `canonical_client_id` after resolving `client_name` / `client_idx`, blocks save when a client name is present but no EIN/SSN id can be formed, and always writes `client_id` into the saved task dict. No git commit (global override).

## What changed

### Modified
- `pages/dashboard_page.py`
  - `_ok` (inside `_task_dialog`): import `canonical_client_id`; set `client_id` from matched `app.items[client_idx]`; refuse save with validation error if `client_name` set and `client_id` empty
  - `out.update({...})`: include `"client_id": client_id or init.get("client_id", "")`

## Spec compliance self-review

| Requirement | Result |
|-------------|--------|
| After `client_name` / `client_idx`, set canonical id | Met — verbatim from brief |
| Refuse save if client selected but no EIN/SSN id | Met — `messagebox.showerror` + `return` |
| Include `client_id` in `out.update` | Met — with init fallback |
| Use `canonical_client_id` from helpers | Met — try/except local import |
| Unit tests still OK | Met — see Test evidence |
| Commit | Skipped per binding override / user instruction |

### Code review notes
- Orphan name (name set, no matching idx) falls through with empty `client_id` and is blocked by the same validation path.
- When no client is selected (`client_name` falsy), save proceeds with `client_id` from fresh compute or existing `init["client_id"]`.
- Manual reopen check (payroll task → Save → verify `ein:…` / `ssn:…`) not run in this session.

## Test evidence

```
$ $env:PYTHONPATH = "."; python tests/test_task_client_ownership.py
OK
```

(PowerShell; `PYTHONPATH=. python ...` is not valid on this shell.)

## Concerns

1. **No automated coverage of Dashboard `_ok` path** — existing `test_task_client_ownership.py` covers helpers only; GUI save/refuse behavior is untested here.
2. **Manual UI verification not performed** — brief Step 3 (edit payroll task → Save → reopen `client_id`) needs a running app.
3. **Name-only orphan still blocked** — selecting a typed name that does not match any `app.items` row shows the same “no EIN/SSN id” error; intentional per brief, but the message does not distinguish “unknown name” vs “known client missing id”.

## Commits

none

## Files touched (uncommitted this task)

- `pages/dashboard_page.py`
