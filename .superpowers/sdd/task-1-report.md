# Task 1 Report: Ownership helpers + failing checks

## Status

**DONE_WITH_CONCERNS**

## Summary

Implemented stable client ownership helpers and the failing-then-passing TDD checks from the brief. No git commit (global override).

## What changed

### Created
- `tests/test_task_client_ownership.py` — exact test file from brief Step 1

### Modified
- `utils/helpers.py` — appended after `normalize_ssn_digits`:
  - `canonical_client_id(client) -> str`
  - `_task_id_digits(raw) -> str`
  - `task_belongs_to_client(task, client) -> bool`
  - `heal_task_client_id(task, clients) -> bool`

## TDD evidence

### RED
```
$ PYTHONPATH=. python tests/test_task_client_ownership.py
ImportError: cannot import name 'canonical_client_id' from 'utils.helpers'
```
(Without `PYTHONPATH=.`, import fails earlier with `No module named 'utils'` / `vertex`; with repo root on `PYTHONPATH`, failure matches brief expectation.)

### GREEN
```
$ PYTHONPATH=. python tests/test_task_client_ownership.py
OK
```

## Spec compliance self-review

| Requirement | Result |
|-------------|--------|
| Match ignores `client_idx` / name; id-only | Met — covered by `test_wrong_idx_correct_id_does_not_match_wrong_client` |
| Heal from `client_name`, never `client_idx` | Met — covered by `test_heal_fills_client_id_from_name_not_idx` |
| Helpers placed after `normalize_ssn_digits` | Met |
| Exact Step 3 implementation | Met (verbatim from brief) |
| Commit | Skipped per global override |

## Concerns

1. **`normalize_task_client_id` listed in Interfaces but not in Step 3 code or tests.** Brief Interfaces section names `normalize_task_client_id(raw: str) -> str`, but the mandated implementation block and the test file only cover `canonical_client_id`, `task_belongs_to_client`, and `heal_task_client_id`. Implemented exactly as Step 3; did not invent `normalize_task_client_id`. Later tasks that expect it will need it added.

2. **Tests require `PYTHONPATH=.` (or equivalent) from repo root** so `from utils.helpers import ...` resolves. Brief command does not set it; on this environment bare `python tests/...` fails with `No module named 'utils'` before reaching the missing-name ImportError.

## Commits

none

## Files touched (uncommitted)

- `utils/helpers.py`
- `tests/test_task_client_ownership.py`
