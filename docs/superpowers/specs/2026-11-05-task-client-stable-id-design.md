# Task ↔ client ownership via stable ID

**Date:** 2026-11-05  
**Status:** Approved for planning  
**Problem:** Profile Tasks shows other clients’ tasks; deleting them deletes the real shared task. Root cause: ownership matched with OR including stale `client_idx` (list position). Client add/delete/reorder drifts indexes; SQL vs JSON storage is irrelevant (tasks are JSON payloads in `vertex.db`).

## Goal

Task ownership must survive client list churn and task add/edit/delete without manual SQL fixes.

## Decision

**Approach 2 — Stable ownership rule:** a task belongs to a client only by canonical `client_id` (`ein:…` / `ssn:…`). List index and name alone never decide ownership.

## Ownership rule

**Canonical key:** client’s existing id, same as `_canonical_client_key`:
- Business → `ein:<9 digits>`
- Individual → `ssn:<9 digits>`

**Match:** `task_belongs_to_client(task, client)` is true only when normalized IDs match:
1. Prefer `task.client_id` vs `client.id` / canonical key
2. Also accept raw 9-digit EIN/SSN on the task if it equals the client’s EIN/SSN

**Never for ownership:** `client_idx`, `company_idx`, or name alone.

`client_idx` / `client_name` may remain for display/UI cache only.

## Write path

On every task save (Dashboard `_task_dialog` and Profile add/edit that uses it):
- Set `client_id` from the chosen client’s canonical key
- Still set `client_name` (and `client_idx` if convenient) for labels only
- Refuse save if the client has no EIN/SSN to form an id (fail closed vs orphan tasks)

## One-time heal (TasksStore.load)

For each task:
- If `client_id` missing or not resolvable to a client, set it from `client_name` → matching client’s canonical id
- Do **not** rewrite ownership from stale `client_idx` (would assign tasks to the wrong client)
- Persist once when any heal occurred so `vertex.db` stays corrected

Ongoing client reorder/delete does not require remapping task indexes for Profile filtering.

## Code touch points

| Area | Change |
|------|--------|
| Helper (e.g. `utils/helpers.py`) | `canonical_client_id(client)`, `task_belongs_to_client(task, client)` |
| `pages/profile_tab.py` | `_client_tasks_source` / `_client_tasks_all_source` use helper only |
| `pages/dashboard_page.py` | Task dialog save always writes `client_id`; Profile init includes it |
| `models/tasks_model.py` | Heal `client_id` on load; stop treating missing `client_idx` as ownership |

## Out of scope (YAGNI)

- Removing `client_idx` from dashboard / held / tracker
- New SQL columns or schema version bump (payload already holds `client_id`)
- Remapping indexes on client delete
- Manual one-off SQL edits as the fix

## Verification

Small runnable check:
1. Task with wrong `client_idx` but correct `client_id` does **not** match the wrong client
2. Task with missing `client_id` + correct `client_name` is healed to canonical id and then matches

## Success criteria

- Profile Tasks lists only that client’s tasks after client list changes
- Del on Profile only removes a task that truly belongs to that client
- New/edited tasks always persist `client_id`
- No recurring need to hand-edit `vertex.db` for index drift
