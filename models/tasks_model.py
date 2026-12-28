from __future__ import annotations

import sys, pathlib
if __package__ in (None, ""):
    _ROOT = pathlib.Path(__file__).resolve().parents[1]  # <Scripts/> root
    if str(_ROOT) not in sys.path:
        sys.path.insert(0, str(_ROOT))
        
from dataclasses import dataclass, field
from pathlib import Path
import datetime as _dt, json, uuid, calendar as _cal
from typing import Iterable, Iterator, Tuple, List, Dict, Any
try:
    from vertex.utils.app_logging import get_logger
except ModuleNotFoundError:
    from utils.app_logging import get_logger

WEEKDAY_NAMES = ["Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday"]
WD_NAME_TO_INT = {name: i for i, name in enumerate(WEEKDAY_NAMES)}
DUE_DATE = 3  # highlight window (used by UI, but harmless here)
SUBMISSION_METHODS = {"mail", "direct_deposit"}
LOG = get_logger("tasks_model")

def _parse_date(s: str | None) -> _dt.date | None:
    if isinstance(s, _dt.datetime):
        return s.date()

    if isinstance(s, _dt.date):
        return s

    if not s:
        return None

    s = str(s).strip()

    try:
        if s.isdigit():
            if len(s) == 8:
                return _dt.datetime.strptime(s, "%Y%m%d").date()

            if len(s) == 6:
                return _dt.datetime.strptime(s, "%m%d%y").date()

            return None

        return _dt.date.fromisoformat(s)

    except ValueError:
        pass

    for fmt in ("%m/%d/%Y", "%m/%d/%y"):
        try:
            return _dt.datetime.strptime(s, fmt).date()
        except ValueError:
            continue

    return None

def _parse_date_safe(s):
    return _parse_date(s)

def recurrence_anchor(task: Dict[str, Any]) -> _dt.date | None:
    rec = task.get("recurrence") or {}

    anchor = _parse_date(rec.get("anchor_date"))
    start = _parse_date(task.get("start_on"))

    base = anchor or start

    if base is None:
        return None

    weekday = rec.get("weekday")

    if weekday is not None:
        try:
            weekday = int(weekday)
        except (TypeError, ValueError):
            return None

        if not 0 <= weekday <= 6:
            return None

        offset = (weekday - base.weekday()) % 7
        base += _dt.timedelta(days=offset)

    return base

def _month_last_day(y: int, m: int) -> int:
    return _cal.monthrange(y, m)[1]

def next_monthly_on_or_after(start: _dt.date, dom: int) -> _dt.date:
    y, m = start.year, start.month
    dom = min(int(dom), _month_last_day(y, m))
    cand = _dt.date(y, m, dom)
    if cand >= start:
        return cand
    m = 1 if m == 12 else m + 1
    y = y + 1 if m == 1 else y
    dom = min(int(dom), _month_last_day(y, m))
    return _dt.date(y, m, dom)

def next_semi_monthly_on_or_after(start: _dt.date, d1: int, d2: int) -> _dt.date:
    if d1 > d2: d1, d2 = d2, d1
    y, m = start.year, start.month
    c1 = _dt.date(y, m, min(d1, _month_last_day(y, m)))
    c2 = _dt.date(y, m, min(d2, _month_last_day(y, m)))
    cands = [d for d in (c1, c2) if d >= start]
    if cands: return min(cands)
    m = 1 if m == 12 else m + 1
    y = y + 1 if m == 1 else y
    c1 = _dt.date(y, m, min(d1, _month_last_day(y, m)))
    c2 = _dt.date(y, m, min(d2, _month_last_day(y, m)))
    return min(c1, c2)

def next_quarterly_on_or_after(start: _dt.date, months: List[int], dom: int) -> _dt.date:
    months = sorted(set(int(x) for x in months)) or [1,4,7,10]
    y, m = start.year, start.month
    for off in range(0, 16):  # scan ~4 years worst-case
        yy = y + (m + off - 1) // 12
        mm = (m + off - 1) % 12 + 1
        if mm not in months: continue
        dd = _dt.date(yy, mm, min(int(dom), _month_last_day(yy, mm)))
        if dd >= start: return dd
    return start

def calc_tags_for_occurrence(task, display_date: _dt.date, is_done: bool, today: _dt.date | None = None):
    """
    Return an ordered list of Treeview tags for one task occurrence.
    Order matters for UI background precedence.
    - done/todo base tag
    - 'submission' (mail/direct_deposit) overrides 'due' yellow
    - else 'due' if overdue or due within DUE_DATE days
    """
    LOG.debug("calc_tags_for_occurrence title=%s date=%s done=%s",
                (task.get("title") or task.get("name") or "")[:40], display_date, is_done)
    today = today or _dt.date.today()
    tags = ["done"] if is_done else ["todo"]

    if is_done:
        return tags

    # submission (orange) wins over generic due (yellow)
    method = (task.get("method") or "").lower()
    lead_flag = int(task.get("action_lead_days", 0) or 0) > 0
    if method in SUBMISSION_METHODS or lead_flag:
        tags.append("submission")
        return tags

    if display_date < today or (display_date - today).days <= DUE_DATE:
        tags.append("due")
    return tags


# US holiday helpers (same behavior as current UI)
_US_HOL_CACHE: Dict[int, set] = {}
def _nth_weekday_of_month(year, month, weekday, n):
    d = _dt.date(year, month, 1)
    while d.weekday() != weekday: d += _dt.timedelta(days=1)
    return d + _dt.timedelta(days=(n-1)*7)
def _last_weekday_of_month(year, month, weekday):
    d = _dt.date(year, month, _month_last_day(year, month))
    while d.weekday() != weekday: d -= _dt.timedelta(days=1)
    return d
def _us_federal_holidays(year: int) -> set:
    if year in _US_HOL_CACHE: return _US_HOL_CACHE[year]
    H = {
        _dt.date(year, 1, 1), _dt.date(year, 6, 19), _dt.date(year, 7, 4),
        _dt.date(year,11,11), _dt.date(year,12,25),
        _nth_weekday_of_month(year, 1, 0, 3),
        _nth_weekday_of_month(year, 2, 0, 3),
        _last_weekday_of_month(year, 5, 0),
        _nth_weekday_of_month(year, 9, 0, 1),
        _nth_weekday_of_month(year,10, 0, 2),
        _nth_weekday_of_month(year,11, 3, 4),
    }
    _US_HOL_CACHE[year] = H
    return H
def adjust_if_weekend_or_holiday(d: _dt.date) -> _dt.date:
    while d.weekday() >= 5 or d in _us_federal_holidays(d.year):
        d -= _dt.timedelta(days=1)
    return d

def _is_business_day(d: _dt.date) -> bool:
    """Return True if the date is a weekday and not a US federal holiday."""
    return d.weekday() < 5 and d not in _us_federal_holidays(d.year)

def _shift_business_days(d: _dt.date, days: int) -> _dt.date:
    """Shift a date by a given number of business days (skipping weekends and holidays)."""
    if days == 0:
        return d
    step = 1 if days > 0 else -1
    remaining = abs(days)
    cur = d
    while remaining:
        cur += _dt.timedelta(days=step)
        if _is_business_day(cur):
            remaining -= 1
    return cur

def display_date_for(task: Dict[str, Any], orig: _dt.date) -> _dt.date:
    """
    Compute the UI display date for a task occurrence:
    - If action_lead_days > 0, shift earlier by that many business days
      (weekends/holidays don't count).
    - Orig date is first rolled back off weekends/holidays if needed.
    """
    lead = int(task.get("action_lead_days", 0) or 0)
    base = adjust_if_weekend_or_holiday(orig)
    disp = _shift_business_days(base, -lead) if lead > 0 else base
    return adjust_if_weekend_or_holiday(disp)


@dataclass
class TasksStore:
    data_dir: Path
    app: Any | None = None
    filename: str = "tasks.json"
    tasks: List[Dict[str, Any]] = field(default_factory=list)

    def __post_init__(self):
        self.data_dir.mkdir(parents=True, exist_ok=True)
        self.path = (self.data_dir / self.filename)
        self.load()

    # ---------- persistence ----------
    @staticmethod
    def _validate_task_records(
        tasks: list,
        *,
        allow_legacy: bool = False,
    ) -> None:
        """
        Validate task identifiers, history and ownership.

        Legacy records are temporarily permitted until
        the permanent ownership migration is activated.

        This method never modifies the records.
        """

        try:
            from vertex.utils.helpers import (
                validate_client_uid,
            )
        except ModuleNotFoundError:
            from utils.helpers import (
                validate_client_uid,
            )

        if not isinstance(tasks, list):
            raise TypeError(
                "Tasks must be a list."
            )

        seen_ids = set()

        for index, task in enumerate(tasks):

            if not isinstance(task, dict):
                raise ValueError(
                    f"Invalid task at index {index}."
                )

            task_id = task.get("id")

            if (
                not isinstance(task_id, str)
                or not task_id.strip()
            ):

                raise ValueError(
                    f"Missing task identifier at index {index}."
                )

            if task_id in seen_ids:

                raise ValueError(
                    f"Duplicate task identifier at index {index}."
                )

            seen_ids.add(task_id)

            for field_name in (
                "completed",
                "cancelled",
            ):

                history = task.get(
                    field_name,
                    [],
                )

                if not isinstance(history, list):

                    raise ValueError(
                        f"Invalid {field_name} history "
                        f"at task index {index}."
                    )

            recurrence = task.get(
                "recurrence",
                {},
            )

            if not isinstance(recurrence, dict):

                raise ValueError(
                    f"Invalid recurrence at task index {index}."
                )

            has_association = (
                "association_type" in task
            )

            has_uid = (
                "client_uid" in task
            )

            if not has_association and not has_uid:

                if allow_legacy:
                    continue

                raise ValueError(
                    f"Legacy task ownership at index {index}."
                )

            if not has_association or not has_uid:

                raise ValueError(
                    f"Incomplete task ownership at index {index}."
                )

            association = task["association_type"]

            client_uid = task["client_uid"]

            if association == "client":

                validate_client_uid(
                    client_uid
                )

            elif association == "standalone":

                if client_uid is not None:

                    raise ValueError(
                        "Standalone tasks cannot have "
                        "a client UUID."
                    )

            elif association == "orphaned":

                if client_uid is not None:

                    validate_client_uid(
                        client_uid
                    )

            else:

                raise ValueError(
                    f"Invalid association type at index {index}."
                )

    def load(self) -> None:
        """
        Load tasks exclusively from the encrypted database.

        Loading must never:
        - Fall back to plaintext storage.
        - Generate replacement task identifiers.
        - Infer ownership from names or list indices.
        - Automatically modify persisted task associations.
        """

        try:
            from vertex.utils.io import load_tasks_list
        except ModuleNotFoundError:
            from utils.io import load_tasks_list

        data = load_tasks_list(self.path)

        if not isinstance(data, list):
            raise RuntimeError(
                "Invalid task data in encrypted database."
            )

        self._validate_task_records(
            data,
            allow_legacy=True,
        )

        # Preserve the original records until the entire
        # encrypted database read has succeeded.

        for task in data:

            task["kind"] = str(
                task.get("kind", "OTHER")
            ).upper()

            task.setdefault(
                "recurrence",
                {"freq": "one-off"},
            )

            task.setdefault("effective_from", "")
            task.setdefault("completed", [])
            task.setdefault("cancelled", [])
            task.setdefault("is_enabled", True)

            task.setdefault("is_paused", False)
            task.setdefault("pause_from", "")
            task.setdefault("resume_from", "")

        self.tasks = data

        LOG.info(
            "Encrypted task records loaded: %d",
            len(self.tasks),
        )

    def save(self) -> None:
        """
        Save validated tasks to the encrypted database.

        Legacy task records remain temporarily supported
        until the UUID ownership migration is activated.
        """

        try:
            from vertex.utils.io import save_tasks_list
        except ModuleNotFoundError:
            from utils.io import save_tasks_list

        self._validate_task_records(
            self.tasks,
            allow_legacy=True,
        )

        save_tasks_list(
            self.tasks,
            self.path,
        )

        LOG.info(
            "Encrypted task records saved: %d",
            len(self.tasks),
        )

    # ---------- recurrence ----------
    def occurs_on(self, task: Dict[str, Any], day: _dt.date) -> bool:
        rec = task.get("recurrence") or {"freq": "one-off"}
        freq = (rec.get("freq") or "one-off").lower()

        effective_from = _parse_date(task.get("effective_from"))
        start_on = _parse_date(task.get("start_on"))
        end_on = _parse_date(task.get("end_on"))

        # Effective date boundaries
        if effective_from and day < effective_from:
            return False

        if start_on and day < start_on:
            return False

        if end_on and day > end_on:
            return False

        # Pause and resume boundaries
        pause_from = _parse_date(task.get("pause_from"))
        resume_from = _parse_date(task.get("resume_from"))

        if task.get("is_paused") and pause_from and day >= pause_from:
            return False

        if (
            pause_from
            and resume_from
            and pause_from < resume_from
            and pause_from <= day < resume_from
        ):
            return False

        # One-off
        if freq == "one-off":
            return _parse_date(task.get("due")) == day

        # Monthly
        if freq == "monthly":
            dom = min(
                int(rec.get("dom", 1)),
                _month_last_day(day.year, day.month)
            )
            return day.day == dom

        # Semi-monthly
        if freq == "semi-monthly":
            last_day = _month_last_day(day.year, day.month)

            d1 = min(int(rec.get("dom", 5)), last_day)
            d2 = min(int(rec.get("dom2", 20)), last_day)

            return day.day in (d1, d2)

        # Weekly / Biweekly
        if freq in ("weekly", "biweekly"):
            base = recurrence_anchor(task)

            if base is None:
                return False

            period = 7 if freq == "weekly" else 14
            delta = (day - base).days

            return delta >= 0 and delta % period == 0

        # Quarterly
        if freq == "quarterly":
            months = rec.get("months") or [1, 4, 7, 10]

            if day.month not in months:
                return False

            dom = min(
                int(rec.get("dom", 15)),
                _month_last_day(day.year, day.month)
            )

            return day.day == dom

        return False

    def iter_occurrences(
        self, task: Dict[str, Any], start_d: _dt.date, end_d: _dt.date, *, buffer_days: int = 10
    ) -> Iterator[Tuple[_dt.date, _dt.date, bool]]:
        """Yield (orig_date, display_date, is_done) scanning a buffer window."""

        end_on = _parse_date_safe(task.get("end_on", ""))
        if end_on and end_d > end_on:
            end_d = end_on

        comp = set(task.get("completed") or [])
        buf = max(0, int(buffer_days))
        scan_start = start_d - _dt.timedelta(days=buf)
        scan_end   = end_d   + _dt.timedelta(days=buf)
        d = scan_start
        while d <= scan_end:
            if self.occurs_on(task, d):
                orig = d
                disp = display_date_for(task, orig)
                is_done = (orig.isoformat() in comp) or (disp.isoformat() in comp)
                yield orig, disp, is_done
            d += _dt.timedelta(days=1)

    # ---------- state flips ----------
    def toggle_done_for_date(self, task, date_obj):
        comp = task.setdefault("completed", [])
        s_actual = date_obj.isoformat()
        s_disp   = display_date_for(task, date_obj).isoformat()
        was_done = (s_actual in comp) or (s_disp in comp)
        if was_done:
            if s_actual in comp: comp.remove(s_actual)
            if s_disp   in comp: comp.remove(s_disp)
        else:
            if s_actual not in comp: comp.append(s_actual)
            if s_disp != s_actual and s_disp not in comp: comp.append(s_disp)
        self.save()
        
    def toggle_cancel_for_date(self, task, date_obj):
        canc = task.setdefault("cancelled", [])
        comp = task.setdefault("completed", [])
        s_actual = date_obj.isoformat()
        s_disp   = display_date_for(task, date_obj).isoformat()

        was_cancelled = (s_actual in canc) or (s_disp in canc)
        if was_cancelled:
            if s_actual in canc: canc.remove(s_actual)
            if s_disp   in canc: canc.remove(s_disp)
        else:
            # When cancelling, ensure it's not marked done
            if s_actual in comp: comp.remove(s_actual)
            if s_disp   in comp: comp.remove(s_disp)
            if s_actual not in canc: canc.append(s_actual)
            if s_disp != s_actual and s_disp not in canc: canc.append(s_disp)
        self.save()

    def set_state_for_date(self, task, date_obj, state: str):
        """
        Enforce a specific state ("todo" | "done" | "cancel") for one occurrence.
        """
        comp = task.setdefault("completed", [])
        canc = task.setdefault("cancelled", [])
        s_actual = date_obj.isoformat()
        s_disp   = display_date_for(task, date_obj).isoformat()

        def _remove(bag):
            if s_actual in bag: bag.remove(s_actual)
            if s_disp   in bag: bag.remove(s_disp)

        if state == "todo":
            _remove(comp); _remove(canc)
        elif state == "done":
            _remove(canc); _remove(comp)
            if s_actual not in comp: comp.append(s_actual)
            if s_disp != s_actual and s_disp not in comp: comp.append(s_disp)
        elif state == "cancel":
            _remove(comp); _remove(canc)
            if s_actual not in canc: canc.append(s_actual)
            if s_disp != s_actual and s_disp not in canc: canc.append(s_disp)
        else:
            raise ValueError(f"Unknown state: {state}")
        self.save()

    def compute_pause_start_date(
        self,
        task: Dict[str, Any],
        today: _dt.date | None = None,
    ) -> _dt.date | None:
        """
        Decide where a recurring task's pause should start.

        Rule:
        - Look at all DONE and CANCELLED dates (actual dates, not display dates).
        - Find the most recent such date <= today (the "last closed" occurrence).
        - Pause from the *next* occurrence after that date.
        - If there is no closed occurrence, pause from the earliest occurrence
          on/after the task's start (or today if start date is unknown).

        Returns a date (pause_from) or None if we cannot find any reasonable
        occurrence (in which case callers can fall back to today).
        """
        today = today or _dt.date.today()
        rec = (task.get("recurrence") or {})
        freq = (rec.get("freq") or "one-off").lower()

        # Only meaningful for recurring tasks
        if freq == "one-off":
            return None

        # Collect closed dates (done or cancelled)
        comp = [ _parse_date_safe(s) for s in (task.get("completed") or []) ]
        canc = [ _parse_date_safe(s) for s in (task.get("cancelled") or []) ]
        closed = [d for d in (comp + canc) if d is not None and d <= today]

        last_closed = max(closed) if closed else None

        if last_closed:
            # Example: 11/1 done, 11/8 cancelled → last_closed = 11/8
            base = last_closed
        else:
            # No closed occurrences: use start_on if available, otherwise today
            base = _parse_date_safe(task.get("start_on", "")) or today

        # If we *do* have a last_closed, we want the NEXT occurrence after it.
        # If not, we want the first occurrence on/after base.
        start_scan = base + _dt.timedelta(days=1) if last_closed else base

        # Scan forward for a reasonable horizon to find the next occurrence.
        # 3 years is overkill but safe for all normal recurrences.
        horizon = today + _dt.timedelta(days=365 * 3)
        d = start_scan
        while d <= horizon:
            if self.occurs_on(task, d):
                return d
            d += _dt.timedelta(days=1)

        # Fallback: none found
        return None

    def batch_pause_for_companies(
        self,
        client_idxs: list[int],
        client_names: list[str],
    ) -> int:
        """
        Pause all *active* recurring tasks for the given companies.

        - One-off tasks are ignored.
        - Tasks with any end_on set ("stopped") are NOT changed.
        - Already-paused tasks are NOT changed.
        - pause_from is computed from the most recent done/cancelled occurrence,
          as per compute_pause_start_date().
        """
        if not client_idxs and not client_names:
            return 0

        today = _dt.date.today()
        idx_set = set(client_idxs)
        name_cf_set = { (n or "").strip().casefold() for n in client_names if n }

        changed = 0

        for t in self.tasks:
            rec = (t.get("recurrence") or {})
            freq = (rec.get("freq") or "one-off").lower()
            if freq == "one-off":
                continue

            # Skip stopped tasks (any end_on means "stopped")
            if t.get("end_on"):
                continue

            # Skip disabled tasks
            if not t.get("is_enabled", True):
                continue

            # Skip if already paused
            if t.get("is_paused"):
                continue

            # Check client match by index or name
            idx = t.get("client_idx")
            cname_cf = (t.get("client_name") or "").strip().casefold()
            if (idx not in idx_set) and (cname_cf not in name_cf_set):
                continue

            pause_start = self.compute_pause_start_date(t, today=today) or today
            t["pause_from"] = pause_start.isoformat()
            # New pause period wipes any older resume marker
            t["resume_from"] = ""
            t["is_paused"] = True
            changed += 1

        if changed:
            self.save()
        return changed

    def batch_resume_for_companies(
        self,
        client_idxs: list[int],
        client_names: list[str],
    ) -> int:
        """
        Resume all paused recurring tasks for the given companies.

        - One-off tasks are ignored.
        - Tasks with any end_on set ("stopped") are NOT changed.
        - Only tasks currently is_paused=True are touched.
        - resume_from is set to today; occurrences between pause_from and
          resume_from remain permanently skipped (per occurs_on()).
        """
        if not client_idxs and not client_names:
            return 0

        today = _dt.date.today()
        idx_set = set(client_idxs)
        name_cf_set = { (n or "").strip().casefold() for n in client_names if n }

        changed = 0

        for t in self.tasks:
            rec = (t.get("recurrence") or {})
            freq = (rec.get("freq") or "one-off").lower()
            if freq == "one-off":
                continue

            # Skip stopped tasks
            if t.get("end_on"):
                continue

            if not t.get("is_paused"):
                continue

            idx = t.get("client_idx")
            cname_cf = (t.get("client_name") or "").strip().casefold()
            if (idx not in idx_set) and (cname_cf not in name_cf_set):
                continue

            t["resume_from"] = today.isoformat()
            t["is_paused"] = False
            changed += 1

        if changed:
            self.save()
        return changed

    def split_recurring_task_from_date(
        self,
        task_index: int,
        new_task: Dict[str, Any],
        effective_from: _dt.date,
    ) -> None:
        """
        Edit a recurring task without changing the past:
        - Old task gets end_on = day before effective_from
        - New task becomes a new series starting at effective_from (effective_from field)
        """
        if task_index is None or task_index < 0 or task_index >= len(self.tasks):
            return

        old = self.tasks[task_index]
        rec = (old.get("recurrence") or {})
        freq = (rec.get("freq") or "one-off").lower()

        # Only split true recurring tasks
        if freq == "one-off":
            self.tasks[task_index] = new_task
            self.save()
            return

        # If effective_from is not valid, fall back to replace
        if not isinstance(effective_from, _dt.date):
            self.tasks[task_index] = new_task
            self.save()
            return

        # If effective_from is <= start_on, splitting doesn't make sense; just replace
        old_start = _parse_date_safe(old.get("start_on", "")) or _parse_date_safe(old.get("due", ""))
        if old_start and effective_from <= old_start:
            self.tasks[task_index] = new_task
            self.save()
            return

        # Cap the old task so it stops BEFORE the edited occurrence
        old_end = effective_from - _dt.timedelta(days=1)
        old["end_on"] = old_end.isoformat()
        # old stays enabled so history still shows
        old["is_enabled"] = True

        # Build the new (future) task
        nt = json.loads(json.dumps(new_task))  # deep copy, safe for lists/dicts
        nt["id"] = str(uuid.uuid4())
        nt["effective_from"] = effective_from.isoformat()

        # Preserve recurrence independently of effective start date.
        nt.setdefault(
            "recurrence",
            old.get("recurrence", {"freq": "one-off"})
        )

        new_rec = dict(nt.get("recurrence") or {})
        nt["recurrence"] = new_rec

        new_freq = (new_rec.get("freq") or "one-off").lower()

        if new_freq in ("weekly", "biweekly"):
            cycle_anchor = recurrence_anchor(nt)

            if cycle_anchor is not None:
                new_rec["anchor_date"] = cycle_anchor.isoformat()

        # Apply effective start boundary without resetting the cycle.
        nt_start = _parse_date(nt.get("start_on"))

        if not nt_start or nt_start < effective_from:
            nt["start_on"] = effective_from.isoformat()

        # If the edited version had an end_on earlier than effective_from, drop it
        nt_end = _parse_date_safe(nt.get("end_on", ""))
        if nt_end and nt_end < effective_from:
            nt["end_on"] = ""

        # Important: do NOT carry past completion/cancel history into the new series
        nt["completed"] = []
        nt["cancelled"] = []

        # Reset pause markers for the new series (optional but safest)
        nt["is_paused"] = False
        nt["pause_from"] = ""
        nt["resume_from"] = ""

        self.tasks.append(nt)
        self.save()
