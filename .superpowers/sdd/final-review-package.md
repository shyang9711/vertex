# Final review package (after Important fixes)
BASE: 29999ac76325c71736882ea8b7a057b27d09b356
HEAD: working tree (uncommitted)

## Diff stat
 models/tasks_model.py   |  14 ++++++  pages/dashboard_page.py |  25 +++++++++-  pages/profile_tab.py    | 112 +++++++++++++-------------------------------  utils/helpers.py        | 122 ++++++++++++++++++++++++++++++++++++++++++++++++  4 files changed, 192 insertions(+), 81 deletions(-)

## Full diff (tracked + note untracked tests)
```
diff --git a/models/tasks_model.py b/models/tasks_model.py index 18d8e43..0079d3f 100644 --- a/models/tasks_model.py +++ b/models/tasks_model.py @@ -190,42 +190,56 @@ class TasksStore:          except Exception:              # Missing/corrupt tasks.json: try to recover from newest valid backup.              data = []              bak = latest_valid_backup(self.path)              if bak is not None:                  try:                      data = json.loads(bak.read_text(encoding="utf-8"))                      LOG.warning("tasks.json unreadable; recovered from backup: %s", bak)                  except Exception:                      data = [] +        try: +            from utils.helpers import heal_task_client_id +        except ModuleNotFoundError: +            from vertex.utils.helpers import heal_task_client_id +          name_to_idx: Dict[str, int] = {}          if self.app:              for i, c in enumerate(getattr(self.app, "items", []) or []):                  n = (c.get("name") or "").strip()                  if n and n not in name_to_idx:                      name_to_idx[n] = i +        clients = list(getattr(self.app, "items", []) or []) if self.app else [] +        healed = False          # normalize          for t in data:              t.setdefault("id", str(uuid.uuid4()))              t["kind"] = str(t.get("kind", "OTHER")).upper()              t.setdefault("recurrence", {"freq": "one-off"})              t.setdefault("effective_from", "")              t.setdefault("completed", [])              t.setdefault("cancelled", [])              t.setdefault("is_enabled", True)              # new pause / resume fields              t.setdefault("is_paused", False)              t.setdefault("pause_from", "")              t.setdefault("resume_from", "")              if t.get("client_idx") is None and t.get("client_name"):                  t["client_idx"] = name_to_idx.get((t.get("client_name") or "").strip()) +            if clients and heal_task_client_id(t, clients): +                healed = True          self.tasks = data +        if healed: +            try: +                self.save() +            except Exception: +                LOG.exception("failed to persist healed task client_id values")        def save(self) -> None:          try:              try:                  from vertex.utils.io import save_tasks_list              except ModuleNotFoundError:                  from utils.io import save_tasks_list              save_tasks_list(self.tasks, self.path)          except Exception:              # surface errors in UI callers; here we just raise diff --git a/pages/dashboard_page.py b/pages/dashboard_page.py index d0cc3af..354d266 100644 --- a/pages/dashboard_page.py +++ b/pages/dashboard_page.py @@ -314,21 +314,21 @@ class DashboardPage:              pass          try:              self._draw_calendar()          except Exception:              pass          self._tasks_dirty = False        # --- Import data ---      def reload_from_disk(self):          # Re-read tasks.json from disk and refresh visible widgets -        self.store = TasksStore(self._data_dir) +        self.store = TasksStore(self._data_dir, app=self.app)          try:              self._refresh_todo_feed()              self._draw_calendar()          except Exception:              pass        # -------- build UI --------      def _build_ui(self, root):          # Apply modern theme if available          if NewUI: @@ -1798,20 +1798,42 @@ class DashboardPage:              return _cal_.monthrange(y, m)[1]            def _ok():              title_txt = v_title.get().strip()              if not title_txt:                  messagebox.showerror("Validation", "Title is required"); return              kind = (v_kind.get() or "other").strip().upper()              kind_other = (v_kind_other.get() or "").strip() if kind == "OTHER" else ""              client_name = v_client_name.get().strip() or None              client_idx = next((i for i,c in enumerate(getattr(self.app, "items", [])) if c.get("name") == client_name), None) +            try: +                from utils.helpers import canonical_client_id, client_id_for_save +            except ModuleNotFoundError: +                from vertex.utils.helpers import canonical_client_id, client_id_for_save + +            client_id = "" +            if isinstance(client_idx, int) and 0 <= client_idx < len(getattr(self.app, "items", []) or []): +                client_id = canonical_client_id(self.app.items[client_idx]) + +            opened_client_name = init.get("client_name") or (self._client_name(init.get("client_idx")) or "") +            client_id = client_id_for_save( +                client_name, +                client_id, +                opened_client_name, +                init.get("client_id", ""), +            ) +            if client_name and not client_id: +                messagebox.showerror( +                    "Validation", +                    "Selected client has no EIN/SSN id; cannot save task ownership.", +                ) +                return              method = v_method.get(); action_lead = int(v_action_lead.get())              if method in ("mail","direct_deposit"): action_lead = max(action_lead, 2)              if v_mode.get() == "one-off":                  rec_ = {"freq": "one-off"}; due = v_due.get().strip()              else:                  f = v_freq.get(); rec_ = {"freq": f}; due = ""                  if f == "monthly": rec_.update(dom=int(v_dom.get()))                  elif f == "semi-monthly": rec_.update(dom=int(v_dom.get()), dom2=int(v_dom2.get()))                  elif f in ("biweekly","weekly"):                      wds = (v_weekday.get() or "").strip() @@ -1886,20 +1908,21 @@ class DashboardPage:                  pass                out.update({                  "id": init.get("id", str(uuid.uuid4())),                  "title": title_txt,                  "kind": kind,                  "kind_other": kind_other if kind == "OTHER" else "",                  "category": init.get("category", "other"),                  "client_idx": client_idx,                  "client_name": client_name, +                "client_id": client_id,                  "start_on": start_on or "",                  "recurrence": rec_,                  "due": due,                  "due_time": init.get("due_time", ""),                  "notify_days": int(v_notify.get()),                  "completed": init.get("completed", []),                  "is_enabled": True,                  # keep cancellation & pause related flags when editing                  "cancelled": init.get("cancelled", []),                  "end_on": init.get("end_on", ""), diff --git a/pages/profile_tab.py b/pages/profile_tab.py index df4b461..0670343 100644 --- a/pages/profile_tab.py +++ b/pages/profile_tab.py @@ -16,34 +16,44 @@ try:      from vertex.models.tasks_model import (          adjust_if_weekend_or_holiday,          next_monthly_on_or_after,          next_semi_monthly_on_or_after,          next_quarterly_on_or_after,          DUE_DATE,          calc_tags_for_occurrence,          display_date_for,      )      from vertex.utils.app_logging import get_logger -    from vertex.utils.helpers import ensure_relation_dict, email_display_string +    from vertex.utils.helpers import ( +        ensure_relation_dict, +        email_display_string, +        canonical_client_id, +        task_belongs_to_client, +    )    except ModuleNotFoundError:      from models.tasks_model import (          adjust_if_weekend_or_holiday,          next_monthly_on_or_after,          next_semi_monthly_on_or_after,          next_quarterly_on_or_after,          DUE_DATE,          calc_tags_for_occurrence,          display_date_for,      )      from utils.app_logging import get_logger -    from utils.helpers import ensure_relation_dict, email_display_string +    from utils.helpers import ( +        ensure_relation_dict, +        email_display_string, +        canonical_client_id, +        task_belongs_to_client, +    )    try:      from vertex.ui.components.scrollframe import ScrollFrame  except ModuleNotFoundError:      from ui.components.scrollframe import ScrollFrame    LOG = get_logger("profile")    def _parse_date_flex_local(s):      s = (s or "").strip() @@ -721,28 +731,33 @@ def init_profile_tab(          """          Use the Dashboard's modern task dialog, prefilled for this client.          """          dash = getattr(app, "dashboard", None)          if not dash or not getattr(dash, "store", None):              messagebox.showinfo("Add Task", "Dashboard is not available.")              return                import uuid          comp_idx = _resolve_client_idx_from_client() -        comp_name = client.get("name") or "" -     +        live = client +        items = getattr(app, "items", []) or [] +        if isinstance(comp_idx, int) and 0 <= comp_idx < len(items): +            live = items[comp_idx] +        comp_name = (live.get("name") or "") if isinstance(live, dict) else "" +          # Default the Type to PAYROLL (you can change this)          init = {              "title": "",              "kind": "PAYROLL",              "client_idx": comp_idx,              "client_name": comp_name, +            "client_id": canonical_client_id(live),              "is_enabled": True,              "notify_days": 4,              "method": "none",              "action_lead_days": 0,              "recurrence": {"freq": "one-off"},  # user can switch to recurring in the dialog              "due": _dt.date.today().isoformat(),          }                # Open the same dialog the Dashboard uses          cur = dash._task_dialog(title="Add Task", init=init) @@ -800,126 +815,63 @@ def init_profile_tab(          return False        # Prefer dashboard helpers if present (holiday/weekend adjustment & occurs_on)      def _occurs_on_bridge(t, day):          dash = getattr(app, "dashboard", None)          if dash and getattr(dash, "store", None):              return dash.store.occurs_on(t, day)          return _occurs_on_local(t, day)        def _client_tasks_source(): -        """ -        Return tasks that belong to this client. -        In .exe, client_idx/name can drift, so also match by client id / EIN. -        """ -        items = getattr(app, "items", []) or [] - +        """Return enabled tasks that belong to this client (stable client_id only).""" +        live = client          idx = _resolve_client_idx_from_client() - -        # Stable identifiers for the current client -        cid = str(client.get("id", "") or "").strip() -        ein = _normalize_ein_9(client.get("ein", "") or "") -        name_key = (client.get("name") or "").strip().casefold() - -        # If we have a resolved idx, derive id/ein/name from the live client too (more accurate) +        items = getattr(app, "items", []) or []          if isinstance(idx, int) and 0 <= idx < len(items):              live = items[idx] -            cid = cid or str(live.get("id", "") or "").strip() -            ein = ein or _normalize_ein_9(live.get("ein", "") or "") -            name_key = name_key or (live.get("name") or "").strip().casefold() - -        out = []            dash = getattr(app, "dashboard", None)          store = getattr(dash, "store", None) if dash else None          tasks = getattr(store, "tasks", None) if store else None -          if not isinstance(tasks, list):              print("[PROFILE] _client_tasks_source: no dash/store/tasks list available")              return []   +        out = []          for t in tasks:              if not isinstance(t, dict):                  continue              if not t.get("is_enabled", True):                  continue - -            # Task fields (some tasks may not have all of these) -            # Fallback to company_idx/company_name if client_idx/client_name don't exist -            t_idx = t.get("client_idx", None) -            if t_idx is None: -                t_idx = t.get("company_idx", None) -             -            t_name = (t.get("client_name") or "").strip().casefold() -            if not t_name: -                t_name = (t.get("company_name") or "").strip().casefold() - -            t_cid = str(t.get("client_id", "") or "").strip() -            # some people store EIN under different keys -            t_ein = _normalize_ein_9(t.get("ein", "") or t.get("client_ein", "") or "") - -            match = False - -            # 1) match by client_id (best) -            if cid and t_cid and t_cid == cid: -                match = True - -            # 2) match by EIN (next best) -            elif ein and t_ein and t_ein == ein: -                match = True - -            # 3) match by idx if we have it -            elif isinstance(idx, int) and isinstance(t_idx, int) and t_idx == idx: -                match = True - -            # 4) match by name (fallback) -            elif name_key and t_name and t_name == name_key: -                match = True - -            if match: +            if task_belongs_to_client(t, live):                  out.append(t)   -        print(f"[PROFILE] _client_tasks_source: matched={len(out)} (idx={idx}, id={cid}, ein={ein}, name='{name_key}')") +        print(f"[PROFILE] _client_tasks_source: matched={len(out)} id={canonical_client_id(live)!r}")          return out        def _client_tasks_all_source(): -        """Same as _client_tasks_source but includes disabled tasks. Returns list of (task, global_index).""" -        items = getattr(app, "items", []) or [] +        """All tasks for this client including disabled. Returns list of (task, global_index).""" +        live = client          idx = _resolve_client_idx_from_client() -        cid = str(client.get("id", "") or "").strip() -        ein = _normalize_ein_9(client.get("ein", "") or "") -        name_key = (client.get("name") or "").strip().casefold() +        items = getattr(app, "items", []) or []          if isinstance(idx, int) and 0 <= idx < len(items):              live = items[idx] -            cid = cid or str(live.get("id", "") or "").strip() -            ein = ein or _normalize_ein_9(live.get("ein", "") or "") -            name_key = name_key or (live.get("name") or "").strip().casefold() -        out = [] +          dash = getattr(app, "dashboard", None)          store = getattr(dash, "store", None) if dash else None          tasks = getattr(store, "tasks", None) if store else None          if not isinstance(tasks, list):              return [] + +        out = []          for i, t in enumerate(tasks): -            if not isinstance(t, dict): -                continue -            t_idx = t.get("client_idx", t.get("company_idx")) -            t_name = (t.get("client_name") or t.get("company_name") or "").strip().casefold() -            t_cid = str(t.get("client_id", "") or "").strip() -            t_ein = _normalize_ein_9(t.get("ein", "") or t.get("client_ein", "") or "") -            match = ( -                (cid and t_cid and t_cid == cid) or -                (ein and t_ein and t_ein == ein) or -                (isinstance(idx, int) and isinstance(t_idx, int) and t_idx == idx) or -                (name_key and t_name and t_name == name_key) -            ) -            if match: +            if isinstance(t, dict) and task_belongs_to_client(t, live):                  out.append((t, i))          return out        def _open_all_tasks_dialog():          dash = getattr(app, "dashboard", None)          if not dash or not getattr(dash, "store", None):              messagebox.showinfo("All Tasks", "Dashboard is not available.")              return          all_tasks = _client_tasks_all_source()          win = tk.Toplevel(app.winfo_toplevel()) diff --git a/utils/helpers.py b/utils/helpers.py index 34a257c..06e7bbd 100644 --- a/utils/helpers.py +++ b/utils/helpers.py @@ -100,20 +100,142 @@ def normalize_phone_digits(s: str) -> str:  def normalize_ein_digits(s: str) -> str:      """Extract EIN digits, return last 9 digits."""      return "".join(PHONE_DIGITS_RE.findall(s or ""))[-9:]      def normalize_ssn_digits(s: str) -> str:      """Extract SSN digits, return last 9 digits."""      return "".join(PHONE_DIGITS_RE.findall(s or ""))[-9:]     +def canonical_client_id(client: dict) -> str: +    """Stable task ownership key: ein:<9> or ssn:<9>. Empty if unavailable.""" +    if not isinstance(client, dict): +        return "" +    existing = str(client.get("id") or "").strip() +    if existing.lower().startswith(("ein:", "ssn:")): +        kind, _, rest = existing.partition(":") +        digits = normalize_ein_digits(rest) if kind.lower() == "ein" else normalize_ssn_digits(rest) +        if digits and len(digits) == 9: +            return f"{kind.lower()}:{digits}" +    is_individual = bool(client.get("is_individual")) or ( +        (client.get("entity_type") or "").strip().casefold() == "individual" +    ) +    if is_individual: +        ssn9 = normalize_ssn_digits(client.get("ssn", "") or "") +        return f"ssn:{ssn9}" if ssn9 else "" +    ein9 = normalize_ein_digits(client.get("ein", "") or "") +    return f"ein:{ein9}" if ein9 else "" + + +def _split_task_client_id(raw: str): +    """Return (prefix, digits). prefix is 'ein'/'ssn' or None. Digits are not truncated.""" +    s = (raw or "").strip() +    low = s.lower() +    if low.startswith("ein:") or low.startswith("ssn:"): +        kind, _, rest = s.partition(":") +        return kind.lower(), "".join(PHONE_DIGITS_RE.findall(rest)) +    return None, "".join(PHONE_DIGITS_RE.findall(s)) + + +def task_belongs_to_client(task: dict, client: dict) -> bool: +    """True only when stable ids match. Ignores client_idx and name. + +    Prefixed ids (ein:/ssn:) must share that prefix and a 9-digit body. +    Bare values match only when the whole digit string is exactly 9 digits. +    """ +    if not isinstance(task, dict) or not isinstance(client, dict): +        return False +    want = canonical_client_id(client) +    if not want: +        return False +    raw = str(task.get("client_id") or "").strip() +    if not raw: +        return False +    if raw.casefold() == want.casefold(): +        return True +    want_kind, _, want_digits = want.partition(":") +    prefix, digits = _split_task_client_id(raw) +    if len(digits) != 9 or digits != want_digits: +        return False +    if prefix is not None and prefix != want_kind: +        return False +    return True + + +def _unique_client_canon_by_name(task: dict, clients: list) -> str: +    name = (task.get("client_name") or task.get("company_name") or "").strip().casefold() +    if not name: +        return "" +    hits = [c for c in clients if (c.get("name") or "").strip().casefold() == name] +    if len(hits) != 1: +        return "" +    return canonical_client_id(hits[0]) + + +def heal_task_client_id(task: dict, clients: list) -> bool: +    """ +    Fill/fix task['client_id'] from client_name when ownership id is missing +    or matches no client. Never uses client_idx. Returns True if mutated. + +    A unique client_name wins over a bare digit id that resolves to a different +    client. A prefixed ein:/ssn: id that already matches one client is only +    normalized to that client's canonical id. +    """ +    if not isinstance(task, dict): +        return False +    clients = [c for c in (clients or []) if isinstance(c, dict)] + +    raw = str(task.get("client_id") or "").strip() +    matches = [c for c in clients if task_belongs_to_client(task, c)] +    name_canon = _unique_client_canon_by_name(task, clients) +    prefix, _digits = _split_task_client_id(raw) +    digit_only = bool(raw) and prefix is None + +    def _write(canon: str) -> bool: +        if not canon or raw == canon: +            return False +        task["client_id"] = canon +        return True + +    # Bare digit hit must not be persisted when the name names someone else. +    if digit_only and name_canon and matches: +        return _write(name_canon) + +    if len(matches) == 1: +        return _write(canonical_client_id(matches[0])) +    if len(matches) > 1: +        return False + +    return _write(name_canon) + + +def client_id_for_save(client_name, live_client_id, init_client_name="", init_client_id="") -> str: +    """client_id to persist from the task dialog. + +    An empty client name clears ownership. A resolved live id is kept. +    init_client_id is kept only when the dialog still shows that same client +    and live resolution did not produce an id. +    """ +    name = str(client_name or "").strip() +    if not name: +        return "" +    live = str(live_client_id or "").strip() +    if live: +        return live +    init_name = str(init_client_name or "").strip() +    init_id = str(init_client_id or "").strip() +    if init_id and name.casefold() == init_name.casefold(): +        return init_id +    return "" + +  def normalize_logs(logs):      """Normalize log entries to standard format."""      out = []      for x in logs or []:          if isinstance(x, dict):              out.append({                  "ts":   str(x.get("ts","")).strip(),                  "user": str(x.get("user","")).strip(),                  "text": str(x.get("text","")).strip(),                  "done": bool(x.get("done", False)),
```

## Untracked test file
```
# tests/test_task_client_ownership.py
from __future__ import annotations

import pathlib
import sys

if __package__ in (None, ""):
    _ROOT = pathlib.Path(__file__).resolve().parents[1]
    if str(_ROOT) not in sys.path:
        sys.path.insert(0, str(_ROOT))


def _helpers():
    try:
        from utils.helpers import (
            canonical_client_id,
            task_belongs_to_client,
            heal_task_client_id,
            client_id_for_save,
        )
    except ModuleNotFoundError:
        from vertex.utils.helpers import (
            canonical_client_id,
            task_belongs_to_client,
            heal_task_client_id,
            client_id_for_save,
        )
    return canonical_client_id, task_belongs_to_client, heal_task_client_id, client_id_for_save


def test_wrong_idx_correct_id_does_not_match_wrong_client():
    canonical_client_id, task_belongs_to_client, _, _ = _helpers()
    sk = {"name": "SK Artisan Foods LLC", "ein": "39-5072275", "id": "ein:395072275", "is_individual": False}
    genesis = {"name": "GENESIS AUTO", "ein": "26-4012846", "id": "ein:264012846", "is_individual": False}
    assert canonical_client_id(sk) == "ein:395072275"
    task = {
        "title": "PAYROLL GENESIS",
        "client_name": "GENESIS AUTO",
        "client_id": "ein:264012846",
        "client_idx": 391,  # SK's index â€” stale
    }
    assert task_belongs_to_client(task, genesis) is True
    assert task_belongs_to_client(task, sk) is False


def test_heal_fills_client_id_from_name_not_idx():
    _, task_belongs_to_client, heal_task_client_id, _ = _helpers()
    clients = [
        {"name": "Fairway Pizza Inc", "ein": "41-4196063", "id": "ein:414196063", "is_individual": False},
        {"name": "New Insight Wealth Advisors", "ein": "87-4215565", "id": "ein:874215565", "is_individual": False},
    ]
    task = {
        "title": "PAYROLL FAIRWAY",
        "client_name": "Fairway Pizza Inc",
        "client_idx": 1,  # points at New Insight â€” stale
        # no client_id
    }
    assert heal_task_client_id(task, clients) is True
    assert task["client_id"] == "ein:414196063"
    assert task_belongs_to_client(task, clients[0]) is True
    assert task_belongs_to_client(task, clients[1]) is False


def test_heal_prefers_name_when_digit_hit_disagrees():
    _, task_belongs_to_client, heal_task_client_id, _ = _helpers()
    fairway = {"name": "Fairway Pizza Inc", "ein": "41-4196063", "id": "ein:414196063", "is_individual": False}
    insight = {"name": "New Insight Wealth Advisors", "ein": "87-4215565", "id": "ein:874215565", "is_individual": False}
    clients = [fairway, insight]
    task = {
        "title": "PAYROLL",
        "client_name": "Fairway Pizza Inc",
        "client_id": "874215565",  # bare digits of New Insight
    }
    assert task_belongs_to_client(task, insight) is True
    assert task_belongs_to_client(task, fairway) is False
    assert heal_task_client_id(task, clients) is True
    assert task["client_id"] == "ein:414196063"
    assert task_belongs_to_client(task, fairway) is True
    assert task_belongs_to_client(task, insight) is False

    # Agreeing bare digits are still canonicalized to the name's id.
    agreeing = {"client_name": "Fairway Pizza Inc", "client_id": "414196063"}
    assert heal_task_client_id(agreeing, clients) is True
    assert agreeing["client_id"] == "ein:414196063"

    # A prefixed id that already resolves is not replaced by a different name.
    prefixed = {"client_name": "Fairway Pizza Inc", "client_id": "ein:874215565"}
    assert heal_task_client_id(prefixed, clients) is False
    assert prefixed["client_id"] == "ein:874215565"


def test_ein_prefix_does_not_match_ssn_with_same_digits():
    _, task_belongs_to_client, heal_task_client_id, _ = _helpers()
    business = {"name": "Acme LLC", "ein": "12-3456789", "id": "ein:123456789", "is_individual": False}
    person = {"name": "Jane Doe", "ssn": "123-45-6789", "id": "ssn:123456789", "is_individual": True}
    ein_task = {"client_id": "ein:123456789", "client_name": "Acme LLC"}
    ssn_task = {"client_id": "ssn:123-45-6789", "client_name": "Jane Doe"}
    assert task_belongs_to_client(ein_task, business) is True
    assert task_belongs_to_client(ein_task, person) is False
    assert task_belongs_to_client(ssn_task, person) is True
    assert task_belongs_to_client(ssn_task, business) is False
    # Longer than 9 digits must not fall back to the last 9.
    assert task_belongs_to_client({"client_id": "1234567890"}, business) is False
    assert task_belongs_to_client({"client_id": "ein:1234567890"}, business) is False

    # Bare 9 digits still match both; heal then follows the unique name.
    bare = {"client_id": "123456789", "client_name": "Jane Doe"}
    assert task_belongs_to_client(bare, business) is True
    assert task_belongs_to_client(bare, person) is True
    assert heal_task_client_id(bare, [business, person]) is True
    assert bare["client_id"] == "ssn:123456789"


def test_cleared_client_name_clears_client_id():
    _, _, _, client_id_for_save = _helpers()
    kept = "ein:414196063"
    assert client_id_for_save(None, "", "Fairway Pizza Inc", kept) == ""
    assert client_id_for_save("", "", "Fairway Pizza Inc", kept) == ""
    assert client_id_for_save("   ", "", "Fairway Pizza Inc", kept) == ""
    # Resolved live id wins over the previous owner.
    assert client_id_for_save("Other Co", "ein:111111111", "Fairway Pizza Inc", kept) == "ein:111111111"
    # Same client still shown, live resolution failed â†’ keep the opened id.
    assert client_id_for_save("Fairway Pizza Inc", "", "Fairway Pizza Inc", kept) == kept
    assert client_id_for_save("fairway pizza inc", "", "Fairway Pizza Inc", kept) == kept
    # A different name that did not resolve must not keep the old id.
    assert client_id_for_save("Someone Else", "", "Fairway Pizza Inc", kept) == ""


if __name__ == "__main__":
    test_wrong_idx_correct_id_does_not_match_wrong_client()
    test_heal_fills_client_id_from_name_not_idx()
    test_heal_prefers_name_when_digit_hit_disagrees()
    test_ein_prefix_does_not_match_ssn_with_same_digits()
    test_cleared_client_name_clears_client_id()
    print("OK")

```
