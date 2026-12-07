from __future__ import annotations

import sys, pathlib
if __package__ in (None, ""):
    _ROOT = pathlib.Path(__file__).resolve().parents[1]  # <Scripts/> root
    if str(_ROOT) not in sys.path:
        sys.path.insert(0, str(_ROOT))
        
import tkinter as tk
from tkinter import ttk, messagebox
from pathlib import Path
import datetime as _dt
import json, calendar as _cal, uuid
from collections import defaultdict
try:
    from vertex.models.tasks_model import (
        TasksStore,
        adjust_if_weekend_or_holiday,
        DUE_DATE,
        calc_tags_for_occurrence,
        display_date_for
    )
    from vertex.pages.checklist_page import ChecklistPage
    from vertex.pages.reports_page import ReportsPage

    from vertex.utils.app_logging import get_logger
    from vertex.utils.io import save_clients
    
    from vertex.ui.components.autocomplete import AutocompletePopup

except ModuleNotFoundError:
    from models.tasks_model import (
        TasksStore,
        adjust_if_weekend_or_holiday,
        DUE_DATE,
        calc_tags_for_occurrence,
        display_date_for
    )
    from pages.checklist_page import ChecklistPage
    from pages.reports_page import ReportsPage

    from utils.app_logging import get_logger
    from utils.io import save_clients

    from ui.components.autocomplete import AutocompletePopup
LOG = get_logger("dashboard")

# --- Theme ---
try:
    from ..styles.new_ui import NewUI
except Exception:
    NewUI = None

class AutoCompleteCombobox(ttk.Combobox):
    """Autocomplete that filters dropdown as you type without overwriting text."""
    def __init__(self, master=None, **kwargs):
        self._all_values = list(kwargs.get("values", []))
        super().__init__(master, **kwargs)
        self.bind("<KeyRelease>", self._on_keyrelease)
        self.bind("<FocusIn>", lambda e: self._refresh_values())

    def set_values(self, values):
        self._all_values = list(values)
        self["values"] = values

    def _refresh_values(self):
        typed = self.get()
        low = typed.lower()
        pool = self._all_values
        matches = [v for v in pool if low in v.lower()] if low else pool
        self["values"] = matches if matches else pool

    def _on_keyrelease(self, event):
        if event.keysym in (
            "Shift_L","Shift_R","Control_L","Control_R","Alt_L","Alt_R",
            "Left","Right","Up","Down","Home","End","Escape","Tab"
        ):
            return
        self._refresh_values()
        try:
            self.focus_set()
        except Exception:
            pass

def _today():
    return _dt.date.today()


def _format_on_hold_type_count(task_name: str, count: int) -> str:
    """
    Human-readable count + task label for dashboard summaries.
    Matches common Vertex predefined task display names (see client_manager._work_task_kind_label).
    """
    name = (task_name or "").strip() or "Task"
    if count < 1:
        return f"{count} {name}"
    if count == 1:
        return f"1 {name}"
    key = name.casefold()
    plural_map = {
        "payroll": f"{count} Payrolls",
        "bank update": f"{count} Bank Updates",
        "statement of information": f"{count} SOI",
        "soi": f"{count} SOI",
        "bookkeeping": f"{count} Bookkeeping",
        "payroll tax": f"{count} Payroll Taxes",
        "sales tax": f"{count} Sales Taxes",
        "workers comp": f"{count} Workers Comp",
        "meeting": f"{count} Meetings",
        "child care support": f"{count} Child Care Supports",
        "income tax": f"{count} Income Taxes",
        "business tax": f"{count} Business Taxes",
        "document request": f"{count} Document Requests",
        "profit and loss": f"{count} Profit and Loss",
        "simple ira": f"{count} Simple IRAs",
        "other": f"{count} Other",
    }
    if key in plural_map:
        return plural_map[key]
    # Short acronyms (e.g. SOI) — avoid "SOIs"
    if name.isupper() and 2 <= len(name) <= 5:
        return f"{count} {name}"
    if name.lower().endswith("s"):
        return f"{count} {name}"
    if name.lower().endswith("y"):
        return f"{count} {name[:-1]}ies"
    return f"{count} {name}s"


# ---------- Weekend/Holiday helpers (unchanged) ----------
WEEKDAY_NAMES = ["Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday"]
WD_NAME_TO_INT = {name: i for i, name in enumerate(WEEKDAY_NAMES)}

class DashboardPage:
    def __init__(self, app):
        self.app = app
        self.frame = None
        self.log = get_logger("dashboard")
        data_dir = None
        try:
            data_dir = getattr(app, "TASKS_DIR", None)
            if data_dir:
                data_dir = Path(data_dir)
                print(f"[Dashboard] TASKS_DIR from app: {data_dir}")
            else:
                print(f"[Dashboard] TASKS_DIR not found on app")
        except Exception as e:
            print(f"[Dashboard] Error getting TASKS_DIR: {e}")
            import traceback
            traceback.print_exc()
            data_dir = None

        if not data_dir:
            # Fallback for dev mode or exe mode
            try:
                # Try to use the app's DATA_ROOT if available
                if hasattr(app, "DATA_ROOT") and app.DATA_ROOT:
                    data_dir = Path(app.DATA_ROOT) / "tasks"
                    print(f"[Dashboard] Using DATA_ROOT/tasks: {data_dir}")
                else:
                    # Try to import TASKS_DIR from utils.io (this has proper exe path resolution)
                    try:
                        from vertex.utils.io import TASKS_DIR
                        data_dir = TASKS_DIR
                        print(f"[Dashboard] Using TASKS_DIR from utils.io: {data_dir}")
                    except ModuleNotFoundError:
                        try:
                            from utils.io import TASKS_DIR
                            data_dir = TASKS_DIR
                            print(f"[Dashboard] Using TASKS_DIR from utils.io (fallback): {data_dir}")
                        except Exception as e2:
                            print(f"[Dashboard] Error importing TASKS_DIR: {e2}")
                            import traceback
                            traceback.print_exc()
                            # Fallback: use relative to script location
                            pages_dir     = Path(__file__).resolve().parent
                            functions_dir = pages_dir.parent
                            data_dir      = functions_dir / "data" / "tasks"
                            print(f"[Dashboard] Using fallback path: {data_dir}")
            except Exception as e:
                print(f"[Dashboard] Error setting up data_dir: {e}")
                import traceback
                traceback.print_exc()
                # Last resort: try to get from utils.io again
                try:
                    from utils.io import TASKS_DIR
                    data_dir = TASKS_DIR
                    print(f"[Dashboard] Last resort: Using TASKS_DIR from utils.io: {data_dir}")
                except Exception:
                    # Final fallback: use current directory
                    data_dir = Path("data") / "tasks"
                    print(f"[Dashboard] Using final fallback path: {data_dir}")

        try:
            data_dir.mkdir(parents=True, exist_ok=True)
            print(f"[Dashboard] Created/verified data_dir: {data_dir}")
        except Exception as e:
            print(f"[Dashboard] ERROR: Failed to create data_dir {data_dir}: {e}")
            import traceback
            traceback.print_exc()

        self._data_dir = data_dir

        try:
            self.store = TasksStore(self._data_dir, app=self.app)
            print(f"[Dashboard] TasksStore initialized")
            if hasattr(self.store, 'tasks'):
                print(f"[Dashboard] TasksStore.tasks count: {len(self.store.tasks) if self.store.tasks else 0}")
                print(f"[Dashboard] TasksStore.tasks type: {type(self.store.tasks)}")
            else:
                print(f"[Dashboard] WARNING: TasksStore has no 'tasks' attribute")
            # Force load if tasks is None or empty
            if not hasattr(self.store, 'tasks') or self.store.tasks is None or len(self.store.tasks) == 0:
                print(f"[Dashboard] Attempting to force load tasks...")
                try:
                    if hasattr(self.store, 'load'):
                        self.store.load()
                        print(f"[Dashboard] After force load, tasks count: {len(self.store.tasks) if self.store.tasks else 0}")
                except Exception as e:
                    print(f"[Dashboard] ERROR during force load: {e}")
                    import traceback
                    traceback.print_exc()
        except Exception as e:
            print(f"[Dashboard] ERROR: Failed to initialize TasksStore: {e}")
            import traceback
            traceback.print_exc()
            # Create a minimal store to prevent crashes
            self.store = None
        self._row_tags = {}

        self._cal_year = None
        self._cal_month = None
        self._cal_wrap = None
        self._todo_rows = {}
        self._show_all_past = False
        self._past_days_loaded = 7
        self._CAL_MAX_DOTS = 4

        self._todo_ctx = None
        try:
            import tkinter.font as tkfont
            self._base_font = tkfont.nametofont("TkDefaultFont")
            self._strike_font = tkfont.Font(**self._base_font.configure())
            self._strike_font.configure(overstrike=1)
        except Exception:
            self._base_font = None
            self._strike_font = None

        self._grey_text = "#6B7280"  # same grey as 'done'

        self._CAL_CELL_MINHEIGHT = 48
        self._tasks_dirty = False


    # -------- lifecycle --------
    def _widget_alive(self, w) -> bool:
        try:
            return w is not None and bool(w.winfo_exists())
        except Exception:
            return False

    def refresh_task_views(self):
        """
        Redraw todo list + calendar from the current TasksStore.
        If the dashboard is not on screen (widgets destroyed), mark dirty so
        the next show/ensure rebuilds from the updated store.
        """
        if self._widget_alive(getattr(self, "todo_tv", None)) or self._widget_alive(getattr(self, "_cal_wrap", None)):
            self._refresh_dashboard_widgets()
            self._tasks_dirty = False
        else:
            self._tasks_dirty = True

    def ensure(self, host):
        self.log.info("ensure() dashboard")
        frame_ok = self._widget_alive(self.frame)
        todo_ok = self._widget_alive(getattr(self, "todo_tv", None))
        if not frame_ok:
            self.frame = ttk.Frame(host, padding=14, style="TFrame")
            self._build_ui(self.frame)
        elif not todo_ok:
            try:
                for w in list(self.frame.winfo_children()):
                    w.destroy()
            except Exception:
                pass
            self._build_ui(self.frame)
        elif getattr(self, "_tasks_dirty", False):
            self._schedule_dashboard_refresh(self.frame)
        return self.frame

    def show(self, host):
        self.log.info("show()")
        frm = self.ensure(host)
        frm.pack(fill=tk.BOTH, expand=True)
        self._tasks_dirty = False
        self._schedule_dashboard_refresh(frm)

    def _schedule_dashboard_refresh(self, widget=None):
        """Refresh todo list + calendar after the UI can paint (avoids blocking startup)."""
        host = widget or getattr(self, "frame", None) or getattr(self.app, "root", None)
        try:
            if host is not None and self._widget_alive(host):
                host.after(0, self._refresh_dashboard_widgets)
                return
        except Exception:
            pass
        self._refresh_dashboard_widgets()

    def _refresh_dashboard_widgets(self):
        try:
            self._refresh_todo_feed()
        except Exception:
            pass
        try:
            self._draw_calendar()
        except Exception:
            pass
        self._tasks_dirty = False

    # --- Import data ---
    def reload_from_disk(self):
        # Re-read tasks.json from disk and refresh visible widgets
        self.store = TasksStore(self._data_dir, app=self.app)
        try:
            self._refresh_todo_feed()
            self._draw_calendar()
        except Exception:
            pass

    # -------- build UI --------
    def _build_ui(self, root):
        # Apply modern theme if available
        if NewUI:
            try:
                NewUI.install(root.winfo_toplevel())
            except Exception:
                pass

        root.columnconfigure(0, weight=0, minsize=100)   # LEFT: compact (held clients + memos)
        root.columnconfigure(1, weight=1, minsize=640)   # MIDDLE: flexible (tasks)
        root.columnconfigure(2, weight=0, minsize=240)   # RIGHT: protected

        root.rowconfigure(1, weight=1)

        # ---- Header bar
        header = ttk.Frame(root, style="TFrame")
        header.grid(row=0, column=0, columnspan=3, sticky="ew", pady=(0,10))
        header.columnconfigure(0, weight=1)   # title stretches left
        header.columnconfigure(1, weight=0)   # nav buttons to the right

        # Title on the left
        title_lbl = ttk.Label(header, text="Dashboard", style="Header.TLabel")
        title_lbl.grid(row=0, column=0, sticky="w")

        # Navigation buttons container (right side)
        nav = ttk.Frame(header)
        nav.grid(row=0, column=1, sticky="e")

        style = ttk.Style()
        style.configure(
            "Compact.TButton",
            width=8
        )

        style.configure(
            "Compact.Outline.TButton",
            width=8
        )

        style.configure(
            "Compact.Accent.TButton",
            width=8
        )

        ttk.Button(
            nav,
            text="Notes",
            command=lambda: self.app.navigate("notes", push=True),
            width=8,
            style="Accent.TButton"
        ).pack(side=tk.LEFT, padx=(0, 12))

        ttk.Button(
            nav,
            text="Client List",
            command=self._open_client_list,
            style="Accent.TButton"
        ).pack(side="left", padx=(0, 8))


        # Buttons to other pages
        ttk.Button(
            nav,
            text="Checklist",
            style="Accent.TButton",
            command=self._open_taxes_page
        ).pack(side="left", padx=(0, 8))

        # add more nav buttons here as needed
        ttk.Button(
            nav,
            text="Reports",
            command=self._open_reports, 
        ).pack(side="left", padx=(0, 8))

        # ---- Left card: Today
        left = ttk.Frame(root, padding=12, style="Card.TFrame")
        left.grid(row=1, column=0, sticky="nsew", padx=(0,10))

        today = _today()
        ttk.Label(left, text=today.strftime("%A,\n%B %d,\n%Y"), style="Header.TLabel").pack(anchor="w")

        items = getattr(self.app, "items", []) or []
        # total = len(items)
        # has_email = sum(1 for c in items if (c.get("emails") if isinstance(c, dict) else False))

        # ttk.Label(left, text=f"Companies: {total}").pack(anchor="w", pady=(10,0))
        # ttk.Label(left, text=f"With Emails: {has_email}", style="Subtle.TLabel").pack(anchor="w")

        # ---- Unchecked logs by client (only show companies with count > 0)
        pending = []
        for c in items:
            if not isinstance(c, dict):
                continue
            cnt = self._count_unchecked_logs_for_client(c)
            if cnt > 0:
                pending.append(((c.get("name") or "").strip(), cnt))

        pending.sort(key=lambda x: (-x[1], x[0].casefold()))

        if pending:
            ttk.Separator(left).pack(fill="x", pady=10)

            total_unchecked = sum(cnt for _name, cnt in pending)
            ttk.Label(left, text=f"Unchecked logs: {total_unchecked}", style="Header.TLabel").pack(anchor="w")

            # show up to N companies to avoid the card getting too tall
            MAX_SHOW = 20
            for name, cnt in pending[:MAX_SHOW]:
                ttk.Label(left, text=f"• {name} — {cnt}", style="Subtle.TLabel").pack(anchor="w")

            if len(pending) > MAX_SHOW:
                ttk.Label(left, text=f"(+{len(pending)-MAX_SHOW} more)", style="Subtle.TLabel").pack(anchor="w")

        # ---- Clients with tasks on hold (compact summary; double-click opens client)
        held_summaries = self._summarize_clients_with_on_hold_tasks()
        ttk.Separator(left).pack(fill="x", pady=10)
        n_clients_held = len(held_summaries)
        ttk.Label(
            left,
            text=f"Clients With Tasks On Hold: {n_clients_held}",
            style="Header.TLabel",
        ).pack(anchor="w")

        if held_summaries:
            held_wrap = ttk.Frame(left)
            held_wrap.pack(fill="both", expand=False, pady=(4, 0))

            cols = ("line",)
            self.held_tv = ttk.Treeview(
                held_wrap,
                columns=cols,
                show="headings",
                selectmode="browse",
                height=6,
                style="Modern.Treeview",
            )
            self.held_tv.heading("line", text="Client — held tasks")
            self.held_tv.column("line", width=220, anchor="w", stretch=False)

            self.held_client_idx_by_iid = {}
            for row in held_summaries:
                line = f"{row['client_name']} — {row['summary']}"
                iid = self.held_tv.insert("", "end", values=(line,))
                self.held_client_idx_by_iid[iid] = row["client_idx"]

            self.held_tv.pack(side=tk.LEFT, fill="both", expand=True)
            held_ys = ttk.Scrollbar(held_wrap, orient="vertical", command=self.held_tv.yview)
            self.held_tv.configure(yscrollcommand=held_ys.set)
            held_ys.pack(side=tk.RIGHT, fill="y")

            self.held_tv.bind("<Double-1>", self._held_summary_open_client)
            ttk.Label(left, text="Double-click to open client.", style="Subtle.TLabel").pack(anchor="w", pady=(4, 0))
        else:
            self.held_tv = None
            self.held_client_idx_by_iid = {}
            ttk.Label(left, text="No clients with held tasks.", style="Subtle.TLabel").pack(anchor="w")

        # ---- Unchecked memos (Logs tab memos; log_type memo, not done)
        pending_memos = []
        for c in items:
            if not isinstance(c, dict):
                continue
            mcnt = self._count_unchecked_memos_for_client(c)
            if mcnt > 0:
                pending_memos.append(((c.get("name") or "").strip(), mcnt))
        pending_memos.sort(key=lambda x: (-x[1], x[0].casefold()))
        ttk.Separator(left).pack(fill="x", pady=10)
        total_memos = sum(cnt for _name, cnt in pending_memos)
        ttk.Label(left, text=f"Unchecked memos: {total_memos}", style="Header.TLabel").pack(anchor="w")
        if pending_memos:
            MAX_MEMO_SHOW = 20
            for name, cnt in pending_memos[:MAX_MEMO_SHOW]:
                ttk.Label(left, text=f"• {name} — {cnt}", style="Subtle.TLabel").pack(anchor="w")
            if len(pending_memos) > MAX_MEMO_SHOW:
                ttk.Label(left, text=f"(+{len(pending_memos)-MAX_MEMO_SHOW} more)", style="Subtle.TLabel").pack(anchor="w")
        else:
            ttk.Label(left, text="No unchecked memos.", style="Subtle.TLabel").pack(anchor="w")

        # ---- Open tracker items by client (refreshable)
        ttk.Separator(left).pack(fill="x", pady=10)
        self._tracker_sidebar_hdr = ttk.Label(left, text="Open Tracker Items: 0", style="Header.TLabel")
        self._tracker_sidebar_hdr.pack(anchor="w")
        self._tracker_sidebar_body = ttk.Frame(left)
        self._tracker_sidebar_body.pack(fill="x", pady=(4, 0))
        self._tracker_client_idx_by_iid = {}
        self._refresh_tracker_sidebar()

        # ---- Middle card: To‑Do
        mid = ttk.Frame(root, padding=12, style="Card.TFrame")
        mid.grid(row=1, column=1, sticky="nsew")
        mid.columnconfigure(0, weight=1)
        mid.rowconfigure(1, weight=1)
        # Right-side toolbar
        top_row = ttk.Frame(mid)
        top_row.grid(row=0, column=0, sticky="ew", pady=(0,4))

        # 3-column layout: left/right flex, center fixed
        top_row.columnconfigure(0, weight=1)   # spacer (left)
        top_row.columnconfigure(1, weight=0)   # center (buttons)
        top_row.columnconfigure(2, weight=1)   # spacer (right)
                
        btns = ttk.Frame(top_row)
        btns.grid(row=0, column=1)  # center column
        ttk.Button(btns, text="Add",    style="Compact.Accent.TButton",  command=self._add_task).pack(side=tk.LEFT)
        ttk.Button(btns, text="Edit",   style="Compact.Outline.TButton",  command=self._edit_task).pack(side=tk.LEFT, padx=(8,0))
        ttk.Button(btns, text="Delete", style="Compact.TButton",  command=self._delete_task).pack(side=tk.LEFT, padx=(8,0))
        ttk.Button(btns, text="Stop",   style="Compact.TButton",  command=self._stop_recurring).pack(side=tk.LEFT, padx=(8,0))
        ttk.Button(btns, text="Pause",  style="Compact.TButton",  command=self._pause_recurring).pack(side=tk.LEFT, padx=(8,0))
        ttk.Button(btns, text="Resume", style="Compact.TButton",  command=self._resume_recurring).pack(side=tk.LEFT, padx=(8,0))


        # Show past toggle aligned to the right
        self._show_past_var = tk.BooleanVar(value=self._show_all_past)
        def _flip_past():
            self._show_all_past = bool(self._show_past_var.get())
            if self._show_all_past:
                self._past_days_loaded = self._PAST_DAYS_CHUNK
            else:
                self._past_days_loaded = self._PAST_DAYS_DEFAULT
            self._refresh_todo_feed()
        ttk.Checkbutton(top_row, text="Show past", variable=self._show_past_var, command=_flip_past).grid(row=1, column=1, sticky="e")

        cols = ("mark", "kind", "client", "date")
        self.todo_tv = ttk.Treeview(mid, columns=cols, show="headings", selectmode="browse", height=14, style="Modern.Treeview")
        self.todo_tv.column("mark", width=16, minwidth=16, stretch=False, anchor="center")
        self.todo_tv.column("kind", width=20, minwidth=20, stretch=True, anchor="center")
        self.todo_tv.column("client", width=20, minwidth=20, stretch=True, anchor="center")
        self.todo_tv.column("date", width=20, minwidth=20, stretch=True, anchor="center")
        self.todo_tv.heading("mark", text="", anchor="center")
        self.todo_tv.heading("kind",    text="Type",    command=lambda: self._on_sort_click("kind"))
        self.todo_tv.heading("client", text="client", command=lambda: self._on_sort_click("client"))
        self.todo_tv.heading("date",    text="Date",    command=lambda: self._on_sort_click("date"))
        self.todo_tv.grid(row=1, column=0, sticky="nsew")
        ysb = ttk.Scrollbar(mid, orient="vertical", command=self.todo_tv.yview)
        self.todo_tv.configure(yscrollcommand=ysb.set)
        ysb.grid(row=1, column=1, sticky="ns")

        # interactions
        self.todo_tv.bind("<Button-1>", self._todo_click)
        self.todo_tv.bind("<Double-1>", self._todo_open_client)
        self.todo_tv.bind("<Button-3>", self._todo_show_context_menu)

        # ---- Right card: Calendar
        right = ttk.Frame(root, padding=12, style="Card.TFrame")
        right.grid(row=1, column=2, sticky="nsew", padx=(10,0))
        self._cal_year, self._cal_month = today.year, today.month

        ctrl = ttk.Frame(right)
        ctrl.pack(anchor="n")
        ttk.Button(ctrl, text="◀", width=3, command=lambda: self._shift_month(-1)).pack(side=tk.LEFT)
        self._cal_label_btn = ttk.Button(ctrl, text="", width=20, command=self._choose_month_year)
        self._cal_label_btn.pack(side=tk.LEFT, padx=6)
        ttk.Button(ctrl, text="▶", width=3, command=lambda: self._shift_month(+1)).pack(side=tk.LEFT)

        self._cal_wrap = ttk.Frame(right)
        self._cal_wrap.pack(pady=(8,0))

        
        legend = ttk.Frame(right)
        legend.pack(anchor="n", pady=(6, 0))
        def _legend_badge(parent, color, text):
            cv = tk.Canvas(parent, width=16, height=16, highlightthickness=0, bd=0)
            cv.create_oval(2, 2, 14, 14, fill=color, outline="")
            cv.pack(side="left", padx=(0,4))
            ttk.Label(parent, text=text).pack(side="left", padx=(0,12))

        _legend_badge(legend, "#22C55E", "to-do")
        _legend_badge(legend, "#9CA3AF", "done")


        self._schedule_dashboard_refresh(root)

        self._sort_col = "date"
        self._sort_asc = False
        self._update_sort_headers()

    # -------------- To‑Do feed --------------
    _PAST_DAYS_DEFAULT = 7
    _PAST_DAYS_CHUNK = 90
    _FUTURE_DAYS_DEFAULT = 7
    _LOAD_MORE_ROW = "__load_more__"

    def _todo_date_window(self):
        import datetime as _dt
        today = _dt.date.today()
        past_days = (
            int(getattr(self, "_past_days_loaded", self._PAST_DAYS_CHUNK))
            if getattr(self, "_show_all_past", False)
            else self._PAST_DAYS_DEFAULT
        )
        window_start = today - _dt.timedelta(days=past_days)
        window_end = today + _dt.timedelta(days=self._FUTURE_DAYS_DEFAULT)
        return today, window_start, window_end

    def _is_load_more_row(self, iid: str) -> bool:
        ref = self._todo_rows.get(iid)
        return bool(ref) and ref[0] == self._LOAD_MORE_ROW

    def _load_more_past(self):
        self._past_days_loaded = int(getattr(self, "_past_days_loaded", self._PAST_DAYS_CHUNK)) + self._PAST_DAYS_CHUNK
        self._refresh_todo_feed()

    def _append_load_more_row(self, tv: ttk.Treeview, window_start: _dt.date) -> None:
        import datetime as _dt
        chunk = self._PAST_DAYS_CHUNK
        next_end = window_start - _dt.timedelta(days=1)
        next_start = window_start - _dt.timedelta(days=chunk)
        label = f"Load more past ({chunk} days)…"
        range_hint = f"{next_start.isoformat()} – {next_end.isoformat()}"
        iid = tv.insert(
            "",
            "end",
            values=("", label, range_hint, ""),
            tags=("load_more",),
        )
        self._todo_rows[iid] = (self._LOAD_MORE_ROW, None)
        tv.tag_configure("load_more", foreground="#2563EB")

    def _refresh_todo_feed(self):
        tv = getattr(self, "todo_tv", None)
        if not tv or not tv.winfo_exists():
            return
        if not getattr(self, "store", None):
            return

        import datetime as _dt
        tv.delete(*tv.get_children())
        self._todo_rows = {}
        
        tv.tag_configure("due", background="#FEF3C7")
        tv.tag_configure("submission", background="#FFEDD5")

        today, window_start, window_end = self._todo_date_window()
        yesterday = today - _dt.timedelta(days=1)

        rows = []
        seen = set()

        def _task_kind_display(task):
            k = (task.get("kind") or "").strip().upper()
            if k == "OTHER" and (task.get("kind_other") or "").strip():
                return (task.get("kind_other") or "").strip()
            return task.get("kind", "")

        for i, t in enumerate(self.store.tasks):
            if not t.get("is_enabled", True):
                continue
            kind = _task_kind_display(t)
            idx, nm = self._task_client_ref(t)
            client = nm or self._client_name(idx) or ""

            if window_start <= yesterday:
                for orig, disp, is_done in self.store.iter_occurrences(t, window_start, yesterday):
                    if window_start <= disp <= window_end:
                        key = (i, orig.isoformat())
                        if key not in seen:
                            rows.append((disp, is_done, i, kind, client, orig))
                            seen.add(key)

            futures = []
            for orig, disp, is_done in self.store.iter_occurrences(t, today, window_end):
                if today <= disp <= window_end:
                    futures.append((disp, is_done, i, kind, client, orig))
            if not futures:
                continue
            futures.sort(key=lambda x: x[0])
            first = futures[0]
            for item in (first, next((f for f in futures[1:] if f[1] is False), None)):
                if item is None:
                    continue
                disp, is_done, i_task, kind, client, orig = item
                key = (i_task, orig.isoformat())
                if key not in seen:
                    rows.append(item)
                    seen.add(key)
        
        def _row_sort_key_date(item):
            disp, is_done, i_task, kind, client, _orig = item
            task = self.store.tasks[i_task]
            method = (task.get("method") or "").lower()
            lead_flag = int(task.get("action_lead_days", 0) or 0) > 0
        
            done_rank = 1 if is_done else 0
        
            submission_first = 0 if (not is_done and (lead_flag or method in ("mail","direct_deposit"))) else 1
        
            date_ord = disp.toordinal() * (-1 if not getattr(self, "_sort_asc", True) else 1)
        
            # Then A→Z for ties
            return (
                date_ord,
                done_rank,
                submission_first,
                (client or "").casefold(),
                (kind or "").casefold(),
            )

        
        key  = getattr(self, "_sort_col", "date")
        asc  = getattr(self, "_sort_asc", False)
        
        if key == "date":
            rows.sort(key=_row_sort_key_date)
        elif key == "kind":
            rows.sort(key=lambda r: ((r[3] or "").casefold(),
                                     (r[4] or "").casefold(),
                                     r[0].toordinal()))
            if not asc: rows.reverse()
        elif key == "client":
            rows.sort(key=lambda r: ((r[4] or "").casefold(),
                                     (r[3] or "").casefold(),
                                     r[0].toordinal()))
            if not asc: rows.reverse()


        for disp, is_done, i_task, kind, client, orig in rows:
            task = self.store.tasks[i_task]
            canc = set(task.get("cancelled", []) or [])
            is_cancelled = (orig.isoformat() in canc) or (disp.isoformat() in canc)

            # Mark symbol: to-do "ㅁ", done "v", cancelled "×"
            if is_cancelled:
                mark = "×"
            else:
                mark = "v" if is_done else "ㅁ"

            iid = tv.insert("", "end", values=(mark, kind, client, disp.isoformat()))
            self._todo_rows[iid] = (i_task, orig)

            # base semantic tags
            tags = list(calc_tags_for_occurrence(task, disp, (is_done or is_cancelled), today))
            # keep submission highlight rules for pending submissions
            if (not is_done) and (not is_cancelled) and int(task.get("action_lead_days", 0) or 0) > 0:
                if "submission" not in tags:
                    tags.append("submission")
            # Show cancelled visually as strikethrough + gray (same as done)
            if is_cancelled and "cancelled" not in tags:
                # force gray base and add cancelled for strikethrough
                tags = [t for t in tags if t not in ("todo",)]  # drop 'todo' if present
                if "done" not in tags:
                    tags.insert(0, "done")
                tags.append("cancelled")

            tv.item(iid, tags=tuple(tags))
            self._row_tags[iid] = tuple(tags)

        tv.tag_configure("done", foreground="#6B7280")
        tv.tag_configure("cancelled", foreground="#6B7280")
        tv.tag_configure("todo", foreground="")
        tv.tag_configure("due", background="#FEF3C7") 
        tv.tag_configure("submission", background="#FFEDD5")

        # zebra striping if theme helper exists
        if NewUI:
            try:
                NewUI.stripe_tree(tv)
            except Exception:
                pass
            self._stripe_and_merge(tv)

            
        try:
            import tkinter.font as tkfont
            _base = tkfont.nametofont("TkDefaultFont")
            self._cancel_font = tkfont.Font(**_base.configure())
            self._cancel_font.configure(overstrike=1)
        except Exception:
            self._cancel_font = None

        # Apply font to cancelled rows (later at paint time)
        if self._cancel_font:
            tv.tag_configure("cancelled", font=self._cancel_font)
            
        for iid in tv.get_children(""):
            if self._is_load_more_row(iid):
                continue
            tags = list(tv.item(iid, "tags") or [])
            if "due" in tags and tags[-1] != "due":
                tags = [t for t in tags if t != "due"] + ["due"]
                tv.item(iid, tags=tuple(tags))

        if getattr(self, "_show_all_past", False):
            self._append_load_more_row(tv, window_start)

        self._update_sort_headers()

    def _todo_click(self, event):
        tv = self.todo_tv
        row = tv.identify_row(event.y)
        col = tv.identify_column(event.x)
        if not row:
            tv.selection_remove(tv.selection())
            return "break"
        if self._is_load_more_row(row):
            self._load_more_past()
            return "break"
        if col == "#1":
            i_task, d = self._todo_rows[row]
            self._toggle_done_for_date(self.store.tasks[i_task], d)
            return "break"
        else:
            tv.selection_set(row)
            tv.focus(row)
            return

    def _todo_open_client(self, _e=None):
        tv = self.todo_tv
        sel = tv.selection()
        if not sel:
            return
        if self._is_load_more_row(sel[0]):
            self._load_more_past()
            return
        i_task, _d = self._todo_rows[sel[0]]
        self._navigate_client(self.store.tasks[i_task])

    def _toggle_done_for_date(self, task, date_obj: _dt.date):
        self.store.toggle_done_for_date(task, date_obj)
        self._refresh_todo_feed()
        self._draw_calendar()

    def _on_sort_click(self, col: str):
        # Toggle if clicking same column; otherwise switch to new col ascending
        if col == getattr(self, "_sort_col", "date"):
            self._sort_asc = not getattr(self, "_sort_asc", True)
        else:
            self._sort_col = col
            self._sort_asc = True
        self._update_sort_headers()
        self._refresh_todo_feed()

    def _update_sort_headers(self):
        tv = getattr(self, "todo_tv", None)
        if not tv or not tv.winfo_exists():
            return
        arrow = "▲" if getattr(self, "_sort_asc", True) else "▼"
        labels = {"mark":"", "kind":"Type", "client":"Client", "date":"Date"}
        for c in ("mark","kind","client","date"):
            text = labels[c]
            if c == getattr(self, "_sort_col", "date") and text:
                text = f"{text} {arrow}"
            # keep commands wired for the sortable ones
            if c == "kind":
                tv.heading(c, text=text, command=lambda cc="kind": self._on_sort_click(cc))
            elif c == "client":
                tv.heading(c, text=text, command=lambda cc="client": self._on_sort_click(cc))
            elif c == "date":
                tv.heading(c, text=text, command=lambda cc="date": self._on_sort_click(cc))
            else:
                tv.heading(c, text=text)

    def _navigate_client(self, task):
        items = getattr(self.app, "items", []) or []
        try:
            from utils.helpers import resolve_client_idx_for_task
        except ModuleNotFoundError:
            from vertex.utils.helpers import resolve_client_idx_for_task

        # Stable client_id first, then unique name — never trust stale client_idx
        idx = resolve_client_idx_for_task(task if isinstance(task, dict) else {}, items)

        if isinstance(idx, int) and 0 <= idx < len(items):
            try:
                self.app.navigate("detail", idx, push=True)
            except Exception as e:
                LOG.exception("Failed navigating to client for task %s: %s", task.get("title"), e)
                self.app.navigate("detail", idx)
        else:
            messagebox.showinfo("Open Client", "No linked client found for this task.")



    def _open_client_list(self):
        # Clear any prior query so the full list shows (harmless if q doesn’t exist)
        try:
            if hasattr(self.app, "q"):
                self.app.q.set("")
        except Exception:
            pass
        # Navigate to the list/table page
        self.app.navigate("search", None, push=True)

    def _open_taxes_page(self):
        self.app.navigate("taxes", None, push=True)

    def _open_reports(self):
        try:
            self.app.navigate("reports", None, push=True)
        except Exception as e:
            LOG.exception("Failed to open Reports page: %s", e)
            
    def open_batch_task_settings(self):
        """
        UI dialog to:
          1) Resume all paused recurring tasks for companies of the selected Account Manager.
          2) Pause all active recurring tasks for companies of the selected Account Manager.
        Stopped tasks (with end_on set) are NOT touched.
        """
        items = getattr(self.app, "items", []) or []

        # --- get account managers from app, if wired ---
        mgr_getter = getattr(self.app, "get_account_managers", None)
        if callable(mgr_getter):
            raw_mgrs = mgr_getter() or []
        else:
            raw_mgrs = []

        mgr_names: list[str] = []
        for x in raw_mgrs:
            if isinstance(x, dict):
                name = (x.get("name") or "").strip()
            else:
                name = str(x).strip()
            if name:
                mgr_names.append(name)

        if not mgr_names:
            messagebox.showinfo(
                "Batch Task Settings",
                "No account managers found. Use Edit → Account Managers… first.",
            )
            return

        d = tk.Toplevel(self.app)
        d.title("Batch Task Settings")
        d.resizable(False, False)

        frm = ttk.Frame(d, padding=12)
        frm.pack(fill="both", expand=True)

        ttk.Label(frm, text="Account Manager", font=("Segoe UI", 10, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 4)
        )

        v_mgr = tk.StringVar()
        cb_mgr = AutoCompleteCombobox(
            frm,
            textvariable=v_mgr,
            values=mgr_names,
            state="readonly",
            width=32,
        )
        cb_mgr.grid(row=1, column=0, columnspan=2, sticky="we", pady=(0, 8))

        ttk.Label(
            frm,
            text=(
                "These actions only affect recurring tasks:\n"
                "• One-off tasks are ignored\n"
                "• Stopped tasks (with an end date) are NOT changed"
            ),
            wraplength=360,
            style="Subtle.TLabel",
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=(0, 10))

        def _selected_manager_name() -> str:
            name = (v_mgr.get() or "").strip()
            if not name:
                messagebox.showwarning(
                    "Batch Task Settings", "Please choose an Account Manager first."
                )
            return name

        def _companies_for_manager(name: str):
            idxs: list[int] = []
            names: list[str] = []

            target = (name or "").strip().casefold()

            for i, c in enumerate(items):
                # Include your real key: acct_mgr
                mgr_val = (
                    c.get("account_manager")
                    or c.get("account_manager_name")
                    or c.get("acct_mgr")      # <--- IMPORTANT
                    or ""
                )
                cur = (mgr_val or "").strip().casefold()
                if cur == target and target:
                    idxs.append(i)
                    cname = (c.get("name") or "").strip()
                    if cname:
                        names.append(cname)

            return idxs, names

        def _do_resume():
            name = _selected_manager_name()
            if not name:
                return
            idxs, names = _companies_for_manager(name)
            if not idxs and not names:
                messagebox.showinfo(
                    "Batch Task Settings",
                    f"No companies found for account manager '{name}'.",
                )
                return

            if not messagebox.askyesno(
                "Confirm",
                (
                    f"Resume all paused recurring tasks for companies\n"
                    f"assigned to '{name}'?\n\n"
                    "Stopped tasks will not be changed."
                ),
            ):
                return

            changed = self.store.batch_resume_for_companies(idxs, names)
            messagebox.showinfo(
                "Batch Task Settings",
                f"Resumed {changed} task(s) for '{name}'."
                if changed
                else f"No paused recurring tasks to resume for '{name}'.",
            )
            self._refresh_todo_feed()
            self._draw_calendar()

        def _do_pause():
            name = _selected_manager_name()
            if not name:
                return
            idxs, names = _companies_for_manager(name)
            if not idxs and not names:
                messagebox.showinfo(
                    "Batch Task Settings",
                    f"No companies found for account manager '{name}'.",
                )
                return

            if not messagebox.askyesno(
                "Confirm",
                (
                    f"Pause all active recurring tasks for companies\n"
                    f"assigned to '{name}'?\n\n"
                    "Stopped tasks will not be changed."
                ),
            ):
                return

            changed = self.store.batch_pause_for_companies(idxs, names)
            messagebox.showinfo(
                "Batch Task Settings",
                f"Paused {changed} task(s) for '{name}'."
                if changed
                else f"No active recurring tasks to pause for '{name}'.",
            )
            self._refresh_todo_feed()
            self._draw_calendar()

        btns = ttk.Frame(frm)
        btns.grid(row=3, column=0, columnspan=2, sticky="e")

        ttk.Button(
            btns,
            text="Resume paused tasks",
            style="Accent.TButton",
            command=_do_resume,
        ).pack(side="left", padx=(0, 8))

        ttk.Button(
            btns,
            text="Pause active tasks",
            command=_do_pause,
        ).pack(side="left", padx=(0, 8))

        ttk.Button(btns, text="Close", command=d.destroy).pack(side="left")

        d.grab_set()
        self.app.wait_window(d)


    # -------------- Calendar --------------
    def _draw_calendar(self):
        self.log.debug("Draw calendar %04d-%02d", self._cal_year or 0, self._cal_month or 0)
        if not self._widget_alive(getattr(self, "_cal_wrap", None)):
            return
        if not self._widget_alive(getattr(self, "_cal_label_btn", None)):
            return
        for w in self._cal_wrap.winfo_children(): w.destroy()
        self._cal_label_btn.config(text=f"{_cal.month_name[self._cal_month]} {self._cal_year}")

        # Header
        header = ttk.Frame(self._cal_wrap)
        header.grid(row=0, column=0, columnspan=7, sticky="ew")
        for i, wd in enumerate(["Mon","Tue","Wed","Thu","Fri","Sat","Sun"]):
            ttk.Label(self._cal_wrap, text=wd, width=6, anchor="center").grid(row=1, column=i, padx=2, pady=(0,4))

        # Build dot map
        from collections import defaultdict
        dot_map = defaultdict(list)
        y, m = self._cal_year, self._cal_month
        month_first = _dt.date(y, m, 1)
        last_day = _cal.monthrange(y, m)[1]
        month_last = _dt.date(y, m, last_day)
        scan_end = month_last + _dt.timedelta(days=3)

        for t in self.store.tasks:
            comp = set(t.get("completed", []) or [])
            canc = set(t.get("cancelled", []) or [])
            for d, disp, is_done in self.store.iter_occurrences(t, month_first, scan_end):
                if disp.year != y or disp.month != m:
                    continue
                d_iso = d.isoformat()
                disp_iso = disp.isoformat()
                is_done = (d_iso in comp) or (disp_iso in comp)
                is_cancelled = (d_iso in canc) or (disp_iso in canc)

                if is_cancelled:
                    state = "cancelled"
                elif is_done:
                    state = "done"
                else:
                    state = "todo"

                dot_map[disp.day].append((state, t, d))

        cal = _cal.Calendar(firstweekday=0)
        for r, week in enumerate(cal.monthdayscalendar(y, m), start=2):
            for c, day in enumerate(week):
                cell = ttk.Frame(self._cal_wrap, padding=4, style="Card.TFrame")
                cell.grid(row=r, column=c, padx=2, pady=2, sticky="nsew")
                self._cal_wrap.grid_columnconfigure(c, weight=1, minsize=64)
                self._cal_wrap.grid_rowconfigure(r, weight=1, uniform="calrow", minsize=self._CAL_CELL_MINHEIGHT)


                if day == 0:
                    continue

                ddate = _dt.date(y, m, day)
                ttk.Label(cell, text=str(day)).pack(anchor="w")

                items = dot_map.get(day, [])
                if items:
                    pending_count = sum(1 for st, *_ in items if st == "todo")
                    gray_count    = sum(1 for st, *_ in items if st in ("done", "cancelled"))

                    # Row to hold our number-in-dot badges
                    badges_row = tk.Frame(cell)
                    badges_row.pack(anchor="w", pady=(2, 0))

                    def _make_badge(parent, count, fill, fg="#FFFFFF"):
                        cv = tk.Canvas(parent, width=20, height=20, highlightthickness=0, bd=0)
                        cv.create_oval(2, 2, 18, 18, fill=fill, outline="")
                        cv.create_text(10, 10, text=str(count), fill=fg, font=("TkDefaultFont", 9, "bold"))
                        cv.pack(side="left", padx=3)
                        return cv

                    # Green = to-do, Gray = done
                    if pending_count > 0:
                        _make_badge(badges_row, pending_count, "#22C55E")   # green
                    if gray_count > 0:
                        _make_badge(badges_row, gray_count, "#9CA3AF")      # gray

                    # Open the day dialog when the cell or badges are clicked
                    def _open_day(_e=None, date=ddate, pairs=items):
                        self._open_day_dialog(date, [(t, orig) for (_state, t, orig) in pairs])

                    cell.bind("<Button-1>", _open_day)
                    for w in badges_row.winfo_children():
                        w.bind("<Button-1>", _open_day)


    def _open_day_dialog(self, display_date: _dt.date, items):
        d = tk.Toplevel(self.app); d.title(display_date.isoformat()); d.resizable(False, False)
        frm = ttk.Frame(d, padding=12)
        frm.pack(fill="both", expand=True)
    
        if not items:
            ttk.Label(frm, text="No tasks on this date.").pack()
            ttk.Button(frm, text="Close", command=d.destroy).pack(pady=(8,0), anchor="e")
            d.grab_set(); self.app.wait_window(d); return
    
        # ✅ sort: submission first, then A→Z (client → type → title)
        today = _dt.date.today()
    
        def _client_of(t):
            return t.get("client_name") or self._client_name(t.get("client_idx")) or ""
    
        def _is_done(t, orig_date):
            comp = t.get("completed", []) or []
            s_actual = orig_date.isoformat()
            try:
                s_disp = display_date_for(t, orig_date).isoformat()
            except Exception:
                s_disp = s_actual
            return (s_actual in comp) or (s_disp in comp)
    
        def _day_sort_key(pair):
            t, orig_date = pair
            client_name = _client_of(t)
            is_done_now  = _is_done(t, orig_date)

            tags = calc_tags_for_occurrence(t, display_date, is_done_now, today)
            if not is_done_now and int(t.get("action_lead_days", 0) or 0) > 0:
                if "submission" not in tags:
                    tags = list(tags) + ["submission"]
            submission_first = 0 if (not is_done_now and "submission" in tags) else 1

            # Use negative ordinal so newer/future dates come first
            neg_date = -orig_date.toordinal()

            return (
                0 if not is_done_now else 1,  # pending before done
                submission_first,             # among pending: submission first
                neg_date,                     # NEW: future → past within group
                client_name.casefold(),
                (t.get("kind") or "").casefold(),
                (t.get("title") or "").casefold(),
            )
    
        items = sorted(items, key=_day_sort_key)
    
        for (t, orig_date) in items:
            idx, nm = self._task_client_ref(t)
            client = nm or self._client_name(idx) or ""
            row = ttk.Frame(frm); row.pack(fill="x", pady=2)

            comp = set(t.get("completed", []) or [])
            canc = set(t.get("cancelled", []) or [])
            disp_s = display_date_for(t, orig_date).isoformat()
            is_done = (orig_date.isoformat() in comp) or (disp_s in comp)
            is_cancelled = (orig_date.isoformat() in canc) or (disp_s in canc)

            v_done = tk.BooleanVar(value=is_done and not is_cancelled)
            v_cancel = tk.BooleanVar(value=is_cancelled)

            # Label with strikethrough when cancelled
            k = (t.get("kind") or "").strip().upper()
            kind_disp = (t.get("kind_other") or "").strip() if k == "OTHER" else (t.get("kind") or "")
            lbl = ttk.Label(row, text=f"{t.get('title','')} ({kind_disp}) — {client}  [actual: {orig_date.isoformat()}]")

            def _refresh_label():
                strike = getattr(self, "_strike_font", None)
                base   = getattr(self, "_base_font", None)
                grey   = getattr(self, "_grey_text", "#6B7280")
                done = v_done.get()
                cancelled = v_cancel.get()
                if strike and base:
                    if cancelled:
                        lbl.configure(font=strike, foreground=grey)
                    elif done:
                        lbl.configure(font=base, foreground=grey)
                    else:
                        lbl.configure(font=base, foreground="")
                else:
                    lbl.configure(foreground=(grey if (cancelled or done) else ""))

            def _flip_done(task=t, date_=orig_date, var=v_done, other=v_cancel):
                # If marking done, clear cancellation
                if var.get():
                    if other.get():
                        other.set(False)
                        self.store.toggle_cancel_for_date(task, date_)
                    # mark done
                    self.store.toggle_done_for_date(task, date_)
                else:
                    # unmark done
                    self.store.toggle_done_for_date(task, date_)
                _refresh_label()
                self._refresh_todo_feed(); self._draw_calendar()

            def _flip_cancel(task=t, date_=orig_date, var=v_cancel, other=v_done):
                # If cancelling, clear done
                if var.get():
                    if other.get():
                        other.set(False)
                        self.store.toggle_done_for_date(task, date_)
                    self.store.toggle_cancel_for_date(task, date_)
                else:
                    self.store.toggle_cancel_for_date(task, date_)
                _refresh_label()
                self._refresh_todo_feed(); self._draw_calendar()

            ttk.Checkbutton(row, text="Done", variable=v_done, command=_flip_done).pack(side=tk.LEFT, padx=(0,6))
            ttk.Checkbutton(row, text="Cancelled", variable=v_cancel, command=_flip_cancel).pack(side=tk.LEFT, padx=(0,10))
            lbl.pack(side=tk.LEFT)

            # initial paint + live updates
            _refresh_label()
            v_cancel.trace_add("write", lambda *_: _refresh_label())
            v_done.trace_add("write",   lambda *_: _refresh_label())
    
        ttk.Separator(frm).pack(fill="x", pady=8)
        ttk.Button(frm, text="Close", command=d.destroy).pack(anchor="e")
        d.grab_set(); self.app.wait_window(d)


    def _choose_month_year(self):
        d = tk.Toplevel(self.app)
        d.title("Pick Month / Year")
        d.resizable(False, False)
        frm = ttk.Frame(d, padding=12)
        frm.pack(fill="both", expand=True)

        ttk.Label(frm, text="Month").grid(row=0, column=0, sticky="w")
        months = list(_cal.month_name)[1:]
        v_month = tk.StringVar(value=_cal.month_name[self._cal_month])
        cb_month = ttk.Combobox(frm, textvariable=v_month, values=months, state="readonly", width=14)
        cb_month.grid(row=1, column=0, sticky="w", pady=(0,6))

        ttk.Label(frm, text="Year").grid(row=0, column=1, sticky="w", padx=(12,0))
        v_year = tk.IntVar(value=self._cal_year)
        sp_year = tk.Spinbox(frm, from_=1980, to=2100, textvariable=v_year, width=8)
        sp_year.grid(row=1, column=1, sticky="w", padx=(12,0), pady=(0,6))

        btns = ttk.Frame(frm)
        btns.grid(row=2, column=0, columnspan=2, sticky="e")
        ttk.Button(btns, text="Cancel", command=d.destroy).pack(side=tk.RIGHT, padx=(6,0))
        def _apply():
            try:
                month_idx = months.index(v_month.get()) + 1
                year_val = int(v_year.get())
            except Exception:
                d.destroy(); return
            self._cal_year, self._cal_month = year_val, month_idx
            self._draw_calendar(); d.destroy()
        ttk.Button(btns, text="Go", style="Accent.TButton", command=_apply).pack(side=tk.RIGHT)
        d.grab_set(); self.app.wait_window(d)

    # -------------- CRUD --------------
    def _add_task(self):
        r = self._task_dialog(title="Add Task", init={
            "recurrence": {"freq": "one-off"},
            "notify_days": 4,
            "method": "none",
            "action_lead_days": 0
        })
        if not r: return
        r.setdefault("id", str(uuid.uuid4()))
        self.store.tasks.append(r)
        self.store.save()
        self._refresh_todo_feed(); self._draw_calendar()

    def _delete_task(self):
        i_task = self._selected_task_index()
        if i_task is None: return
        if not messagebox.askyesno("Confirm", "Delete this task?"): return
        del self.store.tasks[i_task]
        self.store.save()
        self._refresh_todo_feed(); self._draw_calendar()
        
    def _edit_task(self):
        i_task, occ_date = self._selected_task_ref()
        if i_task is None:
            return

        cur = json.loads(json.dumps(self.store.tasks[i_task]))
        r = self._task_dialog(title="Edit Task", init=cur)
        if not r:
            return

        # If a recurring task is selected from the feed, preserve history by splitting
        rec = (cur.get("recurrence") or {})
        freq = (rec.get("freq") or "one-off").lower()

        if freq != "one-off" and occ_date:
            # Split so "past occurrences still show exactly as they were"
            self.store.split_recurring_task_from_date(i_task, r, occ_date)
        else:
            # One-off (or no occurrence context) → normal replace
            self.store.tasks[i_task] = r
            self.store.save()

        self._refresh_todo_feed()
        self._draw_calendar()


    def _selected_task_index(self):
        tv = getattr(self, "todo_tv", None)
        if tv and tv.winfo_exists():
            sel = tv.selection()
            if sel:
                iid = sel[0]
                if self._is_load_more_row(iid):
                    return None
                i_task, _ = self._todo_rows.get(iid, (None, None))
                return i_task
            focus = tv.focus()
            if focus:
                if self._is_load_more_row(focus):
                    return None
                i_task, _ = self._todo_rows.get(focus, (None, None))
                return i_task
        return None
    
    def _selected_task_ref(self):
        tv = getattr(self, "todo_tv", None)
        if tv and tv.winfo_exists():
            sel = tv.selection()
            if sel:
                iid = sel[0]
                if self._is_load_more_row(iid):
                    return (None, None)
                return self._todo_rows.get(iid, (None, None))
            focus = tv.focus()
            if focus:
                if self._is_load_more_row(focus):
                    return (None, None)
                return self._todo_rows.get(focus, (None, None))
        return (None, None)

    def _stop_recurring(self):
        i_task = self._selected_task_index()
        if i_task is None:
            return
        t = self.store.tasks[i_task]
        rec = (t.get("recurrence") or {})
        if (rec.get("freq") or "one-off") == "one-off":
            messagebox.showinfo("Stop Recurrence", "This task is not recurring.")
            return
        today = _dt.date.today().isoformat()
        t["end_on"] = today  # cap future occurrences; past remains
        # keep is_enabled = True so past still shows
        self.store.save()
        self._refresh_todo_feed()
        self._draw_calendar()

    def _pause_recurring(self):
        i_task = self._selected_task_index()
        if i_task is None:
            return
        t = self.store.tasks[i_task]
        rec = (t.get("recurrence") or {})
        if (rec.get("freq") or "one-off") == "one-off":
            messagebox.showinfo("Pause Recurrence", "This task is not recurring.")
            return
        if t.get("is_paused"):
            messagebox.showinfo("Pause Recurrence", "This recurring task is already paused.")
            return

        today = _dt.date.today()
        # Use the same logic as batch pause: start from the first to-do
        # after the most recent done/cancelled occurrence.
        pause_start = self.store.compute_pause_start_date(t, today=today) or today

        t["pause_from"] = pause_start.isoformat()
        # Clear any previous resume marker; this new pause period supersedes it
        t["resume_from"] = ""
        t["is_paused"] = True
        self.store.save()
        self._refresh_todo_feed()
        self._draw_calendar()


    def _resume_recurring(self):
        i_task = self._selected_task_index()
        if i_task is None:
            return
        t = self.store.tasks[i_task]
        rec = (t.get("recurrence") or {})
        if (rec.get("freq") or "one-off") == "one-off":
            messagebox.showinfo("Resume Recurrence", "This task is not recurring.")
            return
        if not t.get("is_paused"):
            messagebox.showinfo("Resume Recurrence", "This recurring task is not paused.")
            return
        today = _dt.date.today().isoformat()
        t["resume_from"] = today
        t["is_paused"] = False
        self.store.save()
        self._refresh_todo_feed()
        self._draw_calendar()


    # -------------- Task dialog (modernized layout) --------------
    def _task_dialog(self, title, init=None):
        init = init or {}
        d = tk.Toplevel(self.app); d.title(title); d.resizable(False, False)
        frm = ttk.Frame(d, padding=12)
        frm.pack(fill="both", expand=True)
        frm.columnconfigure(1, weight=1)

        _title_locked = {"value": False}

        v_kind = tk.StringVar(value=(init.get("kind","payroll") or "other").upper())
        v_kind_other = tk.StringVar(value=(init.get("kind_other") or "").strip())
        v_client_name = tk.StringVar(value= init.get("client_name") or (self._client_name(init.get("client_idx")) or ""))
        rec = init.get("recurrence", {"freq":"one-off"})

        _original_task_id   = init.get("id", "")
        _original_start_on  = init.get("start_on", "")
        _original_anchor    = rec.get("anchor_date", "")

        v_mode = tk.StringVar(value=("recurring" if rec.get("freq","one-off")!="one-off" else "one-off"))
        v_freq = tk.StringVar(value=rec.get("freq","one-off"))
        v_due  = tk.StringVar(value=init.get("due",""))
        v_title = tk.StringVar()
        v_notify = tk.IntVar(value=int(init.get("notify_days", 4)))
        v_method = tk.StringVar(value=init.get("method", "none"))
        v_action_lead = tk.IntVar(value=int(init.get("action_lead_days", 0)))

        default_dom  = 5 if rec.get("freq") == "semi-monthly" else 5
        default_dom2 = 20 if rec.get("freq") == "semi-monthly" else 20
        v_dom  = tk.IntVar(value=int(rec.get("dom", default_dom)))
        v_dom2 = tk.IntVar(value=int(rec.get("dom2", default_dom2)))
        v_anchor = tk.StringVar(value=rec.get("anchor_date",""))
        wk_val = rec.get("weekday", "")
        try:
            wk_display = WEEKDAY_NAMES[int(wk_val)] if wk_val != "" else ""
        except Exception:
            wk_display = ""
        v_weekday = tk.StringVar(value=wk_display)

        v_months = tk.StringVar(value=",".join(str(m) for m in (rec.get("months") or [])))

        def _current_auto_title():
            kind = (v_kind.get() or "").strip().upper()
            comp = (v_client_name.get() or "").strip().upper()
            if (v_mode.get() or "one-off") == "one-off":
                mmdd = ""
                s = (v_due.get() or "").strip()
                try:
                    d_ = _dt.date.fromisoformat(s)
                    mmdd = d_.strftime("%m-%d")
                except Exception:
                    pass
                suffix = f"({mmdd})" if mmdd else "(ONE-OFF)"
            else:
                suffix = f"({(v_freq.get() or '').strip().upper()})"
            base = " ".join(x for x in [kind, comp] if x)
            return f"{base} {suffix}".strip()

        def _maybe_set_auto_title(*_):
            if _title_locked["value"]:
                return
            v_title.set(_current_auto_title())

        def _ensure_freq_when_recurring():
            if (v_mode.get() == "recurring") and (v_freq.get() in ("", "one-off")):
                v_freq.set("monthly")

        def _trace_mode(*_):
            _ensure_due_if_one_off()
            _ensure_freq_when_recurring()
            _maybe_set_auto_title()

        def _ensure_due_if_one_off():
            if (v_mode.get() or "one-off") == "one-off":
                s = (v_due.get() or "").strip()
                if not s:
                    v_due.set(_dt.date.today().isoformat())

        _ensure_due_if_one_off()

        if init.get("title"):
            v_title.set(init["title"]); _title_locked["value"] = True
        else:
            v_title.set(_current_auto_title())

        for var in (v_kind, v_freq, v_client_name):
            var.trace_add("write", _maybe_set_auto_title)
        v_mode.trace_add("write", _trace_mode)
        v_due.trace_add("write", _trace_mode)

        # Title row (now spans and resizes nicely)
        ttk.Label(frm, text="Title").grid(row=0, column=0, sticky="w")
        title_entry = ttk.Entry(frm, textvariable=v_title, width=48)
        title_entry.grid(row=0, column=1, columnspan=3, sticky="we", padx=(6,0), pady=(0,6))
        def _on_title_key(_evt=None):
            if v_title.get() != _current_auto_title():
                _title_locked["value"] = True
        title_entry.bind("<KeyRelease>", _on_title_key)

        # Row: Type / Notify days (tasks always enabled and shown in lists)
        ttk.Label(frm, text="Type").grid(row=1, column=0, sticky="w", pady=(4,0))
        kind_combo = ttk.Combobox(frm, textvariable=v_kind, values=[
            "PAYROLL","BOOKKEEPING","PAYROLL TAX","SALES TAX","CALSAVERS","WORKERS COMP",
            "MEETING","CHILD CARE SUPPORT","INCOME TAX","BUSINESS TAX","STATEMENT OF INFORMATION",
            "DOCUMENT REQUEST","PROFIT AND LOSS","SIMPLE IRA","OTHER"
        ], width=22, state="readonly")
        kind_combo.grid(row=1, column=1, sticky="w", padx=(6,0), pady=(4,0))
        ttk.Label(frm, text="Notify days").grid(row=1, column=2, sticky="e", pady=(4,0))
        ttk.Entry(frm, textvariable=v_notify, width=6).grid(row=1, column=3, sticky="w", padx=(6,0), pady=(4,0))

        # Row: "Specify (if Other):" — visible only when Type is OTHER
        kind_other_lbl = ttk.Label(frm, text="Specify (if Other)")
        kind_other_lbl.grid(row=2, column=0, sticky="w", pady=(2,0))
        kind_other_entry = ttk.Entry(frm, textvariable=v_kind_other, width=32)
        kind_other_entry.grid(row=2, column=1, columnspan=2, sticky="w", padx=(6,0), pady=(2,0))

        def _toggle_kind_other(*_):
            is_other = (v_kind.get() or "").strip().upper() == "OTHER"
            if is_other:
                kind_other_lbl.grid(row=2, column=0, sticky="w", pady=(2,0))
                kind_other_entry.grid(row=2, column=1, columnspan=2, sticky="w", padx=(6,0), pady=(2,0))
            else:
                kind_other_lbl.grid_remove()
                kind_other_entry.grid_remove()
        v_kind.trace_add("write", _toggle_kind_other)
        _toggle_kind_other()

        # client (autocomplete)
        ttk.Label(frm, text="client").grid(row=3, column=0, sticky="w", pady=(6,0))

        items = getattr(self.app, "items", []) or []
        names = [(c.get("name") or "").strip() for c in items if isinstance(c, dict) and (c.get("name") or "").strip()]
        names.sort(key=lambda s: s.casefold())

        client_entry = ttk.Entry(frm, textvariable=v_client_name, width=48)
        client_entry.grid(row=3, column=1, columnspan=4, sticky="we", padx=(6,0), pady=(6,0))

        popup = AutocompletePopup(d, client_entry, on_choose=lambda txt: v_client_name.set(txt))

        def _client_matches(q: str) -> list[str]:
            q = (q or "").strip().casefold()
            if not q:
                return []
            # contains match; you can switch to startswith if you prefer
            out = [n for n in names if q in n.casefold()]
            return out[:20]

        def _on_client_change(*_):
            q = v_client_name.get()
            matches = _client_matches(q)
            if matches:
                popup.show(matches)
            else:
                popup.hide()

        # update on typing, pasting, programmatic set, etc.
        v_client_name.trace_add("write", lambda *_: _on_client_change())

        def _open_client_popup():
            matches = _client_matches(v_client_name.get())
            if matches:
                popup.show(matches)

        def _on_client_enter(e=None):
            # If popup is visible, choose highlighted item; otherwise keep default Enter behavior
            if popup.winfo_viewable():
                popup._choose()
                client_entry.icursor("end")
                return "break"
            return None

        def _on_client_escape(e=None):
            popup.hide()
            return "break"

        popup.bind_entry_arrows(client_entry, on_open=_open_client_popup)
        client_entry.bind("<Return>", _on_client_enter)
        client_entry.bind("<Escape>", _on_client_escape)

        # Ensure popup hides when dialog closes
        d.bind("<Destroy>", lambda _e: popup.destroy() if popup.winfo_exists() else None)


        ttk.Separator(frm).grid(row=4, column=0, columnspan=5, sticky="we", pady=10)

        # Mode + Method
        ttk.Label(frm, text="Task kind").grid(row=5, column=0, sticky="w")
        ttk.Combobox(frm, textvariable=v_mode, values=["one-off","recurring"], width=14, state="readonly").grid(row=5, column=1, sticky="w", padx=(6,12))
        ttk.Label(frm, text="Submission").grid(row=5, column=2, sticky="e")
        ttk.Combobox(frm, textvariable=v_method, values=["none","mail","direct_deposit"], width=18, state="readonly").grid(row=5, column=3, sticky="w", padx=(6,0))
        ttk.Label(frm, text="Lead days").grid(row=5, column=4, sticky="e")
        ttk.Entry(frm, textvariable=v_action_lead, width=6).grid(row=5, column=5, sticky="w", padx=(6,0))

        # Frequency (only for recurring)
        freq_row = ttk.Frame(frm)
        freq_row.grid(row=6, column=0, columnspan=6, sticky="w", pady=(6,0))
        ttk.Label(freq_row, text="Frequency").pack(side=tk.LEFT)
        ttk.Combobox(
            freq_row,
            textvariable=v_freq,
            values=["monthly","semi-monthly","weekly","biweekly","quarterly"],
            width=16,
            state="readonly"
        ).pack(side=tk.LEFT, padx=(6,0))

        # Dynamic area
        dyn = ttk.Frame(frm)
        dyn.grid(row=7, column=0, columnspan=6, sticky="we", pady=(8,0))
        for i in range(6): dyn.columnconfigure(i, weight=1)

        # One-off holder
        holder_one = ttk.Frame(dyn)
        ttk.Label(holder_one, text="Due date (YYYY-MM-DD)").grid(row=0, column=0, sticky="w")
        ttk.Entry(holder_one, textvariable=v_due, width=20).grid(row=0, column=1, sticky="w", padx=(6,0))

        # Recurring holders (only one visible at a time)
        holder_monthly = ttk.Frame(dyn)
        ttk.Label(holder_monthly, text="Day of month").grid(row=0, column=0, sticky="w")
        ttk.Entry(holder_monthly, textvariable=v_dom, width=6).grid(row=0, column=1, sticky="w", padx=(6,0))

        holder_semi = ttk.Frame(dyn)
        ttk.Label(holder_semi, text="Days of month (e.g., 5 & 20)").grid(row=0, column=0, sticky="w")
        ttk.Entry(holder_semi, textvariable=v_dom, width=6).grid(row=0, column=1, sticky="w", padx=(6,0))
        ttk.Entry(holder_semi, textvariable=v_dom2, width=6).grid(row=0, column=2, sticky="w", padx=(6,0))


        _wk_values = WEEKDAY_NAMES
        holder_weekly = ttk.Frame(dyn)
        ttk.Label(holder_weekly, text="Weekday").grid(row=0, column=0, sticky="w")
        ttk.Combobox(holder_weekly, textvariable=v_weekday, values=_wk_values, width=12, state="readonly").grid(row=0, column=1, sticky="w", padx=(6,12))
        ttk.Label(holder_weekly, text="Anchor date (optional, YYYY-MM-DD or YYYYMMDD)").grid(row=1, column=0, sticky="w")
        ttk.Entry(holder_weekly, textvariable=v_anchor, width=20).grid(row=1, column=1, sticky="w", padx=(6,0))

        holder_biweekly = ttk.Frame(dyn)
        ttk.Label(holder_biweekly, text="Weekday").grid(row=0, column=0, sticky="w")
        ttk.Combobox(holder_biweekly, textvariable=v_weekday, values=_wk_values, width=12, state="readonly").grid(row=0, column=1, sticky="w", padx=(6,12))
        ttk.Label(holder_biweekly, text="Anchor date (optional, YYYY-MM-DD or YYYYMMDD)").grid(row=1, column=0, sticky="w")
        ttk.Entry(holder_biweekly, textvariable=v_anchor, width=20).grid(row=1, column=1, sticky="w", padx=(6,0))

        holder_quarterly = ttk.Frame(dyn)
        ttk.Label(holder_quarterly, text="Day of month").grid(row=0, column=0, sticky="w")
        ttk.Entry(holder_quarterly, textvariable=v_dom, width=6).grid(row=0, column=1, sticky="w", padx=(6,0))
        ttk.Label(holder_quarterly, text="Quarter months (e.g., 1,4,7,10)").grid(row=1, column=0, sticky="w")
        ttk.Entry(holder_quarterly, textvariable=v_months, width=20).grid(row=1, column=1, sticky="w", padx=(6,0))

        def _render_dyn(*_):
            # Hide all first
            for w in (holder_one, holder_monthly, holder_semi, holder_weekly, holder_biweekly, holder_quarterly):
                w.grid_forget()

            if v_mode.get() == "one-off":
                holder_one.grid(row=0, column=0, sticky="w")
                try: freq_row.grid_remove()
                except Exception: pass
            else:
                try: freq_row.grid()  # show frequency when recurring
                except Exception: pass
                _ensure_freq_when_recurring()
                f = (v_freq.get() or "").lower()
                if f == "monthly":
                    holder_monthly.grid(row=0, column=0, sticky="w")
                elif f == "semi-monthly":
                    holder_semi.grid(row=0, column=0, sticky="w")
                elif f == "weekly":
                    holder_weekly.grid(row=0, column=0, sticky="w")
                elif f == "biweekly":
                    holder_biweekly.grid(row=0, column=0, sticky="w")
                elif f == "quarterly":
                    holder_quarterly.grid(row=0, column=0, sticky="w")

            _ensure_due_if_one_off()
            _maybe_set_auto_title()


        for var in (v_mode, v_freq):
            var.trace_add("write", lambda *_: _render_dyn())
        _render_dyn()


        out = {}

        def _parse_date_local(s):
            try:
                from vertex.models.tasks_model import _parse_date
            except ModuleNotFoundError:
                from models.tasks_model import _parse_date

            return _parse_date(s)


        def _normalize_date_str(s: str) -> str:
            d = _parse_date_local(s)
            return d.isoformat() if d else ""

        def _month_last_day_local(y, m):
            import calendar as _cal_
            return _cal_.monthrange(y, m)[1]

        def _ok():
            title_txt = v_title.get().strip()
            if not title_txt:
                messagebox.showerror("Validation", "Title is required"); return
            kind = (v_kind.get() or "other").strip().upper()
            kind_other = (v_kind_other.get() or "").strip() if kind == "OTHER" else ""
            client_name = v_client_name.get().strip() or None
            client_idx = next((i for i,c in enumerate(getattr(self.app, "items", [])) if c.get("name") == client_name), None)
            try:
                from utils.helpers import canonical_client_id, client_id_for_save
            except ModuleNotFoundError:
                from vertex.utils.helpers import canonical_client_id, client_id_for_save

            client_id = ""
            if isinstance(client_idx, int) and 0 <= client_idx < len(getattr(self.app, "items", []) or []):
                client_id = canonical_client_id(self.app.items[client_idx])

            opened_client_name = init.get("client_name") or (self._client_name(init.get("client_idx")) or "")
            client_id = client_id_for_save(
                client_name,
                client_id,
                opened_client_name,
                init.get("client_id", ""),
            )
            if client_name and not client_id:
                messagebox.showerror(
                    "Validation",
                    "Selected client has no EIN/SSN id; cannot save task ownership.",
                )
                return
            method = v_method.get(); action_lead = int(v_action_lead.get())
            if method in ("mail","direct_deposit"): action_lead = max(action_lead, 2)
            if v_mode.get() == "one-off":
                rec_ = {"freq": "one-off"}; due = v_due.get().strip()
            else:
                f = v_freq.get(); rec_ = {"freq": f}; due = ""
                if f == "monthly": rec_.update(dom=int(v_dom.get()))
                elif f == "semi-monthly": rec_.update(dom=int(v_dom.get()), dom2=int(v_dom2.get()))
                elif f in ("biweekly", "weekly"):
                    wds = (v_weekday.get() or "").strip()
                    raw_anchor = (v_anchor.get() or "").strip()

                    if raw_anchor:
                        parsed_anchor = _parse_date_local(raw_anchor)

                        if parsed_anchor is None:
                            messagebox.showerror(
                                "Validation",
                                "Invalid anchor date. Use YYYY-MM-DD or MMDDYY."
                            )
                            return

                        rec_["anchor_date"] = parsed_anchor.isoformat()

                    if wds:
                        idx = WD_NAME_TO_INT.get(wds)

                        if idx is not None:
                            rec_["weekday"] = idx

                    if "anchor_date" not in rec_ and "weekday" not in rec_:
                        messagebox.showerror(
                            "Validation",
                            "Select a weekday or enter an anchor date."
                        )
                        return

                elif f == "quarterly":
                    months = [int(x) for x in v_months.get().replace(" ", "").split(",") if x]
                    rec_.update(dom=int(v_dom.get()), months=months)

            start_on = _original_start_on or (init.get("start_on") or None)
            try:
                today = _dt.date.today()
                if (v_mode.get() or "one-off") != "one-off" and not _original_task_id and not start_on:
                    f = (rec_.get("freq") or "").lower()
                    if f == "monthly":
                        dom = int(v_dom.get())
                        y, m = today.year, today.month
                        dom = min(dom, _month_last_day_local(y, m))
                        if today.day > dom:
                            m = 1 if m == 12 else m + 1
                            y = y + 1 if m == 1 else y
                            dom = min(dom, _month_last_day_local(y, m))
                        start_on = _dt.date(y, m, dom).isoformat()
                    elif f == "semi-monthly":
                        d1, d2 = sorted((int(v_dom.get()), int(v_dom2.get())))
                        cands = []
                        for dd in (d1, d2):
                            dd = min(dd, _month_last_day_local(today.year, today.month))
                            if today.day <= dd:
                                cands.append(_dt.date(today.year, today.month, dd))
                        if not cands:
                            y = today.year + (today.month == 12)
                            m = 1 if today.month == 12 else today.month + 1
                            for dd in (d1, d2):
                                dd = min(dd, _month_last_day_local(y, m))
                                cands.append(_dt.date(y, m, dd))
                        start_on = min(cands).isoformat()
                    elif f in ("weekly","biweekly"):
                        wd_s = (v_weekday.get() or "").strip()
                        anc = _normalize_date_str((v_anchor.get() or "").strip())
                        if anc:
                            start_on = anc
                        elif wd_s:
                            idx = WD_NAME_TO_INT.get(wd_s)
                            if idx is not None:
                                offset = (idx - today.weekday()) % 7
                                start_on = (today + _dt.timedelta(days=offset)).isoformat()

                    elif f == "quarterly":
                        months = [int(x) for x in (v_months.get() or "").replace(" ", "").split(",") if x] or [1,4,7,10]
                        dom = int(v_dom.get())
                        y0, m0 = today.year, today.month
                        for step in range(0, 24):
                            y = y0 + (m0 - 1 + step) // 12
                            m = (m0 - 1 + step) % 12 + 1
                            if m in months:
                                dd = min(dom, _month_last_day_local(y, m))
                                cand = _dt.date(y, m, dd)
                                if cand >= today:
                                    start_on = cand.isoformat(); break
            except Exception:
                pass

            out.update({
                "id": init.get("id", str(uuid.uuid4())),
                "title": title_txt,
                "kind": kind,
                "kind_other": kind_other if kind == "OTHER" else "",
                "category": init.get("category", "other"),
                "client_idx": client_idx,
                "client_name": client_name,
                "client_id": client_id,
                "start_on": start_on or "",
                "recurrence": rec_,
                "due": due,
                "due_time": init.get("due_time", ""),
                "notify_days": int(v_notify.get()),
                "completed": init.get("completed", []),
                "is_enabled": True,
                # keep cancellation & pause related flags when editing
                "cancelled": init.get("cancelled", []),
                "end_on": init.get("end_on", ""),
                "is_paused": init.get("is_paused", False),
                "pause_from": init.get("pause_from", ""),
                "resume_from": init.get("resume_from", ""),
                "notes": init.get("notes", ""),
                "method": method,
                "action_lead_days": action_lead,
            })

            d.destroy()

        btns = ttk.Frame(frm)
        btns.grid(row=99, column=0, columnspan=6, sticky="e", pady=(12,0))
        ttk.Button(btns, text="Cancel", command=d.destroy).pack(side=tk.RIGHT, padx=(8,0))
        ttk.Button(btns, text="Save", style="Accent.TButton", command=_ok).pack(side=tk.RIGHT)
        d.grab_set(); self.app.wait_window(d)
        return out if out else None

    # -------------- helpers --------------
    def _client_name(self, idx):
        items = getattr(self.app, "items", [])
        if isinstance(idx, int) and 0 <= idx < len(items):
            return items[idx].get("name")
        return None
    
    def _task_client_ref(self, task: dict):
        """
        Backward compatible client reference for tasks:
          - Prefer client_idx/client_name
          - Fallback to company_idx/company_name
        Returns: (idx, name)
        """
        if not isinstance(task, dict):
            return (None, "")

        idx = task.get("client_idx", None)
        name = task.get("client_name", None)

        if idx is None:
            idx = task.get("company_idx", None)
        if not name:
            name = task.get("company_name", None)

        return (idx, (name or "").strip())

    def _summarize_clients_with_on_hold_tasks(self) -> list[dict]:
        """
        One row per client that has at least one work_item with status on_hold.
        Groups multiple held items by task_name (display label) and formats counts.

        Returns:
            list of {"client_idx": int, "client_name": str, "summary": str}
            sorted by client name (case-insensitive).
        """
        items = getattr(self.app, "items", []) or []
        per_idx: dict[int, dict[str, int]] = {}
        names: dict[int, str] = {}

        for i, c in enumerate(items):
            if not isinstance(c, dict):
                continue
            for wi in c.get("work_items") or []:
                if not isinstance(wi, dict):
                    continue
                if (wi.get("status") or "").strip().lower() != "on_hold":
                    continue
                tn = (wi.get("task_name") or "").strip()
                if not tn:
                    continue
                if i not in per_idx:
                    per_idx[i] = defaultdict(int)
                per_idx[i][tn] += 1
                names[i] = (c.get("name") or "").strip() or "(unnamed)"

        rows: list[dict] = []
        for idx in sorted(per_idx.keys(), key=lambda ix: names.get(ix, "").casefold()):
            counts = per_idx[idx]
            parts = [
                _format_on_hold_type_count(tn, cnt)
                for tn, cnt in sorted(counts.items(), key=lambda x: x[0].casefold())
            ]
            rows.append(
                {
                    "client_idx": idx,
                    "client_name": names[idx],
                    "summary": ", ".join(parts),
                }
            )
        return rows

    def _held_summary_open_client(self, event=None):
        """Double-click a compact held-task row to open that client's detail page."""
        tv = getattr(self, "held_tv", None)
        if not tv or not tv.winfo_exists():
            return
        if event is not None:
            row = tv.identify_row(event.y)
            if not row:
                return
            tv.selection_set(row)
            sel = (row,)
        else:
            sel = tv.selection()
        if not sel:
            return
        idx = (getattr(self, "held_client_idx_by_iid", {}) or {}).get(sel[0])
        n = len(getattr(self.app, "items", []) or [])
        if not isinstance(idx, int) or not (0 <= idx < n):
            return
        try:
            self.app.navigate("detail", idx, push=True)
        except Exception as e:
            LOG.exception("Open client from held summary: %s", e)
            try:
                self.app.navigate("detail", idx)
            except Exception:
                pass

    def _refresh_tracker_sidebar(self):
        """Rebuild the left-panel open tracker items summary."""
        body = getattr(self, "_tracker_sidebar_body", None)
        hdr = getattr(self, "_tracker_sidebar_hdr", None)
        if body is None or not body.winfo_exists():
            return
        try:
            from vertex.utils.client_tracker import count_open_tracker_items
        except ModuleNotFoundError:
            from utils.client_tracker import count_open_tracker_items

        for w in body.winfo_children():
            w.destroy()
        self._tracker_client_idx_by_iid = {}
        if getattr(self, "tracker_tv", None):
            self.tracker_tv = None

        items = getattr(self.app, "items", []) or []
        tracker_pending = []
        for i, c in enumerate(items):
            if not isinstance(c, dict):
                continue
            files, reminders, issues = count_open_tracker_items(c)
            total_open = files + reminders + issues
            if total_open > 0:
                tracker_pending.append(((c.get("name") or "").strip(), files, reminders, issues, i))

        tracker_pending.sort(key=lambda x: (-(x[1] + x[2] + x[3]), x[0].casefold()))
        total_tracker = sum(f + r + iss for _n, f, r, iss, _i in tracker_pending)
        if hdr and hdr.winfo_exists():
            hdr.config(text=f"Open Tracker Items: {total_tracker}")

        if not tracker_pending:
            ttk.Label(body, text="No open tracker items.", style="Subtle.TLabel").pack(anchor="w")
            return

        wrap = ttk.Frame(body)
        wrap.pack(fill="both", expand=False)
        cols = ("line",)
        self.tracker_tv = ttk.Treeview(
            wrap, columns=cols, show="headings", selectmode="browse", height=6, style="Modern.Treeview",
        )
        self.tracker_tv.heading("line", text="Client — tracker items")
        self.tracker_tv.column("line", width=220, anchor="w", stretch=False)
        for name, files, reminders, issues, cidx in tracker_pending[:20]:
            parts = []
            if files:
                parts.append(f"{files} missing/requested")
            if issues:
                parts.append(f"{issues} issue" + ("s" if issues != 1 else ""))
            if reminders:
                parts.append(f"{reminders} reminder" + ("s" if reminders != 1 else ""))
            line = f"{name} — {', '.join(parts) if parts else 'open items'}"
            iid = self.tracker_tv.insert("", "end", values=(line,))
            self._tracker_client_idx_by_iid[iid] = cidx
        self.tracker_tv.pack(side=tk.LEFT, fill="both", expand=True)
        ys = ttk.Scrollbar(wrap, orient="vertical", command=self.tracker_tv.yview)
        self.tracker_tv.configure(yscrollcommand=ys.set)
        ys.pack(side=tk.RIGHT, fill="y")
        self.tracker_tv.bind("<Double-1>", self._tracker_summary_open_client)
        if len(tracker_pending) > 20:
            ttk.Label(body, text=f"(+{len(tracker_pending) - 20} more)", style="Subtle.TLabel").pack(anchor="w")
        ttk.Label(body, text="Double-click to open client.", style="Subtle.TLabel").pack(anchor="w", pady=(4, 0))

    def _tracker_summary_open_client(self, event=None):
        tv = getattr(self, "tracker_tv", None)
        if not tv or not tv.winfo_exists():
            return
        if event is not None:
            row = tv.identify_row(event.y)
            if not row:
                return
            tv.selection_set(row)
            sel = (row,)
        else:
            sel = tv.selection()
        if not sel:
            return
        idx = (getattr(self, "_tracker_client_idx_by_iid", {}) or {}).get(sel[0])
        n = len(getattr(self.app, "items", []) or [])
        if not isinstance(idx, int) or not (0 <= idx < n):
            return
        try:
            self.app.navigate("detail", (idx, "Tracker"), push=True)
        except Exception as e:
            LOG.exception("Open client from tracker summary: %s", e)
            try:
                self.app.navigate("detail", idx, push=True)
            except Exception:
                pass

    def _count_unchecked_logs_for_client(self, client: dict) -> int:
        """
        Best-effort counter for 'unchecked logs' across a few common shapes.

        Supports:
        - client["logs"] = [{"checked": bool}, {"done": bool}, {"is_done": bool}, ...]
        - client["logs"] = {"items": [...]}
        - client["checklist_logs"] / ["log_items"] / ["activity_logs"] etc.
        """
        if not isinstance(client, dict):
            return 0

        # Try several likely keys
        candidates = []
        for k in ("logs", "checklist_logs", "log_items", "activity_logs", "log"):
            v = client.get(k)
            if v is None:
                continue
            candidates.append(v)

        # Normalize into a single list of dicts
        items = []
        for v in candidates:
            if isinstance(v, list):
                items.extend(v)
            elif isinstance(v, dict):
                # sometimes wrapped as {"items":[...]} or {"logs":[...]}
                for kk in ("items", "logs", "rows"):
                    inner = v.get(kk)
                    if isinstance(inner, list):
                        items.extend(inner)

        # Count unchecked
        unchecked = 0
        for it in items:
            if not isinstance(it, dict):
                continue
            # Memo logs are lightweight notes and not part of actionable unchecked-log workflow.
            if str(it.get("log_type", "") or "").strip().lower() == "memo":
                continue

            # Common "checked" flags
            checked_val = it.get("checked", None)
            done_val = it.get("done", None)
            is_done_val = it.get("is_done", None)
            is_checked_val = it.get("is_checked", None)

            # Pick the first flag that exists; default unchecked if none exist
            if checked_val is not None:
                checked = bool(checked_val)
            elif is_checked_val is not None:
                checked = bool(is_checked_val)
            elif done_val is not None:
                checked = bool(done_val)
            elif is_done_val is not None:
                checked = bool(is_done_val)
            else:
                checked = False

            if not checked:
                unchecked += 1

        return unchecked

    def _count_unchecked_memos_for_client(self, client: dict) -> int:
        """
        Count memo log entries that are still unchecked (not toggled done).
        Only considers client['logs'] with log_type memo (or missing log_type for legacy).
        """
        if not isinstance(client, dict):
            return 0
        logs = client.get("logs") or []
        if not isinstance(logs, list):
            return 0
        unchecked = 0
        for it in logs:
            if not isinstance(it, dict):
                continue
            lt = str(it.get("log_type", "") or "").strip().lower()
            if lt not in ("memo", ""):
                continue
            checked_val = it.get("checked", None)
            done_val = it.get("done", None)
            is_done_val = it.get("is_done", None)
            is_checked_val = it.get("is_checked", None)
            if checked_val is not None:
                checked = bool(checked_val)
            elif is_checked_val is not None:
                checked = bool(is_checked_val)
            elif done_val is not None:
                checked = bool(done_val)
            elif is_done_val is not None:
                checked = bool(is_done_val)
            else:
                checked = False
            if not checked:
                unchecked += 1
        return unchecked

    def _shift_month(self, delta):
        y, m = self._cal_year, self._cal_month
        m = m + delta
        y = y + (m-1)//12
        m = (m-1)%12 + 1
        self._cal_year, self._cal_month = y, m
        self._draw_calendar()

            
    def _stripe_and_merge(self, tv: ttk.Treeview) -> None:
        # Merge zebra striping tags with our semantic tags so colors persist
        for iid in tv.get_children(""):
            if self._is_load_more_row(iid):
                continue
            semantic = list(self._row_tags.get(iid, ()))
            current = list(tv.item(iid, "tags") or ())
            # keep any stripe tags but ensure semantic tags remain
            merged = [t for t in current if t not in semantic] + semantic
            # priority: submission > due (these go last so their backgrounds win)
            for prio in ("submission", "due"):
                if prio in merged:
                    merged = [t for t in merged if t != prio] + [prio]
            tv.item(iid, tags=tuple(merged))

    def _todo_show_context_menu(self, event):
        tv = self.todo_tv
        row = tv.identify_row(event.y)
        if not row:
            return "break"

        # ensure selection follows cursor
        tv.selection_set(row)

        if self._is_load_more_row(row):
            return "break"
        i_task, date_obj = self._todo_rows.get(row, (None, None))
        if i_task is None or date_obj is None:
            return "break"

        # (Re)build menu each time to keep it simple
        import tkinter as tk
        if self._todo_ctx is None:
            self._todo_ctx = tk.Menu(tv, tearoff=0)
        else:
            self._todo_ctx.delete(0, "end")

        self._todo_ctx.add_command(
            label="Done",
            command=lambda: self._set_row_state(i_task, date_obj, "done"),
        )
        self._todo_ctx.add_command(
            label="To-do",
            command=lambda: self._set_row_state(i_task, date_obj, "todo"),
        )
        self._todo_ctx.add_command(
            label="Cancel",
            command=lambda: self._set_row_state(i_task, date_obj, "cancel"),
        )

        try:
            self._todo_ctx.tk_popup(event.x_root, event.y_root)
        finally:
            self._todo_ctx.grab_release()

        return "break"

    def _set_row_state(self, i_task, date_obj, state):
        task = self.store.tasks[i_task]
        self.store.set_state_for_date(task, date_obj, state)
        # redraw both list + calendar so strikethrough/markers stay in sync
        self._refresh_todo_feed()
        self._draw_calendar()