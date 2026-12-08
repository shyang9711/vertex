"""Password prompts for the encrypted Vertex database."""

from __future__ import annotations

import tkinter as tk
from tkinter import ttk, messagebox
from typing import NamedTuple

try:
    from vertex.utils.db_crypto import (
        MIN_PASSWORD_LEN,
        SqlcipherUnavailableError,
        current_key,
        encrypt_plaintext_file,
        is_plaintext_sqlite,
        keyring_get,
        remember_key,
        set_session_key,
        try_unlock_from_keyring,
        verify_open,
    )
except ModuleNotFoundError:
    from utils.db_crypto import (
        MIN_PASSWORD_LEN,
        SqlcipherUnavailableError,
        current_key,
        encrypt_plaintext_file,
        is_plaintext_sqlite,
        keyring_get,
        remember_key,
        set_session_key,
        try_unlock_from_keyring,
        verify_open,
    )


class PasswordResult(NamedTuple):
    password: str
    remember: bool


def _db_path():
    try:
        from vertex.utils.sql_store import db_path
    except ModuleNotFoundError:
        from utils.sql_store import db_path
    return db_path()


def _center(win: tk.Toplevel, parent) -> None:
    try:
        win.update_idletasks()
        pw = win.winfo_width()
        ph = win.winfo_height()
        if parent is not None:
            x = parent.winfo_rootx() + max(0, (parent.winfo_width() - pw) // 2)
            y = parent.winfo_rooty() + max(0, (parent.winfo_height() - ph) // 2)
        else:
            x = (win.winfo_screenwidth() - pw) // 2
            y = (win.winfo_screenheight() - ph) // 2
        win.geometry(f"+{x}+{y}")
    except Exception:
        pass

def verify_sensitive_operation(
    parent,
    *,
    operation: str = "Export data",
) -> bool:
    from tkinter import simpledialog

    try:
        path = _db_path()

        if not path.is_file():
            messagebox.showerror(
                operation,
                "An encrypted database is required.",
                parent=parent,
            )
            return False

        if is_plaintext_sqlite(path):
            messagebox.showerror(
                operation,
                "Unencrypted databases are not permitted.",
                parent=parent,
            )
            return False

    except Exception:
        messagebox.showerror(
            operation,
            "Unable to verify database security.",
            parent=parent,
        )
        return False

    for attempt in range(3):
        password = simpledialog.askstring(
            operation,
            "Enter your current database password:",
            show="*",
            parent=parent,
        )

        if password is None:
            return False

        try:
            verified = bool(verify_open(path, password))
        except Exception:
            verified = False
        finally:
            del password

        if verified:
            return True

        remaining = 2 - attempt

        messagebox.showerror(
            operation,
            f"Incorrect password.\n"
            f"Remaining attempts: {remaining}",
            parent=parent,
        )

    return False

class _PasswordDialog(tk.Toplevel):
    def __init__(
        self,
        master,
        *,
        title: str,
        message: str,
        confirm: bool,
        old_password: bool = False,
    ):
        super().__init__(master)
        self.title(title)
        self.resizable(False, False)
        self.result: PasswordResult | None = None
        self._need_confirm = confirm
        self._need_old = old_password
        self.old_value = ""

        frm = ttk.Frame(self, padding=16)
        frm.grid(row=0, column=0, sticky="nsew")
        frm.columnconfigure(1, weight=1)

        ttk.Label(frm, text=message, wraplength=420, justify="left").grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 12)
        )

        row = 1
        self._old = None
        if old_password:
            ttk.Label(frm, text="Current password").grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
            self._old = ttk.Entry(frm, width=36, show="*")
            self._old.grid(row=row, column=1, sticky="ew", pady=4)
            row += 1

        ttk.Label(frm, text="Password" if not confirm else "New password").grid(
            row=row, column=0, sticky="w", padx=(0, 8), pady=4
        )
        self._pw = ttk.Entry(frm, width=36, show="*")
        self._pw.grid(row=row, column=1, sticky="ew", pady=4)
        row += 1

        self._pw2 = None
        if confirm:
            ttk.Label(frm, text="Confirm").grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
            self._pw2 = ttk.Entry(frm, width=36, show="*")
            self._pw2.grid(row=row, column=1, sticky="ew", pady=4)
            row += 1

        self._remember = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            frm,
            text="Remember password on this PC",
            variable=self._remember,
        ).grid(row=row, column=0, columnspan=2, sticky="w", pady=(8, 4))
        row += 1

        ttk.Label(
            frm,
            text=f"Use at least {MIN_PASSWORD_LEN} characters. "
            "Anyone with this password can open a copy of the database file.",
            wraplength=420,
            justify="left",
        ).grid(row=row, column=0, columnspan=2, sticky="w", pady=(0, 12))
        row += 1

        btns = ttk.Frame(frm)
        btns.grid(row=row, column=0, columnspan=2, sticky="e")
        ttk.Button(btns, text="Cancel", command=self._cancel).pack(side=tk.RIGHT, padx=(8, 0))
        ttk.Button(btns, text="OK", command=self._ok).pack(side=tk.RIGHT)

        self.protocol("WM_DELETE_WINDOW", self._cancel)
        self.bind("<Return>", lambda _e: self._ok())
        self.bind("<Escape>", lambda _e: self._cancel())
        self.transient(master)
        _center(self, master)
        self.after(50, (self._old or self._pw).focus_set)
        self.grab_set()

    def _cancel(self) -> None:
        self.result = None
        self.destroy()

    def _ok(self) -> None:
        if self._need_old:
            self.old_value = (self._old.get() if self._old else "") or ""
            if not self.old_value:
                messagebox.showerror("Database password", "Enter the current password.", parent=self)
                return
        pw = (self._pw.get() or "").strip()
        if len(pw) < MIN_PASSWORD_LEN:
            messagebox.showerror(
                "Database password",
                f"Password must be at least {MIN_PASSWORD_LEN} characters.",
                parent=self,
            )
            return
        if self._need_confirm:
            pw2 = (self._pw2.get() if self._pw2 else "") or ""
            if pw != pw2.strip():
                messagebox.showerror("Database password", "Passwords do not match.", parent=self)
                return
        self.result = PasswordResult(password=pw, remember=bool(self._remember.get()))
        self.destroy()


def prompt_unlock_password(parent, message: str) -> PasswordResult | None:
    dlg = _PasswordDialog(parent, title="Unlock database", message=message, confirm=False)
    parent.wait_window(dlg)
    return dlg.result


def prompt_set_password(parent, message: str, *, title: str = "Encrypt database") -> PasswordResult | None:
    dlg = _PasswordDialog(parent, title=title, message=message, confirm=True)
    parent.wait_window(dlg)
    return dlg.result


def prompt_change_password(parent) -> tuple[str, PasswordResult] | None:
    dlg = _PasswordDialog(
        parent,
        title="Change database password",
        message="Choose a new password for vertex.db. Existing backups encrypted "
        "with the old password will be replaced.",
        confirm=True,
        old_password=True,
    )
    parent.wait_window(dlg)
    if dlg.result is None:
        return None
    return dlg.old_value, dlg.result


def _purge_plaintext_leftovers() -> None:
    try:
        try:
            from vertex.utils.sql_store import purge_plaintext_backups
        except ModuleNotFoundError:
            from utils.sql_store import purge_plaintext_backups
        purge_plaintext_backups()
    except Exception:
        pass


def unlock_or_encrypt_database(parent) -> bool:
    """
    Require a valid encrypted database before starting Vertex.

    Missing database:
        Create a new encrypted database if no legacy data exists.

    Plaintext database:
        Require encryption before proceeding.

    Existing encrypted database:
        Verify the password and database schema.

    Corrupted or unavailable database:
        Stop startup.
    """

    try:
        from vertex.utils import sql_store
        from vertex.utils import io
    except ModuleNotFoundError:
        from utils import sql_store
        from utils import io

    try:
        from sqlcipher3 import dbapi2 as sqlite
    except Exception:
        messagebox.showerror(
            "Database Security",
            "SQLCipher is required to run Vertex.",
            parent=parent,
        )
        return False

    try:
        path = sql_store.db_path()

        # First-time installation.
        if not path.exists():

            legacy_files = [
                io.DATA_FILE,
                io.ACCOUNT_MANAGERS_FILE,
                io.TASKS_FILE,
                io.MONTHLY_STATE_FILE,
            ]

            has_legacy_data = any(
                p.exists() for p in legacy_files
            )

            has_legacy_data = (
                has_legacy_data
                or any(io.MATCH_RULES_DIR.glob("*.json"))
                or any(io.DATA_ROOT.rglob("backups/*.json"))
                or any(io.DATA_ROOT.rglob("vertex_*.db"))
            )

            if has_legacy_data:
                messagebox.showwarning(
                    "Database Migration Required",
                    "Existing data or backups were detected.\n\n"
                    "Complete a verified database migration "
                    "or recovery before starting Vertex.",
                    parent=parent,
                )
                return False

            result = prompt_set_password(
                parent,
                "Create a password for the new encrypted database.",
                title="Initialize Vertex Database",
            )

            if result is None:
                return False

            set_session_key(result.password)

            sql_store.ensure_schema()

            if not verify_open(path, result.password):
                raise RuntimeError(
                    "New database encryption verification failed."
                )

            if not sql_store.sql_db_ready():
                raise RuntimeError(
                    "Database initialization failed."
                )

            remember_key(
                result.password,
                result.remember,
            )

            return True

        # Never automatically replace a damaged database.
        if not path.is_file() or path.stat().st_size < 64:
            raise RuntimeError(
                "The existing database is invalid or incomplete. "
                "Database recovery is required."
            )

        # Explicit conversion of an existing plaintext database.
        if is_plaintext_sqlite(path):

            result = prompt_set_password(
                parent,
                "The existing database is not encrypted.\n\n"
                "Set a password to encrypt it.",
                title="Encrypt Existing Database",
            )

            if result is None:
                return False

            encrypt_plaintext_file(
                path,
                result.password,
            )

            if not verify_open(path, result.password):
                raise RuntimeError(
                    "Database encryption verification failed."
                )

            set_session_key(result.password)

            if not sql_store.sql_db_ready():
                raise RuntimeError(
                    "Encrypted database schema could not be verified."
                )

            remember_key(
                result.password,
                result.remember,
            )

            return True

        # Existing encrypted database.
        if try_unlock_from_keyring(path):

            key = current_key()

            if (
                key
                and verify_open(path, key)
                and sql_store.sql_db_ready()
            ):
                return True

            set_session_key(None)

        while True:

            result = prompt_unlock_password(
                parent,
                "Enter the password for the encrypted database.",
            )

            if result is None:
                return False

            if not verify_open(path, result.password):
                messagebox.showerror(
                    "Unlock Database",
                    "Incorrect password or unreadable database.",
                    parent=parent,
                )
                continue

            set_session_key(result.password)

            if not sql_store.sql_db_ready():
                raise RuntimeError(
                    "The database schema could not be verified."
                )

            remember_key(
                result.password,
                result.remember,
            )

            return True

    except Exception as exc:

        set_session_key(None)

        messagebox.showerror(
            "Database Initialization Failed",
            "Vertex cannot safely open its encrypted database.\n\n"
            "No plaintext fallback is permitted.\n\n"
            f"{type(exc).__name__}",
            parent=parent,
        )

        return False


def ensure_password_for_new_database(parent) -> bool:
    """Prompt for a password if this session does not already have one."""
    if current_key():
        return True
    remembered = keyring_get()
    if remembered:
        set_session_key(remembered)
        return True
    result = prompt_set_password(
        parent,
        "Set a password for the new encrypted database (data/vertex.db).\n\n"
        "JSON files will be copied in once, then removed from the data folder.",
        title="Create encrypted database",
    )
    if result is None:
        return False
    set_session_key(result.password)
    remember_key(result.password, result.remember)
    return True


def change_database_password(parent) -> bool:
    try:
        from vertex.utils.sql_store import change_db_password, sql_db_ready
    except ModuleNotFoundError:
        from utils.sql_store import change_db_password, sql_db_ready

    if not sql_db_ready():
        messagebox.showinfo(
            "Change database password",
            "There is no encrypted database yet.\n\nUse File → Migrate to SQL first.",
            parent=parent,
        )
        return False

    pair = prompt_change_password(parent)
    if pair is None:
        return False
    old, result = pair
    try:
        change_db_password(old, result.password)
    except SqlcipherUnavailableError as e:
        messagebox.showerror("Change database password", str(e), parent=parent)
        return False
    except Exception as e:
        messagebox.showerror(
            "Change database password",
            f"Could not change the password:\n{e}",
            parent=parent,
        )
        return False
    remember_key(result.password, result.remember)
    messagebox.showinfo(
        "Change database password",
        "The database password was changed.",
        parent=parent,
    )
    return True
