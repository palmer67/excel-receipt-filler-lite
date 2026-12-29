from __future__ import annotations

import tkinter as tk
import logging

from .theme import ACCENT, BORDER, INPUT_BG, MUTED, PANEL_RAISED, TEXT, TEXT_STRONG, apply_dark_titlebar
from .ui_kit import Button, Entry


DIALOG_BG = PANEL_RAISED
DIALOG_TEXT = TEXT


def _parent_or_default(parent):
    return parent if parent is not None else tk._default_root


def _center(window: tk.Toplevel, parent) -> None:
    window.update_idletasks()
    if parent is not None:
        parent.update_idletasks()
        x = parent.winfo_rootx() + max(0, (parent.winfo_width() - window.winfo_width()) // 2)
        y = parent.winfo_rooty() + max(0, (parent.winfo_height() - window.winfo_height()) // 2)
    else:
        x = max(0, (window.winfo_screenwidth() - window.winfo_width()) // 2)
        y = max(0, (window.winfo_screenheight() - window.winfo_height()) // 2)
    window.geometry(f"+{x}+{y}")


def _base(title: str, parent, width: int = 460) -> tuple[tk.Toplevel, tk.Frame, tk.Frame]:
    parent = _parent_or_default(parent)
    window = tk.Toplevel(parent)
    window.title(title)
    window.configure(bg=DIALOG_BG)
    window.transient(parent)
    window.resizable(False, False)
    window.minsize(width, 100)
    outer = tk.Frame(window, bg=DIALOG_BG, highlightbackground=BORDER, highlightthickness=1)
    outer.pack(fill="both", expand=True)
    body = tk.Frame(outer, bg=DIALOG_BG)
    body.pack(fill="both", expand=True, padx=18, pady=(32, 30))
    window.update_idletasks()
    apply_dark_titlebar(window)
    return window, outer, body


def _actions(body: tk.Frame) -> tk.Frame:
    frame = tk.Frame(body, bg=DIALOG_BG)
    frame.pack(fill="x", pady=(18, 0))
    return frame


def _finish(window: tk.Toplevel, value):
    window._dialog_value = value
    window.destroy()


def _wait_modal(window: tk.Toplevel, parent, focus=None):
    window.update_idletasks()
    width = max(window.winfo_reqwidth(), window.minsize()[0])
    height = max(window.winfo_reqheight(), 100)
    screen_height = window.winfo_screenheight()
    height = min(height, max(100, screen_height - 80))
    window.geometry(f"{width}x{height}")
    _center(window, parent)
    window.update_idletasks()
    if window.winfo_height() < 60:
        logging.warning("Dialog %r remained below 60px high; skipping grab_set", window.title())
    else:
        window.grab_set()
    if focus is not None:
        focus.focus_set()
    window.wait_window()


def _message(title: str, message: str, parent=None, kind: str = "primary") -> str:
    window, outer, body = _base(title, parent)
    tk.Label(body, text=message, bg=DIALOG_BG, fg=DIALOG_TEXT,
             justify="left", anchor="w", wraplength=420,
             font=("Microsoft YaHei UI", 10)).pack(fill="x")
    actions = _actions(body)
    Button(actions, text="确定", command=lambda: _finish(window, "ok"), kind=kind,
           bg=DIALOG_BG, height=30).pack(side="right")
    window.bind("<Return>", lambda event: _finish(window, "ok"))
    window.bind("<Escape>", lambda event: _finish(window, None))
    window.protocol("WM_DELETE_WINDOW", lambda: _finish(window, None))
    _wait_modal(window, _parent_or_default(parent))
    return getattr(window, "_dialog_value", None)


def show_error(title: str, message: str, parent=None):
    return _message(title, message, parent, "danger")


def show_info(title: str, message: str, parent=None):
    return _message(title, message, parent, "primary")


def show_warning(title: str, message: str, parent=None):
    return _message(title, message, parent, "warning")


def ask_yes_no(title: str, message: str, parent=None, confirm_text: str = "继续",
               cancel_text: str = "取消") -> bool:
    window, outer, body = _base(title, parent)
    tk.Label(body, text=message, bg=DIALOG_BG, fg=DIALOG_TEXT,
             justify="left", anchor="w", wraplength=440,
             font=("Microsoft YaHei UI", 10)).pack(fill="x")
    actions = _actions(body)
    Button(actions, text=cancel_text, command=lambda: _finish(window, False), kind="secondary",
           bg=DIALOG_BG, height=30).pack(side="right", padx=(8, 0))
    Button(actions, text=confirm_text, command=lambda: _finish(window, True), kind="primary",
           bg=DIALOG_BG, height=30).pack(side="right")
    window.bind("<Return>", lambda event: _finish(window, True))
    window.bind("<Escape>", lambda event: _finish(window, False))
    window.protocol("WM_DELETE_WINDOW", lambda: _finish(window, False))
    _wait_modal(window, _parent_or_default(parent))
    return bool(getattr(window, "_dialog_value", False))


def ask_text(title: str, prompt: str, initialvalue: str = "", parent=None):
    window, outer, body = _base(title, parent)
    tk.Label(body, text=prompt, bg=DIALOG_BG, fg=DIALOG_TEXT,
             justify="left", anchor="w", wraplength=420,
             font=("Microsoft YaHei UI", 10)).pack(fill="x", pady=(0, 8))
    value = tk.StringVar(value=initialvalue or "")
    entry = Entry(body, textvariable=value, width=38, bg=DIALOG_BG, radius=6)
    entry.pack(fill="x")
    actions = _actions(body)
    Button(actions, text="取消", command=lambda: _finish(window, None), kind="secondary",
           bg=DIALOG_BG, height=30).pack(side="right", padx=(8, 0))
    Button(actions, text="确定", command=lambda: _finish(window, value.get()), kind="primary",
           bg=DIALOG_BG, height=30).pack(side="right")
    window.bind("<Return>", lambda event: _finish(window, value.get()))
    window.bind("<Escape>", lambda event: _finish(window, None))
    window.protocol("WM_DELETE_WINDOW", lambda: _finish(window, None))
    entry.selection_range(0, "end")
    _wait_modal(window, _parent_or_default(parent), entry)
    return getattr(window, "_dialog_value", None)


def ask_integer(title: str, prompt: str, initialvalue=None, minvalue=None, maxvalue=None, parent=None):
    while True:
        value = ask_text(title, prompt, "" if initialvalue is None else str(initialvalue), parent)
        if value is None:
            return None
        try:
            number = int(value.strip())
        except ValueError:
            show_warning(title, "请输入整数。", parent)
            continue
        if minvalue is not None and number < minvalue or maxvalue is not None and number > maxvalue:
            show_warning(title, f"请输入 {minvalue} 到 {maxvalue} 之间的整数。", parent)
            continue
        return number


def ask_float(title: str, prompt: str, initialvalue=None, minvalue=None, maxvalue=None, parent=None):
    while True:
        value = ask_text(title, prompt, "" if initialvalue is None else str(initialvalue), parent)
        if value is None:
            return None
        try:
            number = float(value.strip())
        except ValueError:
            show_warning(title, "请输入数字。", parent)
            continue
        if minvalue is not None and number < minvalue or maxvalue is not None and number > maxvalue:
            show_warning(title, f"请输入 {minvalue} 到 {maxvalue} 之间的数字。", parent)
            continue
        return number
