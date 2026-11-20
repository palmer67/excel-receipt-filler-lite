from __future__ import annotations

import ctypes
import tkinter as tk
from tkinter import ttk


WINDOW_BG = "#0A0B0D"
FOOTER_BG = "#0A0B0D"
PANEL_BG = "#121418"
PANEL_RAISED = "#16191E"
HEADER_BG = "#0A0B0D"
HOVER_BG = "#171A1F"
SELECT_BG = "#152724"
INPUT_BG = "#15171B"
BORDER = "#1C2026"
BORDER_SOFT = "#262B32"
DIVIDER = "#15181D"
TEXT = "#E9EAEC"
TEXT_STRONG = "#F4F6F8"
MUTED = "#7D838C"
WEAK = "#565C64"
ACCENT = "#5EEAD4"
ACCENT_PRESSED = "#3FCFB8"
ACCENT_TEXT = "#04231D"
ACCENT_DIM = "#2A4A45"
SUCCESS_TEXT = "#6EE7B7"
SUCCESS_BG = "#12332B"
WARNING_TEXT = "#F0B45A"
WARNING_BG = "#33270F"
DANGER_TEXT = "#F09595"
DANGER_BG = "#3A1A1A"
SCROLLBAR_TRACK = "#0E1013"
SCROLLBAR_THUMB = "#22262C"
PROGRESS_TROUGH = "#1C2026"

HIGHLIGHT_TOP = "#252A31"
SHADOW_BOTTOM = "#0B0D10"

RADIUS_CARD = 12
RADIUS_CONTROL = 8
RADIUS_CHIP = 6
HEIGHT_CONTROL = 32
ROW_HEIGHT = 36
GAP = 8

FONT_FAMILY = "Microsoft YaHei UI"
BODY_FONT = (FONT_FAMILY, 10)
HEADING_FONT = (FONT_FAMILY, 9)
TITLE_FONT = (FONT_FAMILY, 12)


def apply_theme(root: tk.Misc) -> ttk.Style:
    """Apply the shared dark ttk palette and return the configured style."""
    root.configure(background=WINDOW_BG)
    root.option_add("*TCombobox*Listbox.background", PANEL_BG)
    root.option_add("*TCombobox*Listbox.foreground", TEXT)
    root.option_add("*TCombobox*Listbox.selectBackground", SELECT_BG)
    root.option_add("*TCombobox*Listbox.selectForeground", TEXT)

    style = ttk.Style(root)
    style.theme_use("clam")
    style.configure(".", background=WINDOW_BG, foreground=TEXT, font=BODY_FONT)
    style.configure("TFrame", background=WINDOW_BG)
    style.configure("TLabel", background=WINDOW_BG, foreground=TEXT, font=BODY_FONT)
    style.configure("TButton", background=INPUT_BG, foreground=TEXT, bordercolor=BORDER,
                    lightcolor=BORDER, darkcolor=BORDER, relief="flat",
                    padding=(10, 6), font=BODY_FONT)
    style.map("TButton", background=[("active", HOVER_BG), ("pressed", SELECT_BG)],
              foreground=[("disabled", WEAK)])
    style.configure("Primary.TButton", background=ACCENT, foreground=ACCENT_TEXT,
                    bordercolor=ACCENT, lightcolor=ACCENT, darkcolor=ACCENT,
                    relief="flat", font=(FONT_FAMILY, 10, "bold"), padding=(12, 8))
    style.map("Primary.TButton", background=[("active", ACCENT_PRESSED), ("pressed", ACCENT_PRESSED)],
              foreground=[("active", ACCENT_TEXT), ("pressed", ACCENT_TEXT)])
    style.configure("Secondary.TButton", background=INPUT_BG, foreground=TEXT,
                    bordercolor=BORDER, lightcolor=BORDER, darkcolor=BORDER,
                    relief="flat", padding=(10, 6), font=BODY_FONT)
    style.map("Secondary.TButton", background=[("active", HOVER_BG), ("pressed", SELECT_BG)])
    style.configure("Quiet.TButton", background=WINDOW_BG, foreground=MUTED,
                    bordercolor=WINDOW_BG, lightcolor=WINDOW_BG, darkcolor=WINDOW_BG,
                    relief="flat", padding=(8, 5), font=BODY_FONT)
    style.map("Quiet.TButton", background=[("active", HOVER_BG), ("pressed", SELECT_BG)],
              foreground=[("active", TEXT), ("pressed", TEXT)])
    style.configure("Card.TFrame", background=PANEL_BG, bordercolor=BORDER,
                    lightcolor=BORDER, darkcolor=BORDER, borderwidth=1,
                    relief="solid")
    style.configure("CardInner.TFrame", background=PANEL_BG, borderwidth=0)
    style.configure("Card.TLabel", background=PANEL_BG, foreground=TEXT, font=BODY_FONT)
    style.configure("CardTitle.TLabel", background=PANEL_BG, foreground=TEXT,
                    font=(FONT_FAMILY, 11, "bold"))
    style.configure("AppTitle.TLabel", background=HEADER_BG, foreground=TEXT_STRONG,
                    font=(FONT_FAMILY, 13, "bold"))
    style.configure("AppSub.TLabel", background=HEADER_BG, foreground=MUTED,
                    font=(FONT_FAMILY, 9))
    style.configure("TEntry", fieldbackground=INPUT_BG, foreground=TEXT,
                    bordercolor=BORDER, lightcolor=BORDER, darkcolor=BORDER,
                    insertcolor=TEXT)
    style.configure("TCombobox", fieldbackground=INPUT_BG, background=INPUT_BG,
                    foreground=TEXT, bordercolor=BORDER, lightcolor=BORDER,
                    darkcolor=BORDER, arrowcolor=MUTED)
    style.map("TCombobox", fieldbackground=[("readonly", INPUT_BG)],
              foreground=[("readonly", TEXT)], background=[("readonly", INPUT_BG)])
    style.configure("TCheckbutton", background=WINDOW_BG, foreground=TEXT)
    style.map("TCheckbutton", background=[("active", WINDOW_BG)], foreground=[("disabled", WEAK)])
    style.configure("TNotebook", background=WINDOW_BG, borderwidth=0, bordercolor=WINDOW_BG,
                    lightcolor=WINDOW_BG, darkcolor=WINDOW_BG,
                    tabmargins=(0, 0, 0, 0), focuscolor=WINDOW_BG)
    style.configure("TNotebook.Tab", background=INPUT_BG, foreground=MUTED,
                    bordercolor=BORDER, lightcolor=BORDER, darkcolor=BORDER,
                    padding=(12, 6))
    style.map("TNotebook.Tab", background=[("selected", PANEL_BG), ("active", HOVER_BG)],
              foreground=[("selected", TEXT), ("active", TEXT)])
    style.configure("TPanedwindow", background=WINDOW_BG)
    style.configure("Treeview", background=PANEL_BG, fieldbackground=PANEL_BG,
                    foreground=TEXT, rowheight=ROW_HEIGHT, borderwidth=0,
                    bordercolor=PANEL_BG, lightcolor=PANEL_BG, darkcolor=PANEL_BG,
                    relief="flat", font=BODY_FONT)
    style.configure("Treeview.Heading", background=PANEL_BG, foreground=MUTED,
                    relief="flat", borderwidth=0, font=HEADING_FONT, padding=(0, 6))
    style.map("Treeview", background=[("selected", SELECT_BG), ("active", HOVER_BG)],
              foreground=[("selected", TEXT_STRONG)])
    style.map("Treeview.Heading", background=[("active", PANEL_BG)], foreground=[("active", TEXT)])
    style.layout("Treeview.Heading", [
        ("Treeheading.cell", {"sticky": "nswe"}),
        ("Treeheading.padding", {"sticky": "nswe", "children": [
            ("Treeheading.image", {"side": "right", "sticky": ""}),
            ("Treeheading.text", {"sticky": "we"}),
        ]}),
    ])
    style.configure("TScrollbar", background=SCROLLBAR_THUMB, troughcolor=SCROLLBAR_TRACK,
                    bordercolor=SCROLLBAR_TRACK, lightcolor=SCROLLBAR_TRACK,
                    darkcolor=SCROLLBAR_TRACK, arrowcolor=MUTED, width=10)
    style.map("TScrollbar", background=[("active", "#2E333A"), ("pressed", "#3A4049")])
    style.configure("Horizontal.TScrollbar", background=SCROLLBAR_THUMB, troughcolor=SCROLLBAR_TRACK,
                    bordercolor=SCROLLBAR_TRACK, lightcolor=SCROLLBAR_TRACK,
                    darkcolor=SCROLLBAR_TRACK, arrowcolor=MUTED)
    style.configure("Vertical.TScrollbar", background=SCROLLBAR_THUMB, troughcolor=SCROLLBAR_TRACK,
                    bordercolor=SCROLLBAR_TRACK, lightcolor=SCROLLBAR_TRACK,
                    darkcolor=SCROLLBAR_TRACK, arrowcolor=MUTED)
    style.configure("TProgressbar", background=ACCENT, troughcolor=PROGRESS_TROUGH,
                    bordercolor=PROGRESS_TROUGH, lightcolor=ACCENT, darkcolor=ACCENT,
                    thickness=4)
    style.configure("TSeparator", background=DIVIDER)
    return style


def apply_dark_titlebar(window: tk.Misc) -> None:
    """Best-effort Windows dark title bar; silently keeps the system default on failure."""
    try:
        if window.tk.call("tk", "windowingsystem") != "win32":
            return
        hwnd = window.winfo_id()
        frame = ctypes.windll.user32.GetParent(hwnd) or hwnd
        enabled = ctypes.c_int(1)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(frame, 20, ctypes.byref(enabled), ctypes.sizeof(enabled))
        hwnd = window.winfo_id()
        uxtheme = ctypes.windll.LoadLibrary("uxtheme.dll")
        get_proc = ctypes.windll.kernel32.GetProcAddress
        get_proc.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        get_proc.restype = ctypes.c_void_p
        set_mode_address = get_proc(uxtheme._handle, ctypes.c_void_p(135))
        allow_dark_address = get_proc(uxtheme._handle, ctypes.c_void_p(104))
        set_mode = ctypes.WINFUNCTYPE(ctypes.c_int, ctypes.c_int)(set_mode_address) if set_mode_address else None
        allow_dark = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_bool)(allow_dark_address) if allow_dark_address else None
        if set_mode:
            set_mode(2)
        if allow_dark:
            allow_dark(hwnd, True)
    except Exception:
        return


def apply_window_theme(window: tk.Misc) -> None:
    """Apply the app palette and title-bar preference to a Tk top-level window."""
    apply_theme(window)
    apply_dark_titlebar(window)
