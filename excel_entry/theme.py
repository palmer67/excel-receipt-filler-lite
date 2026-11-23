from __future__ import annotations

import ctypes
import tkinter as tk
from tkinter import ttk


# 浅色体系：米白纸感。正文深墨绿灰，主色为深绿，选中用极淡的绿。
WINDOW_BG = "#FDFCF8"
FOOTER_BG = "#F5F4EE"
PANEL_BG = "#FFFFFF"
PANEL_RAISED = "#F6F6EE"
HEADER_BG = "#F0F0E9"
HOVER_BG = "#EAEBE0"
SELECT_BG = "#E4EEE4"
INPUT_BG = "#FFFFFF"
BORDER = "#DCDED5"
BORDER_SOFT = "#E7E8DF"
DIVIDER = "#E8E9E0"
TEXT = "#252925"
TEXT_STRONG = "#14180F"
MUTED = "#6A7067"
WEAK = "#8B9187"
ACCENT = "#2F5B49"
ACCENT_PRESSED = "#24483A"
ACCENT_TEXT = "#FFFFFF"
ACCENT_DIM = "#C6D9CC"
SUCCESS_TEXT = "#2E6B47"
SUCCESS_BG = "#E6F1E7"
WARNING_TEXT = "#80530E"
WARNING_BG = "#FAF0D8"
DANGER_TEXT = "#A13A2C"
DANGER_BG = "#FBEAE5"
SCROLLBAR_TRACK = "#F4F3EC"
SCROLLBAR_THUMB = "#D3D6CB"
PROGRESS_TROUGH = "#E4E6DC"

# 浅色下顶部高光取纯白（白卡片上不可见），底部暗边用极淡的灰模拟一层薄投影。
HIGHLIGHT_TOP = "#FFFFFF"
SHADOW_BOTTOM = "#ECEDE4"

RADIUS_CARD = 12
RADIUS_CONTROL = 8
RADIUS_CHIP = 6
HEIGHT_CONTROL = 32
ROW_HEIGHT = 38
GAP = 8

FONT_FAMILY = "Microsoft YaHei UI"
BODY_FONT = (FONT_FAMILY, 10)
HEADING_FONT = (FONT_FAMILY, 9)
TITLE_FONT = (FONT_FAMILY, 12)

# 浅色界面配深色标题栏会割裂，这里统一走系统默认标题栏。
DARK_TITLEBAR = False


def apply_theme(root: tk.Misc) -> ttk.Style:
    """Apply the shared light ttk palette and return the configured style."""
    root.configure(background=WINDOW_BG)
    root.option_add("*TCombobox*Listbox.background", PANEL_BG)
    root.option_add("*TCombobox*Listbox.foreground", TEXT)
    root.option_add("*TCombobox*Listbox.selectBackground", SELECT_BG)
    root.option_add("*TCombobox*Listbox.selectForeground", TEXT_STRONG)

    style = ttk.Style(root)
    style.theme_use("clam")
    style.configure(".", background=WINDOW_BG, foreground=TEXT, font=BODY_FONT)
    style.configure("TFrame", background=WINDOW_BG)
    style.configure("TLabel", background=WINDOW_BG, foreground=TEXT, font=BODY_FONT)
    style.configure("TButton", background=PANEL_RAISED, foreground=TEXT, bordercolor=BORDER,
                    lightcolor=BORDER, darkcolor=BORDER, relief="flat",
                    padding=(10, 6), font=BODY_FONT)
    style.map("TButton", background=[("active", HOVER_BG), ("pressed", SELECT_BG)],
              foreground=[("disabled", WEAK)])
    style.configure("Primary.TButton", background=ACCENT, foreground=ACCENT_TEXT,
                    bordercolor=ACCENT, lightcolor=ACCENT, darkcolor=ACCENT,
                    relief="flat", font=(FONT_FAMILY, 10, "bold"), padding=(12, 8))
    style.map("Primary.TButton", background=[("active", ACCENT_PRESSED), ("pressed", ACCENT_PRESSED)],
              foreground=[("active", ACCENT_TEXT), ("pressed", ACCENT_TEXT)])
    style.configure("Secondary.TButton", background=PANEL_RAISED, foreground=TEXT,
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
    style.configure("TNotebook.Tab", background=PANEL_RAISED, foreground=MUTED,
                    bordercolor=BORDER, lightcolor=BORDER, darkcolor=BORDER,
                    padding=(12, 6))
    style.map("TNotebook.Tab", background=[("selected", PANEL_BG), ("active", HOVER_BG)],
              foreground=[("selected", TEXT), ("active", TEXT)])
    style.configure("TPanedwindow", background=WINDOW_BG)
    style.configure("Treeview", background=PANEL_BG, fieldbackground=PANEL_BG,
                    foreground=TEXT, rowheight=ROW_HEIGHT, borderwidth=0,
                    bordercolor=PANEL_BG, lightcolor=PANEL_BG, darkcolor=PANEL_BG,
                    relief="flat", font=BODY_FONT)
    style.configure("Treeview.Heading", background=PANEL_RAISED, foreground=MUTED,
                    relief="flat", borderwidth=0, font=HEADING_FONT, padding=(0, 6))
    style.map("Treeview", background=[("selected", SELECT_BG), ("active", HOVER_BG)],
              foreground=[("selected", TEXT_STRONG)])
    style.map("Treeview.Heading", background=[("active", PANEL_RAISED)], foreground=[("active", TEXT)])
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
    style.map("TScrollbar", background=[("active", "#C3C6BA"), ("pressed", "#B3B7AA")])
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
    """Best-effort Windows dark title bar; silently keeps the system default on failure.

    浅色界面下由 DARK_TITLEBAR 关闭，直接使用系统默认标题栏。
    """
    if not DARK_TITLEBAR:
        return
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
