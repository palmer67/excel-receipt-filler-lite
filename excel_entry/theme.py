from __future__ import annotations

import ctypes
import tkinter as tk
from tkinter import ttk


# 现代蓝白商务风：冷调浅灰底 + 纯白卡片细边框 + 商务蓝主色，文字对比清晰。
WINDOW_BG = "#F3F5F9"
FOOTER_BG = "#FFFFFF"
PANEL_BG = "#FFFFFF"
PANEL_RAISED = "#F8FAFC"
HEADER_BG = "#FFFFFF"
HOVER_BG = "#F1F5F9"
SELECT_BG = "#E8F0FE"
INPUT_BG = "#FFFFFF"
BORDER = "#CBD5E1"
BORDER_SOFT = "#E2E8F0"
DIVIDER = "#E2E8F0"
TEXT = "#1E293B"
TEXT_STRONG = "#0F172A"
MUTED = "#475569"
WEAK = "#94A3B8"
ACCENT = "#2563EB"
ACCENT_PRESSED = "#1D4ED8"
ACCENT_TEXT = "#FFFFFF"
ACCENT_DIM = "#BFDBFE"
ACCENT_SOFT_BG = "#EFF6FF"
SUCCESS_TEXT = "#15803D"
SUCCESS_BG = "#DCFCE7"
WARNING_TEXT = "#B45309"
WARNING_BG = "#FEF3C7"
DANGER_TEXT = "#DC2626"
DANGER_BG = "#FEE2E2"
SCROLLBAR_TRACK = "#F8FAFC"
SCROLLBAR_THUMB = "#CBD5E1"
PROGRESS_TROUGH = "#E2E8F0"

# 浅色下顶部高光取纯白（白卡片上不可见），底部暗边用极淡的灰模拟一层薄投影。
HIGHLIGHT_TOP = "#FFFFFF"
SHADOW_BOTTOM = "#F1F5F9"

RADIUS_CARD = 10
RADIUS_CONTROL = 6
RADIUS_CHIP = 6
HEIGHT_CONTROL = 32
ROW_HEIGHT = 34
GAP = 8

FONT_FAMILY = "Microsoft YaHei UI"
BODY_FONT = (FONT_FAMILY, 10)
HEADING_FONT = (FONT_FAMILY, 9)
TITLE_FONT = (FONT_FAMILY, 12)

# 浅色界面配深色标题栏会割裂，这里统一走系统默认标题栏。
DARK_TITLEBAR = False


def _make_check_images(root: tk.Misc) -> dict[str, tk.PhotoImage]:
    """生成高清复选框指示图标，替换 clam 默认的「方框打叉」样式。

    返回 unchecked / checked / unchecked_disabled / checked_disabled 四张图，
    引用挂在 root 上防止被 GC 回收。
    """
    from PIL import Image, ImageDraw, ImageTk

    scale = 4
    box_size = 17
    width, height = 23, 19  # 右侧 6px 透明边距作为图标与文字的间距
    canvas_w, canvas_h = width * scale, height * scale

    def render(bg: str, border: str, check_color: str | None, border_w: int = 1.4) -> tk.PhotoImage:
        img = Image.new("RGBA", (canvas_w, canvas_h), (0, 0, 0, 0))
        draw = ImageDraw.Draw(img)
        pad_x, pad_y = 1 * scale, 1 * scale
        box = (pad_x, pad_y, pad_x + (box_size - 2) * scale, pad_y + (box_size - 2) * scale)
        radius = 4 * scale
        if border:
            draw.rounded_rectangle(box, radius=radius, fill=bg, outline=border,
                                   width=max(1, int(round(border_w * scale))))
        else:
            draw.rounded_rectangle(box, radius=radius, fill=bg)
        if check_color:
            pts = [(4.8 * scale, 9.4 * scale), (7.6 * scale, 12.2 * scale),
                   (13.4 * scale, 5.8 * scale)]
            draw.line(pts, fill=check_color, width=int(2.1 * scale), joint="curve")
            # 圆头线帽，让对勾两端更圆润
            r = 1.05 * scale
            for cx, cy in (pts[0], pts[-1]):
                draw.ellipse((cx - r, cy - r, cx + r, cy + r), fill=check_color)
        img = img.resize((width, height), Image.LANCZOS)
        return ImageTk.PhotoImage(img, master=root)

    images = {
        "unchecked": render(PANEL_BG, "#94A3B8", None),
        "checked": render(ACCENT, ACCENT, "#FFFFFF"),
        "unchecked_disabled": render("#F1F5F9", "#CBD5E1", None),
        "checked_disabled": render("#BFDBFE", "#BFDBFE", "#FFFFFF"),
    }
    root._check_indicator_images = images  # noqa: SLF001  # 持有引用避免垃圾回收
    return images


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
    style.configure("TButton", background=PANEL_BG, foreground=TEXT_STRONG, bordercolor=BORDER,
                    lightcolor=BORDER, darkcolor=BORDER, relief="flat",
                    padding=(10, 6), font=BODY_FONT)
    style.map("TButton", background=[("active", HOVER_BG), ("pressed", SELECT_BG)],
              foreground=[("disabled", WEAK)])
    style.configure("Primary.TButton", background=ACCENT, foreground=ACCENT_TEXT,
                    bordercolor=ACCENT, lightcolor=ACCENT, darkcolor=ACCENT,
                    relief="flat", font=(FONT_FAMILY, 10, "bold"), padding=(12, 8))
    style.map("Primary.TButton", background=[("active", ACCENT_PRESSED), ("pressed", ACCENT_PRESSED)],
              foreground=[("active", ACCENT_TEXT), ("pressed", ACCENT_TEXT)])
    style.configure("Secondary.TButton", background=PANEL_BG, foreground=TEXT_STRONG,
                    bordercolor=BORDER, lightcolor=BORDER, darkcolor=BORDER,
                    relief="flat", padding=(10, 6), font=BODY_FONT)
    style.map("Secondary.TButton", background=[("active", HOVER_BG), ("pressed", SELECT_BG)])
    style.configure("Quiet.TButton", background=WINDOW_BG, foreground=MUTED,
                    bordercolor=WINDOW_BG, lightcolor=WINDOW_BG, darkcolor=WINDOW_BG,
                    relief="flat", padding=(8, 5), font=BODY_FONT)
    style.map("Quiet.TButton", background=[("active", HOVER_BG), ("pressed", SELECT_BG)],
              foreground=[("active", ACCENT), ("pressed", ACCENT)])
    style.configure("Card.TFrame", background=PANEL_BG, bordercolor=BORDER_SOFT,
                    lightcolor=BORDER_SOFT, darkcolor=BORDER_SOFT, borderwidth=1,
                    relief="solid")
    style.configure("CardInner.TFrame", background=PANEL_BG, borderwidth=0)
    style.configure("Card.TLabel", background=PANEL_BG, foreground=TEXT, font=BODY_FONT)
    style.configure("CardTitle.TLabel", background=PANEL_BG, foreground=TEXT_STRONG,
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
    check_imgs = _make_check_images(root)
    # clam 默认布局里 Checkbutton.indicator 画「方框叉号」，而 -image 选项画在 label 内。
    # 因此把 indicator 从布局中移除，仅用 label 左侧的自定义图片，避免同时出现两个图标。
    clean_layout = [
        ("Checkbutton.padding", {
            "sticky": "nswe",
            "children": [
                ("Checkbutton.focus", {
                    "side": "left", "sticky": "w",
                    "children": [("Checkbutton.label", {"sticky": "nswe"})],
                })
            ],
        })
    ]
    for name, bg in (("TCheckbutton", WINDOW_BG), ("Card.TCheckbutton", PANEL_BG)):
        style.layout(name, clean_layout)
        style.configure(name, background=bg, foreground=TEXT, font=(FONT_FAMILY, 10),
                        focuscolor=bg, padding=(0, 2), anchor="w", compound="left")
        # 列表从上到下优先匹配：禁用选中 → 禁用未选 → 选中 → 默认未选
        style.map(name, image=[
            ("disabled selected", check_imgs["checked_disabled"]),
            ("disabled", check_imgs["unchecked_disabled"]),
            ("selected", check_imgs["checked"]),
            ("", check_imgs["unchecked"]),
        ], background=[
            ("active", bg),
        ], foreground=[
            ("disabled", WEAK), ("active", TEXT_STRONG),
        ])
    for name, bg in (("TRadiobutton", WINDOW_BG), ("Card.TRadiobutton", PANEL_BG)):
        style.configure(name, background=bg, foreground=TEXT, font=(FONT_FAMILY, 9),
                        focuscolor=bg, indicatorcolor=INPUT_BG, indicatormargin=(0, 0, 4, 0))
        style.map(name,
                  background=[("active", bg)],
                  foreground=[("disabled", WEAK), ("active", TEXT_STRONG)],
                  indicatorcolor=[("selected", ACCENT), ("!disabled", INPUT_BG)],
                  bordercolor=[("selected", ACCENT), ("!disabled", BORDER)])
    style.configure("TNotebook", background=WINDOW_BG, borderwidth=0, bordercolor=WINDOW_BG,
                    lightcolor=WINDOW_BG, darkcolor=WINDOW_BG,
                    tabmargins=(0, 0, 0, 0), focuscolor=WINDOW_BG)
    style.configure("TNotebook.Tab", background=PANEL_RAISED, foreground=MUTED,
                    bordercolor=BORDER_SOFT, lightcolor=BORDER_SOFT, darkcolor=BORDER_SOFT,
                    padding=(12, 6))
    style.map("TNotebook.Tab", background=[("selected", PANEL_BG), ("active", HOVER_BG)],
              foreground=[("selected", ACCENT), ("active", TEXT)])
    style.configure("TPanedwindow", background=WINDOW_BG)
    style.configure("Treeview", background=PANEL_BG, fieldbackground=PANEL_BG,
                    foreground=TEXT, rowheight=ROW_HEIGHT, borderwidth=0,
                    bordercolor=PANEL_BG, lightcolor=PANEL_BG, darkcolor=PANEL_BG,
                    relief="flat", font=(FONT_FAMILY, 9))
    style.configure("Treeview.Heading", background=PANEL_RAISED, foreground=TEXT_STRONG,
                    relief="flat", borderwidth=0, font=(FONT_FAMILY, 9, "bold"), padding=(6, 8))
    style.map("Treeview", background=[("selected", SELECT_BG)], foreground=[("selected", TEXT_STRONG)])
    style.map("Treeview.Heading", background=[("active", HOVER_BG)], foreground=[("active", TEXT_STRONG)])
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
    style.map("TScrollbar", background=[("active", "#94A3B8"), ("pressed", "#64748B")])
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
