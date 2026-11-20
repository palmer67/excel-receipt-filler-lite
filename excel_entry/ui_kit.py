"""Rounded, flat-drawn widgets for the dark UI.

ttk widgets draw rectangles only; the rounded look needs shapes. Tk's canvas has
no anti-aliasing, so every rounded corner is rendered by Pillow at four times the
target size and downsampled with LANCZOS before being placed as an image. That is
the only way to get genuinely smooth corners and hairline highlights on Windows.

Each widget is still a thin Canvas subclass hosting real children, so the
ttk.Treeview and native Entry underneath keep working unchanged.
"""
from __future__ import annotations

import tkinter as tk
from tkinter import font as tkfont

from PIL import Image, ImageDraw, ImageTk

from .theme import (ACCENT, ACCENT_PRESSED, ACCENT_TEXT, BORDER, DANGER_BG, DANGER_TEXT, FONT_FAMILY,
                    HIGHLIGHT_TOP, HOVER_BG, INPUT_BG, MUTED, PANEL_BG, RADIUS_CHIP, RADIUS_CONTROL,
                    SELECT_BG, SHADOW_BOTTOM, TEXT, TEXT_STRONG, WARNING_BG, WARNING_TEXT, WINDOW_BG)

BORDER_SOFT = "#262B32"
CARD_DIVIDER = "#1C2026"

SAMPLE = 4
CACHE_LIMIT = 160
_CACHE: dict[tuple, ImageTk.PhotoImage] = {}


def _rgb(color: str) -> tuple[int, int, int]:
    color = color.lstrip("#")
    return int(color[0:2], 16), int(color[2:4], 16), int(color[4:6], 16)


def lerp_color(start: str, end: str, t: float) -> str:
    """Blend two #rrggbb colours; t=0 returns start, t=1 returns end."""
    if start == end:
        return start
    a, b = _rgb(start), _rgb(end)
    return "#%02X%02X%02X" % tuple(round(a[i] + (b[i] - a[i]) * t) for i in range(3))


def _render(width, height, radius, fill, border, outer, top_line, bottom_line):
    scale = SAMPLE
    w, h = max(2, width) * scale, max(2, height) * scale
    r = max(0.0, min(radius * scale, w / 2, h / 2))
    image = Image.new("RGB", (w, h), outer)
    draw = ImageDraw.Draw(image)
    box = (0, 0, w - 1, h - 1)
    if border:
        draw.rounded_rectangle(box, radius=r, fill=border)
        inset = scale
        draw.rounded_rectangle((inset, inset, w - 1 - inset, h - 1 - inset),
                               radius=max(0.0, r - inset), fill=fill)
    else:
        draw.rounded_rectangle(box, radius=r, fill=fill)
    if top_line:
        y = scale * 0.5
        draw.line((r, y, w - 1 - r, y), fill=top_line, width=scale)
    if bottom_line:
        y = h - 1 - scale * 0.5
        draw.line((r, y, w - 1 - r, y), fill=bottom_line, width=scale)
    return ImageTk.PhotoImage(image.resize((width, height), Image.LANCZOS))


def rounded_photo(width, height, radius, fill, border=None, outer=WINDOW_BG,
                  top_line=None, bottom_line=None):
    """Cached anti-aliased rounded rectangle as a PhotoImage."""
    width, height = max(2, int(width)), max(2, int(height))
    key = (width, height, round(radius, 1), fill, border, outer, top_line, bottom_line)
    cached = _CACHE.get(key)
    if cached is not None:
        return cached
    if len(_CACHE) > CACHE_LIMIT:
        for stale in list(_CACHE)[: CACHE_LIMIT // 2]:
            _CACHE.pop(stale, None)
    photo = _render(width, height, radius, fill, border, outer, top_line, bottom_line)
    _CACHE[key] = photo
    return photo


class _Rounded(tk.Canvas):
    """Canvas that paints one anti-aliased rounded plate behind its children."""

    def __init__(self, parent, width, height, bg):
        super().__init__(parent, width=width, height=height, bg=bg, highlightthickness=0, bd=0)
        self._outer = bg
        self._plate = None
        self._geometry = (0, 0)

    def _place_plate(self, fill, border=None, radius=RADIUS_CONTROL, top_line=None, bottom_line=None,
                     height=None):
        width = self.winfo_width() or int(self["width"])
        height = height or self.winfo_height() or int(self["height"])
        if width <= 1:
            width = int(self["width"])
        self._geometry = (width, height)
        self._plate = rounded_photo(width, height, radius, fill, border, self._outer, top_line, bottom_line)
        self.delete("plate")
        self.create_image(0, 0, image=self._plate, anchor="nw", tags="plate")
        self.tag_lower("plate")


class Entry(_Rounded):
    """Rounded text field; hosts a flat native Entry so IME and selection keep working."""

    def __init__(self, parent, textvariable=None, width=20, bg=WINDOW_BG, height=32,
                 radius=RADIUS_CONTROL, readonly=False, font_size=10, justify="left"):
        self._font = tkfont.Font(family=FONT_FAMILY, size=font_size)
        pixel_width = width * self._font.measure("0") + 24
        super().__init__(parent, pixel_width, height, bg)
        self._radius, self._height = radius, height
        self._field = tk.Entry(self, textvariable=textvariable, bd=0, relief="flat",
                               bg=INPUT_BG, fg=TEXT, insertbackground=TEXT,
                               readonlybackground=INPUT_BG, font=self._font, justify=justify,
                               selectbackground=SELECT_BG, selectforeground=TEXT_STRONG,
                               highlightthickness=0)
        if readonly:
            self._field.configure(state="readonly")
        self._window = self.create_window(12, height / 2, window=self._field, anchor="w",
                                          width=max(1, pixel_width - 24), height=height - 12)
        self.bind("<Configure>", self._on_configure)
        self._field.bind("<FocusIn>", lambda _event: self._draw(ACCENT))
        self._field.bind("<FocusOut>", lambda _event: self._draw(BORDER_SOFT))

    def _draw(self, border):
        self._place_plate(INPUT_BG, border, self._radius, height=self._height)

    def _on_configure(self, _event):
        self._draw(BORDER_SOFT)
        self.itemconfigure(self._window, width=max(1, self.winfo_width() - 24), height=self._height - 12)

    def focus_set(self):
        self._field.focus_set()

    def selection_range(self, start, end):
        self._field.selection_range(start, end)

    def get(self):
        return self._field.get()

    def set(self, value):
        state = self._field.cget("state")
        if state == "readonly":
            self._field.configure(state="normal")
            self._field.delete(0, "end")
            self._field.insert(0, value)
            self._field.configure(state="readonly")
        else:
            self._field.delete(0, "end")
            self._field.insert(0, value)


class Combobox(Entry):
    """Rounded readonly/editable combo box with a native listbox popup."""

    def __init__(self, parent, textvariable=None, values=(), width=20, bg=WINDOW_BG,
                 height=32, radius=RADIUS_CONTROL, state="readonly", font_size=10):
        super().__init__(parent, textvariable=textvariable, width=width, bg=bg, height=height,
                         radius=radius, readonly=state == "readonly", font_size=font_size)
        self._values = list(values)
        self._index = None
        self._variable = textvariable
        self._readonly = state == "readonly"
        self._popup = None
        self._arrow = self.create_polygon(0, 0, 0, 0, 0, 0, fill=MUTED, tags="arrow")
        self._layout_arrow()
        self.bind("<Button-1>", self._on_click)
        self._field.bind("<Button-1>", self._on_click)

    def _layout_arrow(self):
        width, height = self.winfo_width() or int(self["width"]), self._height
        x, y = width - 18, height / 2 - 2
        self.coords(self._arrow, x - 4, y, x + 4, y, x, y + 4)

    def _on_configure(self, event):
        super()._on_configure(event)
        self._layout_arrow()

    def _on_click(self, event):
        if self._readonly or event.widget is self:
            self.open()

    def _text(self):
        return self._variable.get() if self._variable is not None else self._field.get()

    def open(self):
        if self._popup is not None:
            self.close()
            return
        values = list(self._values)
        if not values:
            return
        popup = tk.Toplevel(self)
        popup.wm_overrideredirect(True)
        popup.configure(bg=BORDER_SOFT)
        current = self._text()
        listbox = tk.Listbox(popup, activestyle="none", bd=0, highlightthickness=0,
                             bg=PANEL_BG, fg=TEXT, selectbackground=SELECT_BG, selectforeground=TEXT_STRONG,
                             font=self._font)
        for value in values:
            listbox.insert("end", value)
        if current in values:
            listbox.selection_set(values.index(current))
            listbox.see(values.index(current))
        listbox.pack(fill="both", expand=True, padx=1, pady=1)
        height = min(len(values), 8) * 24 + 2
        width = self.winfo_width()
        popup.geometry(f"{width}x{height}+{self.winfo_rootx()}+{self.winfo_rooty() + self._height}")
        self._popup = popup

        def choose(_event=None):
            selection = listbox.curselection()
            if not selection:
                return
            value = values[selection[0]]
            self._index = selection[0]
            if self._variable is not None:
                self._variable.set(value)
            else:
                self.set(value)
            self.close()
            self.event_generate("<<ComboboxSelected>>")

        listbox.bind("<ButtonRelease-1>", choose)
        listbox.bind("<Return>", choose)
        listbox.bind("<Escape>", lambda _event: self.close())
        listbox.bind("<FocusOut>", lambda _event: self.close())
        listbox.focus_set()

    def close(self):
        if self._popup is not None:
            self._popup.destroy()
            self._popup = None

    def values(self):
        return list(self._values)

    def current(self, index=None):
        if index is None:
            value = self._text()
            if self._index is not None and 0 <= self._index < len(self._values) \
                    and self._values[self._index] == value:
                return self._index
            return self._values.index(value) if value in self._values else -1
        if 0 <= index < len(self._values):
            self._index = index
            value = self._values[index]
            if self._variable is not None:
                self._variable.set(value)
            else:
                self.set(value)

    def __setitem__(self, key, value):
        if key == "values":
            self._values = list(value)
            if self._index is not None and self._index >= len(self._values):
                self._index = None


class Panel(_Rounded):
    """Rounded container with a lit top edge; children are added to `.body`."""

    def __init__(self, parent, bg=PANEL_BG, outer_bg=WINDOW_BG, border=None, radius=12, inset=1,
                 height=120, **kwargs):
        super().__init__(parent, 200, height, outer_bg)
        self._bg, self._border, self._radius, self._inset = bg, border, radius, inset
        self._requested = 0
        self.body = tk.Frame(self, bg=bg)
        self._window = self.create_window(inset, inset, window=self.body, anchor="nw")
        self.bind("<Configure>", self._redraw)
        self.body.bind("<Configure>", self._sync_height)

    def _sync_height(self, event=None):
        need = self.body.winfo_reqheight()
        if need and need != self._requested:
            self._requested = need
            self.configure(height=need + 2 * self._inset)

    def _redraw(self, event=None):
        width, height = self.winfo_width(), self.winfo_height()
        if width <= 2 or height <= 2:
            return
        self._place_plate(self._bg, self._border, self._radius,
                          top_line=HIGHLIGHT_TOP, bottom_line=SHADOW_BOTTOM)
        self.itemconfigure(self._window, width=max(1, width - 2 * self._inset),
                           height=max(1, height - 2 * self._inset))


BUTTON_STYLES = {
    "primary": (ACCENT, ACCENT_TEXT, ACCENT_PRESSED, "#35B9A4", None, ACCENT_TEXT, "bold"),
    "secondary": (None, "#B7BDC5", "#1D2127", "#22272E", "#2A2F37", TEXT_STRONG, "normal"),
    "quiet": (None, "#9AA1A9", "#1A1E23", "#1F242A", None, TEXT_STRONG, "normal"),
    "danger": (DANGER_BG, DANGER_TEXT, "#46201F", "#4E2523", None, DANGER_TEXT, "bold"),
    "warning": (WARNING_BG, WARNING_TEXT, "#3F300F", "#473612", None, WARNING_TEXT, "bold"),
}


class Button(_Rounded):
    """Flat rounded button; keeps ttk.Button's pack/grid usage."""

    def __init__(self, parent, text="", command=None, kind="secondary", bg=WINDOW_BG,
                 radius=RADIUS_CONTROL, height=32, padx=14, font_size=10):
        fill, fg, hover_fill, press_fill, border, hover_fg, weight = BUTTON_STYLES[kind]
        self._font = tkfont.Font(family=FONT_FAMILY, size=font_size, weight=weight)
        width = self._font.measure(text) + padx * 2
        surface = fill or bg
        super().__init__(parent, width, height, bg)
        self._spec = dict(fill=surface, fg=fg, hover_fill=hover_fill, press_fill=press_fill,
                          border=border, hover_fg=hover_fg, radius=radius, bg=bg, height=height)
        self._command = command
        self._state = "normal"
        self._current = surface
        self._anim = None
        self._text_id = self.create_text(width / 2, height / 2, text=text, fill=fg, font=self._font)
        self._paint(surface, fg)
        self.configure(takefocus=1)
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<Button-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)
        self.bind("<FocusIn>", lambda _event: self._draw_focus(True))
        self.bind("<FocusOut>", lambda _event: self._draw_focus(False))
        self.bind("<Return>", self._activate)
        self.bind("<space>", self._activate)

    def _paint(self, fill, fg):
        self._current = fill
        self._place_plate(fill, self._spec["border"], self._spec["radius"], height=self._spec["height"])
        self.itemconfigure(self._text_id, fill=fg)

    def _blend_to(self, target, fg):
        """Six-frame colour transition so hover reads as a fade, not a flip."""
        if self._anim is not None:
            try:
                self.after_cancel(self._anim)
            except Exception:
                pass
            self._anim = None
        start = self._current
        if start == target:
            self.itemconfigure(self._text_id, fill=fg)
            return
        frames = 5
        self.itemconfigure(self._text_id, fill=fg)

        def step(index):
            self._paint(lerp_color(start, target, index / frames), fg)
            if index < frames:
                self._anim = self.after(14, lambda: step(index + 1))
            else:
                self._anim = None

        step(1)

    def _on_enter(self, _event):
        if self._state == "normal":
            self._blend_to(self._spec["hover_fill"], self._spec["hover_fg"])

    def _on_leave(self, _event):
        self._blend_to(self._spec["fill"], self._spec["fg"])

    def _on_press(self, _event):
        if self._state == "normal":
            self._blend_to(self._spec["press_fill"], self._spec["hover_fg"])

    def _on_release(self, event):
        if self._state != "normal":
            return
        inside = 0 <= event.x <= self.winfo_width() and 0 <= event.y <= self._spec["height"]
        self._blend_to(self._spec["hover_fill"], self._spec["hover_fg"])
        if inside and self._command is not None:
            self._command()

    def _activate(self, _event):
        if self._state == "normal" and self._command is not None:
            self._command()
        return "break"

    def _draw_focus(self, enabled):
        self.delete("focus")
        if not enabled:
            return
        width = self.winfo_width() or int(self["width"])
        height = self._spec["height"]
        ring = ACCENT_TEXT if self._spec["fill"] == ACCENT else ACCENT
        self.create_line(6, height - 1, width - 6, height - 1, fill=ring, width=2, tags="focus")

    def set_text(self, text):
        self.itemconfigure(self._text_id, text=text)
        width = self._font.measure(text) + 28
        self.configure(width=width)
        self.coords(self._text_id, width / 2, self._spec["height"] / 2)
        self._paint(self._current, self._spec["fg"])


class Chip(tk.Canvas):
    """Small rounded counter badge bound to a StringVar."""

    def __init__(self, parent, variable, bg=PANEL_BG, fg=MUTED, fill="#1D2127", radius=RADIUS_CHIP,
                 font_size=9):
        self._font = tkfont.Font(family=FONT_FAMILY, size=font_size)
        self._var, self._fg, self._fill, self._radius, self._bg = variable, fg, fill, radius, bg
        text = variable.get()
        width = self._font.measure(text) + 20
        super().__init__(parent, width=width, height=22, bg=bg, highlightthickness=0, bd=0)
        self._photo = None
        self._draw(text)
        variable.trace_add("write", self._update)

    def _draw(self, text):
        self.delete("all")
        width = self._font.measure(text) + 20
        self.configure(width=width)
        self._photo = rounded_photo(width, 22, self._radius, self._fill, None, self._bg)
        self.create_image(0, 0, image=self._photo, anchor="nw")
        self.create_text(width / 2, 11, text=text, fill=self._fg, font=self._font)

    def _update(self, *_args):
        self._draw(self._var.get())


class TabBar(tk.Frame):
    """Underline tab bar; pages must be created inside `.body`."""

    def __init__(self, parent, bg=WINDOW_BG):
        super().__init__(parent, bg=bg)
        self._bg = bg
        self.header = tk.Frame(self, bg=bg)
        self.header.pack(fill="x")
        self.body = tk.Frame(self, bg=bg)
        self.body.pack(fill="both", expand=True)
        tk.Frame(self, bg=CARD_DIVIDER, height=1).pack(fill="x", before=self.body)
        self._tabs = {}
        self._current = None

    def add(self, page, text):
        holder = tk.Frame(self.header, bg=self._bg)
        holder.pack(side="left", padx=(0, 2))
        label = tk.Label(holder, text=text, bg=self._bg, fg=MUTED, font=(FONT_FAMILY, 10), padx=10, pady=8)
        label.pack()
        underline = tk.Frame(holder, bg=self._bg, height=2)
        underline.pack(fill="x")
        self._tabs[page] = (label, underline)
        label.bind("<Button-1>", lambda _event, target=page: self.select(target))
        label.bind("<Enter>", lambda _event, target=page: self._hover(target, True))
        label.bind("<Leave>", lambda _event, target=page: self._hover(target, False))
        if self._current is None:
            self.select(page)

    def _hover(self, page, entering):
        if page is self._current:
            return
        label, _underline = self._tabs[page]
        label.configure(fg=TEXT if entering else MUTED)

    def select(self, page):
        if page not in self._tabs:
            return
        for item, (label, underline) in self._tabs.items():
            active = item is page
            label.configure(fg=TEXT_STRONG if active else MUTED)
            underline.configure(bg=ACCENT if active else self._bg)
            if active:
                page.pack(fill="both", expand=True)
            else:
                item.pack_forget()
        self._current = page
