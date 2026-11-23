"""全宽明细表：固定表头 + 可滚动行区 + 行内展开详情。

ttk.Treeview 的每一行都是统一行高，装不下跨列、带按钮、要跟着行滚动的详情区。
这里改用 Canvas 承载一个普通 Frame 行区，列宽自己算，详情区直接 pack 到目标行后面。
"""
from __future__ import annotations

import tkinter as tk
from tkinter import font as tkfont
from tkinter import ttk

from .theme import (ACCENT, BODY_FONT, DANGER_BG, DANGER_TEXT, DIVIDER, FONT_FAMILY,
                    MUTED, PANEL_BG, RADIUS_CHIP, ROW_HEIGHT, SELECT_BG, SUCCESS_TEXT,
                    TEXT, WARNING_BG, WARNING_TEXT, WEAK)
from .ui_kit import rounded_photo


ROW_PAD = 12          # 单元格左右内边距
CHIP_HEIGHT = 21      # 状态色块高度
ROW_HOVER = "#F7F7EF"  # 行悬停：比控件悬停更淡，避免和选中色混淆

# key, 表头, 基准列宽, 是否吸收剩余宽度, 对齐
COLUMNS = (
    ("idx", "序号", 54, False, "center"),
    ("party", "对方单位 / 户名", 236, True, "w"),
    ("date", "交易日期", 122, False, "w"),
    ("direction", "方向", 72, False, "center"),
    ("amount", "金额 / 元", 142, False, "e"),
    ("summary", "摘要 / 用途", 250, True, "w"),
    ("status", "处理状态", 112, False, "w"),
)

# 状态类型 -> (底色, 文字色)。None 表示不加底色，只染色文字。
# 只有需要注意的状态才配底块，正常态用纯文字，避免整列色块压住表格。
STATUS_STYLES = {
    "ready": (None, SUCCESS_TEXT),
    "exported": (None, "#4A5148"),
    "pending": (WARNING_BG, WARNING_TEXT),
    "mapping": (WARNING_BG, WARNING_TEXT),
    "failed": (DANGER_BG, DANGER_TEXT),
    "skipped": (None, WEAK),
}


def status_kind(status: str) -> str:
    """状态文字 -> 色块类型。"""
    if status.startswith("待核对"):
        return "pending"
    return {
        "可导出": "ready",
        "已导出": "exported",
        "已跳过": "skipped",
        "导出失败": "failed",
        "待字段对应": "mapping",
    }.get(status, "pending")


class StatusChip(tk.Canvas):
    """状态标记：需要注意的配圆角底块，正常态只染色文字。"""

    def __init__(self, parent, text, kind="pending", bg=PANEL_BG):
        self._font = tkfont.Font(family=FONT_FAMILY, size=9)
        self._text = text
        self._kind = kind
        self._box_bg = bg
        self._fill, self._fg = STATUS_STYLES.get(kind, STATUS_STYLES["pending"])
        self._chip_width = self._font.measure(text) + (18 if self._fill else 2)
        super().__init__(parent, width=self._chip_width, height=CHIP_HEIGHT, bg=bg,
                         highlightthickness=0, bd=0)
        self._photo = None
        self._draw()

    def _draw(self):
        self.delete("all")
        self._photo = None
        if self._fill:
            self._photo = rounded_photo(self._chip_width, CHIP_HEIGHT, RADIUS_CHIP,
                                        self._fill, None, self._box_bg)
            self.create_image(0, 0, image=self._photo, anchor="nw")
        self.create_text(self._chip_width / 2, CHIP_HEIGHT / 2, text=self._text,
                         fill=self._fg, font=self._font)

    def set_bg(self, bg):
        if bg == self._box_bg:
            return
        self._box_bg = bg
        self.configure(bg=bg)
        self._draw()


class RecordTable(tk.Frame):
    """七列明细表：单击选中、双击编辑、点同一行展开 / 收起详情。"""

    def __init__(self, parent, bg=PANEL_BG, on_activate=None, on_double=None, on_selection=None):
        super().__init__(parent, bg=bg)
        self._bg = bg
        self._widths = [column[2] for column in COLUMNS]
        self._rows: dict[str, tk.Frame] = {}
        self._values: dict[str, dict] = {}
        self._order: list[str] = []
        self._selected: set[str] = set()
        self._anchor: str | None = None
        self._detail: tk.Frame | None = None
        self._detail_rid: str | None = None
        self._hover: str | None = None
        self.on_activate = on_activate
        self.on_double = on_double
        self.on_selection = on_selection
        self.detail_builder = None

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        self._header = tk.Frame(self, bg=PANEL_BG, height=30)
        self._header.grid(row=0, column=0, sticky="ew")
        self._header.grid_propagate(False)
        self._heading_font = tkfont.Font(family=FONT_FAMILY, size=9)
        self._headings: dict[str, tk.Label] = {}
        for key, title, _width, _stretch, anchor in COLUMNS:
            label = tk.Label(self._header, text=title, bg=PANEL_BG, fg=MUTED,
                             font=self._heading_font, anchor=anchor)
            label.place(x=0, y=0, height=30)
            self._headings[key] = label
        self._divider = tk.Frame(self, bg=DIVIDER, height=1)
        self._divider.grid(row=1, column=0, sticky="ew")

        body = tk.Frame(self, bg=bg)
        body.grid(row=2, column=0, sticky="nsew")
        body.grid_columnconfigure(0, weight=1)
        body.grid_rowconfigure(0, weight=1)
        self._canvas = tk.Canvas(body, bg=bg, highlightthickness=0, bd=0)
        self._scroll = ttk.Scrollbar(body, orient="vertical", command=self._canvas.yview)
        self._canvas.configure(yscrollcommand=self._scroll.set)
        self._canvas.grid(row=0, column=0, sticky="nsew")
        self._scroll.grid(row=0, column=1, sticky="ns")
        self.inner = tk.Frame(self._canvas, bg=bg)
        self._window = self._canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.inner.bind("<Configure>", self._on_inner_configure)
        self._canvas.bind("<Configure>", self._on_canvas_configure)
        self._canvas.bind_all("<MouseWheel>", self._on_wheel, add="+")

    def set_empty(self, empty):
        """空表时不画表头和滚动条：一排表头加一条滚动槽会让人以为下面还有内容。"""
        if empty:
            self._header.grid_remove()
            self._divider.grid_remove()
            self._scroll.grid_remove()
        else:
            self._header.grid()
            self._divider.grid()
            self._sync_scroll()

    def _sync_scroll(self):
        """只有内容超出可视高度才出现滚动条。"""
        content = self.inner.winfo_reqheight()
        view = self._canvas.winfo_height()
        if not self._order or content <= view + 1:
            if self._scroll.winfo_ismapped():
                self._scroll.grid_remove()
        elif not self._scroll.winfo_ismapped():
            self._scroll.grid()

    # ---------- 布局 ----------

    def _on_inner_configure(self, _event=None):
        self._canvas.configure(scrollregion=self._canvas.bbox("all"))
        # 行增删会改变内容高度，滚动条按需出现 / 隐藏
        self.after_idle(self._sync_scroll)

    def _on_canvas_configure(self, event):
        self._canvas.itemconfigure(self._window, width=event.width)
        widths = self._compute_widths(event.width)
        if widths != self._widths:
            self._widths = widths
            self._relayout()

    def _compute_widths(self, total):
        widths = [column[2] for column in COLUMNS]
        extra = max(0, total - sum(widths))
        stretch = [index for index, column in enumerate(COLUMNS) if column[3]]
        if stretch and extra:
            share = extra // len(stretch)
            for index in stretch:
                widths[index] += share
            widths[stretch[0]] += extra - share * len(stretch)
        return widths

    def _relayout(self):
        x = 0
        for (key, _title, _w, _s, _a), width in zip(COLUMNS, self._widths):
            self._headings[key].place(x=x + ROW_PAD, y=0, width=max(1, width - 2 * ROW_PAD),
                                      height=30)
            x += width
        for rid in self._order:
            self._place_cells(self._rows[rid], self._values[rid])

    def _place_cells(self, row, values):
        x = 0
        for (key, _t, _w, _s, anchor), width in zip(COLUMNS, self._widths):
            widget = row.cells.get(key)
            if widget is not None:
                if key == "status":
                    widget.place(x=x + ROW_PAD, y=(ROW_HEIGHT - CHIP_HEIGHT) // 2)
                else:
                    widget.place(x=x + ROW_PAD, y=0, width=max(1, width - 2 * ROW_PAD),
                                 height=ROW_HEIGHT)
            x += width

    # ---------- 数据 ----------

    def set_rows(self, rows):
        """rows: [(record_id, values dict, status_kind), ...]，整体重建。"""
        position = self._canvas.yview()[0]
        self.close_detail()
        for row in self._rows.values():
            row.destroy()
        self._rows.clear()
        self._values.clear()
        self._order.clear()
        self._hover = None
        valid = {rid for rid, _v, _k in rows}
        self._selected &= valid
        if self._anchor not in valid:
            self._anchor = None
        for rid, values, kind in rows:
            self._add_row(rid, values, kind)
        self._paint_selection()
        self._canvas.yview_moveto(position)

    def _add_row(self, rid, values, kind):
        row = tk.Frame(self.inner, bg=self._bg, height=ROW_HEIGHT)
        row.pack_propagate(False)
        row.cells = {}
        row.rid = rid
        for key, _title, _w, _stretch, anchor in COLUMNS:
            if key == "status":
                chip = StatusChip(row, values.get(key, ""), kind=kind, bg=self._bg)
                chip.bind("<Button-1>", lambda event, target=rid: self._on_click(event, target))
                chip.bind("<Double-1>", lambda event, target=rid: self._on_double(event, target))
                row.cells[key] = chip
            else:
                label = tk.Label(row, text=values.get(key, ""), bg=self._bg, fg=TEXT,
                                 font=BODY_FONT, anchor=anchor, justify="left")
                label.bind("<Button-1>", lambda event, target=rid: self._on_click(event, target))
                label.bind("<Double-1>", lambda event, target=rid: self._on_double(event, target))
                label.bind("<Enter>", lambda _event, target=rid: self._set_hover(target))
                label.bind("<Leave>", lambda _event, target=rid: self._set_hover(None))
                row.cells[key] = label
        row.bind("<Button-1>", lambda event, target=rid: self._on_click(event, target))
        row.bind("<Double-1>", lambda event, target=rid: self._on_double(event, target))
        row.bind("<Enter>", lambda _event, target=rid: self._set_hover(target))
        row.bind("<Leave>", lambda _event, target=rid: self._set_hover(None))
        self._rows[rid] = row
        self._values[rid] = values
        self._order.append(rid)
        self._place_cells(row, values)
        row.pack(fill="x")

    # ---------- 交互 ----------

    def _on_click(self, event, rid):
        state = event.state
        if state & 0x0004:  # Ctrl：切换单行
            if rid in self._selected:
                self._selected.discard(rid)
            else:
                self._selected.add(rid)
            self._anchor = rid
        elif state & 0x0001 and self._anchor in self._order:  # Shift：区间
            start = self._order.index(self._anchor)
            end = self._order.index(rid)
            low, high = sorted((start, end))
            self._selected = set(self._order[low:high + 1])
        else:
            self._selected = {rid}
            self._anchor = rid
        self._paint_selection()
        if self.on_activate and not (state & 0x0005):
            # 只有不带 Ctrl / Shift 的单击才切换展开，多选时不该改变展开状态
            self.on_activate(rid)
        return "break"

    def _on_double(self, _event, rid):
        if self.on_double:
            self.on_double(rid)
        return "break"

    def _set_hover(self, rid):
        if self._hover == rid:
            return
        previous, self._hover = self._hover, rid
        for target in (previous, rid):
            if target and target in self._rows and target not in self._selected:
                bg = ROW_HOVER if target == rid else self._bg
                self._paint_row_bg(self._rows[target], bg)

    def _paint_row_bg(self, row, bg):
        row.configure(bg=bg)
        for key, widget in row.cells.items():
            if key == "status":
                widget.set_bg(bg)
            else:
                widget.configure(bg=bg)

    def _paint_selection(self):
        for rid, row in self._rows.items():
            self._paint_row_bg(row, SELECT_BG if rid in self._selected else self._bg)
        if self.on_selection:
            self.on_selection(self.selected_ids())

    # ---------- 详情 ----------

    def toggle_detail(self, rid):
        """同一行再点一次收起；点别的行则换展开。"""
        if self._detail is not None and self._detail_rid == rid:
            self.close_detail()
            return
        self.close_detail()
        row = self._rows.get(rid)
        if row is None:
            return
        detail = tk.Frame(self.inner, bg=SELECT_BG)
        bar = tk.Frame(detail, bg=ACCENT, width=3)
        bar.pack(side="left", fill="y")
        body = tk.Frame(detail, bg=SELECT_BG)
        body.pack(side="left", fill="both", expand=True, padx=(21, 16), pady=(12, 14))
        detail.pack(fill="x", after=row)
        self._detail = detail
        self._detail_rid = rid
        if self.detail_builder:
            self.detail_builder(rid, body)
        self.after_idle(self._scroll_to_detail)

    def _scroll_to_detail(self):
        if self._detail is None:
            return
        self._canvas.update_idletasks()
        total = self.inner.winfo_height() or 1
        top = self._detail.winfo_y() / total
        bottom = top + self._detail.winfo_height() / total
        visible = self._canvas.yview()
        if bottom > visible[1] or top < visible[0]:
            self._canvas.yview_moveto(max(0.0, top - 0.04))

    def close_detail(self):
        if self._detail is not None:
            self._detail.destroy()
            self._detail = None
            self._detail_rid = None

    @property
    def expanded_id(self):
        return self._detail_rid

    # ---------- 选择 ----------

    def selected_ids(self):
        return [rid for rid in self._order if rid in self._selected]

    def select(self, rid):
        self._selected = {rid}
        self._anchor = rid
        self._paint_selection()

    def clear_selection(self):
        self._selected.clear()
        self._paint_selection()

    def _on_wheel(self, event):
        if not self.winfo_ismapped():
            return
        widget = self.winfo_containing(event.x_root, event.y_root)
        while widget is not None:
            if widget is self:
                self._canvas.yview_scroll(int(-event.delta / 120), "units")
                return
            widget = getattr(widget, "master", None)
