from __future__ import annotations

from pathlib import Path
import tkinter as tk
from tkinter import filedialog, ttk

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter, range_boundaries
from PIL import ImageTk

from .domain import save_json, unique_file
from .preview import render_sheet
from .recognition import TextBox, load_page_image
from .theme import FONT_FAMILY, MUTED, TEXT, WINDOW_BG, apply_window_theme
from .ui_dialogs import (DIALOG_BG, ask_float, ask_integer, ask_text, ask_yes_no, show_error,
                         show_info)
from .ui_kit import Button, Combobox, Entry
from .workbooks import set_value


# 银行电子回单常用字体（GB/T 44554.4-2025 推荐宋体/黑体，行业实践另用仿宋、楷体等）
TEMPLATE_FONTS = ("宋体", "黑体", "仿宋", "楷体", "微软雅黑", "等线",
                  "华文中宋", "Arial", "Times New Roman")
TEMPLATE_SIZES = ("8", "9", "10", "11", "12", "14", "16", "18", "20")


class PageEditor(tk.Toplevel):
    def __init__(self, parent, page, on_change):
        super().__init__(parent)
        apply_window_theme(self)
        self.title("识别校正与原图对照")
        self.geometry("1250x820")
        self.page, self.on_change = page, on_change
        toolbar = ttk.Frame(self, padding=8)
        toolbar.pack(fill="x")
        for label, command in (("修改文字", self.edit_text), ("增加文字", self.add_text),
                               ("排除/恢复文字", self.exclude), ("完成", self.finish)):
            kind = "primary" if label == "完成" else "secondary"
            Button(toolbar, text=label, command=command, kind=kind, bg=WINDOW_BG, height=30).pack(side="left", padx=(0, 6))
        ttk.Label(self, text="双击修改提取值；橙色文字需核对。可将文字加入导出记录，或直接导出提取清单。").pack(fill="x", padx=10)
        split = ttk.Panedwindow(self, orient="horizontal")
        split.pack(fill="both", expand=True)
        left, right = ttk.Frame(split), ttk.Frame(split)
        split.add(left, weight=3)
        split.add(right, weight=2)
        self.canvas = tk.Canvas(left, bg="#e5e7eb", highlightthickness=0)
        self.canvas.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(right, columns=("text", "score"), show="headings", selectmode="extended")
        self.tree.heading("text", text="可编辑文字")
        self.tree.heading("score", text="置信度")
        self.tree.column("text", width=330)
        self.tree.column("score", width=65)
        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<Double-1>", lambda event: self.edit_text())
        self.tree.bind("<<TreeviewSelect>>", lambda event: self.draw())
        self.image = load_page_image(page)
        self._mode, self.start, self.last_regions = "select", None, []
        self.canvas.bind("<Configure>", lambda event: self.draw())
        self.canvas.bind("<ButtonPress-1>", self.press)
        self.canvas.bind("<B1-Motion>", self.drag)
        self.canvas.bind("<ButtonRelease-1>", self.release)
        self.protocol("WM_DELETE_WINDOW", self.finish)
        self.refresh()

    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        for i, text in enumerate(self.page.texts):
            self.tree.insert("", "end", iid=str(i), values=(("[排除] " if text.excluded else "") + text.text, f"{text.confidence:.0%}"))
        self.draw()

    def draw(self):
        if not self.winfo_exists():
            return
        self.scale = min(max(1, self.canvas.winfo_width() - 10) / self.image.width,
                         max(1, self.canvas.winfo_height() - 10) / self.image.height)
        size = max(1, round(self.image.width * self.scale)), max(1, round(self.image.height * self.scale))
        self.photo = ImageTk.PhotoImage(self.image.resize(size))
        self.canvas.delete("all")
        self.canvas.create_image(0, 0, anchor="nw", image=self.photo)
        for index in self.tree.selection():
            self.canvas.create_rectangle(*[v * self.scale for v in self.page.texts[int(index)].bbox], outline="#ef4444", width=2)

    def edit_text(self):
        if not self.tree.selection():
            return
        item = self.page.texts[int(self.tree.selection()[0])]
        value = ask_text("修改文字", "核对后输入（原识别值保留）：", initialvalue=item.text, parent=self)
        if value is not None:
            item.text = value
            item.confidence = 1
            self.refresh()

    def add_text(self):
        value = ask_text("新增文字", "输入内容后，在原图框选位置：", parent=self)
        if value:
            self.new_text = value
            self.mode("text")

    def exclude(self):
        for index in self.tree.selection():
            text = self.page.texts[int(index)]
            text.excluded = not text.excluded
        self.refresh()

    def mode(self, mode):
        self._mode = mode
        self.canvas.configure(cursor="crosshair")

    def press(self, event):
        if self._mode == "select":
            x, y = event.x / self.scale, event.y / self.scale
            candidates = [(i, t) for i, t in enumerate(self.page.texts) if t.bbox[0] <= x <= t.bbox[2] and t.bbox[1] <= y <= t.bbox[3]]
            if candidates:
                self.tree.selection_set(str(candidates[0][0]))
                self.tree.see(str(candidates[0][0]))
            return
        self.start = event.x, event.y

    def drag(self, event):
        if self.start:
            self.canvas.delete("selection")
            self.canvas.create_rectangle(*self.start, event.x, event.y, outline="blue", width=2, tags="selection")

    def release(self, event):
        if not self.start:
            return
        x, y = self.start
        bbox = [max(0, min(x, event.x) / self.scale), max(0, min(y, event.y) / self.scale),
                min(self.page.width, max(x, event.x) / self.scale), min(self.page.height, max(y, event.y) / self.scale)]
        self.start = None
        if bbox[2] - bbox[0] > 3 and bbox[3] - bbox[1] > 3:
            if self._mode == "text":
                self.page.texts.append(TextBox(self.new_text, bbox, 1, ""))
            else:
                self.page.texts.append(TextBox(self.new_text, bbox, 1, ""))
        self._mode = "select"
        self.canvas.configure(cursor="")
        self.refresh()

    def finish(self):
        self.on_change()
        self.destroy()


class WorkbookEditor(tk.Toplevel):
    def __init__(self, parent, path: Path, config_path: Path | None = None, source_image=None, on_saved=lambda: None):
        super().__init__(parent)
        apply_window_theme(self)
        self.title("模板文字、结构和打印布局校正")
        self.geometry("1280x850")
        self.path, self.config_path, self.on_saved = path, config_path, on_saved
        self.book = load_workbook(path)
        self.sheet = self.book.active
        bar = ttk.Frame(self, padding=6)
        bar.pack(fill="x")
        for label, command in (("修改单元格", self.edit), ("字体", self.font),
                               ("对齐方式", self.align),
                               ("合并区域", self.merge), ("取消合并", self.unmerge),
                               ("行高/列宽", self.dimensions), ("打印布局", self.printing), ("保存校正版", self.save)):
            kind = "primary" if label == "保存校正版" else "secondary"
            Button(bar, text=label, command=command, kind=kind, bg=WINDOW_BG, height=30).pack(side="left", padx=(0, 6))
        ttk.Label(self, text="单元格、行高单位为磅；列宽为 Excel 字符单位。左侧是近似预览，最终打印请在 Excel/WPS 核对。").pack(fill="x", padx=8)
        split = ttk.Panedwindow(self, orient="horizontal")
        split.pack(fill="both", expand=True)
        left, right = ttk.Frame(split), ttk.Frame(split)
        split.add(left, weight=3)
        split.add(right, weight=2)
        self.layout = None
        self.active_coord = "B1"
        self._selecting = False
        self._dialogs = {}
        self.active_var = tk.StringVar(value="当前单元格：—   点击左侧表格中任意格（含空白格）即可选中")
        tk.Label(left, textvariable=self.active_var, bg=WINDOW_BG, fg=MUTED,
                 font=(FONT_FAMILY, 8), anchor="w").pack(fill="x", padx=4, pady=(2, 0))
        self.canvas = tk.Canvas(left, bg="#ddd", highlightthickness=0)
        scroll = ttk.Scrollbar(left, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self.canvas.pack(fill="both", expand=True)
        self.canvas.bind("<Button-1>", self.on_preview_click)
        self.tree = ttk.Treeview(right, columns=("cell", "text"), show="headings")
        self.tree.heading("cell", text="单元格")
        self.tree.heading("text", text="文字/样例值（可清空）")
        self.tree.column("cell", width=85)
        self.tree.column("text", width=300)
        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<Double-1>", lambda event: self.edit())
        self.tree.bind("<<TreeviewSelect>>", lambda event: self._sync_from_tree())
        if source_image:
            Button(right, text="查看模板原图", command=lambda: self.show_source(source_image),
                   kind="secondary", bg=WINDOW_BG, height=30).pack(fill="x", pady=(6, 0))
        self.protocol("WM_DELETE_WINDOW", self.close)
        self.refresh()

    def show_source(self, page):
        window = tk.Toplevel(self)
        apply_window_theme(window)
        window.title("原图对照")
        image = load_page_image(page)
        image.thumbnail((900, 850))
        window.photo = ImageTk.PhotoImage(image)
        ttk.Label(window, image=window.photo).pack()

    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        merged = {str(r): r for r in self.sheet.merged_cells.ranges}
        anchors = {(r.min_row, r.min_col) for r in merged.values()}
        for row in self.sheet:
            for cell in row:
                if cell.value is not None or (cell.row, cell.column) in anchors:
                    self.tree.insert("", "end", iid=cell.coordinate, values=(cell.coordinate, str(cell.value or "")))
        image, self.layout = render_sheet(self.sheet, 760, with_layout=True)
        self.photo = ImageTk.PhotoImage(image)
        self.canvas.delete("all")
        self.canvas.create_image(0, 0, image=self.photo, anchor="nw")
        self.canvas.configure(scrollregion=(0, 0, image.width, image.height))
        self.highlight()

    def _cell_at(self, x, y):
        """把预览图上的点击坐标换算成单元格地址。"""
        if not self.layout:
            return None
        xs, ys = self.layout["xs"], self.layout["ys"]
        column = next((i + 1 for i in range(len(xs) - 1) if xs[i] <= x < xs[i + 1]), None)
        row = next((i + 1 for i in range(len(ys) - 1) if ys[i] <= y < ys[i + 1]), None)
        if column is None or row is None:
            return None
        return f"{get_column_letter(column)}{row}"

    def on_preview_click(self, event):
        coord = self._cell_at(self.canvas.canvasx(event.x), self.canvas.canvasy(event.y))
        if coord:
            self.select_cell(coord)

    def select_cell(self, coord):
        # 防重入：selection_set 会再触发 <<TreeviewSelect>>，不挡住会死循环把界面卡死
        if self._selecting or coord == self.active_coord:
            return
        self._selecting = True
        try:
            self.active_coord = coord
            merged = next((str(a) for a in self.sheet.merged_cells.ranges if coord in a), "")
            cell = self.sheet[coord]
            face = cell.font
            style = f"{face.name or '默认字体'} {int(face.sz or 11)}pt" + (" 加粗" if face.bold else "")
            suffix = f" · 合并区 {merged}" if merged else ""
            self.active_var.set(f"当前单元格：{coord}{suffix} · {style}   点上方按钮可改文字/字体/对齐")
            if self.tree.exists(coord):
                self.tree.selection_set(coord)
                self.tree.see(coord)
            self.highlight()
        finally:
            self._selecting = False

    def _sync_from_tree(self):
        selection = self.tree.selection()
        if selection and selection[0] != self.active_coord:
            self.select_cell(selection[0])

    def highlight(self):
        self.canvas.delete("pick")
        if not self.layout:
            return
        c1, r1, c2, r2 = range_boundaries(self.active_coord)
        xs, ys = self.layout["xs"], self.layout["ys"]
        if c1 >= len(xs) or r1 >= len(ys):
            return
        x1, y1 = xs[c1 - 1], ys[r1 - 1]
        x2, y2 = xs[min(c2, len(xs) - 1)], ys[min(r2, len(ys) - 1)]
        self.canvas.create_rectangle(x1, y1, x2, y2, outline="#ef4444", width=2, tags="pick")

    def guarded(self, action):
        try:
            action()
            self.refresh()
        except Exception as exc:
            show_error("无法修改", str(exc), parent=self)

    def edit(self):
        selected = self.tree.selection()
        coord = selected[0] if selected else self.active_coord
        if not coord:
            return
        def action():
            value = ask_text("修改单元格", f"{coord} 内容（留空清除样例值）：", initialvalue=str(self.sheet[coord].value or ""), parent=self)
            if value is not None:
                set_value(self.sheet[coord], value)
        self.guarded(action)

    def merge(self):
        region = ask_text("合并", "合并区域，例如 C4:F4。区域内非左上角内容会被清除：", parent=self)
        if region:
            def action():
                c1, r1, c2, r2 = range_boundaries(region)
                if any(self.sheet.cell(r, c).value is not None for r in range(r1, r2 + 1) for c in range(c1, c2 + 1) if (r, c) != (r1, c1)):
                    if not ask_yes_no("合并内容", "该区域存在多处文字，合并将清除非左上角文字。是否继续？", parent=self):
                        return
                self.sheet.merge_cells(region)
            self.guarded(action)

    def unmerge(self):
        region = ask_text("取消合并", "完整合并区域：", parent=self)
        if region:
            self.guarded(lambda: self.sheet.unmerge_cells(region))

    def _claim_dialog(self, key: str, title: str) -> bool:
        window = self._dialogs.get(key)
        if window is not None and window.winfo_exists():
            window.deiconify()
            window.lift()
            try:
                window.focus_force()
            except tk.TclError:
                pass
            return False
        return True

    def _track_dialog(self, key: str, window):
        self._dialogs[key] = window

        def forget(event=None):
            if event is None or event.widget is window:
                if self._dialogs.get(key) is window:
                    self._dialogs.pop(key, None)

        window.bind("<Destroy>", forget, add="+")

    def font(self):
        """按区域设置字体/字号/粗细，一个表里可以分块用不同字体。"""
        selected = self.tree.selection()
        coord = selected[0] if selected else self.active_coord
        current = self.sheet[coord]
        if not self._claim_dialog("font", "设置字体"):
            return
        dialog = tk.Toplevel(self)
        self._track_dialog("font", dialog)
        apply_window_theme(dialog)
        dialog.title("设置字体")
        dialog.geometry("430x290")
        dialog.transient(self)
        dialog.configure(bg=DIALOG_BG)

        tk.Label(dialog, text="区域（可填 C4:F4 批量设置）", bg=DIALOG_BG, fg=TEXT,
                 font=(FONT_FAMILY, 9)).pack(anchor="w", padx=14, pady=(14, 4))
        region_var = tk.StringVar(value=coord)
        Entry(dialog, textvariable=region_var, width=50, bg=DIALOG_BG).pack(fill="x", padx=14)

        font_var = tk.StringVar(value=current.font.name or "宋体")
        size_var = tk.StringVar(value=str(int(current.font.sz or 10)))
        weight_var = tk.StringVar(value="加粗" if current.font.bold else "常规")

        row = tk.Frame(dialog, bg=DIALOG_BG)
        row.pack(fill="x", padx=14, pady=(12, 4))
        tk.Label(row, text="字体", bg=DIALOG_BG, fg=TEXT, font=(FONT_FAMILY, 9)).pack(side="left")
        Combobox(row, textvariable=font_var, values=list(TEMPLATE_FONTS), state="readonly",
                 width=16, bg=DIALOG_BG).pack(side="left", padx=(4, 12))
        tk.Label(row, text="字号", bg=DIALOG_BG, fg=TEXT, font=(FONT_FAMILY, 9)).pack(side="left")
        Combobox(row, textvariable=size_var, values=list(TEMPLATE_SIZES), state="readonly",
                 width=6, bg=DIALOG_BG).pack(side="left", padx=(4, 12))
        tk.Label(row, text="样式", bg=DIALOG_BG, fg=TEXT, font=(FONT_FAMILY, 9)).pack(side="left")
        Combobox(row, textvariable=weight_var, values=["常规", "加粗"], state="readonly",
                 width=7, bg=DIALOG_BG).pack(side="left", padx=4)

        tk.Label(dialog, text="提示：国标建议正文 10pt 宋体、字段名 11pt 宋体、回单名称 18pt 黑体；"
                              "数字可用 Arial 或 Times New Roman。",
                 bg=DIALOG_BG, fg=MUTED, font=(FONT_FAMILY, 8), wraplength=390,
                 justify="left").pack(anchor="w", padx=14, pady=(6, 0))

        def apply():
            region = region_var.get().strip()
            if not region:
                return
            try:
                c1, r1, c2, r2 = range_boundaries(region)
            except Exception as exc:
                show_error("区域无效", str(exc), parent=dialog)
                return
            name = font_var.get()
            try:
                size = float(size_var.get())
            except ValueError:
                size = 10.0
            bold = weight_var.get() == "加粗"

            def action():
                for r in range(r1, r2 + 1):
                    for c in range(c1, c2 + 1):
                        cell = self.sheet.cell(row=r, column=c)
                        old = cell.font
                        cell.font = Font(name=name, size=size, bold=bold,
                                         italic=old.italic, color=old.color,
                                         underline=old.underline)
            dialog.destroy()
            self.guarded(action)

        Button(dialog, text="应用到该区域", command=apply, kind="primary",
               bg=DIALOG_BG, height=32).pack(pady=8)

    def align(self):
        """设置选中区域文字的水平/垂直对齐（原件有的居中、有的靠左）。"""
        selected = self.tree.selection()
        coord = selected[0] if selected else self.active_coord
        if not self._claim_dialog("align", "设置对齐方式"):
            return
        dialog = tk.Toplevel(self)
        self._track_dialog("align", dialog)
        apply_window_theme(dialog)
        dialog.title("设置对齐方式")
        dialog.geometry("400x230")
        dialog.transient(self)
        dialog.configure(bg=DIALOG_BG)
        tk.Label(dialog, text="区域（可填 C4:F4 批量设置）", bg=DIALOG_BG, fg=TEXT,
                 font=(FONT_FAMILY, 9)).pack(anchor="w", padx=14, pady=(14, 4))
        region_var = tk.StringVar(value=coord)
        Entry(dialog, textvariable=region_var, width=46, bg=DIALOG_BG).pack(fill="x", padx=14)

        h_var = tk.StringVar(value="靠左")
        v_var = tk.StringVar(value="居中")
        row = tk.Frame(dialog, bg=DIALOG_BG)
        row.pack(fill="x", padx=14, pady=12)
        tk.Label(row, text="水平", bg=DIALOG_BG, fg=TEXT, font=(FONT_FAMILY, 9)).pack(side="left")
        Combobox(row, textvariable=h_var, values=["靠左", "居中", "靠右"],
                 state="readonly", width=10, bg=DIALOG_BG).pack(side="left", padx=(4, 16))
        tk.Label(row, text="垂直", bg=DIALOG_BG, fg=TEXT, font=(FONT_FAMILY, 9)).pack(side="left")
        Combobox(row, textvariable=v_var, values=["顶端", "居中", "底部"],
                 state="readonly", width=10, bg=DIALOG_BG).pack(side="left", padx=4)

        def apply():
            region = region_var.get().strip()
            if not region:
                return
            try:
                c1, r1, c2, r2 = range_boundaries(region)
            except Exception as exc:
                show_error("区域无效", str(exc), parent=dialog)
                return
            horizontal = {"靠左": "left", "居中": "center", "靠右": "right"}[h_var.get()]
            vertical = {"顶端": "top", "居中": "center", "底部": "bottom"}[v_var.get()]

            def action():
                for r in range(r1, r2 + 1):
                    for c in range(c1, c2 + 1):
                        cell = self.sheet.cell(row=r, column=c)
                        current = cell.alignment
                        cell.alignment = Alignment(horizontal=horizontal, vertical=vertical,
                                                   wrap_text=current.wrap_text,
                                                   text_rotation=current.text_rotation)
            dialog.destroy()
            self.guarded(action)

        Button(dialog, text="应用到该区域", command=apply, kind="primary",
               bg=DIALOG_BG, height=32).pack(pady=4)

    def dimensions(self):
        target = ask_text("尺寸", "输入行号或列名，例如 4 或 C：", parent=self)
        if not target:
            return
        value = ask_float("尺寸", "新行高（磅）/列宽（字符单位）：", minvalue=1, maxvalue=500, parent=self)
        if value is not None:
            def action():
                if target.isdigit():
                    self.sheet.row_dimensions[int(target)].height = value
                else:
                    self.sheet.column_dimensions[target.upper()].width = value
            self.guarded(action)

    def printing(self):
        region = ask_text("打印区域", "例如 A1:L13：", initialvalue=str(self.sheet.print_area).split("!")[-1].replace("$", ""), parent=self)
        if region:
            def action():
                self.sheet.print_area = region
                self.sheet.page_setup.paperSize = self.sheet.PAPERSIZE_A4
                self.sheet.page_setup.fitToWidth = 1
                self.sheet.page_setup.fitToHeight = 1
                self.sheet.page_setup.orientation = "landscape" if ask_yes_no("纸张方向", "使用 A4 横向？选择否为纵向。", parent=self) else "portrait"
            self.guarded(action)

    def save(self):
        def action():
            destination = unique_file(self.path.parent, self.path.stem + "-校正")
            try:
                self.book.save(destination)
            except Exception:
                destination.unlink(missing_ok=True)
                raise
            if self.config_path:
                import json
                config = json.loads(self.config_path.read_text(encoding="utf-8"))
                config["workbook"] = destination.name
                save_json(self.config_path, config)
            self.path = destination
            self.on_saved()
            show_info("已保存", f"已另存：{destination}", parent=self)
        self.guarded(action)

    def close(self):
        self.book.close()
        self.destroy()
