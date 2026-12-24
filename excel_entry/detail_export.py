"""明细表模板（kind="detail"）导出：整批记录分页绘制为版式 PDF，并附数据核对 XLSX。

与回单模板的区别：回单是一条记录一张表、填进 xlsx 模板再转 PDF；
明细表是多行记录排成多页表格，版式由模板 JSON 的 layout 坐标配置决定，
用 PyMuPDF 按坐标直出 PDF，位置不经 WPS 转换、不漂移。
不绘制任何印章、二维码或校验码。
"""
from __future__ import annotations

import os
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import Workbook

from .domain import mapped_values, unique_file
from .workbooks import set_value

# Windows 自带宋体优先（与机构原件 STSong 观感接近），其余平台退回常见宋体路径。
FONT_CANDIDATES = (
    r"C:\Windows\Fonts\simsun.ttc",
    r"C:\Windows\Fonts\SimSun.ttc",
    "/usr/share/fonts/truetype/noto/NotoSerifCJK-Regular.ttc",
    "/System/Library/Fonts/Supplemental/Songti.ttc",
)


def find_font(config: dict) -> str:
    """字体来源：环境变量覆盖 > 模板配置 > 系统宋体候选。"""
    override = os.environ.get("DETAIL_TEMPLATE_FONT", "")
    candidates = [override, config.get("font", ""), *FONT_CANDIDATES]
    for candidate in candidates:
        if candidate and Path(candidate).is_file():
            return candidate
    raise ValueError("未找到宋体字体文件，请在模板配置 font 中指定字体路径")


def _fmt(value, money: bool = False) -> str:
    if value is None:
        return ""
    if money:
        try:
            return f"{Decimal(str(value).replace(',', '')):,.2f}"
        except InvalidOperation:
            return str(value)
    return str(value).strip()


def _total(rows: list[dict], field: str) -> str:
    total = Decimal("0")
    seen = False
    for row in rows:
        try:
            total += Decimal(str(row.get(field, "")).replace(",", ""))
            seen = True
        except InvalidOperation:
            continue
    return f"{total:,.2f}" if seen else ""


def render_detail_pdf(rows: list[dict], config: dict, destination: Path,
                      meta: dict | None = None) -> Path:
    """按 layout 坐标把 rows（字段名 -> 值）分页绘制为 PDF。"""
    import pymupdf

    layout = config["layout"]
    columns = layout["columns"]
    xs = layout["column_bounds"]
    per_page = layout.get("rows_per_page", 12)
    row_height = layout.get("row_height", 21)
    header_height = layout.get("header_height", 40)
    meta = {**config.get("meta", {}), **(meta or {})}
    font_path = find_font(config)
    font = pymupdf.Font(fontfile=font_path)

    doc = pymupdf.open()
    chunks = [rows[i:i + per_page] for i in range(0, len(rows), per_page)] or [[]]
    pages = len(chunks)

    def text(page, x, y, value, size, align="left", color=(0, 0, 0), fit_width=None):
        value = "" if value is None else str(value)
        if not value:
            return
        width = font.text_length(value, size)
        if align == "right":
            x -= width
        elif align == "center":
            x -= width / 2
        page.insert_font(fontname="detail-serif", fontfile=font_path)
        if fit_width and width > fit_width:
            # 超宽横向压扁（如证件号），字号高度不变，与机构原件处理一致。
            page.insert_text((x, y), value, fontsize=size, fontname="detail-serif",
                             color=color,
                             morph=(pymupdf.Point(x, y), pymupdf.Matrix(fit_width / width, 1)))
        else:
            page.insert_text((x, y), value, fontsize=size, fontname="detail-serif", color=color)

    for page_index, chunk in enumerate(chunks):
        page = doc.new_page(width=layout["page_width"], height=layout["page_height"])
        first = page_index == 0
        top = layout["table_top_first"] if first else layout["table_top_rest"]
        for item in layout.get("page_texts", []):
            if item.get("first_only") and not first:
                continue
            if item.get("rest_only") and first:
                continue
            value = item["text"].format(**meta) if "{" in item["text"] else item["text"]
            text(page, item["x"], item["y"] if first else item.get("y_rest", item["y"]),
                 value, item.get("size", 9), item.get("align", "left"))
        is_last = page_index == pages - 1
        n_rows = len(chunk) + (1 if is_last and layout.get("total_row") else 0)
        bottom = top + header_height + row_height * n_rows
        total_top = top + header_height + row_height * len(chunk) if is_last else None
        merged_header_divider = layout.get("merged_header_divider")
        total_merged = set(layout.get("total_row_merged_dividers", []))
        for index, x in enumerate(xs):
            y_start = top + header_height / 2 if index == merged_header_divider else top
            y_end = total_top if (is_last and index in total_merged) else bottom
            page.draw_line((x, y_start), (x, y_end), color=(0, 0, 0), width=0.6)
        for i in range(n_rows + 1):
            y = top + header_height + row_height * i
            page.draw_line((xs[0], y), (xs[-1], y), color=(0, 0, 0), width=0.6)
        page.draw_line((xs[0], top), (xs[-1], top), color=(0, 0, 0), width=0.6)
        if merged_header_divider is not None:
            page.draw_line((xs[merged_header_divider - 1], top + header_height / 2),
                           (xs[merged_header_divider + 1], top + header_height / 2),
                           color=(0, 0, 0), width=0.6)
        for header in layout.get("headers", []):
            text(page, header["x"], top + header["dy"], header["text"], header.get("size", 9))
        for i, row in enumerate(chunk):
            row_top = top + header_height + row_height * i
            for column in columns:
                value = _fmt(row.get(column["field"]), column.get("money", False))
                text(page, column["x"], row_top + column.get("dy", 14.5), value,
                     column.get("size", 9), column.get("align", "left"),
                     fit_width=column.get("fit_width"))
        if is_last and layout.get("total_row"):
            spec = layout["total_row"]
            text(page, spec["label_x"], total_top + 14, spec.get("label", "合计："), 9)
            for column in columns:
                if column.get("total"):
                    text(page, column["x"], total_top + 13.5, _total(rows, column["field"]),
                         column.get("size", 8), column.get("align", "right"))
                elif column.get("total_text"):
                    text(page, column["x"], total_top + 14,
                         _fmt(rows[0].get(column["field"])) if rows else "", 9)
        # 页脚相对表格底边定位：满页与原件一致，尾页不留大间隔。
        footer = layout.get("footer", {})
        text(page, footer.get("page_x", 326.9), bottom + footer.get("page_dy", 23),
             f"第{page_index + 1}页", 9)
        text(page, footer.get("pages_x", 404.4), bottom + footer.get("page_dy", 23),
             f"共{pages}页", 9)
        text(page, footer.get("printer_x", 43), bottom + footer.get("printer_dy", 55),
             "打印人:", 9)
        text(page, footer.get("date_label_x", 527), bottom + footer.get("date_dy", 135),
             "打印日期:", 9)
        text(page, footer.get("date_x", 604), bottom + footer.get("date_dy", 135),
             meta.get("打印日期", ""), 9)
        note = layout.get("note")
        if note:
            text(page, note["x"], note["y"], note["text"], note.get("size", 7),
                 note.get("align", "right"), color=(0.45, 0.45, 0.45))
    doc.subset_fonts()
    doc.save(destination, garbage=4, deflate=True)
    doc.close()
    return destination


def export_detail(records, config: dict, directory: Path, common: dict,
                  stem: str | None = None) -> tuple[Path, Path]:
    """整批导出：返回（数据核对 XLSX， 版式 PDF）。"""
    if not config.get("mappings_confirmed"):
        raise ValueError("字段对应关系尚未确认")
    mappings = config.get("mappings", {})
    rows = [mapped_values(record, mappings, common) for record in records]
    # 源表自带的合计行、空白行不进明细，合计由本工具按明细重算。
    rows = [row for row in rows
            if any(str(value).strip() for value in row.values() if value is not None)
            and not any(str(value).strip().startswith("合计")
                        for value in row.values() if value is not None)]
    for index, row in enumerate(rows, 1):
        if not str(row.get("序号", "")).strip():
            row["序号"] = str(index)
    fields = [column["field"] for column in config["layout"]["columns"]]
    meta = {key: common.get(key, "") or config.get("meta", {}).get(key, "")
            for key in ("单位编号", "单位名称", "打印日期")}
    directory = Path(directory)
    directory.mkdir(parents=True, exist_ok=True)
    stem = stem or config.get("name", "明细表")
    pdf_path = unique_file(directory, stem, ".pdf")
    render_detail_pdf(rows, config, pdf_path, meta)
    book = Workbook()
    sheet = book.active
    sheet.title = "明细数据"
    sheet.append(fields)
    for row in rows:
        sheet.append([None] * len(fields))
        for index, field in enumerate(fields, 1):
            set_value(sheet.cell(sheet.max_row, index), row.get(field, ""))
    xlsx_path = unique_file(directory, f"{stem}_数据核对", ".xlsx")
    book.save(xlsx_path)
    book.close()
    return xlsx_path, pdf_path
