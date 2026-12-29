from __future__ import annotations

from copy import copy
from dataclasses import dataclass
from decimal import Decimal
from io import BytesIO
from pathlib import Path
import json
import math

from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries
from openpyxl.utils.cell import coordinate_from_string
from openpyxl.worksheet.page import PageMargins

from .domain import (build_export_name, direction_and_issues, mapped_values, money, save_json,
                     transform_template_values, unique_file)
from .pdf_template import (export_pdf_receipt, is_pdf_template, validate_pdf_config,
                           validate_pdf_record)
from .recognition import Page, load_page_image
from .template_import import reject_unsupported_shapes


def set_value(cell, value):
    if value is None:
        cell.value = None
    elif isinstance(value, Decimal):
        cell.value = value
        cell.number_format = '#,##0.00'
    else:
        # OCR and customer input are literal text, including leading = + - @.
        cell.value = str(value)
        cell.data_type = "s"
        cell.number_format = "@"


# 变长文本的字号由格宽反算，而不是交给「缩小字体填充」。后者只落在少数粗档上
# （实测 8.25→6.25→5.25），临界长度会整档下调：22 字比 21 字只多一个字，字号
# 却小 20%，格子里还空着近 20% 的宽度。按格宽连续计算才能用满空间。
FULL_WIDTH_EM = 1.0
HALF_WIDTH_EM = 0.5


def text_em_width(text):
    """按全角 1em、半角 0.5em 估算文字宽度，单位 em。"""
    if text is None or text == "":
        return 0.0
    return sum(FULL_WIDTH_EM if ord(ch) > 0x2E7F else HALF_WIDTH_EM for ch in str(text))


def region_width_pt(sheet, region):
    """把区域的列宽合计换算成 pt。模板可用 autofit.usable 覆盖此估算值。"""
    first, _, last, _ = range_boundaries(region)
    total = sum((sheet.column_dimensions[get_column_letter(i)].width or 8.43)
                for i in range(first, last + 1))
    base = sheet.sheet_format.baseColWidth or 8
    return total * base * 0.75


def fit_font_size(text, usable_pt, base_size, min_size):
    """可用宽度内放得下的最大字号，向下取 0.25pt 档。"""
    em = text_em_width(text)
    if em <= 0 or usable_pt is None or usable_pt <= 0:
        return base_size
    size = min(float(base_size), float(usable_pt) / em)
    size = math.floor(size * 4) / 4
    return max(float(min_size), size)


def apply_autofit(sheet, config):
    """按 config['autofit'] 对指定字段连续缩放字号，并关闭分档的 shrink。

    配置形如 {"付款人户名": {"base": 8.25, "usable": 176, "min": 3.5}}；
    usable 省略时按列宽估算。未配置的字段保持模板原样。
    """
    spec = config.get("autofit") or {}
    for field, options in spec.items():
        region = (config.get("fields") or {}).get(field)
        if not region:
            continue
        first, row, _, _ = range_boundaries(region)
        cell = sheet.cell(row, first)
        usable = options.get("usable") or region_width_pt(sheet, region)
        base = options.get("base") or cell.font.sz or 11
        size = fit_font_size(cell.value, usable, base, options.get("min", 3.5))
        font = copy(cell.font)
        font.sz = size
        cell.font = font
        alignment = copy(cell.alignment)
        alignment.shrink_to_fit = False
        cell.alignment = alignment


def snap_axis(values, limit, tolerance=5):
    ordered = sorted(max(0, min(float(limit), float(x))) for x in values)
    groups = []
    for value in ordered:
        if groups and value - groups[-1][-1] <= tolerance:
            groups[-1].append(value)
        else:
            groups.append([value])
    return sorted(set(round(sum(group) / len(group), 2) for group in groups))


def nearest(axis, value):
    return min(range(len(axis)), key=lambda i: abs(axis[i] - value))


def reconstruct_sheet(book: Workbook, page: Page, title: str):
    sheet = book.create_sheet(title[:31])
    texts = [text for text in page.texts if not text.excluded]
    # Real enclosed cells provide topology; free text and unbordered forms retain positions.
    cells = page.cells
    inside = set()
    assignments = [[] for _ in cells]
    for index, text in enumerate(texts):
        x1, y1, x2, y2 = text.bbox
        candidates = [(i, (b[2] - b[0]) * (b[3] - b[1])) for i, b in enumerate(cells)
                      if b[0] - 3 <= (x1 + x2) / 2 <= b[2] + 3 and b[1] - 3 <= (y1 + y2) / 2 <= b[3] + 3]
        if candidates:
            i = min(candidates, key=lambda pair: pair[1])[0]
            assignments[i].append(text)
            inside.add(index)
    regions = [(bbox, assigned, True) for bbox, assigned in zip(cells, assignments)]
    regions.extend((text.bbox, [text], False) for i, text in enumerate(texts) if i not in inside)
    regions.extend((bbox, [], False) for bbox in page.graphics)
    xs = snap_axis([0, page.width] + [r[0][i] for r in regions for i in (0, 2)], page.width)
    ys = snap_axis([0, page.height] + [r[0][i] for r in regions for i in (1, 3)], page.height, 4)
    if len(xs) > 450 or len(ys) > 800:
        raise ValueError("版面过于密集，请先按区域拆分后转换")
    scale = min(1.0, 760 / page.width)
    for i in range(len(xs) - 1):
        sheet.column_dimensions[get_column_letter(i + 1)].width = max(.15, (xs[i + 1] - xs[i]) * scale / 7)
    for i in range(len(ys) - 1):
        sheet.row_dimensions[i + 1].height = max(1, (ys[i + 1] - ys[i]) * scale * .75)
    occupied = set()
    thin = Side(style="thin", color="333333")
    # Bordered cells precede free text. Larger blank regions keep their editable merged area.
    for bbox, assigned, bordered in regions:
        c1, c2 = nearest(xs, bbox[0]) + 1, nearest(xs, bbox[2])
        r1, r2 = nearest(ys, bbox[1]) + 1, nearest(ys, bbox[3])
        c2, r2 = max(c1, c2), max(r1, r2)
        area = {(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)}
        if occupied.intersection(area):
            # Preserve content if overlapping OCR boxes cannot be safely merged.
            if assigned:
                for text in assigned:
                    cell = sheet.cell(r1, c1)
                    for merged in sheet.merged_cells.ranges:
                        if cell.coordinate in merged:
                            cell = sheet.cell(merged.min_row, merged.min_col)
                            break
                    set_value(cell, (str(cell.value) + "\n" if cell.value else "") + text.text)
            continue
        occupied.update(area)
        if c2 > c1 or r2 > r1:
            sheet.merge_cells(start_row=r1, end_row=r2, start_column=c1, end_column=c2)
        cell = sheet.cell(r1, c1)
        assigned = sorted(assigned, key=lambda t: (round(t.bbox[1] / 12), t.bbox[0]))
        content = "\n".join(t.text for t in assigned)
        if content:
            set_value(cell, content)
        height = max((t.bbox[3] - t.bbox[1] for t in assigned), default=20)
        cell.font = Font(name="宋体", size=max(8, min(22, height * scale * .72)))
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        if bordered:
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    sheet.cell(r, c).border = Border(left=thin if c == c1 else Side(), right=thin if c == c2 else Side(),
                                                    top=thin if r == r1 else Side(), bottom=thin if r == r2 else Side())
        if any(t.confidence < .85 for t in assigned):
            cell.font = Font(name="宋体", size=cell.font.sz, color="B45309")
    if page.graphics:
        source = load_page_image(page)
        for bbox in page.graphics:
            buffer = BytesIO()
            source.crop(tuple(map(int, bbox))).save(buffer, format="PNG")
            picture = ExcelImage(buffer)
            picture.width = (bbox[2] - bbox[0]) * scale
            picture.height = (bbox[3] - bbox[1]) * scale
            sheet.add_image(picture, f"{get_column_letter(nearest(xs, bbox[0]) + 1)}{nearest(ys, bbox[1]) + 1}")
    sheet.sheet_view.showGridLines = False
    sheet.print_area = f"A1:{get_column_letter(max(1, len(xs) - 1))}{max(1, len(ys) - 1)}"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.orientation = "portrait" if page.height >= page.width else "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 1
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_margins = PageMargins(left=.2, right=.2, top=.25, bottom=.25, header=0, footer=0)
    return sheet


def export_pages(pages: list[Page], directory: Path, stem: str):
    """Export extracted values and provenance, not an image-based layout imitation."""
    book = Workbook()
    first = True
    for index, page in enumerate(pages, 1):
        sheet = book.active if first else book.create_sheet()
        first = False
        sheet.title = f"第{index}页"[:31]
        sheet.append(["序号", "识别结果", "原始识别", "置信度", "来源文件", "页码", "图像区域"])
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = f"A1:G{max(1, len(page.texts) + 1)}"
        for number, item in enumerate(page.texts, 1):
            if item.excluded:
                continue
            x1, y1, x2, y2 = item.bbox
            row = sheet.max_row + 1
            sheet.append([number, None, None, item.confidence, page.source, page.number,
                          f"{x1:.0f},{y1:.0f},{x2:.0f},{y2:.0f}"])
            set_value(sheet.cell(row, 2), item.text)
            set_value(sheet.cell(row, 3), item.original)
            sheet.cell(row, 4).number_format = "0%"
        for col, width in zip("ABCDEFG", (8, 40, 40, 12, 60, 10, 28)):
            sheet.column_dimensions[col].width = width
        sheet.sheet_view.showGridLines = False
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 0
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.print_title_rows = "1:1"
        sheet.freeze_panes = "A2"
    if not book.worksheets:
        raise ValueError("没有可导出的页面")
    destination = unique_file(directory, stem)
    try:
        book.save(destination)
    except Exception:
        destination.unlink(missing_ok=True)
        raise
    finally:
        book.close()
    return destination


RECEIPT_FIELDS = {
    "电子回单号码": "D3:L3", "付款人户名": "C4:F4", "付款人账号": "C5:F5", "付款人开户行": "C6:F6",
    "收款人户名": "I4:L4", "收款人账号": "I5:L5", "收款人开户行": "I6:L6",
    "金额": "C7:F7", "金额大写": "I7:L7", "摘要": "C8:F8", "业务种类": "I8:L8", "用途": "C9:L9",
    "交易流水号": "C10:F10", "时间戳": "I10:L10", "记账码": "C12:L12",
    "记账号": "C13:D13", "记账员": "G13:H13", "记账日期": "K13:L13",
}


def create_receipt_template(directory: Path, direction: str):
    """Manually corrected editable reconstruction of the supplied image, no Excel original."""
    directory.mkdir(parents=True, exist_ok=True)
    book = Workbook()
    sheet = book.active
    sheet.title = direction
    widths = [4.2, 12, 8, 10, 8, 7, 4.2, 12, 8, 10, 8, 7]
    for index, width in enumerate(widths, 1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    for row in range(1, 14):
        sheet.row_dimensions[row].height = {1: 28, 2: 8, 3: 23, 11: 130, 12: 30, 13: 30}.get(row, 26)
    sheet.merge_cells("A1:L1")
    sheet["A1"] = f"汇款记录登记（{direction}）"
    sheet["A1"].font = Font(name="宋体", size=18)
    sheet["A1"].alignment = Alignment(horizontal="center", vertical="center")
    sheet.merge_cells("A3:C3")
    sheet["A3"] = "电子回单号码："
    regions = {
        "A4:A6": "付款人", "B4:B4": "户名", "B5:B5": "账号", "B6:B6": "开户银行",
        "G4:G6": "收款人", "H4:H4": "户名", "H5:H5": "账号", "H6:H6": "开户银行",
        "A7:B7": "金额", "G7:H7": "金额（大写）", "A8:B8": "摘要", "G8:H8": "业务（产品）种类",
        "A9:B9": "用途", "A10:B10": "交易流水号", "G10:H10": "时间戳",
        "A11:B12": "", "C11:J11": "", "K11:L11": "",
        "A13:B13": "记账号", "E13:F13": "记账员", "I13:J13": "记账日期",
    }
    for region in RECEIPT_FIELDS.values():
        regions[region] = ""
    thin = Side(style="thin", color="333333")
    for region, label in regions.items():
        c1, r1, c2, r2 = range_boundaries(region)
        if c1 != c2 or r1 != r2:
            sheet.merge_cells(region)
        cell = sheet.cell(r1, c1)
        cell.value = label
        cell.font = Font(name="宋体", size=10)
        cell.alignment = Alignment(horizontal="center" if label else "left", vertical="center", wrap_text=True)
        if r1 >= 4:
            for row in range(r1, r2 + 1):
                for col in range(c1, c2 + 1):
                    sheet.cell(row, col).border = Border(left=thin if col == c1 else Side(), right=thin if col == c2 else Side(),
                                                        top=thin if row == r1 else Side(), bottom=thin if row == r2 else Side())
    sheet.sheet_view.showGridLines = False
    sheet.print_area = "A1:L13"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.orientation = "portrait"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 1
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_margins = PageMargins(left=.45, right=.45, top=.5, bottom=.5)
    destination = unique_file(directory, direction)
    book.save(destination)
    book.close()
    config = {"name": f"回单-{direction}", "kind": "receipt", "workbook": destination.name, "sheet": direction,
              "direction": direction, "required": ["付款人户名", "付款人账号", "付款人开户行", "收款人户名", "收款人账号", "收款人开户行", "金额", "时间戳"],
              "fields": RECEIPT_FIELDS, "mappings_confirmed": False, "mappings": {}}
    config_path = destination.with_suffix(".json")
    save_json(config_path, config)
    return config_path


def load_template(path: Path):
    config = json.loads(path.read_text(encoding="utf-8"))
    if is_pdf_template(config):
        bg_path = validate_pdf_config(config, path)
        return config, bg_path
    if config.get("kind") == "detail":
        detail = config.get("detail")
        if not isinstance(detail, dict) or not detail:
            raise ValueError("明细表模板缺少 detail 段")
        for key in ("rows_per_page", "start_row", "columns"):
            if key not in detail:
                raise ValueError(f"明细表模板缺少 detail.{key}")
        columns = detail["columns"]
        if not isinstance(columns, dict) or not columns:
            raise ValueError("明细表模板 detail.columns 不能为空")
        fields_in_columns = []
        for col, field in columns.items():
            try:
                if column_index_from_string(str(col)) < 1:
                    raise ValueError
            except Exception as exc:
                raise ValueError(f"明细表模板 detail.columns 列号无效：{col}") from exc
            if not str(field or "").strip():
                raise ValueError(f"明细表模板 detail.columns.{col} 缺少字段名")
            fields_in_columns.append(str(field))
        if len(set(fields_in_columns)) != len(fields_in_columns):
            raise ValueError("明细表模板 detail.columns 字段名重复")
        marker = detail.get("total_marker_field")
        if marker and marker not in fields_in_columns:
            raise ValueError(f"明细表模板 detail.total_marker_field 不在 columns 中：{marker}")
        for col in (detail.get("total_fields") or {}):
            try:
                column_index_from_string(str(col))
            except Exception as exc:
                raise ValueError(f"明细表模板 detail.total_fields 列号无效：{col}") from exc
        for key in ("page_no_cell", "page_total_cell"):
            if detail.get(key):
                try:
                    coordinate_from_string(str(detail[key]))
                except Exception as exc:
                    raise ValueError(f"明细表模板 detail.{key} 单元格无效：{detail[key]}") from exc
        if not config.get("workbook"):
            raise ValueError("明细表模板缺少 workbook")
        sheets = config.get("sheets") or {}
        if not sheets.get("first") or not sheets.get("next"):
            raise ValueError("明细表模板缺少 sheets.first / sheets.next")
        book_path = (path.parent / config["workbook"]).resolve()
        if not book_path.is_file():
            raise ValueError("模板 Excel 不存在")
        with book_path.open("rb") as stream:
            book = load_workbook(stream)
            try:
                for key in ("first", "next"):
                    name = sheets.get(key)
                    if name not in book.sheetnames:
                        raise ValueError(f"模板缺少工作表：{name}")
                first_sheet = book[sheets["first"]]
                field_regions = {}
                for part in ("fields", "first_fields", "tail_fields"):
                    section = config.get(part) or {}
                    if not isinstance(section, dict):
                        raise ValueError(f"明细表模板 {part} 必须是字典")
                    field_regions.update(section)
                for field, region in field_regions.items():
                    try:
                        c1, r1, c2, r2 = range_boundaries(region)
                    except Exception as exc:
                        raise ValueError(f"字段位置无效：{field}") from exc
                    if c1 < 1 or r1 < 1 or c2 > 16384 or r2 > 1048576:
                        raise ValueError(f"字段位置无效：{field}")
                    for merged in first_sheet.merged_cells.ranges:
                        if (first_sheet.cell(r1, c1).coordinate in merged
                                and (r1, c1) != (merged.min_row, merged.min_col)):
                            raise ValueError(f"字段 {field} 指向合并区域内部，请改为左上角")
            finally:
                book.close()
        return config, book_path
    book_path = (path.parent / config["workbook"]).resolve()
    if not book_path.is_file():
        raise ValueError("模板 Excel 不存在")
    reject_unsupported_shapes(book_path)
    with book_path.open("rb") as stream:
        book = load_workbook(stream)
        try:
            sheet = book[config["sheet"]]
            for field, region in config["fields"].items():
                c1, r1, c2, r2 = range_boundaries(region)
                if c1 < 1 or r1 < 1 or c2 > 16384 or r2 > 1048576:
                    raise ValueError(f"字段位置无效：{field}")
                # Field must start at a real cell, never inside another merged cell.
                for merged in sheet.merged_cells.ranges:
                    if sheet.cell(r1, c1).coordinate in merged and (r1, c1) != (merged.min_row, merged.min_col):
                        raise ValueError(f"字段 {field} 指向合并区域内部，请改为左上角")
        finally:
            book.close()
    return config, book_path


def export_record(record, config, template_path, directory, common, index, pattern=None):
    if is_pdf_template(config):
        if not config.get("mappings_confirmed"):
            raise ValueError("字段对应关系尚未确认")
        return export_pdf_receipt(record, config, template_path, directory, common, index,
                                  pattern=pattern)
    mappings = config.get("mappings", {})
    if not config.get("mappings_confirmed"):
        raise ValueError("字段对应关系尚未确认")
    direction, values, issues = validate_record(record, config, common)
    if issues:
        raise ValueError("；".join(issues))
    values = transform_template_values(values, config.get("transforms", {}))
    prefixes = config.get("prefixes") or {}
    # Load fresh for each output so drawings, print settings and styles are preserved.
    reject_unsupported_shapes(template_path)
    book = load_workbook(template_path)
    destination = None
    try:
        sheet = book[config["sheet"]]
        for field, region in config["fields"].items():
            c1, r1, _, _ = range_boundaries(region)
            value = values.get(field, "")
            prefix = prefixes.get(field, "")
            if prefix:
                # 标签和值必须同格：银行回单常把「摘要或附言：」直接写在值前面。
                text = "" if value is None else (f"{value:,.2f}" if isinstance(value, Decimal) else str(value))
                set_value(sheet.cell(r1, c1), prefix + text)
            else:
                set_value(sheet.cell(r1, c1), value)
        apply_autofit(sheet, config)
        stem = (build_export_name(pattern, values, direction, record, index, config)
                if pattern else f"{index:03d}_{direction}_{record.id[:8]}")
        destination = unique_file(directory, stem)
        book.save(destination)
    except Exception:
        if destination:
            destination.unlink(missing_ok=True)
        raise
    finally:
        book.close()
    return destination


def export_extracted(record, directory: Path, index: int):
    """One editable extraction workbook per image/PDF page or manually split record."""
    from openpyxl.styles import Alignment, Font, PatternFill

    book = Workbook()
    sheet = book.active
    sheet.title = "提取结果"
    sheet.append(["字段", "核对后内容", "原始识别", "来源位置", "状态"])
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="334155")
        cell.alignment = Alignment(vertical="center")
    for key in dict.fromkeys([*record.fields, *record.edits]):
        value = record.fields.get(key)
        current = record.text(key)
        original = value.text if value else ""
        source = value.source if value else "人工补充"
        state = "人工修正" if key in record.edits else (value.state if value else "人工补充")
        sheet.append([key, None, None, source, state])
        set_value(sheet.cell(sheet.max_row, 2), current)
        set_value(sheet.cell(sheet.max_row, 3), original)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for col, width in zip("ABCDE", (24, 45, 45, 68, 18)):
        sheet.column_dimensions[col].width = width
    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    sheet.sheet_view.showGridLines = False
    destination = unique_file(directory, f"{index:03d}_提取结果_{record.id[:8]}")
    try:
        book.save(destination)
    except Exception:
        destination.unlink(missing_ok=True)
        raise
    finally:
        book.close()
    return destination


def validate_record(record, config, common):
    mappings = config.get("mappings", {})
    # Mapping confirmation is a template-level prerequisite. Do not expand an
    # empty/unconfirmed mapping into a misleading list of missing business
    # fields; those fields cannot be evaluated until their source columns are
    # explicitly mapped and saved.
    if not config.get("mappings_confirmed"):
        return "", {}, ["模板字段对应尚未确认：请先点击主界面的“字段对应”并确认保存"]
    if is_pdf_template(config):
        return validate_pdf_record(record, config, common)
    if config.get("kind") == "receipt":
        direction, values, issues = direction_and_issues(record, mappings, common)
        if config.get("direction") and direction != config["direction"]:
            issues.append(f"记录方向与模板 {config['direction']} 不符")
    else:
        direction = "表单"
        values = mapped_values(record, mappings, common)
        issues = []
        for target, source in mappings.items():
            value = record.fields.get(source)
            if value and source not in record.edits and source not in record.confirmed and value.state not in ("ok", "blank"):
                issues.append(f"{target}：来源{value.state}，需修改或确认")
    for field in config.get("required", []):
        if field in config.get("transforms", {}):
            try:
                if config["transforms"][field] in ("金额", "大写", "回单金额") and values.get(field) not in (None, ""):
                    money(values[field])
            except ValueError as exc:
                issues.append(f"{field}：{exc}")
        if values.get(field) is None or values.get(field) == "":
            issues.append(f"缺少必填字段：{field}")
    return direction, values, issues
