"""明细表（kind="detail"）工作簿引擎。

整批记录填进一份可编辑的 xlsx 模板工作簿：按每页行数切分，每页一个工作表
（首页 + 克隆续页），最后一页保留合计行，页码逐页写入。版式、列宽、行高、
合并格与打印设置全部来自模板工作簿本身；字段坐标、列映射、合计字段来自
模板 JSON 的 fields / detail / mappings。PDF 交给 pdf_export 整簿转换，
不绘制印章、二维码或校验码。

PyMuPDF 在本模块只用于校验 WPS/Excel 转出的 PDF 页数（防止首次读取新工作簿
偶发缩放/多页），不参与任何版式绘制。
"""
from __future__ import annotations

from copy import copy
from decimal import Decimal, InvalidOperation
from pathlib import Path
import uuid

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries
from openpyxl.utils.cell import coordinate_from_string

from .domain import mapped_values, unique_file
from .pdf_export import (convert_excel_to_pdf, finalize_pdf_layout,
                         normalize_hairline_strokes, trim_pdf_pages)
from .workbooks import fit_font_size

# 数字格式里含这些标记的单元格按数值写入（openpyxl 直接写 Decimal），其余按文本：
# "0" 覆盖整数列（月数/人数/基数，显示为整数），"#,##0" 覆盖金额列（0.00"  "、
# #,##0.00 等，去掉千分位后是 0.00"  " 也含 "0"）。文本占位 @ 的格式不含这些标记。
MONEY_FORMAT_HINT = ("0", "#,##0")
FILE_CHECK_CODE_FIELD = "文件检验码"


def generate_file_check_code() -> str:
    """文件检验码：UUID v4 去掉横杠并转大写（32 位十六进制，与官方样式一致）。"""
    return uuid.uuid4().hex.upper()


def resolve_workbook_path(config: dict, template_path) -> Path:
    """模板工作簿路径：模板配置 JSON 旁边的 workbook，或直接给的 xlsx。"""
    path = Path(template_path)
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        return path
    name = config.get("workbook")
    if not name:
        raise ValueError("明细表模板缺少 workbook 配置")
    return path.parent / name


def to_decimal(value):
    if value is None:
        return None
    text = str(value).strip().replace(",", "").replace("，", "")
    if not text:
        return None
    try:
        number = Decimal(text)
    except InvalidOperation:
        return None
    return number if number.is_finite() else None


def total_marker_field(config: dict) -> str:
    """判定源表合计行只看这一列（模板 detail.total_marker_field，默认序号列）。"""
    detail = config.get("detail") or {}
    field = detail.get("total_marker_field")
    if field:
        return field
    columns = detail.get("columns") or {}
    return columns.get("A", "序号")


def is_total_row(values: dict, config: dict) -> bool:
    """源表合计行判定：仅当指定判定列的取值以「合计」开头。"""
    value = values.get(total_marker_field(config))
    return str(value or "").strip().startswith("合计")


def detail_rows(records, config: dict, common: dict) -> list[dict]:
    """按 mappings 取数，剔除空白行与源表自带合计行，缺省序号按顺序补齐。"""
    mappings = config.get("mappings", {})
    rows = [mapped_values(record, mappings, common) for record in records]
    rows = [row for row in rows
            if any(str(value).strip() for value in row.values() if value is not None)
            and not is_total_row(row, config)]
    for index, row in enumerate(rows, 1):
        if not str(row.get("序号", "")).strip():
            row["序号"] = str(index)
    return rows


def compute_totals(rows: list[dict], config: dict) -> dict[str, Decimal | None]:
    """按 detail.total_fields 对全部明细行重算合计；没有任何数值时返回 None。"""
    totals: dict[str, Decimal | None] = {}
    for field in (config.get("detail", {}).get("total_fields") or {}).values():
        total = Decimal("0")
        seen = False
        for row in rows:
            number = to_decimal(row.get(field, ""))
            if number is None:
                continue
            total += number
            seen = True
        totals[field] = total if seen else None
    return totals


def summary_amount(totals: dict[str, Decimal | None], config: dict) -> Decimal:
    detail = config.get("detail") or {}
    preferred_summary = detail.get("summary_field")
    if preferred_summary and preferred_summary in totals:
        return totals[preferred_summary] or Decimal("0.00")
    fields = list((detail.get("total_fields") or {}).values())
    for preferred in ("缴费总金额", "合计金额"):
        if preferred in totals:
            return totals[preferred] or Decimal("0.00")
    if fields:
        return totals.get(fields[-1]) or Decimal("0.00")
    return Decimal("0.00")


def paginate_rows(rows: list[dict], config: dict) -> list[list[dict]]:
    """按模板分页配置把明细行切成每页一组（与 build_detail_workbook 的写入分页一致）。

    首页最多 rows_per_page 条；续页每页 next_rows_per_page 条（首页续页可不同）；
    尾页最多 tail_rows_per_page 条（缺省为续页容量）。续页剩余 tail+1..next 条时
    数据排满当前页、不写合计，另起一页空数据页只放合计与签名。
    """
    detail = config.get("detail") or {}
    per_page = int(detail.get("rows_per_page", 0))
    if not per_page:
        raise ValueError("明细表模板缺少 detail.rows_per_page")
    next_per_page = int(detail.get("next_rows_per_page") or per_page)
    tail_per_page = int(detail.get("tail_rows_per_page") or next_per_page)
    chunks: list[list[dict]] = []
    position = 0
    while position < len(rows) or not chunks:
        left = len(rows) - position
        first_page = not chunks
        if first_page:
            take = min(per_page, left)          # 首页（最多 per_page 条）
        elif left > next_per_page:
            take = next_per_page                # 还剩超过一页：续页排满
        elif left <= tail_per_page:
            take = left                         # 尾页（数据 + 合计 + 签名同页放得下）
        else:
            # tail < left <= next：数据排满当前续页但不写合计/签名，
            # 合计/签名另起一页（续页表头格式 + 空数据区 + 合计 + 签名）
            take = left
        chunk = rows[position:position + take]
        chunks.append(chunk)
        position += len(chunk)
        if (not first_page and position == len(rows)
                and tail_per_page < len(chunk) <= next_per_page):
            chunks.append([])
            break
    return chunks


def _write_value(cell, value):
    if value is None or str(value).strip() == "":
        cell.value = None
        return
    number_format = cell.number_format or "General"
    if any(hint in number_format for hint in MONEY_FORMAT_HINT):
        number = to_decimal(value)
        if number is not None:
            cell.value = number
            return
    cell.value = str(value).strip()


def _delete_rows(ws, start: int, count: int):
    """删行并同步行高、合并区与合并区外框（openpyxl delete_rows 不搬这些）。"""
    if count <= 0:
        return
    moved = []
    for merged in list(ws.merged_cells.ranges):
        if merged.max_row < start:
            continue
        borders = {}
        for row in range(merged.min_row, merged.max_row + 1):
            for col in range(merged.min_col, merged.max_col + 1):
                borders[(row, col)] = copy(ws.cell(row, col).border)
        ws.unmerge_cells(str(merged))
        if merged.min_row >= start + count:
            moved.append((merged.min_row - count, merged.min_col,
                          merged.max_row - count, merged.max_col, borders, count, 0))
    heights = {row: ws.row_dimensions[row].height for row in range(1, ws.max_row + count + 1)}
    ws.delete_rows(start, count)
    for row in range(start, ws.max_row + count + 1):
        ws.row_dimensions[row].height = heights.get(row + count)
    for row1, col1, row2, col2, borders, row_shift, col_shift in moved:
        ws.merge_cells(start_row=row1, start_column=col1, end_row=row2, end_column=col2)
        for row in range(row1, row2 + 1):
            for col in range(col1, col2 + 1):
                ws.cell(row, col).border = borders[(row + row_shift, col + col_shift)]


def _print_bounds(ws):
    area = ws.print_area or ""
    if isinstance(area, (list, tuple)):
        area = area[0] if area else ""
    text = str(area).split("!")[-1].replace("$", "")
    if not text:
        return 1, 1, ws.max_column, ws.max_row
    return range_boundaries(text)


def _clone_layout_sheet(wb, source, title: str):
    """克隆续页工作表，并补上 copy_worksheet 不会复制的页脚、打印区域等。"""
    target = wb.copy_worksheet(source)
    target.title = title
    target.oddFooter = copy(source.oddFooter)
    target.evenFooter = copy(source.evenFooter)
    target.firstFooter = copy(source.firstFooter)
    target.oddHeader = copy(source.oddHeader)
    target.evenHeader = copy(source.evenHeader)
    target.firstHeader = copy(source.firstHeader)
    target.print_options = copy(source.print_options)
    target.sheet_view.showGridLines = source.sheet_view.showGridLines
    c1, r1, c2, r2 = _print_bounds(source)
    target.print_area = f"{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{r2}"
    return target


def build_detail_workbook(rows: list[dict], config: dict, template_path, destination,
                          meta: dict | None = None) -> dict:
    """把 rows 填进模板工作簿并保存到 destination，返回行数/页数/合计。"""
    if not config.get("mappings_confirmed"):
        raise ValueError("字段对应关系尚未确认")
    detail = config.get("detail") or {}
    for key in ("rows_per_page", "start_row", "columns"):
        if key not in detail:
            raise ValueError(f"明细表模板缺少 detail.{key}")
    per_page = int(detail["rows_per_page"])
    # 续页每页行数可与首页不同（如医保/生育 首页 12、续页 13；养老/工伤 首页 14、续页 17）。
    # 续页模板在数据区多出 delta 行，合计行、页码、尾页字段等（行号 >= total_row 的配置）
    # 在续页上整体下移 delta 行。
    next_per_page = int(detail.get("next_rows_per_page") or per_page)
    # 尾页容量（可选，缺省 = 续页每页行数）：尾页还要放合计行、签名与页脚，
    # 放不下 next_per_page 条（如养老/工伤续页 17 行，但尾页含签名+页脚最多 13 条）。
    # 续页剩余 tail+1..next 条时：该页照常排满（不输出合计行/签名），再按续页表头格式
    # 另起一页只放合计行+签名（空数据页）——不再把数据拆散均分到前一页。
    tail_per_page = int(detail.get("tail_rows_per_page") or next_per_page)
    start_row = int(detail["start_row"])
    total_row = int(detail.get("total_row", start_row + per_page))
    columns = detail["columns"]
    total_fields = detail.get("total_fields") or {}
    total_text_column = detail.get("total_text_column")
    total_text_field = detail.get("total_text_field")
    page_no_cell = detail.get("page_no_cell")
    page_total_cell = detail.get("page_total_cell")
    fields = config.get("fields") or {}
    first_fields = config.get("first_fields") or {}
    tail_fields = config.get("tail_fields") or {}
    prefixes = config.get("prefixes") or {}
    suffixes = config.get("suffixes") or {}
    trailing_rows = int(detail.get("trailing_rows", 0) or 0)
    autofit = config.get("autofit") or {}
    sheets = config.get("sheets") or {}
    merged_meta = {**config.get("meta", {}), **(meta or {})}
    for alias, source in (config.get("meta_aliases") or {}).items():
        if not str(merged_meta.get(alias, "") or "").strip():
            merged_meta[alias] = merged_meta.get(source, "")
    meta_values = {key: merged_meta.get(key, "") for key in
                   (*fields.keys(), *first_fields.keys(), *tail_fields.keys())}
    # 文件检验码留空时按 UUID v4 自动生成（32 位大写、无横杠）；手填指定值仍优先保留。
    if (FILE_CHECK_CODE_FIELD in meta_values
            and not str(meta_values.get(FILE_CHECK_CODE_FIELD) or "").strip()):
        meta_values[FILE_CHECK_CODE_FIELD] = generate_file_check_code()

    workbook_path = resolve_workbook_path(config, template_path)
    if not workbook_path.is_file():
        raise FileNotFoundError(f"模板 Excel 不存在：{workbook_path}")
    book = load_workbook(workbook_path)
    try:
        first_name = sheets.get("first", "首页")
        next_name = sheets.get("next", "续页")
        if first_name not in book.sheetnames:
            raise ValueError(f"模板缺少工作表：{first_name}")
        first_sheet = book[first_name]
        next_sheet = book[next_name] if next_name in book.sheetnames else None
        bounds = {first_name: _print_bounds(first_sheet)}
        if next_sheet is not None:
            bounds[next_name] = _print_bounds(next_sheet)

        chunks = paginate_rows(rows, config)
        page_count = len(chunks)
        pages = [first_sheet]
        for index in range(1, page_count):
            if next_sheet is None:
                raise ValueError(f"模板缺少续页工作表：{next_name}")
            pages.append(_clone_layout_sheet(book, next_sheet, f"__page{index + 1}"))
        if next_sheet is not None:
            book.remove(next_sheet)

        autofit_columns = {field: col for col, field in columns.items()}
        totals = compute_totals(rows, config)
        first_record = rows[0] if rows else {}

        def fill_sheet(ws, page_index, chunk, is_last):
            capacity = per_page if page_index == 0 else next_per_page
            delta = capacity - per_page if page_index > 0 else 0
            page_total_row = total_row + delta
            total_shift = 0
            # 本页没填满的空白数据行直接删掉（尾页，或尾页放不下时拆出的前一页）：
            # 数据区末尾删 unused 行；非尾页再删合计行及其随行。二者之后的行号统一上移。
            unused = capacity - len(chunk)
            if unused > 0:
                _delete_rows(ws, start_row + len(chunk), unused)
                total_shift += unused
            if not is_last:
                _delete_rows(ws, page_total_row - total_shift, 1 + trailing_rows)
                total_shift += 1 + trailing_rows

            def translate(row: int) -> int:
                return row - total_shift if row >= page_total_row else row

            def template_row(row: int) -> int:
                """配置坐标（按首页模板行号）换算到当前页模板：续页合计行及以下 +delta。"""
                return row + delta if delta and row >= total_row else row

            def place_field(field, region):
                col1, row1, _, _ = range_boundaries(region)
                value = meta_values.get(field, "")
                text = "" if value is None else str(value)
                cell = ws.cell(translate(template_row(row1)), col1)
                prefix, suffix = prefixes.get(field, ""), suffixes.get(field, "")
                cell.value = (prefix + text + suffix) if (prefix or suffix or text) else None

            for field, region in fields.items():
                place_field(field, region)
            if page_index == 0:
                for field, region in first_fields.items():
                    place_field(field, region)
            if is_last:
                for field, region in tail_fields.items():
                    place_field(field, region)

            for offset, row in enumerate(chunk):
                excel_row = start_row + offset
                for col, field in columns.items():
                    _write_value(ws[f"{col}{excel_row}"], row.get(field, ""))
                for field, options in autofit.items():
                    col = autofit_columns.get(field)
                    if not col:
                        continue
                    cell = ws[f"{col}{excel_row}"]
                    if cell.value in (None, ""):
                        continue
                    size = fit_font_size(str(cell.value), options.get("usable"),
                                         options.get("base"), options.get("min", 6))
                    font = copy(cell.font)
                    font.sz = size
                    cell.font = font
                    alignment = copy(cell.alignment)
                    alignment.shrink_to_fit = False
                    cell.alignment = alignment

            if is_last:
                total_row_now = translate(page_total_row)
                if total_text_column and total_text_field:
                    text = str(first_record.get(total_text_field, "") or "").strip()
                    ws[f"{total_text_column}{total_row_now}"] = text or None
                for col, field in total_fields.items():
                    value = totals.get(field)
                    ws[f"{col}{total_row_now}"] = value if value is not None else None

            if page_no_cell:
                col, row = coordinate_from_string(page_no_cell)
                ws.cell(translate(template_row(int(row))), column_index_from_string(col)).value = f"第{page_index + 1}页"
            if page_total_cell:
                col, row = coordinate_from_string(page_total_cell)
                ws.cell(translate(template_row(int(row))), column_index_from_string(col)).value = f"共{page_count}页"

            c1, r1, c2, r2 = bounds[first_name if page_index == 0 else next_name]
            ws.print_area = f"{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{max(r1, r2 - total_shift)}"

        for index, (ws, chunk) in enumerate(zip(pages, chunks)):
            fill_sheet(ws, index, chunk, index == page_count - 1)
        for index, ws in enumerate(pages, 1):
            ws.title = f"第{index}页"
        destination = Path(destination)
        destination.parent.mkdir(parents=True, exist_ok=True)
        book.save(destination)
    except Exception:
        Path(destination).unlink(missing_ok=True)
        raise
    finally:
        book.close()
    return {
        "rows": len(rows),
        "pages": page_count,
        "totals": {field: (f"{value:,.2f}" if value is not None else "") for field, value in totals.items()},
        "amount": f"{summary_amount(totals, config):,.2f}",
    }


def _validate_detail_pdf(pdf_path: Path, expected_pages: int):
    """只校验整簿转出的 PDF 页数；PyMuPDF 仅用于读取页数，不参与绘制。"""
    try:
        import pymupdf
    except ImportError:
        return
    doc = pymupdf.open(pdf_path)
    try:
        if len(doc) != expected_pages:
            raise ValueError(f"PDF 页数异常：期望 {expected_pages} 页，实际 {len(doc)} 页")
    finally:
        doc.close()


def finalize_detail_pdf(pdf_path, expected_pages: int, page_size: dict | None = None):
    """校验 PDF 页数，并把表格线统一成 0.5pt、按模板裁纸；页数不符抛 ValueError。"""
    pdf_path = Path(pdf_path)
    _validate_detail_pdf(pdf_path, expected_pages)
    width_pt, height_pt = (page_size.get("width_pt"), page_size.get("height_pt")) \
        if isinstance(page_size, dict) else (None, None)
    finalize_pdf_layout(pdf_path, width_pt, height_pt)
    return pdf_path


def _convert_with_check(xlsx_path: Path, pdf_desired: Path, expected_pages: int,
                        page_size: dict | None = None) -> Path:
    # WPS 首次读取新写出的工作簿偶发列宽缩放异常，转换后校验页数/页面尺寸再重试。
    last_error = None
    for _ in range(3):
        pdf_path = convert_excel_to_pdf(xlsx_path, pdf_desired)
        try:
            return finalize_detail_pdf(pdf_path, expected_pages, page_size)
        except ValueError as exc:
            last_error = exc
            Path(pdf_path).unlink(missing_ok=True)
    raise last_error


def export_detail_workbook(records, config: dict, template_path, directory: Path, common: dict,
                           stem: str | None = None):
    """整批导出：一份 xlsx 工作簿 + 一份整簿转出的 PDF。返回（xlsx, pdf, 汇总）。"""
    if not config.get("mappings_confirmed"):
        raise ValueError("字段对应关系尚未确认")
    rows = detail_rows(records, config, common)
    meta_keys = (set(config.get("fields") or {}) | set(config.get("first_fields") or {})
                 | set(config.get("tail_fields") or {}))
    meta = {key: (common.get(key) or config.get("meta", {}).get(key, ""))
            for key in meta_keys}
    directory = Path(directory)
    directory.mkdir(parents=True, exist_ok=True)
    stem = stem or config.get("name", "明细表")
    xlsx_path = unique_file(directory, stem, ".xlsx")
    try:
        summary = build_detail_workbook(rows, config, template_path, xlsx_path, meta)
    except Exception:
        xlsx_path.unlink(missing_ok=True)
        raise
    summary["pdf_error"] = ""
    try:
        pdf_path = _convert_with_check(xlsx_path, xlsx_path.with_suffix(".pdf"), summary["pages"],
                                       config.get("pdf_page"))
    except Exception as exc:
        # PDF 转换失败不回滚已生成的 xlsx，由调用方分别报告 Excel / PDF 状态。
        pdf_path = ""
        summary["pdf_error"] = str(exc)
    return xlsx_path, pdf_path, summary
