from __future__ import annotations

from datetime import datetime
from hashlib import sha256
from pathlib import Path
import re
import uuid
from decimal import Decimal, InvalidOperation

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from .domain import money, unique_file
from .version import app_version


SOURCE_PATTERN = re.compile(r"^(.*?)\s+\|\s+(.*?)!([A-Z]{1,3})(\d+)$")


def parse_source(source: str):
    match = SOURCE_PATTERN.match(source.strip())
    if not match:
        return "", "", ""
    return match.group(1), match.group(2), int(match.group(4))


def _hash_file(path: str, cache: dict[str, str]):
    if not path:
        return ""
    resolved = str(Path(path))
    if resolved not in cache:
        try:
            digest = sha256()
            with Path(resolved).open("rb") as stream:
                for chunk in iter(lambda: stream.read(1024 * 1024), b""):
                    digest.update(chunk)
            cache[resolved] = digest.hexdigest()
        except OSError:
            cache[resolved] = "不可读取"
    return cache[resolved]


def _source_details(record):
    source = next((value.source for value in record.fields.values() if value.source), "")
    return parse_source(source)


def build_batch_manifest(items, directory: Path, batch_id: str | None = None, detail_exports=None):
    """Write an audit workbook without duplicating customer field values.

    明细表整批只产出一份工作簿 + 一份 PDF：detail_exports 每项记一条产出
    （输出文件、PDF、明细行数、合计金额），不再让每条记录共用同一个 output。
    """
    detail_exports = list(detail_exports or [])
    batch_id = batch_id or uuid.uuid4().hex[:12].upper()
    directory = Path(directory)
    book = Workbook()
    summary = book.active
    summary.title = "批次汇总"
    detail = book.create_sheet("导出明细")
    summary.append(["项目", "内容"])
    detail_records = sum(int(entry.get("records", entry.get("rows", 0)) or 0) for entry in detail_exports)
    total_records = len(items) + detail_records
    summary_rows = [
        ("批次号", batch_id), ("导出时间", datetime.now().astimezone().isoformat(timespec="seconds")),
        ("程序版本", app_version()), ("总记录数", total_records),
    ]
    counts = {}
    amount_total = Decimal("0")
    hash_cache = {}

    def add_amount(amount):
        nonlocal amount_total
        try:
            if amount not in (None, ""):
                parsed_amount = money(amount)
                if parsed_amount is not None:
                    amount_total += parsed_amount
        except (InvalidOperation, TypeError, ValueError):
            pass

    detail.append(["序号", "状态", "失败原因", "输出文件", "模板", "模板 SHA-256",
                   "源工作簿", "工作表", "源行号", "来源 SHA-256", "金额", "人工修改字段", "PDF 状态", "PDF 输出文件",
                   "明细行数", "合计金额"])
    for item in items:
        record = item["record"]
        status = item["status"]
        counts[status] = counts.get(status, 0) + 1
        source_path, sheet_name, row_number = _source_details(record)
        template_path = item.get("template_path", "")
        amount = item.get("amount", "")
        add_amount(amount)
        detail.append([item.get("index", ""), status, item.get("reason", ""), item.get("output", ""),
                       item.get("template", ""), _hash_file(template_path, hash_cache),
                       source_path, sheet_name, row_number, _hash_file(source_path, hash_cache), amount,
                       "、".join(sorted(record.edits)), item.get("pdf_status", "未导出"), item.get("pdf_output", ""),
                       "", ""])
    for index, entry in enumerate(detail_exports, 1):
        status = entry.get("status", "成功")
        records = int(entry.get("records", entry.get("rows", 0)) or 0)
        counts[status] = counts.get(status, 0) + records
        amount = entry.get("amount", "")
        add_amount(amount)
        rows = entry.get("rows", 0)
        detail.append([entry.get("label", "明细表") if len(detail_exports) == 1 else f"明细表{index}",
                       status, entry.get("reason", ""), entry.get("xlsx", ""),
                       entry.get("template", ""), _hash_file(entry.get("template_path", ""), hash_cache),
                       "", "", "", "", amount, "", entry.get("pdf_status", "未导出"), entry.get("pdf", ""),
                       rows, amount])
    summary_rows.extend((f"状态-{status}", count) for status, count in sorted(counts.items()))
    summary_rows.extend([("金额合计", str(amount_total)), ("记录数合计", total_records)])
    for index, entry in enumerate(detail_exports, 1):
        label = "明细表" if len(detail_exports) == 1 else f"明细表{index}"
        summary_rows.extend([
            (f"{label}-产出文件", entry.get("xlsx", "")),
            (f"{label}-PDF文件", entry.get("pdf", "")),
            (f"{label}-明细行数", entry.get("rows", 0)),
            (f"{label}-合计金额", entry.get("amount", "")),
            (f"{label}-PDF状态", entry.get("pdf_status", "未导出")),
        ])
        if entry.get("pdf_error"):
            summary_rows.append((f"{label}-PDF失败原因", entry.get("pdf_error", "")))
        for field, value in (entry.get("totals") or {}).items():
            summary_rows.append((f"{label}-合计-{field}", value))
    for row in summary_rows:
        summary.append(list(row))
    for sheet in (summary, detail):
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions if sheet is detail else "A1:B1"
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="177E73")
        for column in sheet.columns:
            width = min(64, max(12, max(len(str(cell.value or "")) for cell in column) + 2))
            sheet.column_dimensions[column[0].column_letter].width = width
    output = unique_file(directory, f"批次清单_{batch_id}")
    try:
        book.save(output)
    except Exception:
        output.unlink(missing_ok=True)
        raise
    finally:
        book.close()
    return output
