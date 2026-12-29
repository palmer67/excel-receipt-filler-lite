"""缴费明细批量（按文件）：一个源 Excel 生成一份明细表工作簿 + PDF。

正式数据通常按「险种文件夹 / 月份文件」组织（如 工伤保险/焦点202605工伤保险-GH.xlsx，
一个文件夹 7 个月 7 个文件）。本模块把一个或几个文件夹里的每个 xlsx 当作独立一单：

- 按文件名 / 文件夹名关键词自动匹配已加载的明细模板（养老 / 工伤 / 医保 / 生育），
  也可以在界面上手动指定模板；
- 从源表表头与页脚读取模板需要的元信息（文件检验码、经办日期、社保编码、单位名称、
  单位编号、打印日期、缴费期间、险种类型），文件检验码不再随机生成；
- 明细范围固定为「数据起始行 → 合计行前一行」，按模板 mappings 取数并重算合计；
- 导出前逐项校验（列头、行数、序号、必填、合计与源表合计行、险种类型、费款所属期、
  文件名月份、元信息、输出重名），任何一项不通过都不进入导出；
- 底层导出默认写《批量导出核对表.csv》（界面「明细批量导出」统一命名模式传 write_report=False 不写说明 CSV，
  按「{单位简称}_{险种}_{起YYYYMM}-{止YYYYMM}_明细表」文件夹 + 「{险种简称}_{YYYYMM}」文件 + 同名 ZIP 输出）。
"""
from __future__ import annotations

from copy import deepcopy
from dataclasses import dataclass, field
from datetime import date, datetime, time
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
import csv
import queue as queue_module
import re
import shutil
import tempfile
import threading

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from .detail_workbook import (
    build_detail_workbook, compute_totals, detail_rows, finalize_detail_pdf, paginate_rows,
    summary_amount, to_decimal, total_marker_field,
)
from .domain import Record
from .excel_input import cell_value, read_excel, trailing_note_rows
from .pdf_export import PdfConverter, abort_active_converters

AUTO_TEMPLATE = "按文件名自动识别"
REPORT_NAME = "批量导出核对表.csv"
EXPORT_FORMATS = ("both", "pdf", "xlsx")
EXPORT_FORMAT_LABELS = {"both": "全部导出（xlsx + PDF）", "pdf": "仅导出 PDF", "xlsx": "仅导出 xlsx"}
_XLSX_SUFFIXES = (".xlsx", ".xlsm")
_TEMPLATE_KEYWORD_ALIASES = {"医保": ("医疗", "医保")}
_ROW_KIND_KEYWORDS = {"医保": "医疗", "医疗": "医疗", "养老": "养老", "工伤": "工伤", "生育": "生育"}
_ID_PATTERN = re.compile(r"^(?:\d{15}|\d{17}[\dXx])$")

_DATE_RE = r"[0-9]{4}\s*年\s*[0-9]{1,2}\s*月\s*[0-9]{1,2}\s*日|[0-9]{4}[-/.]\s*[0-9]{1,2}[-/.]\s*[0-9]{1,2}"

_LABEL_PATTERNS = {
    "文件检验码": r"文件检验码\s*[：:]\s*([0-9A-Za-z]+)",
    "社保编码": r"社保编码\s*[：:]\s*([0-9A-Za-z]+)",
    "单位编号": r"单位编号\s*[：:]\s*([0-9A-Za-z]+)",
    "经办日期": rf"经办日期\s*[：:]\s*({_DATE_RE})",
    "打印日期": rf"打印日期\s*[：:]\s*({_DATE_RE})",
    "单位名称": r"单位名称\s*[：:]\s*(.+)$",
    "险种类型": r"险种类型\s*[：:]\s*(.+)$",
}


@dataclass
class BatchDetailItem:
    """一个源文件对应的一单（一份明细表 xlsx + PDF）。"""

    path: Path
    relative: str
    template_name: str = ""
    template_path: Path | None = None
    config: dict | None = None
    sheet: str = ""
    period: str = ""
    period_code: str = ""
    rows_count: int = 0
    amount: str = ""
    pages: int = 0
    output_stem: str = ""
    meta: dict = field(default_factory=dict)
    extracted_meta: dict = field(default_factory=dict)
    meta_overrides: dict = field(default_factory=dict)
    row_overrides: dict = field(default_factory=dict)
    missing_fields: list[str] = field(default_factory=list)
    headers: list = field(default_factory=list)
    first_row: int = 0
    last_row: int = 0
    source_total_values: dict = field(default_factory=dict)
    expected_row_count: int | None = None
    filter_note: str = ""
    missing_headers: list = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    records: list = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return not self.errors

    @property
    def status_text(self) -> str:
        if self.errors:
            return "；".join(self.errors)
        if self.warnings:
            return "通过（提示：" + "；".join(self.warnings) + "）"
        return "通过"


def _text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, float):
        return str(int(value)) if value.is_integer() else format(value, ".15g")
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    return str(value).strip()


def normalize_checkbox(text: str) -> str:
    """把官方源表勾选文本规范成模板固定格式（去掉括号内外多余空格）：

    「企业养老  [√] 工伤保险 [    ]」→「企业养老[√]工伤保险[ ]」。
    """
    compact = re.sub(r"\s+", "", str(text or ""))
    compact = re.sub(r"\[(?:√|✓|✔)\]", "[√]", compact)
    return compact.replace("[]", "[ ]")


def _compact(value) -> str:
    return re.sub(r"\s+", "", _text(value))


def template_keywords(config: dict) -> tuple[str, ...]:
    """自动识别用的关键词：模板 batch.keywords 优先，否则由模板名推出（医保→医疗/医保）。"""
    explicit = (config.get("batch") or {}).get("keywords")
    if explicit:
        return tuple(str(item).strip() for item in explicit if str(item).strip())
    base = str(config.get("name") or "").replace("缴费明细", "").strip()
    if not base:
        return ()
    return _TEMPLATE_KEYWORD_ALIASES.get(base, (base,))


def match_detail_template(relative: str, templates) -> tuple[tuple[dict, Path] | None, str]:
    """按文件名（优先）或相对路径里的险种关键词匹配明细模板。"""
    path = Path(relative)
    filename = path.name.lower()
    full = relative.lower().replace("\\", "/")

    def hits(text: str):
        found = []
        for template in templates:
            config, _ = template
            keywords = template_keywords(config)
            if keywords and any(keyword.lower() in text for keyword in keywords):
                found.append(template)
        return found

    matched = hits(filename) or hits(full)
    if len(matched) == 1:
        return matched[0], ""
    if not matched:
        return None, "文件名/文件夹名里没有识别出险种（养老/工伤/医疗/生育），请在模板下拉里手动指定"
    names = "、".join(str(template[0].get("name") or "") for template in matched)
    return None, f"文件名/文件夹名同时命中多个模板（{names}），请在模板下拉里手动指定"


def list_source_files(folder: Path, recursive: bool = True, exclude=None) -> list[Path]:
    """列出待处理的 xlsx / xlsm（跳过 Excel/WPS 锁文件 ~$、输出目录、批次导出文件夹与隐藏文件）。

    exclude 支持单个路径或路径列表；同时自动跳过名称以「_明细表」「_叠图版」结尾的批次目录，
    避免输出目录位于源文件夹内时把已导出的成品 xlsx 再次当作源表扫描。
    """
    folder = Path(folder)
    if exclude is None:
        excluded = []
    elif isinstance(exclude, (str, Path)):
        excluded = [Path(exclude).resolve()]
    else:
        excluded = [Path(item).resolve() for item in exclude if item]

    def is_excluded(path: Path) -> bool:
        resolved = path.resolve()
        for ex in excluded:
            try:
                if resolved.is_relative_to(ex):
                    return True
            except (OSError, ValueError):
                continue
        try:
            for parent_dir in path.relative_to(folder).parents:
                # relative_to(folder).parents 从直接父目录一路到 "."，不含 folder 本身
                if str(parent_dir) != "." and (
                        parent_dir.name.endswith("_明细表") or parent_dir.name.endswith("_叠图版")):
                    return True
        except ValueError:
            pass
        return False

    iterator = folder.rglob("*") if recursive else folder.iterdir()
    files = []
    for path in iterator:
        if not path.is_file() or path.suffix.lower() not in _XLSX_SUFFIXES:
            continue
        if path.name.startswith("~$") or path.name.startswith("."):
            continue
        if is_excluded(path):
            continue
        files.append(path)

    def sort_key(path: Path):
        relative = str(path.relative_to(folder)).replace("\\", "/")
        return [int(part) if part.isdigit() else part.lower() for part in re.split(r"(\d+)", relative)]

    return sorted(files, key=sort_key)


def _read_sheet_values(path: Path, sheet_name: str | None = None) -> tuple[str, list[list]]:
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet_name and sheet_name in book.sheetnames:
            sheet = book[sheet_name]
        elif book.worksheets:
            sheet = book.worksheets[0]
        else:
            raise ValueError("工作簿里没有工作表")
        rows = [list(row) for row in sheet.iter_rows(values_only=True)]
        width = max((len(row) for row in rows), default=0)
        return sheet.title, [row + [None] * (width - len(row)) for row in rows]
    finally:
        book.close()


def _headers_from_row(row) -> list[str]:
    """与 excel_input.read_excel 完全一致的列名规则（空表头叫 列N，重名加 (2)）。"""
    raw = [str(value).strip() if value is not None else f"列{i}" for i, value in enumerate(row, 1)]
    counts: dict[str, int] = {}
    headers = []
    for name in raw:
        counts[name] = counts.get(name, 0) + 1
        headers.append(name if counts[name] == 1 else f"{name} ({counts[name]})")
    return headers


def extract_source_meta(rows, config: dict) -> dict[str, str]:
    """从源表所有单元格里按标签提取模板需要的表头/页脚元信息。

    支持「标签：值」在同一个格里的多组标签（如生育 A3 同时有单位编号与单位名称）、
    缴费期间取以模板 suffix 结尾的标题单元格、险种类型规范勾选空格。
    """
    texts = []
    for row in rows:
        for value in row:
            text = _text(value)
            if text:
                texts.append(text)
    keys = (set(config.get("fields") or {}) | set(config.get("first_fields") or {})
            | set(config.get("tail_fields") or {}))
    keys -= set((config.get("meta_aliases") or {}).keys())
    suffixes = config.get("suffixes") or {}
    meta: dict[str, str] = {}
    for key in keys:
        pattern = _LABEL_PATTERNS.get(key)
        found = ""
        suffix = str(suffixes.get(key, "") or "").strip()
        if suffix and not pattern:
            # 缴费期间：标题单元格 = 「2026年05月至2026年05月」+「社会保险缴费明细表」
            for text in texts:
                if text.endswith(suffix):
                    found = text[: -len(suffix)].strip()
                    break
            if not found:
                for text in texts:
                    period_match = re.search(
                        r"(\d{4}\s*年\s*\d{1,2}\s*月\s*(?:至|—|-|~)\s*\d{4}\s*年\s*\d{1,2}\s*月)", text)
                    if period_match:
                        found = re.sub(r"\s+", "", period_match.group(1))
                        break
        if not found and pattern:
            regex = re.compile(pattern)
            for text in texts:
                match = regex.search(text)
                if match:
                    found = match.group(1).strip()
                    break
        if not found and not pattern and not suffix:
            regex = re.compile(rf"{re.escape(key)}\s*[：:]\s*(.+)$")
            for text in texts:
                match = regex.search(text)
                if match:
                    found = match.group(1).strip()
                    break
        if key == "险种类型" and found:
            found = normalize_checkbox(found)
        if key in ("经办日期", "打印日期") and found:
            found = re.sub(r"\s+", "", found)
        if found:
            meta[key] = found
    return meta


def _row_kind_keyword(config: dict) -> str:
    base = str(config.get("name") or "").replace("缴费明细", "").strip()
    return _ROW_KIND_KEYWORDS.get(base, "")


def _safe_stem(name: str) -> str:
    stem = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip(" .")[:100]
    return stem or "明细表"


def _resolve_meta(meta: dict, config: dict) -> dict:
    """与 detail_workbook 一致地展开 meta_aliases（缴费单位负责人 ← 单位名称 等）。"""
    merged = {**(config.get("meta") or {}), **meta}
    for alias, source in (config.get("meta_aliases") or {}).items():
        if not _text(merged.get(alias)):
            merged[alias] = merged.get(source, "")
    return merged


def _period_from_text(text: str) -> tuple[str, str] | None:
    """把「2026年05月至2026年05月」或「202605」转成（显示值, 文件名用的期间代码）。"""
    text = _text(text)
    compact = re.fullmatch(r"(\d{6})(?:-(\d{6}))?", text)
    if compact:
        code = text if compact.group(2) and compact.group(2) != compact.group(1) else compact.group(1)
        return text, code
    months = re.findall(r"(\d{4})\s*年\s*(\d{1,2})\s*月", text)
    if months:
        start = f"{months[0][0]}{int(months[0][1]):02d}"
        end = f"{months[1][0]}{int(months[1][1]):02d}" if len(months) > 1 else start
        code = start if start == end else f"{start}-{end}"
        return text, code
    return None


def _meta_keys(config: dict) -> list[str]:
    keys = list(dict.fromkeys([
        *(config.get("fields") or {}).keys(),
        *(config.get("first_fields") or {}).keys(),
        *(config.get("tail_fields") or {}).keys(),
    ]))
    return keys


def info_fields_for_config(config: dict) -> list[tuple[str, str, bool]]:
    """返回本模板「表头单位信息」字段 [(字段键, 显示标签, True)]，字段数量与模板一一对应：

    - 养老 / 工伤（6 项）：单位名称、社保编码、经办日期、险种类型、缴费期间、文件检验码；
    - 医保 / 生育（3 项）：单位名称、单位编号、打印日期。
    不把明细行里的险种类型/费款所属期混进表头单位信息字段（它们在编辑弹窗顶部只读展示）。
    """
    meta_keys = set(_meta_keys(config))
    if "社保编码" in meta_keys:
        order = ["单位名称", "社保编码", "经办日期", "险种类型", "缴费期间", "文件检验码"]
    elif "单位编号" in meta_keys:
        order = ["单位名称", "单位编号", "打印日期"]
    else:
        order = []
    for key in meta_keys:
        if key not in ("缴费单位负责人", "经办人", "缴费单位") and key not in order:
            order.append(key)
    return [(key, key, True) for key in order if key in meta_keys]


def current_field_value(item: BatchDetailItem, key: str, is_meta: bool) -> str:
    if is_meta:
        return _text(item.meta.get(key))
    if key in item.row_overrides:
        return item.row_overrides[key]
    rows = detail_rows(item.records, item.config or {}, item.meta)
    values = [_text(row.get(key)) for row in rows if _text(row.get(key))]
    return max(set(values), key=values.count) if values else ""


def effective_rows(item: BatchDetailItem) -> list[dict]:
    """当前生效的明细行（含用户在页签里对险种类型 / 费款所属期等明细行字段的修改）。"""
    rows = detail_rows(item.records, item.config or {}, item.meta)
    if item.row_overrides:
        rows = [dict(row, **item.row_overrides) for row in rows]
    return rows


def revalidate_item(item: BatchDetailItem) -> BatchDetailItem:
    """基于已解析的记录 + 当前 meta/行覆盖值重新校验（改完信息后立即调用，不重读源文件）。"""
    config = item.config or {}
    item.warnings = []
    if not item.headers or not item.records:
        return item
    errors: list[str] = []
    errors.extend(item.missing_headers and [
        "源表表头与模板不匹配，缺少列：" + "、".join(item.missing_headers[:6])
        + (f" 等 {len(item.missing_headers)} 处" if len(item.missing_headers) > 6 else "")
    ] or [])
    rows = effective_rows(item)
    expected_rows = item.expected_row_count if item.expected_row_count is not None else (
        item.last_row - item.first_row + 1)
    item.rows_count = len(rows)
    if len(rows) != expected_rows:
        errors.append(f"明细行数不符：数据区第 {item.first_row}–{item.last_row} 行共 {expected_rows} 行，"
                      f"解析出 {len(rows)} 条（有空白行/说明行被跳过）")

    columns = (config.get("detail") or {}).get("columns") or {}
    mappings = config.get("mappings") or {}
    missing: dict[str, int] = {}
    for row in rows:
        for field_name in config.get("required") or []:
            if not _text(row.get(field_name)):
                missing[field_name] = missing.get(field_name, 0) + 1
    for field_name, count in missing.items():
        errors.append(f"必填字段“{field_name}”为空（{count} 行）")

    if rows and "序号" in mappings:
        bad_seq = [index for index, row in enumerate(rows, 1)
                   if _text(row.get("序号")) != str(index)]
        if bad_seq:
            first = bad_seq[0]
            errors.append(f"序号不连续：第 {first} 条应为“{first}”，实际为"
                          f"“{_text(rows[first - 1].get('序号'))}”（共 {len(bad_seq)} 处）")

    totals = compute_totals(rows, config)
    if item.filter_note:
        item.warnings.append(item.filter_note)
    cent = Decimal("0.01")
    for field_name in (() if item.filter_note else ((config.get("detail") or {}).get("total_fields") or {}).values()):
        calculated = totals.get(field_name)
        source_text = item.source_total_values.get(field_name, "")
        source_value = to_decimal(source_text)
        # 源表公式缓存常带 Excel 浮点尾差（如 96318.8999999998），按分位四舍五入后比对
        calc_cmp = calculated.quantize(cent, rounding=ROUND_HALF_UP) if calculated is not None else None
        src_cmp = source_value.quantize(cent, rounding=ROUND_HALF_UP) if source_value is not None else None
        if calc_cmp is None and src_cmp is None:
            continue
        if calc_cmp is None or src_cmp is None or calc_cmp != src_cmp:
            shown = f"{calc_cmp:,.2f}" if calc_cmp is not None else "空"
            src_shown = f"{src_cmp:,.2f}" if src_cmp is not None else "空"
            if "月数" in field_name and not item.missing_headers and not item.filter_note:
                # 月数列非金额：源表合计格自身写错（如明细全 1 共 129 行，合计格写 164）时
                # 导出按明细真实重算值填合计，给出明确提示而不卡死整批。
                item.warnings.append(
                    f"{field_name}源表合计写为 {src_shown}，明细重算为 {shown}，导出按明细重算值填写")
            else:
                errors.append(f"合计不一致：{field_name} 源表合计 {src_shown}，按明细重算 {shown}")
    item.amount = f"{summary_amount(totals, config):,.2f}"
    item.pages = len(paginate_rows(rows, config)) if rows else 0

    meta = item.meta
    expected_kind = normalize_checkbox((config.get("meta") or {}).get("险种类型") or "")
    if expected_kind:
        actual_kind = _text(meta.get("险种类型"))
        if not actual_kind:
            errors.append("源表里没有找到“险种类型”")
        elif actual_kind != expected_kind:
            errors.append(f"险种类型不符：源表为“{actual_kind}”，模板为“{expected_kind}”（可能选错模板）")
    keyword = _row_kind_keyword(config)
    if keyword and rows:
        row_kinds = sorted({_text(row.get("险种类型")) for row in rows if _text(row.get("险种类型"))})
        wrong = [value for value in row_kinds if keyword not in value]
        if wrong:
            errors.append(f"明细的险种类型与模板“{item.template_name}”不符（应含“{keyword}”）："
                          + "、".join(wrong[:3]))

    # 费款所属期（明细行）与期间代码
    source_rows = detail_rows(item.records, config, meta)
    period_field = "费款所属期" if "费款所属期" in columns.values() else ""
    source_period_code = ""
    source_period_text = ""
    period_check_rows = rows if (period_field and period_field in item.row_overrides) else source_rows
    if period_field and period_check_rows:
        source_period_values = sorted({_text(row.get(period_field)) for row in period_check_rows
                                       if _text(row.get(period_field))})
        if len(source_period_values) == 1:
            parsed_source = _period_from_text(source_period_values[0])
            if parsed_source:
                source_period_code = parsed_source[1]
    if period_field and rows:
        period_values = sorted({_text(row.get(period_field)) for row in rows if _text(row.get(period_field))})
        if not period_values:
            errors.append("明细行“费款所属期”全部为空，无法确定所属月份")
        elif len(period_values) > 1:
            errors.append("费款所属期不一致：" + "、".join(period_values[:4]))
        else:
            parsed = _period_from_text(period_values[0])
            if parsed is None:
                errors.append(f"费款所属期格式无法识别：{period_values[0]}")
            else:
                item.period, item.period_code = parsed
                if "账目年月" in columns.values():
                    first_code = item.period_code.split("-")[0]
                    bad_months = sorted({_text(row.get("账目年月")) for row in rows
                                         if _text(row.get("账目年月"))
                                         and not _text(row.get("账目年月")).startswith(first_code)})
                    if bad_months:
                        errors.append(f"账目年月与费款所属期不一致：{bad_months[0]}")
    else:
        during = _text(meta.get("缴费期间"))
        if during:
            parsed = _period_from_text(during)
            if parsed is None:
                errors.append(f"缴费期间格式无法识别：{during}")
            else:
                item.period, item.period_code = parsed
        else:
            errors.append("无法确定费款所属期：模板与源表都没有“缴费期间”/“费款所属期”")

    # 表头“缴费期间”被手工改过且合法时，显示期间与输出文件名随之更新
    if "缴费期间" in item.meta_overrides:
        during = _text(meta.get("缴费期间"))
        parsed = _period_from_text(during) if during else None
        if during and parsed is None:
            errors.append(f"缴费期间格式无法识别：{during}（应为 2026年05月至2026年05月 或 202605）")
        elif parsed:
            item.period, item.period_code = parsed

    # 文件名里的 6 位年月与源表原始所属期核对（不受手工改表头影响）
    check_code = source_period_code or item.period_code
    if check_code:
        name_month = re.search(r"(20\d{2})(?:\D{1,2})?(0[1-9]|1[0-2])(?:\D|$)", Path(item.path).stem)
        if name_month:
            token = name_month.group(1) + name_month.group(2)
            if token != check_code[:6]:
                errors.append(f"文件名里的月份 {token} 与表内费款所属期 {check_code[:6]} 不一致"
                              "（若确认源表期间列笔误，可双击本行在弹窗中修改“费款所属期”）")

    # 元信息完备：非 alias 的 meta 字段 + 模板适用的险种类型/期间（明细行字段）
    merged_meta = _resolve_meta(meta, config)
    alias_keys = set((config.get("meta_aliases") or {}).keys())
    missing_fields: list[str] = []
    # 只列根字段：缴费单位负责人/经办人/缴费单位等 alias 自动跟随单位名称，不重复报缺
    for key in _meta_keys(config):
        if key in alias_keys:
            continue
        if not _text(meta.get(key)) and key not in missing_fields:
            missing_fields.append(key)
    if "险种类型" in columns.values() and "险种类型" not in _meta_keys(config):
        if rows and not any(_text(row.get("险种类型")) for row in rows) and "险种类型" not in missing_fields:
            missing_fields.append("险种类型")
    # 兼容原有提示语义：文件检验码等找不到时包含具体字段名
    if missing_fields:
        errors.append("缺少表头/单位信息：" + "、".join(missing_fields))
    item.missing_fields = missing_fields

    for id_field in ("居民身份证号码", "证件号码"):
        if id_field not in columns.values() and id_field not in mappings:
            continue
        bad_ids = [_text(row.get(id_field)) for row in rows
                   if _text(row.get(id_field)) and not _ID_PATTERN.match(_text(row.get(id_field)))]
        if bad_ids:
            item.warnings.append(f"{id_field}格式异常 {len(bad_ids)} 行（如 {bad_ids[0]}）")

    item.errors = errors
    if item.period_code:
        item.output_stem = _safe_stem(f"{item.template_name}_{item.period_code}")
    else:
        item.output_stem = ""
    return item


def apply_item_overrides(item: BatchDetailItem, values: dict[str, str]) -> BatchDetailItem:
    """把界面编辑后的字段值写入本文件：meta 字段存 meta_overrides，明细行字段存 row_overrides。"""
    is_meta_map = {key: is_meta for key, _label, is_meta in info_fields_for_config(item.config or {})}
    meta_set = set(_meta_keys(item.config or {}))
    for key, raw in values.items():
        value = "" if raw is None else str(raw).strip()
        if key in meta_set or (key in is_meta_map and is_meta_map[key]):
            original = _text(item.extracted_meta.get(key))
            if value != original:
                item.meta_overrides[key] = value
            else:
                item.meta_overrides.pop(key, None)
            item.meta = {**item.extracted_meta, **item.meta_overrides}
        else:
            item.row_overrides[key] = value
    # 明细行的「账目年月」（如 202605-202605）与「费款所属期」同源：手工改费款所属期时一并同步，
    # 避免改完所属期反而触发“账目年月与费款所属期不一致”。
    if "费款所属期" in values and "账目年月" in (item.config.get("mappings") or {}):
        code = _text(values.get("费款所属期"))
        parsed = _period_from_text(code)
        if parsed and parsed[1]:
            parts = parsed[1].split("-")
            had_dash = any("-" in _text(r.get("账目年月")) for r in detail_rows(item.records, item.config or {}, item.meta))
            if len(parts) == 1 and had_dash:
                item.row_overrides["账目年月"] = f"{parts[0]}-{parts[0]}"
            else:
                item.row_overrides["账目年月"] = parts[0] if len(parts) == 1 else f"{parts[0]}-{parts[1]}"
    item.meta = {**item.extracted_meta, **item.meta_overrides}
    return revalidate_item(item)


def reset_item_overrides(item: BatchDetailItem) -> BatchDetailItem:
    """清除本文件手工修改，恢复源表自动提取的原值。"""
    item.meta_overrides = {}
    item.row_overrides = {}
    item.meta = dict(item.extracted_meta)
    return revalidate_item(item)


def apply_to_same_unit(items: list[BatchDetailItem], source_item: BatchDetailItem,
                       values: dict[str, str], include_dates: bool = False) -> list[BatchDetailItem]:
    """先保存本文件修改，再把单位信息同步到同单位（同单位名称/社保编码/单位编号）的其他文件。

    同步范围：单位名称（跨险种同步）；社保编码 / 单位编号（仅同步到具有同一字段的模板）；
    险种类型（仅同步到同险种模板）；include_dates=True 时连同经办日期/打印日期一起同步。
    缴费期间与文件检验码按月/按文件不同，永不同步。
    """
    apply_item_overrides(source_item, values)
    meta_keys = set(_meta_keys(source_item.config or {}))
    name_new = _text(values.get("单位名称"))
    name_old = _text(source_item.extracted_meta.get("单位名称"))
    def same_unit(other: BatchDetailItem) -> bool:
        if other is source_item:
            return True
        other_names = {_text(other.meta.get("单位名称")), _text(other.extracted_meta.get("单位名称"))}
        other_names.discard("")
        if (name_new and name_new in other_names) or (name_old and name_old in other_names):
            return True
        for key in ("社保编码", "单位编号"):
            source_codes = {_text(source_item.meta.get(key)), _text(source_item.extracted_meta.get(key))}
            source_codes.discard("")
            other_codes = {_text(other.meta.get(key)), _text(other.extracted_meta.get(key))}
            other_codes.discard("")
            if source_codes & other_codes:
                return True
        return False

    changed = [source_item]
    for other in items:
        if other is source_item or other.config is None or not same_unit(other):
            continue
        other_meta_keys = set(_meta_keys(other.config))
        subset: dict[str, str] = {}
        for key, value in values.items():
            if key == "单位名称" and "单位名称" in other_meta_keys:
                subset[key] = value
            elif key in ("社保编码", "单位编号") and key in other_meta_keys and key in meta_keys:
                subset[key] = value
            elif key == "险种类型" and other.template_name == source_item.template_name:
                subset[key] = value
            elif include_dates and key in ("经办日期", "打印日期") and key in other_meta_keys:
                subset[key] = value
        if subset:
            apply_item_overrides(other, subset)
            changed.append(other)
    flag_duplicate_outputs(items)
    return changed


def missing_info_summary(items) -> list[tuple[str, list[str]]]:
    """汇总本批缺单位/表头信息的文件：[(源文件相对路径, 缺失字段列表)]。"""
    return [(item.relative, list(item.missing_fields)) for item in items if item.missing_fields]


def revalidate_batch(items: list[BatchDetailItem]) -> list[BatchDetailItem]:
    for item in items:
        revalidate_item(item)
    flag_duplicate_outputs(items)
    return items


def _read_xml_merges(path: Path, sheet_title: str, max_row: int = 60):
    """直接从 xlsx 压缩包内的 worksheet XML 解析 mergeCell（不用加载全表样式单元格 DOM）。"""
    import xml.etree.ElementTree as ET
    import zipfile
    from openpyxl.worksheet.cell_range import CellRange

    main_ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    rid_attr = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    with zipfile.ZipFile(path) as archive:
        wb_root = ET.fromstring(archive.read("xl/workbook.xml"))
        target_rid = first_rid = None
        for node in wb_root.iter(f"{main_ns}sheet"):
            rid = node.attrib.get(rid_attr)
            if first_rid is None:
                first_rid = rid
            if node.attrib.get("name") == sheet_title:
                target_rid = rid
                break
        target_rid = target_rid or first_rid
        if not target_rid:
            return []
        rel_root = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        target_part = ""
        for rel in rel_root:
            if rel.attrib.get("Id") == target_rid:
                target_part = rel.attrib.get("Target") or ""
                break
        if not target_part:
            return []
        part_path = target_part.lstrip("/")
        if not part_path.startswith("xl/"):
            part_path = "xl/" + part_path
        xml_bytes = archive.read(part_path)
    merges = []
    for match in re.finditer(rb'<(?:[\w.]+:)?mergeCell\b[^>]*\bref="([^"]+)"', xml_bytes):
        cell_range = CellRange(match.group(1).decode("ascii"))
        if cell_range.min_row <= max_row:
            merges.append(cell_range)
    return merges


def _load_values_and_merges(path: Path, sheet_name: str | None = None):
    """读取工作表全部缓存值与合并单元格范围（用于表头定位，兼容换公司行/列偏移）。

    优先只读流式取值 + 轻量 XML 解析合并区，省去普通模式为全表建样式对象的开销；
    非常规结构下回退到普通模式读取，结果保持一致。
    """
    try:
        book = load_workbook(path, data_only=True, read_only=True)
        try:
            ws = book[sheet_name] if sheet_name and sheet_name in book.sheetnames else book.worksheets[0]
            title = ws.title
            max_column = getattr(ws, "max_column", 0) or 0
            rows = [list(row) for row in ws.iter_rows(values_only=True)]
        finally:
            book.close()
        width = max([len(row) for row in rows] + [max_column, 1])
        values = [list(row) + [None] * (width - len(row)) for row in rows]
        merges = _read_xml_merges(Path(path), title, 60)
        return title, values, merges
    except Exception:
        book = load_workbook(path, data_only=True, read_only=False)
        try:
            ws = book[sheet_name] if sheet_name and sheet_name in book.sheetnames else book.worksheets[0]
            rows = [list(row) for row in ws.iter_rows(values_only=True)]
            width = max([len(row) for row in rows] + [ws.max_column or 0, 1])
            values = [list(row) + [None] * (width - len(row)) for row in rows]
            merges = [mr for mr in ws.merged_cells.ranges if mr.min_row <= 60]
            return ws.title, values, merges
        finally:
            book.close()


def _span_at(merges, row_1based: int, col_0based: int) -> tuple[int, int]:
    col_1 = col_0based + 1
    for mr in merges:
        if mr.min_row <= row_1based <= mr.max_row and mr.min_col <= col_1 <= mr.max_col:
            return mr.min_col - 1, mr.max_col - 1
    return col_0based, col_0based


def _is_vert_merged(merges, row_1based: int, col_0based: int) -> bool:
    lo, hi = _span_at(merges, row_1based, col_0based)
    del lo, hi
    col_1 = col_0based + 1
    for mr in merges:
        if mr.min_col <= col_1 <= mr.max_col and mr.min_row <= row_1based and mr.max_row >= row_1based + 1:
            return True
    return False


def _detect_header_row(values, social: bool, fallback: int | None) -> int | None:
    for index, row in enumerate(values[:50], 1):
        cc = [_compact(v) for v in row]
        if social:
            if ("序号" in cc and ("姓名" in cc or "人员姓名" in cc)
                    and "险种类型" in cc and any("缴费金额" in c for c in cc)):
                return index
        else:
            if (("人员姓名" in cc or "姓名" in cc) and "险种类型" in cc
                    and any("费款所属期" in c for c in cc) and any("证件" in c for c in cc)):
                return index
    return fallback if isinstance(fallback, int) and 1 <= fallback <= len(values) else None


def _resolve_semantic_anchors(targets: list[str], top: list[str], sub: list[str]) -> dict[str, tuple[int, bool]]:
    """按表头主标题与子标题（单位/个人、单位实缴金额/个人实缴金额）定位每个目标字段的锚点列。

    返回 {target: (col_0based, is_sub_label)}，找不到的字段不出现在结果里（由调用方报缺列）。
    """
    found: dict[str, tuple[int, bool]] = {}

    def put(target: str, col: int | None, is_sub: bool = False):
        if col is not None and 0 <= col < len(top):
            found[target] = (col, is_sub)

    def first_top(pred):
        return next((i for i, t in enumerate(top) if t and pred(t)), None)

    def first_sub(pred):
        return next((i for i, s in enumerate(sub) if s and pred(s)), None)

    if "序号" in targets:
        put("序号", first_top(lambda t: t == "序号") if "序号" in top else 0)
    for target, pred in (
        ("居民身份证号码", lambda t: t in ("居民身份证号码", "身份证号码", "身份证号", "证件号码") or "身份证" in t),
        ("姓名", lambda t: t in ("姓名", "人员姓名")),
        ("人员姓名", lambda t: t in ("人员姓名", "姓名")),
        ("证件号码", lambda t: "证件号码" in t or "身份证" in t),
        ("人员类型", lambda t: t == "人员类型"),
        ("险种类型", lambda t: t == "险种类型"),
        ("费款所属期", lambda t: "费款所属期" in t),
        ("账目年月", lambda t: "账目年月" in t),
        ("单位缴费基数", lambda t: "缴费基数" in t),
        ("本期正常实缴月数", lambda t: "正常" in t and "月数" in t and "补" not in t),
        ("本期正常缴费基数", lambda t: "正常" in t and "基数" in t and "补" not in t),
        ("本期补缴月数", lambda t: "补缴" in t and "月数" in t),
        ("本期补缴基数", lambda t: "补缴" in t and "基数" in t),
        ("本期政策性月数", lambda t: "政策" in t and "月数" in t),
        ("本期政策性基数", lambda t: "政策" in t and "基数" in t),
        ("本期缴费月数合计", lambda t: "月数合计" in t),
        ("本期缴费基数合计", lambda t: "基数合计" in t),
        ("缴费总金额", lambda t: "缴费总金额" in t or t == "总金额"),
        ("划拨金额", lambda t: "划拨金额" in t),
    ):
        if target in targets:
            put(target, first_top(pred))

    if "本期单位缴费金额" in targets:
        col = first_sub(lambda s: s in ("单位", "单位缴费", "单位实缴", "单位缴费金额"))
        put("本期单位缴费金额", col if col is not None else first_top(lambda t: "缴费金额" in t), col is not None)
    if "本期个人缴费金额" in targets:
        col = first_sub(lambda s: s in ("个人", "个人缴费", "个人实缴", "个人缴费金额"))
        fallback = [i for i, t in enumerate(top) if "缴费金额" in t]
        put("本期个人缴费金额", col if col is not None else (fallback[1] if len(fallback) > 1 else None),
            col is not None)
    if "单位实缴金额" in targets:
        col = first_sub(lambda s: "单位实缴" in s)
        fallback = first_top(lambda t: "单位实缴金额" in t or ("职工基本医疗保险缴费" in t and "总" not in t))
        put("单位实缴金额", col if col is not None else fallback, col is not None)
    if "个人实缴金额" in targets:
        col = first_sub(lambda s: "个人实缴" in s)
        unit_col = found.get("单位实缴金额", (None,))[0]
        fallback = first_top(lambda t: "个人实缴金额" in t)
        if fallback is None and unit_col is not None and unit_col + 1 < len(top) and top[unit_col + 1]:
            fallback = unit_col + 1
        put("个人实缴金额", col if col is not None else fallback, col is not None)
    return found


def _pick_data_column(anchor_col: int, span: tuple[int, int], next_anchor: int,
                      values, first_row: int, last_row: int) -> int:
    """在表头合并跨度内（无合并时允许右移最多 2 列且不越过下一个表头）找真正存放数据的列。

    解决焦点生育「表头标签在 B 列、数据在 C 列」这类错位合并；无错位时自然落在原列。
    """
    lo, hi = span
    width = len(values[0]) if values else 1
    upper = min(hi, next_anchor - 1) if hi > lo else min(lo + 2, next_anchor - 1)
    upper = min(width - 1, max(lo, upper))
    sample_end = min(last_row, first_row + 29)
    sample_rows = range(first_row, sample_end + 1)
    best_col, best_key = lo, (-1, -999)
    for col in range(lo, upper + 1):
        count = sum(1 for r in sample_rows if 0 <= col < len(values[r - 1])
                    and values[r - 1][col] is not None and str(values[r - 1][col]).strip() != "")
        key = (count, -abs(col - anchor_col))
        if key > best_key:
            best_col, best_key = col, key
    return best_col


def _resolve_layout(values, merges, config: dict) -> tuple[int | None, int | None, dict[str, int], list[str]]:
    mappings = config.get("mappings") or {}
    targets = [t for t, s in mappings.items() if not str(s).startswith(("公共:", "固定:"))]
    social = "居民身份证号码" in targets or "本期正常缴费基数" in targets
    defaults = config.get("import_defaults") or {}
    header_row = _detect_header_row(values, social, defaults.get("header_row"))
    if header_row is None:
        return None, None, {}, [f"未找到表头行（{'序号/姓名' if social else '人员姓名/费款所属期'}）"]

    width = len(values[0]) if values else 0
    top = [""] * width
    sub = [""] * width
    for c in range(1, width + 1):
        lo, hi = _span_at(merges, header_row, c - 1)
        del lo, hi
        # 横向合并：同一行多个格共用一个表头文字，直接向右扩值
        for mr in merges:
            if mr.min_row <= header_row <= mr.max_row and mr.min_col <= c <= mr.max_col:
                top[c - 1] = _compact(values[mr.min_row - 1][mr.min_col - 1])
                break
        else:
            top[c - 1] = _compact(values[header_row - 1][c - 1])
        if header_row < len(values) and not _is_vert_merged(merges, header_row, c - 1):
            sub[c - 1] = _compact(values[header_row][c - 1])

    has_sub = any(s in ("单位", "个人", "单位实缴金额", "个人实缴金额")
                  or "单位实缴" in s or "个人实缴" in s for s in sub)
    first_row = header_row + (2 if has_sub else 1)
    anchors = _resolve_semantic_anchors(targets, top, sub)
    ordered = sorted(anchors.items(), key=lambda kv: kv[1][0])
    col_map: dict[str, int] = {}
    for pos, (target, (anchor_col, is_sub)) in enumerate(ordered):
        next_anchor = next((anchors[n][0] for n in [t for t, _ in ordered[pos + 1:]]
                            if anchors[n][0] > anchor_col), width)
        label_row = header_row + 1 if (is_sub and header_row < len(values)) else header_row
        span = _span_at(merges, label_row, anchor_col)
        col_map[target] = _pick_data_column(anchor_col, span, next_anchor, values, first_row,
                                            max(first_row, len(values)))
    missing = [t for t in targets if t not in col_map]
    return header_row, first_row, col_map, missing


def _read_mapped_records(path: Path, sheet: str, col_map: dict[str, int], first_row: int,
                         last_row: int, width: int) -> list[Record]:
    """按已解析的列号读取明细记录（沿用 read_excel 的公式缓存与注脚剔除规则）。"""
    formulas = load_workbook(path, read_only=True, data_only=False)
    cached = None
    try:
        cached = load_workbook(path, read_only=True, data_only=True)
        ws, cache = formulas[sheet], cached[sheet]
        raw_source_rows = list(zip(
            ws.iter_rows(min_row=first_row, max_row=last_row, max_col=width),
            cache.iter_rows(min_row=first_row, max_row=last_row, max_col=width),
        ))
        row_data = [(row_number, [cell.value for cell in row])
                    for row_number, (row, _) in enumerate(raw_source_rows, first_row)]
        trimmed = trailing_note_rows(row_data)
        keys = {col: f"col_{col + 1}" for col in range(width)}
        records: list[Record] = []
        for row_number, (row, cache_row) in enumerate(raw_source_rows, first_row):
            populated = sum(cell.value is not None and bool(str(cell.value).strip()) for cell in row)
            if populated < 2 or row_number in trimmed:
                continue
            fields = {keys[index]: cell_value(cell, cache_row[index], path, sheet,
                                              f"{get_column_letter(index + 1)}{row_number}")
                      for index, cell in enumerate(row) if index < width}
            records.append(Record(fields))
        return records
    finally:
        formulas.close()
        if cached is not None:
            cached.close()


def _filter_medical_records(item: BatchDetailItem, local_config: dict, col_map: dict[str, int],
                            raw_total_values: dict, header_row: int, first_row: int,
                            last_row: int, physical_span: int, records: list[Record]) -> list[Record]:
    """医保源文件若混入生育/大额医疗行，按用户确认口径只保留职工基本医疗并重排序号。"""
    if _row_kind_keyword(item.config or local_config) != "医疗" or "险种类型" not in col_map:
        return records
    kind_key = f"col_{col_map['险种类型'] + 1}"

    def is_basic_medical(record: Record) -> bool:
        kind = _text(record.text(kind_key))
        return "医疗" in kind and "大额" not in kind and "生育" not in kind

    kept = [r for r in records if is_basic_medical(r)]
    dropped = len(records) - len(kept)
    if dropped <= 0:
        return kept
    seq_key = f"col_{col_map.get('序号', 0) + 1}"
    for index, record in enumerate(kept, 1):
        record.edit(seq_key, str(index))
    item.expected_row_count = len(kept)
    raw_k_val = to_decimal(raw_total_values.get("缴费总金额", ""))
    raw_k = f"{raw_k_val:,.2f}" if raw_k_val is not None else "空"
    item.filter_note = (f"源表混入生育/大额行，已只保留职工基本医疗 {len(kept)} 行（剔除 {dropped} 行），"
                        f"合计按保留行重算（原表混合合计 {raw_k}）")
    del physical_span, header_row
    return kept


def scan_detail_file(path: Path, relative: str, config: dict, template_path, sheet_name: str | None = None) -> BatchDetailItem:
    """扫描并校验单个源文件；不写任何文件，错误都收集在 item.errors 里。

    表头行、数据起始行和列位置均按实际文件内容自适应识别（换公司/换导出格式后行号列号变化也能读）。
    """
    path = Path(path)
    item = BatchDetailItem(path=path, relative=relative, template_name=str(config.get("name") or ""),
                           template_path=Path(template_path) if template_path else None, config=config)
    try:
        sheet, values, merges = _load_values_and_merges(
            path, sheet_name or (config.get("batch") or {}).get("sheet"))
        item.sheet = sheet
        # 元信息提取与表头/明细范围解耦：即使表头异常也能先看到单位名称等信息
        item.extracted_meta = extract_source_meta(values, config)
        item.meta = dict(item.extracted_meta)
    except Exception as exc:
        item.errors.append(f"无法读取工作簿：{exc}")
        return item

    try:
        header_row, first_row, col_map, missing_targets = _resolve_layout(values, merges, config)
        if header_row is None or first_row is None:
            item.errors.append("找不到明细表头行，无法确定数据范围")
            return item
        item.first_row, item.last_row = first_row, header_row
        item.expected_row_count = None
        item.filter_note = ""
        width = len(values[0]) if values else 0
        item.headers = [f"col_{i + 1}" for i in range(width)]
        item.missing_headers = missing_targets

        seq_col = col_map.get("序号", 0)
        total_row = next((row for row in range(first_row, len(values) + 1)
                          if _compact(values[row - 1][seq_col]).startswith("合计")), None)
        if total_row is None and seq_col != 0:
            total_row = next((row for row in range(first_row, len(values) + 1)
                              if _compact(values[row - 1][0]).startswith("合计")), None)
        if total_row is None:
            item.errors.append("未找到“合计”行，无法确定数据到哪一行结束")
            return item
        last_row = total_row - 1
        if last_row < first_row:
            item.errors.append("合计行之前没有数据行")
            return item
        item.last_row = last_row

        raw_total_values: dict[str, str] = {}
        for field_name in ((config.get("detail") or {}).get("total_fields") or {}).values():
            if field_name in col_map:
                raw_total_values[field_name] = _text(values[total_row - 1][col_map[field_name]])
        item.source_total_values = dict(raw_total_values)

        local_config = deepcopy(config)
        mappings = config.get("mappings") or {}
        local_config["mappings"] = {
            target: (f"col_{col_map[target] + 1}" if target in col_map
                     else (source if str(source).startswith(("公共:", "固定:")) else f"__missing_{target}"))
            for target, source in mappings.items()
        }
        item.config = local_config
        records = _read_mapped_records(path, sheet, col_map, first_row, last_row, width)
        physical_span = last_row - first_row + 1
        records = _filter_medical_records(item, local_config, col_map, raw_total_values,
                                          header_row, first_row, last_row, physical_span, records)
        item.records = records
        revalidate_item(item)
    except Exception as exc:
        item.errors.append(f"校验出错：{exc}")
    return item


def flag_duplicate_outputs(items: list[BatchDetailItem]):
    """同一批里模板 + 期间相同会写同名文件：全部标错，避免互相覆盖（可重复调用，自动清理旧重名标记）。"""
    for item in items:
        item.errors = [err for err in item.errors if not str(err).startswith("输出文件名重复：")]
    groups: dict[str, list[BatchDetailItem]] = {}
    for item in items:
        if item.output_stem:
            groups.setdefault(item.output_stem.casefold(), []).append(item)
    for group in groups.values():
        if len(group) < 2:
            continue
        for item in group:
            others = "、".join(other.relative for other in group if other is not item)
            item.errors.append(f"输出文件名重复：{item.output_stem}（与 {others} 同为 {item.template_name} {item.period}）")


def scan_batch(paths, base_dir: Path, templates, template_name: str | None = None,
               progress=None) -> list[BatchDetailItem]:
    """批量扫描：paths 为源文件列表，base_dir 用来计算相对路径，templates 为明细模板列表。"""
    base = Path(base_dir)
    override = None
    if template_name and template_name != AUTO_TEMPLATE:
        override = next((template for template in templates
                         if str(template[0].get("name") or "") == template_name), None)
        if override is None:
            raise ValueError(f"未找到模板：{template_name}")
    items: list[BatchDetailItem] = []
    total = len(paths)
    for index, path in enumerate(paths, 1):
        path = Path(path)
        try:
            relative = str(path.relative_to(base)).replace("\\", "/")
        except ValueError:
            relative = path.name
        if progress is not None:
            progress(f"正在校验第 {index}/{total} 个：{relative}")
        if override is not None:
            template, reason = override, ""
        else:
            template, reason = match_detail_template(relative, templates)
        if template is None:
            item = BatchDetailItem(path=path, relative=relative)
            item.errors.append(reason or "未找到匹配的明细模板")
            items.append(item)
            continue
        config, template_path = template
        items.append(scan_detail_file(path, relative, config, template_path))
    flag_duplicate_outputs(items)
    return items


def write_batch_report(directory: Path, results: list[dict]) -> Path:
    path = Path(directory) / REPORT_NAME
    headers = ["序号", "结果", "源文件", "模板", "费款所属期", "人数", "合计金额", "页数",
               "输出XLSX", "输出PDF", "说明"]
    with path.open("w", encoding="utf-8-sig", newline="") as stream:
        writer = csv.writer(stream)
        writer.writerow(headers)
        for index, result in enumerate(results, 1):
            writer.writerow([
                index, result.get("status", ""), result.get("relative", ""), result.get("template", ""),
                result.get("period", ""), result.get("rows", ""), result.get("amount", ""),
                result.get("pages", ""), result.get("xlsx", ""), result.get("pdf", ""),
                result.get("reason", ""),
            ])
    return path


def _cancelled_result(item: BatchDetailItem) -> dict:
    return {"relative": item.relative, "template": item.template_name, "period": item.period,
            "rows": item.rows_count, "amount": item.amount, "pages": item.pages,
            "stem": item.output_stem, "xlsx": "", "pdf": "", "status": "已取消", "reason": "任务已取消"}


def export_batch_items(items, directory: Path, progress=None, cancel_event=None,
                       export_format: str = "both", *, file_stem_for=None,
                       write_report: bool = True) -> dict:
    """按所选格式导出（both=xlsx+PDF / pdf=仅 PDF / xlsx=仅 xlsx）。

    默认行为保持旧契约（写核对表 CSV、文件名用 item.output_stem）以兼容底层调用；
    界面统一命名模式通过传入 file_stem_for 与 write_report=False 启用新文件名并关闭说明 CSV。
    """
    export_format = str(export_format or "both").strip().lower()
    if export_format not in EXPORT_FORMATS:
        raise ValueError(f"不支持的导出格式：{export_format}（可选 {', '.join(EXPORT_FORMATS)}）")
    want_xlsx = export_format in ("both", "xlsx")
    want_pdf = export_format in ("both", "pdf")
    suffixes = (".xlsx", ".pdf") if export_format == "both" else ((".xlsx",) if want_xlsx else (".pdf",))

    items = list(items)
    if not items:
        raise ValueError("没有可导出的文件，请先选择输入文件夹并完成扫描")
    revalidate_batch(items)
    invalid = [item for item in items if item.errors]
    if invalid:
        first = invalid[0]
        raise ValueError(f"有 {len(invalid)} 个文件未通过校验，本批不会导出。"
                         f"例如 {first.relative}：{first.errors[0]}")

    def stem_of(item) -> str:
        return file_stem_for(item) if file_stem_for is not None else item.output_stem

    directory = Path(directory)
    directory.mkdir(parents=True, exist_ok=True)
    existing = []
    for item in items:
        for suffix in suffixes:
            target = directory / f"{stem_of(item)}{suffix}"
            if target.exists():
                existing.append(target.name)
    if existing:
        more = f" 等 {len(existing)} 个" if len(existing) > 4 else ""
        raise ValueError("输出目录里已有同名文件，请换一个空目录或先移走：" + "、".join(existing[:4]) + more)

    results: list[dict] = []
    total = len(items)
    with tempfile.TemporaryDirectory(prefix="detail_batch_pdf_") as tmp_dir:
        work_dir = Path(tmp_dir)
        if not want_pdf:
            for index, item in enumerate(items, 1):
                if cancel_event is not None and cancel_event.is_set():
                    results.extend(_cancelled_result(rest) for rest in items[index - 1:])
                    break
                if progress is not None:
                    progress(f"正在导出第 {index}/{total} 份：{item.template_name} {item.period}")
                item_stem = stem_of(item)
                xlsx_target = directory / f"{item_stem}.xlsx"
                pdf_target = directory / f"{item_stem}.pdf"
                record = _base_export_record(item)
                record["stem"] = item_stem
                try:
                    _build_checked_xlsx(item, xlsx_target)
                    record["xlsx"] = xlsx_target.name
                    record["status"] = "成功"
                except Exception as exc:
                    record["status"], record["reason"] = "失败", str(exc)
                    for target in (xlsx_target, pdf_target):
                        try:
                            target.unlink(missing_ok=True)
                        except OSError:
                            pass
                results.append(record)
        else:
            # 单 WPS/Excel 实例 + 前后台流水线：后台提前生成后续 xlsx，当前线程顺序转 PDF。
            # 多开 WPS 实例并发导 PDF 实测会出现页数翻倍/串配置，因此只用一个 COM 会话。
            results = _export_pdf_pipeline(items, directory, work_dir, want_xlsx=want_xlsx,
                                           progress=progress, cancel_event=cancel_event,
                                           file_stem_for=file_stem_for)

    report = write_batch_report(directory, results) if write_report else None
    success = sum(1 for result in results if result["status"] == "成功")
    failed = sum(1 for result in results if result["status"] in ("失败", "PDF失败"))
    cancelled = sum(1 for result in results if result["status"] == "已取消")
    return {"results": results, "directory": str(directory), "report": str(report) if report else "",
            "total": total, "success": success, "failed": failed, "cancelled": cancelled}


def _base_export_record(item: BatchDetailItem) -> dict:
    return {"relative": item.relative, "template": item.template_name, "period": item.period,
            "rows": item.rows_count, "amount": item.amount, "pages": item.pages,
            "stem": item.output_stem, "xlsx": "", "pdf": "", "status": "失败", "reason": ""}


def _build_checked_xlsx(item: BatchDetailItem, xlsx_target: Path):
    rows = effective_rows(item)
    summary = build_detail_workbook(rows, item.config, item.template_path, xlsx_target,
                                    dict(item.meta))
    if int(summary.get("rows", -1)) != item.rows_count:
        raise ValueError(f"导出行数不符：期望 {item.rows_count} 条，实际 {summary.get('rows')} 条")
    if int(summary.get("pages", -1)) != item.pages:
        raise ValueError(f"导出页数不符：期望 {item.pages} 页，实际 {summary.get('pages')} 页")


def _export_pdf_pipeline(items: list[BatchDetailItem], directory: Path, work_dir: Path, *,
                         want_xlsx: bool, progress, cancel_event,
                         file_stem_for=None) -> list[dict]:
    """后台线程生产 xlsx、调用线程独占一个 COM 会话顺序导出 PDF。

    - 生成的中间 xlsx 一律先放系统临时目录 work_dir，需要保留 xlsx 时再复制到输出目录；
    - 取消时未进入转换的队列项清理预生成的 xlsx 并标「已取消」，转换器统一在本线程关闭；
    - 结果按原始序号回填，核对表顺序与界面列表一致。
    """
    total = len(items)
    slots: list[dict | None] = [None] * total
    pdf_queue: queue_module.Queue = queue_module.Queue()
    producer_errors: list[Exception] = []

    def cancel_pending(index: int, record: dict, work_xlsx: Path, pdf_target: Path, xlsx_target: Path):
        for target in (work_xlsx, pdf_target):
            try:
                target.unlink(missing_ok=True)
            except OSError:
                pass
        if record.get("xlsx"):
            try:
                xlsx_target.unlink(missing_ok=True)
            except OSError:
                pass
        slots[index] = _cancelled_result(items[index])
        slots[index]["stem"] = record.get("stem", slots[index]["stem"])

    def producer():
        try:
            for index, item in enumerate(items):
                if cancel_event is not None and cancel_event.is_set():
                    break
                if progress is not None:
                    progress(f"正在导出第 {index + 1}/{total} 份：{item.template_name} {item.period}")
                item_stem = file_stem_for(item) if file_stem_for is not None else item.output_stem
                record = _base_export_record(item)
                record["stem"] = item_stem
                work_xlsx = work_dir / f"{index}_{item_stem}.xlsx"
                xlsx_target = directory / f"{item_stem}.xlsx"
                pdf_target = directory / f"{item_stem}.pdf"
                try:
                    _build_checked_xlsx(item, work_xlsx)
                    if want_xlsx:
                        shutil.copy2(work_xlsx, xlsx_target)
                        record["xlsx"] = xlsx_target.name
                except Exception as exc:
                    record["status"], record["reason"] = "失败", str(exc)
                    for target in (work_xlsx, xlsx_target, pdf_target):
                        try:
                            target.unlink(missing_ok=True)
                        except OSError:
                            pass
                    slots[index] = record
                    continue
                pdf_queue.put((index, work_xlsx, pdf_target, xlsx_target, record))
        finally:
            pdf_queue.put(None)

    def run_producer():
        try:
            producer()
        except Exception as exc:
            producer_errors.append(exc)
            pdf_queue.put(None)

    converter = None
    converter_error = ""
    worker = threading.Thread(target=run_producer, name="detail-xlsx-producer", daemon=True)
    worker.start()
    try:
        while True:
            entry = pdf_queue.get()
            if entry is None:
                break
            index, work_xlsx, pdf_target, xlsx_target, record = entry
            item = items[index]
            if cancel_event is not None and cancel_event.is_set():
                cancel_pending(index, record, work_xlsx, pdf_target, xlsx_target)
                continue
            # 第一步（后台已完成）→ 这里只负责 PDF：复用同一个 COM 会话，页数不对最多重转 3 次
            if converter is None and not converter_error:
                converter = PdfConverter()
                try:
                    converter.open()
                except Exception as exc:
                    converter_error = str(exc)
            if converter_error:
                record["status"], record["reason"] = "PDF失败", converter_error
                slots[index] = record
                continue
            pdf_path = None
            last_error = ""
            for _attempt in range(3):
                if cancel_event is not None and cancel_event.is_set():
                    break
                try:
                    candidate = converter.export(work_xlsx, pdf_target)
                except Exception as exc:
                    last_error = str(exc)
                    # COM 会话可能已失效：重启一次，换新实例继续本份
                    try:
                        converter.close()
                        converter.open()
                    except Exception as reopen_exc:
                        converter_error = str(reopen_exc)
                        break
                    continue
                try:
                    finalize_detail_pdf(candidate, item.pages, item.config.get("pdf_page"))
                    pdf_path = Path(candidate)
                    last_error = ""
                    break
                except ValueError as exc:
                    last_error = str(exc)
                    try:
                        Path(candidate).unlink(missing_ok=True)
                    except OSError:
                        pass
                except Exception as exc:
                    last_error = str(exc)
                    try:
                        Path(candidate).unlink(missing_ok=True)
                    except OSError:
                        pass
                    break
            if pdf_path is not None and not last_error:
                record["pdf"], record["status"] = pdf_path.name, "成功"
            elif cancel_event is not None and cancel_event.is_set():
                cancel_pending(index, record, work_xlsx, pdf_target, xlsx_target)
                continue
            else:
                record["status"] = "PDF失败"
                record["reason"] = last_error or converter_error or "PDF 生成失败"
            slots[index] = record
    finally:
        worker.join(timeout=30)
        if converter is not None:
            converter.close()

    if producer_errors:
        raise producer_errors[0]
    for index, item in enumerate(items):
        if slots[index] is None:
            slots[index] = _cancelled_result(item)
    return [slot for slot in slots if slot is not None]
