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
- 导出后写《批量导出核对表.csv》，逐文件记录人数、合计金额、页数、输出文件与结果。
"""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path
import csv
import re
import tempfile

from openpyxl import load_workbook

from .detail_workbook import (
    build_detail_workbook, compute_totals, detail_rows, finalize_detail_pdf, paginate_rows,
    summary_amount, to_decimal, total_marker_field,
)
from .excel_input import read_excel
from .pdf_export import PdfConverter, abort_active_converters

AUTO_TEMPLATE = "按文件名自动识别"
REPORT_NAME = "批量导出核对表.csv"
EXPORT_FORMATS = ("both", "pdf", "xlsx")
EXPORT_FORMAT_LABELS = {"both": "全部导出（xlsx + PDF）", "pdf": "仅导出 PDF", "xlsx": "仅导出 xlsx"}
_XLSX_SUFFIXES = (".xlsx", ".xlsm")
_TEMPLATE_KEYWORD_ALIASES = {"医保": ("医疗", "医保")}
_ROW_KIND_KEYWORDS = {"医保": "医疗", "医疗": "医疗", "养老": "养老", "工伤": "工伤", "生育": "生育"}
_ID_PATTERN = re.compile(r"^(?:\d{15}|\d{17}[\dXx])$")

_LABEL_PATTERNS = {
    "文件检验码": r"文件检验码\s*[：:]\s*([0-9A-Za-z]+)",
    "社保编码": r"社保编码\s*[：:]\s*([0-9A-Za-z]+)",
    "单位编号": r"单位编号\s*[：:]\s*([0-9A-Za-z]+)",
    "经办日期": r"经办日期\s*[：:]\s*([0-9]{4}年[0-9]{1,2}月[0-9]{1,2}日|[0-9]{4}[-/.][0-9]{1,2}[-/.][0-9]{1,2})",
    "打印日期": r"打印日期\s*[：:]\s*([0-9]{4}年[0-9]{1,2}月[0-9]{1,2}日|[0-9]{4}[-/.][0-9]{1,2}[-/.][0-9]{1,2})",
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
    """把官方源表的「[ √]」「[  ]」规范成模板用的「[√]」「[ ]」。"""
    normalized = re.sub(r"\[\s*[√✓✔]\s*\]", "[√]", str(text).strip())
    return re.sub(r"\[\s*\]", "[ ]", normalized)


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


def list_source_files(folder: Path, recursive: bool = True, exclude: Path | None = None) -> list[Path]:
    """列出待处理的 xlsx / xlsm（跳过 Excel/WPS 锁文件 ~$、输出目录与隐藏文件）。"""
    folder = Path(folder)
    excluded = Path(exclude).resolve() if exclude else None
    iterator = folder.rglob("*") if recursive else folder.iterdir()
    files = []
    for path in iterator:
        if not path.is_file() or path.suffix.lower() not in _XLSX_SUFFIXES:
            continue
        if path.name.startswith("~$") or path.name.startswith("."):
            continue
        if excluded is not None:
            try:
                if path.resolve().is_relative_to(excluded):
                    continue
            except (OSError, ValueError):
                pass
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
    months = re.findall(r"(\d{4})年(\d{1,2})月", text)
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
    if not item.headers or not item.records:
        return item
    errors: list[str] = []
    errors.extend(item.missing_headers and [
        "源表表头与模板不匹配，缺少列：" + "、".join(item.missing_headers[:6])
        + (f" 等 {len(item.missing_headers)} 处" if len(item.missing_headers) > 6 else "")
    ] or [])
    rows = effective_rows(item)
    expected_rows = item.last_row - item.first_row + 1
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
    for field_name in ((config.get("detail") or {}).get("total_fields") or {}).values():
        calculated = totals.get(field_name)
        source_text = item.source_total_values.get(field_name, "")
        source_value = to_decimal(source_text)
        if calculated is None and source_value is None:
            continue
        if calculated is None or source_value is None or calculated != source_value:
            shown = f"{calculated:,.2f}" if calculated is not None else "空"
            errors.append(f"合计不一致：{field_name} 源表合计 {source_text or '空'}，按明细重算 {shown}")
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
    if period_field and source_rows:
        source_period_values = sorted({_text(row.get(period_field)) for row in source_rows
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
        name_month = re.search(r"(20\d{2})(0[1-9]|1[0-2])", Path(item.path).stem)
        if name_month:
            token = name_month.group(1) + name_month.group(2)
            if token != check_code[:6]:
                errors.append(f"文件名里的月份 {token} 与表内费款所属期 {check_code[:6]} 不一致")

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
        if key in meta_set or is_meta_map.get(key, True):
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


def scan_detail_file(path: Path, relative: str, config: dict, template_path, sheet_name: str | None = None) -> BatchDetailItem:
    """扫描并校验单个源文件；不写任何文件，错误都收集在 item.errors 里。"""
    path = Path(path)
    item = BatchDetailItem(path=path, relative=relative, template_name=str(config.get("name") or ""),
                           template_path=Path(template_path) if template_path else None, config=config)
    try:
        defaults = config.get("import_defaults") or {}
        header_row, first_row = defaults.get("header_row"), defaults.get("first_row")
        if not isinstance(header_row, int) or not isinstance(first_row, int):
            item.errors.append("模板缺少 import_defaults.header_row / first_row，无法确定表头与数据起始行")
            return item
        sheet, values = _read_sheet_values(path, sheet_name or (config.get("batch") or {}).get("sheet"))
        item.sheet = sheet
    except Exception as exc:
        item.errors.append(f"无法读取工作簿：{exc}")
        return item

    try:
        if header_row < 1 or header_row > len(values):
            item.errors.append(f"表头行 {header_row} 超出工作表范围（共 {len(values)} 行）")
            return item
        headers = _headers_from_row(values[header_row - 1])
        item.headers = headers
        item.first_row = first_row
        mappings = config.get("mappings") or {}
        item.missing_headers = [f"{target}←{source}" for target, source in mappings.items()
                                if not str(source).startswith(("公共:", "固定:")) and source not in headers]
        marker_field = total_marker_field(config)
        marker_source = mappings.get(marker_field, marker_field)
        if marker_source not in headers:
            item.errors.append(f"找不到合计判定列“{marker_source}”，无法确定数据范围")
            return item
        marker_index = headers.index(marker_source)
        total_row = next((row for row in range(first_row, len(values) + 1)
                          if _text(values[row - 1][marker_index]).startswith("合计")), None)
        if total_row is None:
            item.errors.append("未找到“合计”行，无法确定数据到哪一行结束")
            return item
        last_row = total_row - 1
        if last_row < first_row:
            item.errors.append("合计行之前没有数据行")
            return item
        item.last_row = last_row

        total_fields = (config.get("detail") or {}).get("total_fields") or {}
        item.source_total_values = {}
        for field_name in total_fields.values():
            source = mappings.get(field_name, "")
            if source in headers:
                item.source_total_values[field_name] = _text(values[total_row - 1][headers.index(source)])

        item.extracted_meta = extract_source_meta(values, config)
        item.meta = dict(item.extracted_meta)
        item.records = read_excel(path, sheet, header_row, first_row, last_row)
        revalidate_item(item)
    except Exception as exc:
        item.errors.append(f"校验出错：{exc}")
    return item


def flag_duplicate_outputs(items: list[BatchDetailItem]):
    """同一批里模板 + 期间相同会写同名文件：全部标错，避免互相覆盖。"""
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
                       export_format: str = "both") -> dict:
    """按所选格式导出（both=xlsx+PDF / pdf=仅 PDF / xlsx=仅 xlsx）并写核对表。

    要求全部通过校验且输出目录没有所选格式的同名文件；仅导出 PDF 时中间 xlsx 写入临时目录，
    转完自动清理，不在输出目录留下 xlsx。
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
    directory = Path(directory)
    directory.mkdir(parents=True, exist_ok=True)
    existing = []
    for item in items:
        for suffix in suffixes:
            target = directory / f"{item.output_stem}{suffix}"
            if target.exists():
                existing.append(target.name)
    if existing:
        more = f" 等 {len(existing)} 个" if len(existing) > 4 else ""
        raise ValueError("输出目录里已有同名文件，请换一个空目录或先移走：" + "、".join(existing[:4]) + more)

    results: list[dict] = []
    total = len(items)
    # 整个批次复用同一个 WPS/Excel COM 会话（约 0.3 秒/份）；逐份 DispatchEx 既慢又容易卡在 Quit。
    converter = None
    converter_error = ""
    with tempfile.TemporaryDirectory(prefix="detail_batch_pdf_") as tmp_dir:
        work_dir = Path(tmp_dir)
        try:
            for index, item in enumerate(items, 1):
                if cancel_event is not None and cancel_event.is_set():
                    for rest in items[index - 1:]:
                        results.append(_cancelled_result(rest))
                    break
                if progress is not None:
                    progress(f"正在导出第 {index}/{total} 份：{item.template_name} {item.period}")
                xlsx_target = (directory if want_xlsx else work_dir) / f"{item.output_stem}.xlsx"
                pdf_target = directory / f"{item.output_stem}.pdf"
                record = {"relative": item.relative, "template": item.template_name, "period": item.period,
                          "rows": item.rows_count, "amount": item.amount, "pages": item.pages,
                          "stem": item.output_stem, "xlsx": "", "pdf": "", "status": "失败", "reason": ""}
                # 第一步：生成 xlsx 并核对行数、页数（不通过就整单失败，删掉半成品）
                try:
                    rows = effective_rows(item)
                    summary = build_detail_workbook(rows, item.config, item.template_path, xlsx_target,
                                                    dict(item.meta))
                    if int(summary.get("rows", -1)) != item.rows_count:
                        raise ValueError(f"导出行数不符：期望 {item.rows_count} 条，实际 {summary.get('rows')} 条")
                    if int(summary.get("pages", -1)) != item.pages:
                        raise ValueError(f"导出页数不符：期望 {item.pages} 页，实际 {summary.get('pages')} 页")
                    if want_xlsx:
                        record["xlsx"] = xlsx_target.name
                except Exception as exc:
                    record["status"], record["reason"] = "失败", str(exc)
                    for target in (xlsx_target, pdf_target):
                        try:
                            target.unlink(missing_ok=True)
                        except OSError:
                            pass
                    results.append(record)
                    continue
                if not want_pdf:
                    record["status"] = "成功"
                    results.append(record)
                    continue
                # 第二步：转 PDF，校验页数后统一线宽/裁纸；页数不对最多重转 3 次
                if converter is None and not converter_error:
                    converter = PdfConverter()
                    try:
                        converter.open()
                    except Exception as exc:
                        converter_error = str(exc)
                if converter_error:
                    record["status"], record["reason"] = "PDF失败", converter_error
                    results.append(record)
                    continue
                pdf_path = None
                last_error = ""
                for _attempt in range(3):
                    if cancel_event is not None and cancel_event.is_set():
                        break
                    try:
                        candidate = converter.export(xlsx_target, pdf_target)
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
                    record["status"], record["reason"] = "已取消", "任务已取消"
                else:
                    record["status"] = "PDF失败"
                    record["reason"] = last_error or converter_error or "PDF 生成失败"
                results.append(record)
        finally:
            if converter is not None:
                converter.close()

    report = write_batch_report(directory, results)
    success = sum(1 for result in results if result["status"] == "成功")
    failed = sum(1 for result in results if result["status"] in ("失败", "PDF失败"))
    cancelled = sum(1 for result in results if result["status"] == "已取消")
    return {"results": results, "directory": str(directory), "report": str(report),
            "total": total, "success": success, "failed": failed, "cancelled": cancelled}
