from __future__ import annotations

from copy import deepcopy
from dataclasses import asdict
from pathlib import Path
import json
import logging
from datetime import datetime
import hashlib
import os
import queue
import shutil
import threading
import time
import tkinter as tk
from tkinter import filedialog, simpledialog, ttk

from openpyxl import load_workbook

from . import detail_batch
from . import export_naming
from . import stamp_presets
from .domain import (DEFAULT_FILENAME_PATTERN, FILENAME_FIELDS, Record, Value, build_export_name,
                     direction_and_issues, money, record_dict, record_from_dict, save_json, unique_file)
from .batch_manifest import build_batch_manifest
from .editors import PageEditor, WorkbookEditor
from .excel_input import inspect_excel, read_excel
from .pdf_template import bank_route_template_name, export_pdf_statement, is_pdf_statement, is_pdf_template
from .template_backup import backup_templates, default_backup_root, set_backup_root
from .recognition import Page, Recognizer, page_record
from .runtime import (enforce_offline, load_settings, ocr_available, portable_templates_root,
                      save_settings, user_root)
from .theme import (ACCENT, ACCENT_DIM, ACCENT_SOFT_BG, ACCENT_TEXT, BODY_FONT, BORDER, BORDER_SOFT,
                    DANGER_BG, DANGER_TEXT, DIVIDER, FONT_FAMILY, FOOTER_BG, HEADER_BG, HOVER_BG, MUTED,
                    PANEL_BG, PANEL_RAISED, SELECT_BG, SUCCESS_TEXT, TEXT, TEXT_STRONG, WARNING_TEXT,
                    WEAK, WINDOW_BG, apply_dark_titlebar, apply_theme, apply_window_theme)
from .ui_kit import (CARD_DIVIDER, Button, Combobox, Entry, MenuPopup, menu_group, menu_item,
                     menu_sep, rounded_photo)

from .record_table import RecordTable, status_kind
from .template_import import import_template, reject_unsupported_shapes
from .ui_dialogs import (DIALOG_BG, ask_integer, ask_text, ask_yes_no, show_error, show_info,
                        show_warning)
from .workbooks import create_receipt_template, export_extracted, export_pages, export_record, load_template, validate_record
from .version import app_version, build_label


def format_amount(text) -> str:
    raw = str(text or "").strip()
    if not raw:
        return ""
    try:
        return f"{money(raw):,.2f}"
    except (ValueError, ArithmeticError):
        return raw


def record_preview(record, direction="", amount="", issues=()):
    def first(*keys):
        return next((record.text(key).strip() for key in keys if record.text(key).strip()), "")

    date = first("交易时间", "时间戳", "交易日期", "日期")
    counterparty = first("对方单位", "对方户名", "对方名称", "付款单位", "收款单位")
    summary = first("摘要", "用途", "备注", "交易说明")
    if not direction:
        incoming, outgoing = first("转入金额"), first("转出金额")
        try:
            incoming_value = money(incoming)
            outgoing_value = money(outgoing)
            if incoming_value is not None and incoming_value > 0 and not outgoing_value:
                direction, amount = "汇入", incoming
            elif outgoing_value is not None and outgoing_value > 0 and not incoming_value:
                direction, amount = "汇出", outgoing
        except ValueError:
            pass
    if not amount:
        amount = first("金额", "转入金额", "转出金额")
    return date or "—", counterparty or "—", direction or "待确认", format_amount(amount) or "—", summary or "—"


def detail_total_record(record, config, common):
    """明细表源表自带的合计行：导出时不进明细，界面按已跳过处理。"""
    if not config or config.get("kind") != "detail":
        return False
    try:
        _, values, _ = validate_record(record, config, common)
    except Exception:
        return False
    from .detail_workbook import is_total_row
    return is_total_row(values, config)


def group_detail_jobs(detail_jobs):
    """同一批出现多个明细模板时按模板分组导出，不静默只用第一个模板。"""
    groups = []
    positions = {}
    for _, record, template in detail_jobs:
        config, path = template[0], template[1]
        key = (str(path), config.get("name", ""))
        if key not in positions:
            positions[key] = len(groups)
            groups.append((template, []))
        groups[positions[key]][1].append(record)
    return groups


def record_status(record, issues, mappings_ready, auto_skipped=False, output_override=None):
    if record.skipped or auto_skipped:
        return "已跳过", ""
    out_val = record.output if output_override is None else output_override
    if out_val:
        return "已导出", "success"
    if record.error:
        return "导出失败", "problem"
    if not mappings_ready:
        return "待字段对应", "problem"
    return (f"待核对 · {len(issues)} 项", "problem") if issues else ("可导出", "success")


def review_issue_summary(record, config, common):
    if not config:
        return "当前记录无法匹配目标模板。"
    if not config.get("mappings_confirmed"):
        return "模板字段对应尚未完成：请先回主界面点击“字段对应”，核对候选来源后点击“确认对应并保存”。逐条核对不能代替这一步。"
    _, _, issues = validate_record(record, config, common)
    if not issues:
        return "当前记录已满足导出条件。"
    return f"仍有 {len(issues)} 项待处理：" + "；".join(issues)


def suggest_field_mappings(fields, sources, common_fields):
    aliases = {
        "对方户名": "对方单位",
        "对方开户行": "对方行名",
        "时间戳": "交易时间",
    }
    suggestions = {}
    for field in fields:
        source = field if field in sources else aliases.get(field, field)
        if field.startswith("本方"):
            suggestions[field] = "公共:" + field if field in common_fields else ""
        elif source in sources:
            suggestions[field] = source
    return {field: source for field, source in suggestions.items() if source}


REQUIRED_RECEIPT_MAPPINGS = (
    "对方户名", "对方账号", "对方开户行", "本方户名", "本方账号", "本方开户行",
    "转入金额", "转出金额", "时间戳",
)

# 只有这三项缺失才值得拦住整批导出；开户行号等附加公共字段缺了就让单元格留空，
# 否则一份模板新增一个可选字段就会把整个批次卡死。
CORE_COMMON_FIELDS = ("本方户名", "本方账号", "本方开户行")


def missing_batch_common(mappings_list, common):
    """批量导出前检查本方核心信息；非核心公共字段不阻断。"""
    missing = set()
    for mappings in mappings_list:
        for source in (mappings or {}).values():
            if not isinstance(source, str) or not source.startswith("公共:"):
                continue
            key = source[3:]
            if key in CORE_COMMON_FIELDS and not str(common.get(key, "")).strip():
                missing.add(key)
    return sorted(missing)


def missing_receipt_mappings(mappings):
    return [field for field in REQUIRED_RECEIPT_MAPPINGS if not mappings.get(field, "").strip()]


def read_bank_excel_files(paths, *, user_header=None, user_first=None, already_keys=(),
                          import_defaults=None, remembered=None, progress=None):
    """批量读取多个银行流水 Excel：每个文件自动识别表头范围（或按用户统一行号覆盖），合并去重导入。"""
    all_recs, keys_to_add, stats, errors = [], set(), [], []
    dup_count = 0
    already_set = set(already_keys or ())
    total = max(1, len(paths))
    for idx, raw_path in enumerate(paths, 1):
        path = Path(raw_path).resolve()
        if progress:
            progress(f"正在读取 {idx}/{total}：{path.name}")
        try:
            meta = inspect_excel(path)
            if not meta:
                raise ValueError("未找到可读取的工作表")
            sheet = max(meta, key=lambda s: len(meta[s].get("candidate_rows") or []))
            h, s, e, _src = resolve_import_range(meta[sheet], import_defaults, remembered)
            if user_header is not None:
                h = user_header
            if user_first is not None:
                s = user_first
            if user_header is not None or user_first is not None:
                e = max(s, int(meta[sheet].get("last_data_row") or s))
            if s > e or s < 1:
                raise ValueError(f"数据范围无效（首行 {s}，末行 {e}）")
            key = f"{path}|{sheet}|{h}|{s}|{e}"
            if key in already_set:
                dup_count += 1
                continue
            recs = read_excel(path, sheet, h, s, e, progress=progress)
            all_recs.extend(recs)
            keys_to_add.add(key)
            stats.append((path.name, len(recs), sheet, h, s, e))
        except Exception as exc:
            errors.append((path.name, str(exc)))
    return all_recs, keys_to_add, stats, errors, dup_count


def missing_required_mappings(required, mappings):
    return sorted(field for field in required if not mappings.get(field, "").strip())


def missing_template_mappings(config, required, mappings):
    if is_pdf_template(config):
        return missing_required_mappings(required, mappings)
    if config.get("kind") == "receipt":
        return missing_receipt_mappings(mappings)
    return missing_required_mappings(required, mappings)


def count_unexported_records(records, auto_skipped_ids=()):
    """清空批次前提示用：没有产出文件、且不是主动/自动跳过的记录。"""
    skipped = set(auto_skipped_ids)
    return sum(1 for record in records
               if not record.output and not record.skipped and record.id not in skipped)


def clear_batch_message(record_count, unexported_count):
    lines = [f"将清空当前批次的 {record_count} 条记录，批次标题与汇总回到初始状态。"]
    if unexported_count:
        lines.append(f"其中 {unexported_count} 条尚未导出，清空后无法恢复。")
    lines.append("已导入过的客户 Excel 需要重新导入；模板、本方信息与提取页不受影响。")
    return "\n".join(lines)


def imported_batch_status(imported_count, total_count):
    """导入完成提示：明确本次是追加，并给出追加后的批次总数。"""
    return f"导入 {imported_count} 条记录（已追加到当前批次，共 {total_count} 条）"


def imported_batch_hint(existing_count, same_file=False):
    lines = []
    if existing_count:
        lines.append(f"当前批次已有 {existing_count} 条记录：本次导入会追加到现有记录之后，不会替换。"
                     "如需重来，请先用「更多… → 清空当前批次」。")
    if same_file:
        lines.append("该文件此前已导入过；更换数据范围再次导入会追加记录，可能产生重复。")
    return "\n".join(lines)


def keep_page_imports(imported):
    """清空记录批次时只释放 Excel 导入标记（含“|”），保留提取页按文件去重。"""
    return {key for key in imported if "|" not in key}


IMPORT_RANGES_KEY = "import_ranges"


def template_names(templates):
    return [str(config.get("name") or "") for config, _path in templates]


def template_kind_hint(templates, name):
    """返回模板下拉旁的简短类型说明，标明当前选的是回单凭证还是缴费明细表/对账单。"""
    names = template_names(templates)
    index = names.index(name) if name in names else None
    kind = templates[index][0].get("kind") if index is not None and index < len(templates) else ""
    if kind == "statement":
        return "（银行对账单模板）"
    if kind == "detail":
        return "（缴费明细表，不是回单凭证）"
    if kind == "receipt" or (index is not None and str(name or "").startswith("回单")):
        return "（回单凭证模板）"
    return "（自定义模板）"


def template_company(config: dict) -> str:
    """模板所属公司/机构分组名；未显式配置 company 时按名称/类型合理归类。"""
    explicit = str(config.get("company") or "").strip()
    if explicit:
        return explicit
    name = str(config.get("name") or "")
    if "招商银行" in name or name.startswith("招行"):
        return "招商银行"
    kind = config.get("kind")
    if kind == "detail" or any(k in name for k in ("养老", "工伤", "医保", "医疗", "生育")):
        return "社保缴费"
    if kind == "receipt":
        return "通用银行回单"
    return "其他模板"


def template_category(config: dict) -> str:
    """模板类型分组名（回单凭证 / 缴费明细表 / 银行对账单）。"""
    kind = config.get("kind")
    if kind == "receipt":
        return "回单凭证"
    if kind == "detail":
        return "缴费明细表"
    if kind == "statement":
        return "银行对账单"
    return str(config.get("category") or "其他模板")


_COMPANY_SORT_ORDER = {"招商银行": 0, "社保缴费": 1, "通用银行回单": 2}
_CATEGORY_SORT_ORDER = {"回单凭证": 0, "银行对账单": 1, "缴费明细表": 2}


def template_group_tree(templates, group_by: str = "company", keyword: str = "") -> list[dict]:
    """构建可展开树形分组的纯数据：按公司或按类型作为主分组，另一维度作为子分组。

    返回 [{'label': 主分组名, 'children': [{'label': 子分组名, 'indices': [模板下标...]}]}]，
    搜索关键字匹配模板名、公司名或类型名；空分组自动剔除。
    """
    kw = str(keyword or "").strip().lower()
    outer: dict[str, dict[str, list[int]]] = {}
    for index, (config, _path) in enumerate(templates):
        company = template_company(config)
        category = template_category(config)
        name = str(config.get("name") or "")
        if kw and not any(kw in text.lower() for text in (name, company, category)):
            continue
        top = company if group_by != "type" else category
        sub = category if group_by != "type" else company
        outer.setdefault(top, {}).setdefault(sub, []).append(index)

    outer_order = _COMPANY_SORT_ORDER if group_by != "type" else _CATEGORY_SORT_ORDER
    result = []
    for top in sorted(outer, key=lambda k: (outer_order.get(k, 99), k)):
        subs = outer[top]
        sub_order = _CATEGORY_SORT_ORDER if group_by != "type" else _COMPANY_SORT_ORDER
        children = []
        for sub in sorted(subs, key=lambda k: (sub_order.get(k, 99), k)):
            children.append({"label": sub, "indices": sorted(subs[sub])})
        result.append({"label": top, "children": children})
    return result


def template_import_key(config):
    """按模板记忆导入参数的键：模板显示名（如 医保缴费明细 / 生育缴费明细）。"""
    if not isinstance(config, dict):
        return ""
    return str(config.get("name") or "").strip()


def remembered_import_range(settings, template_key):
    ranges = settings.get(IMPORT_RANGES_KEY) if isinstance(settings, dict) else None
    if not template_key or not isinstance(ranges, dict):
        return None
    entry = ranges.get(template_key)
    return entry if isinstance(entry, dict) else None


def remember_import_range(settings, template_key, header_row, first_row, last_row):
    """返回记录该模板最近一次成功导入参数后的新 settings，不修改入参。"""
    updated = dict(settings) if isinstance(settings, dict) else {}
    ranges = updated.get(IMPORT_RANGES_KEY)
    ranges = dict(ranges) if isinstance(ranges, dict) else {}
    if template_key:
        ranges[template_key] = {
            "header_row": int(header_row),
            "first_row": int(first_row),
            "last_row": int(last_row),
        }
    updated[IMPORT_RANGES_KEY] = ranges
    return updated


def _positive_row(value):
    return isinstance(value, int) and not isinstance(value, bool) and value > 0


def resolve_import_range(info, defaults=None, remembered=None):
    """决定导入对话框的初始 表头行/首行/末行：上次成功导入 > 模板预置 > 自动猜测。

    返回 (header_row, first_row, last_row, source)，source 为 remembered/defaults/guess。
    记住的末行超出当前工作表时退回本表最后一条数据行；表头/首行非法时继续降级。
    """
    rows = int(info.get("rows") or 0)
    last_data = int(info.get("last_data_row") or 0)

    def candidate(entry, source):
        if not isinstance(entry, dict):
            return None
        header, first, last = entry.get("header_row"), entry.get("first_row"), entry.get("last_row")
        if not (_positive_row(header) and _positive_row(first)):
            return None
        if not (1 <= header < first <= rows):
            return None
        if not (_positive_row(last) and first <= last <= rows):
            last = last_data if first <= last_data <= rows else first
        return header, first, last, source

    for entry, source in ((remembered, "remembered"), (defaults, "defaults")):
        resolved = candidate(entry, source)
        if resolved:
            return resolved
    preview = info.get("preview") or []
    candidates = [(sum(bool(v) for v in row), i) for i, row in enumerate(preview, 1)]
    guess = max(candidates, key=lambda item: item[0])[1] if candidates else 1
    return guess, guess + 1, last_data, "guess"


def detail_mapping_config(config, mappings, required):
    """明细模板保存字段对应：只改 mappings / required，detail/fields 等版式配置原样保留。"""
    updated = deepcopy(config)
    updated["mappings"] = {key: value for key, value in mappings.items() if value}
    updated["required"] = sorted(required)
    updated["mappings_confirmed"] = True
    return updated


def persist_bundled_template(source_path, user_template_root):
    source_path = Path(source_path)
    user_template_root = Path(user_template_root)
    source_bytes = source_path.read_bytes()
    source_config = json.loads(source_bytes.decode("utf-8"))
    target_directory = user_template_root / "bundled" / source_path.stem
    target_directory.mkdir(parents=True, exist_ok=True)
    target_config = target_directory / source_path.name
    # 只有随程序提供的定义发生变化（升级）时才覆盖本地副本；
    # 源文件没变就保留用户通过界面保存的修改。摘要同时包含 JSON、工作簿与 PDF 底图。
    hasher = hashlib.sha1(source_bytes)
    rel_assets = []
    if source_config.get("workbook"):
        rel_assets.append(source_config["workbook"])
    pdf_bg_rel = (source_config.get("pdf") or {}).get("background")
    if pdf_bg_rel:
        rel_assets.append(pdf_bg_rel)
    for rel in rel_assets:
        asset_path = source_path.parent / rel
        if asset_path.is_file():
            hasher.update(f"\0asset\0{rel}\0".encode("utf-8"))
            hasher.update(asset_path.read_bytes())
    digest = hasher.hexdigest()
    marker = target_directory / ".bundled-sha1"
    try:
        previous = marker.read_text(encoding="utf-8").strip()
    except OSError:
        previous = ""
    if not target_config.exists() or previous != digest:
        shutil.copy2(source_path, target_config)
        for rel in rel_assets:
            src_asset = source_path.parent / rel
            if src_asset.is_file():
                dst_asset = target_directory / rel
                dst_asset.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(src_asset, dst_asset)
        try:
            marker.write_text(digest, encoding="utf-8")
        except OSError:
            pass
    return target_config


def manifest_amount(record, config, common):
    if not config:
        return ""
    try:
        _, values, _ = validate_record(record, config, common)
        return values.get("金额", "") or values.get("转入金额", "") or values.get("转出金额", "")
    except Exception:
        return ""


def manifest_record_snapshot(index, record, template, common):
    config, path = template if template else ({}, "")
    return {
        "index": index,
        "record": deepcopy(record),
        "template": config.get("name", ""),
        "template_path": str(path) if path else "",
        "amount": manifest_amount(record, config, common),
        "output": record.output,
        "pdf_output": record.pdf_output,
        "pdf_error": record.pdf_error,
        "skipped": record.skipped,
    }


def related_receipt_template_indices(templates, selected_index):
    """Return the selected receipt template and its unique opposite-direction pair."""
    if not 0 <= selected_index < len(templates):
        return (selected_index,)
    selected = templates[selected_index][0]
    if selected.get("kind") != "receipt":
        return (selected_index,)
    direction = selected.get("direction")
    opposite = {"汇入": "汇出", "汇出": "汇入"}.get(direction)
    if not opposite:
        return (selected_index,)
    selected_fields = set(selected.get("fields", {}))
    selected_required = set(selected.get("required", []))
    matches = [i for i, (config, _) in enumerate(templates)
               if i != selected_index and config.get("kind") == "receipt"
               and config.get("direction") == opposite
               and set(config.get("fields", {})) == selected_fields
               and set(config.get("required", [])) == selected_required]
    return (selected_index, matches[0]) if len(matches) == 1 else (selected_index,)


_NUMERIC_TRANSLATE = str.maketrans("０１２３４５６７８９。．−－", "0123456789..--")


def normalize_numeric_text(raw: str, decimal: bool = True) -> str:
    """把中文输入法常见的全角数字、中文句号转成半角小数格式，输入中间态（如 '30.'、'-'）原样保留。"""
    text = str(raw or "").translate(_NUMERIC_TRANSLATE).replace(" ", "")
    if not decimal:
        return text.split(".")[0]
    if text.count(".") > 1:
        head, *rest = text.split(".")
        text = head + "." + "".join(rest)
    return text


def bind_numeric_sanitizer(var: tk.StringVar, decimal: bool = True):
    """trace 净化输入：全角转半角且不吞掉正在输入的小数点（'30.' 保持 '30.'）。"""
    state = {"busy": False}

    def _fix(*_args):
        if state["busy"]:
            return
        raw = var.get()
        fixed = normalize_numeric_text(raw, decimal=decimal)
        if fixed != raw:
            state["busy"] = True
            try:
                var.set(fixed)
            finally:
                state["busy"] = False

    return var.trace_add("write", _fix)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        apply_dark_titlebar(self)
        self.title(f"票单助手 {app_version()} {build_label()}")
        screen_width, screen_height = self.winfo_screenwidth(), self.winfo_screenheight()
        window_width = min(1280, max(600, screen_width - 32))
        window_height = min(860, max(500, screen_height - 64))
        self.geometry(f"{window_width}x{window_height}+{max(0, (screen_width - window_width) // 2)}+{max(0, (screen_height - window_height) // 2)}")
        self.minsize(min(1050, window_width), min(700, window_height))
        self.pages: list[Page] = []
        self.records: list[Record] = []
        self.imported = set()
        self.template_paths: list[Path] = []
        self.templates = []
        self.template_index = -1
        self.common = {name: "" for name in ("本方户名", "本方账号", "本方开户行", "本方开户行号",
                                       "单位编号", "单位名称", "打印日期",
                                       "社保编码", "经办日期", "文件检验码", "缴费期间", "险种类型")}
        self.recognizer = Recognizer()
        self.ocr = ocr_available()
        self.events = queue.Queue()
        self.busy = False
        self.cancel_event = threading.Event()
        self.session_path = None
        # 记录级模板指定（record.id -> 模板名）与银行流水自动分流开关
        self.record_templates: dict[str, str] = {}
        self.record_exported_tpl: dict[str, str] = {}
        self.bank_auto_route = tk.BooleanVar(value=True)
        self.bank_with_statement = tk.BooleanVar(value=True)
        self.work_mode = "receipt"
        self.dialogs: dict[str, tk.Toplevel] = {}
        self.filename_pattern = load_settings().get("filename_pattern") or DEFAULT_FILENAME_PATTERN
        self._build()
        self.load_stamp_settings()
        self.load_bundled_templates()
        self.sync_template_backup(quiet=True)
        self.after(100, self._poll)
        self.protocol("WM_DELETE_WINDOW", self.close)

    def claim_dialog(self, key: str, title: str) -> bool:
        """同一个窗口只允许开一个；已打开则前置并返回 False。"""
        window = self.dialogs.get(key)
        if window is not None and window.winfo_exists():
            window.deiconify()
            window.lift()
            try:
                window.focus_force()
            except tk.TclError:
                pass
            self.status.set(f"“{title}”已经打开，已切换到该窗口。")
            return False
        return True

    def track_dialog(self, key: str, window):
        self.dialogs[key] = window

        def forget(event=None):
            if event is None or event.widget is window:
                if self.dialogs.get(key) is window:
                    self.dialogs.pop(key, None)

        window.bind("<Destroy>", forget, add="+")

    def _build(self):
        apply_theme(self)
        # 顶部白色导航栏 + 底部 1px 分隔线
        header = tk.Frame(self, bg=HEADER_BG)
        header.pack(fill="x")
        header_inner = tk.Frame(header, bg=HEADER_BG)
        header_inner.pack(fill="x", padx=18, pady=(11, 10))
        brand = tk.Canvas(header_inner, width=26, height=26, bg=HEADER_BG, highlightthickness=0)
        brand.pack(side="left", padx=(0, 9))
        self._brand_photo = rounded_photo(26, 26, 7, ACCENT, None, HEADER_BG)
        brand.create_image(0, 0, image=self._brand_photo, anchor="nw")
        brand.create_line(9, 13, 9, 19, fill=ACCENT_TEXT, width=3, capstyle="round")
        brand.create_line(13, 7, 13, 19, fill=ACCENT_TEXT, width=3, capstyle="round")
        brand.create_line(17, 11, 17, 19, fill=ACCENT_TEXT, width=3, capstyle="round")
        tk.Label(header_inner, text="票单助手", bg=HEADER_BG, fg=TEXT_STRONG,
                 font=(FONT_FAMILY, 12, "bold")).pack(side="left", padx=(0, 18))
        tk.Frame(header_inner, bg=BORDER_SOFT, width=1, height=18).pack(side="left", padx=(0, 14))
        self.current_page = "work"
        self.page_labels: dict[str, tk.Label] = {}
        self.page_underlines: dict[str, tk.Frame] = {}
        # 一级入口只保留两个：批量做单（统一工作台）与工具箱（收纳盖章加图等零散工具）
        for key, text in (("work", "批量做单"), ("tools", "工具箱")):
            holder = tk.Frame(header_inner, bg=HEADER_BG)
            holder.pack(side="left", padx=(0, 24))
            label = tk.Label(holder, text=text, bg=HEADER_BG, fg=MUTED,
                             font=(FONT_FAMILY, 10), cursor="hand2")
            label.pack()
            underline = tk.Frame(holder, bg=HEADER_BG, height=3)
            underline.pack(fill="x", pady=(5, 0))
            label.bind("<Button-1>", lambda _event, target=key: self.switch_page(target))
            holder.bind("<Button-1>", lambda _event, target=key: self.switch_page(target))
            label.bind("<Enter>", lambda _event, target=key: self.hover_page(target, True))
            label.bind("<Leave>", lambda _event, target=key: self.hover_page(target, False))
            self.page_labels[key] = label
            self.page_underlines[key] = underline
        self.progress_button = Button(header_inner, text="存档 / 进度 ▼", command=self.progress_menu,
                                      kind="secondary", bg=HEADER_BG, height=28, font_size=9)
        self.progress_button.pack(side="right")
        self.work_settings_button = Button(header_inner, text="模板设置 ▾",
                                          command=lambda: self.template_settings_menu(anchor=self.work_settings_button),
                                          kind="secondary", bg=HEADER_BG, height=28, font_size=9)
        self.work_settings_button.pack(side="right", padx=(0, 8))
        tk.Frame(self, bg=BORDER_SOFT, height=1).pack(fill="x")

        self.page_host = tk.Frame(self, bg=WINDOW_BG)
        self.page_host.pack(fill="both", expand=True)
        self.convert_tab = tk.Frame(self.page_host, bg=WINDOW_BG)
        self.work_tab = tk.Frame(self.page_host, bg=WINDOW_BG)
        self.tools_tab = tk.Frame(self.page_host, bg=WINDOW_BG)
        # 子面板直接用最终父容器创建：保证 Tk 父子窗口关系与 pack 容器一致，不会被兄弟面板背景遮挡
        self.work_body = tk.Frame(self.work_tab, bg=WINDOW_BG)
        self.work_body.pack(fill="both", expand=True)
        tools_outer = tk.Frame(self.tools_tab, bg=WINDOW_BG)
        tools_outer.pack(fill="both", expand=True, padx=12, pady=(12, 10))
        tools_side = tk.Frame(tools_outer, bg=PANEL_BG, width=176,
                              highlightthickness=1, highlightbackground=BORDER_SOFT)
        tools_side.pack(side="left", fill="y")
        tools_side.pack_propagate(False)
        tk.Label(tools_side, text="工具箱", bg=PANEL_BG, fg=MUTED, font=(FONT_FAMILY, 9),
                 anchor="w").pack(fill="x", padx=12, pady=(12, 6))
        self.tool_stamp_btn = Button(tools_side, text="PDF 盖章加图", command=lambda: self.select_tool("stamp"),
                                     kind="secondary", bg=PANEL_BG, height=32)
        self.tool_stamp_btn.pack(fill="x", padx=8)
        self.tools_content = tk.Frame(tools_outer, bg=WINDOW_BG)
        self.tools_content.pack(side="left", fill="both", expand=True, padx=(10, 0))
        self.current_tool = "stamp"
        self.stamp_tab = tk.Frame(self.tools_content, bg=WINDOW_BG)
        self.batch_detail_tab = tk.Frame(self.work_body, bg=WINDOW_BG)
        self.fill_tab = tk.Frame(self.work_body, bg=WINDOW_BG)
        # 「图片 / PDF 提取」底层控件保留（不显示、不可切换），保证旧工作进度的保存/恢复字段不丢。
        import_label = "导入 PDF（本版无图片识别）" if self.ocr else "导入图片 / PDF"
        bar = tk.Frame(self.convert_tab, bg=WINDOW_BG)
        bar.pack(fill="x")
        for label, command in ((import_label, self.import_documents), ("文字与原图校正", self.edit_page),
                               ("拆分选中页面", self.split_page), ("导出提取结果", self.export_direct)):
            Button(bar, text=label, command=command, kind="secondary", bg=WINDOW_BG).pack(side="left", padx=(0, 6))
        pages_card = tk.Frame(self.convert_tab, bg=PANEL_BG)
        pages_card.pack(fill="both", expand=True)
        self.page_tree = ttk.Treeview(pages_card, columns=("file", "page", "texts", "issues"),
                                      show="headings", selectmode="extended")
        for key, label, width in (("file", "原始资料", 430), ("page", "页", 65),
                                  ("texts", "提取文字", 95), ("issues", "核对提示", 400)):
            self.page_tree.heading(key, text=label)
            self.page_tree.column(key, width=width)
        self.page_tree.pack(fill="both", expand=True)
        self.page_tree.bind("<Double-1>", lambda event: self.edit_page())
        Button(self.convert_tab, text="将选中页加入导出记录", command=self.pages_to_records,
               kind="secondary", bg=WINDOW_BG).pack(anchor="w")
        self._build_stamp_tab()
        self._build_batch_detail_tab()

        # 「批量做单」统一工作台头部：客户方案 + 统一导入入口 + 唯一导出按钮 + 两种业务模式切换
        work_header = tk.Frame(self.work_tab, bg=WINDOW_BG)
        work_header.pack(fill="x", padx=16, pady=(10, 2), before=self.work_body)
        wh_row1 = tk.Frame(work_header, bg=WINDOW_BG)
        wh_row1.pack(fill="x")
        tk.Label(wh_row1, text="客户方案", bg=WINDOW_BG, fg=TEXT, font=BODY_FONT).pack(side="left")
        self.work_company_var = tk.StringVar(value="自动识别")
        self.work_company_box = Combobox(wh_row1, textvariable=self.work_company_var,
                                         values=("自动识别",), width=16, state="readonly", bg=WINDOW_BG)
        self.work_company_box.pack(side="left", padx=(8, 14))
        self.work_company_box.bind("<<ComboboxSelected>>", self.on_work_company_change)
        self.work_import_button = Button(wh_row1, text="导入数据 ▾",
                                        command=lambda: self.work_import_menu(self.work_import_button),
                                        kind="primary", bg=WINDOW_BG, height=32)
        self.work_import_button.pack(side="left", padx=(0, 8))
        self.work_export_button = Button(wh_row1, text="批量导出…", command=self.run_work_export,
                                        kind="primary", bg=WINDOW_BG, height=32)
        self.work_export_button.pack(side="left", padx=(0, 8))
        Button(wh_row1, text="本方信息", command=self.edit_common, kind="secondary",
               bg=WINDOW_BG, height=32).pack(side="right", padx=(8, 0))
        Button(wh_row1, text="字段对应", command=self.mapping, kind="secondary",
               bg=WINDOW_BG, height=32).pack(side="right")

        wh_row2 = tk.Frame(work_header, bg=WINDOW_BG)
        wh_row2.pack(fill="x", pady=(8, 0))
        self.work_mode_labels: dict[str, tk.Label] = {}
        for mode, text in (("receipt", "银行回单 / 流水"), ("detail", "社保缴费明细表")):
            lbl = tk.Label(wh_row2, text=text, bg=WINDOW_BG, fg=MUTED,
                           font=(FONT_FAMILY, 10), cursor="hand2")
            lbl.pack(side="left", padx=(0, 16))
            lbl.bind("<Button-1>", lambda _event, m=mode: self.set_work_mode(m))
            self.work_mode_labels[mode] = lbl
        self._work_mode_sep = tk.Label(wh_row2, text="｜", bg=WINDOW_BG, fg=BORDER, font=(FONT_FAMILY, 10))
        self._work_mode_sep.pack(side="left", padx=(0, 10))
        self.receipt_options = tk.Frame(wh_row2, bg=WINDOW_BG)
        for text, var, cmd in (("按业务类型自动分模板", self.bank_auto_route, self.refresh_records),
                               ("附带对账单 PDF", self.bank_with_statement, self.update_template_hint)):
            tk.Checkbutton(self.receipt_options, text=text, variable=var, command=cmd,
                           bg=WINDOW_BG, activebackground=WINDOW_BG, fg=TEXT, selectcolor=PANEL_BG,
                           font=(FONT_FAMILY, 9)).pack(side="left", padx=(0, 12))
        Button(self.receipt_options, text="选择模板…", command=self.open_template_picker,
               kind="quiet", bg=WINDOW_BG, height=24, font_size=9).pack(side="left")
        self.detail_options = tk.Frame(wh_row2, bg=WINDOW_BG)
        tk.Label(self.detail_options, text="按文件名 / 险种自动匹配养老、工伤、医保、生育模板，下方可统一指定",
                 bg=WINDOW_BG, fg=MUTED, font=(FONT_FAMILY, 9)).pack(side="left")

        # 批次标题行：保留在回单面板内部（导出按钮统一放在工作台头部）
        self.batch_area = tk.Frame(self.fill_tab, bg=WINDOW_BG)
        self.batch_name = tk.StringVar(value="银行回单 / 流水")
        tk.Label(self.batch_area, textvariable=self.batch_name, bg=WINDOW_BG, fg=TEXT_STRONG,
                 font=(FONT_FAMILY, 13, "bold")).pack(side="left")
        self.template_picker_button = Button(self.batch_area, text="输出模板…", command=self.open_template_picker,
                                             kind="secondary", bg=WINDOW_BG, height=28, font_size=9)
        self.template_picker_button.pack(side="left", padx=(16, 0))
        self.export_button = Button(self.batch_area, text="批量导出…", command=self.export_batch,
                                    kind="secondary", bg=WINDOW_BG, height=30)

        # 紧凑工具行：整行只有计数与筛选，低频入口收进「更多…」（分流与对账单开关已放工作台头部）
        self.tools_row = tk.Frame(self.fill_tab, bg=WINDOW_BG)
        self.batch_summary = tk.StringVar(value="0 笔明细 · 0 笔待核对")
        tk.Label(self.tools_row, textvariable=self.batch_summary, bg=WINDOW_BG, fg=MUTED,
                 font=(FONT_FAMILY, 9)).pack(side="left")
        self.more_button = Button(self.tools_row, text="更多…", command=self.more_menu, kind="quiet",
                                  bg=WINDOW_BG, height=28)
        self.more_button.pack(side="right")
        self.filter_button = Button(self.tools_row, text="只看待核对", command=self.toggle_pending_filter,
                                    kind="quiet", bg=WINDOW_BG, height=28)
        self.filter_button.pack(side="right", padx=(0, 10))
        self.pending_only = False

        # 全宽明细：不加卡片边框，靠表头分隔线区分
        card = tk.Frame(self.fill_tab, bg=PANEL_BG)
        card.pack(fill="both", expand=True, padx=16, pady=(0, 10))
        self.card = card
        self.table = RecordTable(card, bg=PANEL_BG, on_activate=self.on_row_activate,
                                 on_double=lambda _rid: self.edit_record())
        self.table.detail_builder = self.build_detail
        self.table.pack(fill="both", expand=True)
        # 空状态浮在页面上，不套白面板：一整块空白板会让中间那组引导显得悬空
        self.empty_state = tk.Frame(self.fill_tab, bg=WINDOW_BG)
        tk.Label(self.empty_state, text="批量做单", bg=WINDOW_BG, fg=TEXT_STRONG,
                 font=(FONT_FAMILY, 15, "bold")).pack(pady=(0, 6))
        tk.Label(self.empty_state, text="导入银行流水 / 回单 Excel，按客户方案自动分模板批量生成；也可切换上方「社保缴费明细表」。",
                 bg=WINDOW_BG, fg=MUTED, font=BODY_FONT).pack(pady=(0, 16))
        start_row = tk.Frame(self.empty_state, bg=WINDOW_BG)
        start_row.pack()
        empty_imp_btn = Button(start_row, text="导入数据 ▾",
                               command=lambda: self.work_import_menu(empty_imp_btn), kind="primary",
                               bg=WINDOW_BG)
        empty_imp_btn.pack(side="left")
        Button(start_row, text="打开已有进度", command=self.open_session, kind="secondary",
               bg=WINDOW_BG).pack(side="left", padx=(8, 0))
        tk.Label(self.empty_state, text="支持 .xlsx / .xlsm 文件，不要求固定格式；列名对不上时会引导手动对应。也可打开上次保存的进度继续。",
                 bg=WINDOW_BG, fg=MUTED, font=(FONT_FAMILY, 9)).pack(pady=(12, 0))
        # 空状态也允许先选输出模板：默认选回单凭证类模板，并标明当前所选模板的类型
        template_row = tk.Frame(self.empty_state, bg=WINDOW_BG)
        template_row.pack(pady=(14, 0))
        tk.Label(template_row, text="输出模板", bg=WINDOW_BG, fg=MUTED, font=BODY_FONT).pack(
            side="left", padx=(0, 8))
        self.empty_template = tk.StringVar()
        self.empty_template_kind = tk.StringVar(value="")
        self.empty_template_box = Combobox(template_row, textvariable=self.empty_template, values=(),
                                           width=22, bg=WINDOW_BG, state="readonly")
        self.empty_template_box.pack(side="left")
        tk.Label(template_row, textvariable=self.empty_template_kind, bg=WINDOW_BG, fg=MUTED,
                 font=(FONT_FAMILY, 9)).pack(side="left", padx=(8, 0))
        self.empty_template_box.bind("<<ComboboxSelected>>", self.on_empty_template_selected)
        Button(template_row, text="展开分类…", command=self.open_template_picker,
               kind="secondary", bg=WINDOW_BG, height=28).pack(side="left", padx=(8, 0))
        self.empty_state.place(relx=0.5, rely=0.44, anchor="center")
        # 筛掉全部记录时的提示：只剩表头会让人以为卡住了
        self.table_hint = tk.Label(card, text="", bg=PANEL_BG, fg=MUTED, font=BODY_FONT)
        footer = tk.Frame(self, bg=FOOTER_BG)
        footer.pack(fill="x")
        tk.Frame(footer, bg=CARD_DIVIDER, height=1).pack(fill="x")
        footer_inner = tk.Frame(footer, bg=FOOTER_BG)
        footer_inner.pack(fill="x", padx=16, pady=(7, 8))
        self.status = tk.StringVar(value="就绪")
        self.status_dot = tk.Canvas(footer_inner, width=8, height=8, bg=FOOTER_BG, highlightthickness=0)
        self._status_dot_id = self.status_dot.create_oval(1, 1, 7, 7, fill=WEAK, outline=WEAK)
        self.status_dot.pack(side="left", padx=(0, 8))
        tk.Label(footer_inner, textvariable=self.status, bg=FOOTER_BG, fg=MUTED,
                 font=(FONT_FAMILY, 9)).pack(side="left")
        self.progress = ttk.Progressbar(footer_inner, mode="indeterminate", length=110)
        self.cancel_button = Button(footer_inner, text="取消任务", command=self.cancel_job,
                                    kind="quiet", bg=FOOTER_BG, height=24)
        # 右侧只说清楚这批会用哪张模板；具体选择在「更多…→输出模板」里
        self.template_hint = tk.StringVar(value="")
        tk.Label(footer_inner, textvariable=self.template_hint, bg=FOOTER_BG, fg=WEAK,
                 font=(FONT_FAMILY, 9)).pack(side="right")
        self.switch_page("work")

    # 叠图行各列 (列号, minsize, weight)，表头与每一行共用同一套列宽约束保证上下对齐
    _STAMP_GRID_SPECS = (
        (0, 68, 0), (1, 100, 1), (2, 62, 0), (3, 64, 0), (4, 64, 0),
        (5, 64, 0), (6, 64, 0), (7, 62, 0), (8, 64, 0), (9, 40, 0),
    )

    @classmethod
    def _configure_stamp_grid(cls, frame):
        for col, minsize, weight in cls._STAMP_GRID_SPECS:
            frame.columnconfigure(col, minsize=minsize, weight=weight)

    def _build_stamp_tab(self):
        """「PDF 叠图」页签：卡片分区、坐标表格对齐、右侧实时预览卡片。"""
        self.stamp_pdf_dir = tk.StringVar(value="")
        self.stamp_output_dir = tk.StringVar(value="")
        self.stamp_unit_short = tk.StringVar(value="")
        self.stamp_folder_preview = tk.StringVar(value="选 PDF 后自动生成批次文件夹名，可修改单位简称")
        self.stamp_make_zip = tk.BooleanVar(value=True)
        self._stamp_unit_auto = True
        self._suppress_stamp_auto = False
        self._stamp_insights: list[dict] = []
        self.stamp_preview_page = tk.StringVar(value="1")
        self.stamp_overlays: list[dict] = []
        self.stamp_preview_label = tk.StringVar(value="")
        self._stamp_preview_photo = None
        self._stamp_preview_job = None
        self.stamp_preview_page.trace_add("write", lambda *_: self.schedule_stamp_preview())

        self._page_header(
            self.stamp_tab,
            "PDF 盖章加图",
            "给 PDF 批量加上公章和二维码；选险种自动定位，换公司只需在对应行换图。",
            "切换险种会自动填好位置和默认图片，换公司只需在对应行点「换图…」，位置尺寸不变、图片按险种记忆。"
            "坐标与尺寸单位均为毫米（mm），原点在页面左上角；「仅第几页」留空 = 每页都放，填 1 = 只放第 1 页；"
            "勾选「文字下」= 图片垫在文字下层不遮字。处理结果输出到新文件夹，不会修改源 PDF。")

        body = tk.Frame(self.stamp_tab, bg=WINDOW_BG)
        body.pack(fill="both", expand=True)

        # 右侧预览卡片（加宽 + 占满纵向空间 + 随窗口宽度弹性伸缩，预览随卡片实际大小自适应）
        preview_card = tk.Frame(body, bg=PANEL_BG, width=450, highlightbackground=BORDER_SOFT,
                                highlightthickness=1)
        preview_card.pack(side="right", fill="y", padx=(12, 0))
        preview_card.pack_propagate(False)
        preview_head = tk.Frame(preview_card, bg=PANEL_BG)
        preview_head.pack(fill="x", padx=14, pady=(10, 8))
        tk.Label(preview_head, text="放置预览", bg=PANEL_BG, fg=TEXT_STRONG,
                 font=(FONT_FAMILY, 10, "bold")).pack(side="left")
        Button(preview_head, text="大图预览", command=self.open_stamp_preview_window,
               kind="secondary", bg=PANEL_BG, height=26, font_size=9, padx=8).pack(side="right")
        preview_box = tk.Frame(preview_card, bg=PANEL_RAISED, highlightbackground=BORDER_SOFT,
                               highlightthickness=1)
        preview_box.pack(fill="both", expand=True, padx=14)
        self.stamp_preview_box = preview_box
        self.stamp_preview_widget = tk.Label(preview_box, bg=PANEL_RAISED, fg=MUTED,
                                             font=BODY_FONT, justify="center", wraplength=390,
                                             cursor="hand2")
        self.stamp_preview_widget.place(relx=0.5, rely=0.5, anchor="center")
        self.stamp_preview_widget.bind("<Button-1>", lambda _e: self.open_stamp_preview_window())
        self._stamp_preview_last_box = (0, 0)
        preview_box.bind("<Configure>", self._on_stamp_preview_box_configure)
        tk.Label(preview_card, textvariable=self.stamp_preview_label, bg=PANEL_BG, fg=MUTED,
                 font=(FONT_FAMILY, 8), justify="left", anchor="w", wraplength=420).pack(
            anchor="w", padx=14, pady=(8, 6))
        preview_page_row = tk.Frame(preview_card, bg=PANEL_BG)
        preview_page_row.pack(anchor="w", padx=14, pady=(0, 10))
        tk.Label(preview_page_row, text="预览页码", bg=PANEL_BG, fg=MUTED,
                 font=(FONT_FAMILY, 9)).pack(side="left")
        Entry(preview_page_row, textvariable=self.stamp_preview_page, width=4, bg=PANEL_BG).pack(
            side="left", padx=(6, 4))
        Button(preview_page_row, text="上一页", command=lambda: self.step_stamp_preview_page(-1),
               kind="secondary", bg=PANEL_BG, height=26, font_size=8, padx=8).pack(side="left")
        Button(preview_page_row, text="下一页", command=lambda: self.step_stamp_preview_page(1),
               kind="secondary", bg=PANEL_BG, height=26, font_size=8, padx=8).pack(side="left", padx=(4, 8))
        tk.Label(preview_page_row, text="点图放大", bg=PANEL_BG, fg=WEAK,
                 font=(FONT_FAMILY, 8)).pack(side="left")

        left = tk.Frame(body, bg=WINDOW_BG)
        left.pack(side="left", fill="both", expand=True)

        def _fit_preview_card_width(event):
            target = max(440, min(620, int(event.width * 0.36)))
            if abs(int(float(preview_card.cget("width"))) - target) >= 12:
                preview_card.configure(width=target)

        body.bind("<Configure>", _fit_preview_card_width)
        label_kw = dict(bg=PANEL_BG, fg=TEXT, font=BODY_FONT)

        # 卡片 1：来源与输出
        _c1, c1 = self._card(left, "来源与输出")
        c1.columnconfigure(1, weight=1)
        tk.Label(c1, text="PDF 来源", **label_kw).grid(row=0, column=0, sticky="w", pady=4)
        Entry(c1, textvariable=self.stamp_pdf_dir, width=24, bg=PANEL_BG).grid(
            row=0, column=1, sticky="ew", padx=(12, 8), pady=4)
        src_btns = tk.Frame(c1, bg=PANEL_BG)
        src_btns.grid(row=0, column=2, sticky="w", pady=4)
        Button(src_btns, text="选文件夹…", command=self.choose_stamp_pdf_dir, kind="secondary",
               bg=PANEL_BG, height=30, font_size=9).pack(side="left")
        Button(src_btns, text="选单个 PDF…", command=self.choose_stamp_pdf_file, kind="secondary",
               bg=PANEL_BG, height=30, font_size=9).pack(side="left", padx=(6, 0))
        tk.Label(c1, text="保存到目录", **label_kw).grid(row=1, column=0, sticky="w", pady=4)
        Entry(c1, textvariable=self.stamp_output_dir, width=24, bg=PANEL_BG).grid(
            row=1, column=1, sticky="ew", padx=(12, 8), pady=4)
        Button(c1, text="选择位置…", command=self.choose_stamp_output_dir, kind="secondary",
               bg=PANEL_BG, height=30, font_size=9).grid(row=1, column=2, sticky="w", pady=4)

        tk.Label(c1, text="单位简称", **label_kw).grid(row=2, column=0, sticky="w", pady=4)
        stamp_unit_entry = Entry(c1, textvariable=self.stamp_unit_short, width=24, bg=PANEL_BG)
        stamp_unit_entry.grid(row=2, column=1, sticky="ew", padx=(12, 8), pady=4)
        ttk.Checkbutton(c1, text="同时打包同名 ZIP", variable=self.stamp_make_zip,
                        style="Card.TCheckbutton",
                        command=self._refresh_stamp_folder_preview).grid(row=2, column=2, sticky="w", pady=4)
        tk.Label(c1, text="新建文件夹", **label_kw).grid(row=3, column=0, sticky="nw", pady=(2, 4))
        tk.Label(c1, textvariable=self.stamp_folder_preview, bg=PANEL_BG, fg=TEXT_STRONG,
                 font=(FONT_FAMILY, 9), anchor="w", justify="left", wraplength=450).grid(
            row=3, column=1, columnspan=2, sticky="ew", padx=(12, 8), pady=(2, 4))
        self.stamp_unit_short.trace_add("write", lambda *_: self._on_stamp_unit_var_change())

        # 卡片 2：险种预设（选中下拉即自动套用位置与图片）
        _c2, c2 = self._card(left, "险种预设（选中即自动套用）")
        preset_bar = tk.Frame(c2, bg=PANEL_BG)
        preset_bar.pack(fill="x")
        tk.Label(preset_bar, text="险种", **label_kw).pack(side="left")
        self.stamp_preset_choice = tk.StringVar(value=stamp_presets.preset_full_labels()[0])
        self.stamp_preset_default_img = tk.BooleanVar(value=False)  # 兼容旧逻辑，界面改由按钮触发
        self.stamp_preset_box = Combobox(preset_bar, textvariable=self.stamp_preset_choice,
                                         values=stamp_presets.preset_full_labels(), width=12,
                                         bg=PANEL_BG, state="readonly")
        self.stamp_preset_box.pack(side="left", padx=(12, 10))
        Button(preset_bar, text="恢复默认位置", command=self.reset_stamp_positions, kind="secondary",
               bg=PANEL_BG, height=30, font_size=9).pack(side="left")
        Button(preset_bar, text="恢复默认图片", command=self.reset_stamp_default_images, kind="quiet",
               bg=PANEL_BG, height=30, font_size=9).pack(side="left", padx=(6, 0))
        self.stamp_preset_box.bind("<<ComboboxSelected>>", lambda _e: self.apply_stamp_preset(confirm=False))
        tk.Label(c2, text="选择险种会自动填好位置和默认图；换公司只需在下方对应行点「换图…」，位置尺寸不变、图片按险种自动记忆。",
                 bg=PANEL_BG, fg=MUTED, font=(FONT_FAMILY, 9), anchor="w", justify="left",
                 wraplength=680).pack(fill="x", pady=(8, 0))

        # 卡片 3：唯一的图片与位置编辑表（不再另设重复选图行）
        _c3, c3 = self._card(left, "图片与放置位置", expand=True)
        actions_row = tk.Frame(c3, bg=PANEL_BG)
        actions_row.pack(fill="x", pady=(0, 6))
        Button(actions_row, text="开始盖章加图", command=self.run_stamp, kind="primary",
               bg=PANEL_BG, height=32, padx=20).pack(side="left")
        Button(actions_row, text="添加其他图片", command=self.add_stamp_row, kind="secondary",
               bg=PANEL_BG, height=30, font_size=9).pack(side="left", padx=(8, 0))
        tk.Label(actions_row, text="坐标单位：毫米（mm），原点在页面左上角",
                 bg=PANEL_BG, fg=MUTED, font=(FONT_FAMILY, 9)).pack(side="left", padx=(12, 0))
        tk.Label(c3, text="「仅第几页」留空 = 每页都放，填 1 = 只放第 1 页；勾选「文字下」= 图片垫在文字下层、不遮字。",
                 bg=PANEL_BG, fg=MUTED, font=(FONT_FAMILY, 8), anchor="w").pack(fill="x", pady=(0, 6))

        head = tk.Frame(c3, bg=PANEL_RAISED)
        head.pack(fill="x")
        self._configure_stamp_grid(head)
        for col, text in ((0, "内容"), (1, "图片路径"), (2, ""), (3, "X"), (4, "Y"),
                          (5, "宽"), (6, "高"), (7, "仅第几页"), (8, "文字下"), (9, "")):
            tk.Label(head, text=text, bg=PANEL_RAISED, fg=MUTED, font=(FONT_FAMILY, 8),
                     anchor="w" if col in (1, 3, 4, 5, 6) else "center").grid(
                         row=0, column=col, sticky="w" if col in (1, 3, 4, 5, 6) else "ew",
                         padx=(6 if col == 1 else 3, 3), pady=5)
        self.stamp_rows_frame = tk.Frame(c3, bg=PANEL_BG)
        self.stamp_rows_frame.pack(fill="x", pady=(4, 0))

    def add_stamp_row(self, data=None):
        data = data if isinstance(data, dict) else {}
        image_var = tk.StringVar(value=str(data.get("image") or ""))
        x_var = tk.StringVar(value="0" if data.get("x") is None else str(data.get("x")))
        y_var = tk.StringVar(value="0" if data.get("y") is None else str(data.get("y")))
        width_var = tk.StringVar(value="" if data.get("width") is None else str(data.get("width")))
        height_var = tk.StringVar(value="" if data.get("height") is None else str(data.get("height")))
        raw_page = data.get("page")
        page_var = tk.StringVar(value="" if raw_page is None else str(raw_page).strip())
        below_var = tk.BooleanVar(value=str(data.get("layer") or "below").strip().lower() != "above")
        frame = tk.Frame(self.stamp_rows_frame, bg=PANEL_BG)
        frame.pack(fill="x", pady=2)
        self._configure_stamp_grid(frame)
        label_var = tk.StringVar(value="")
        tk.Label(frame, textvariable=label_var, bg=PANEL_BG, fg=MUTED, anchor="w",
                 font=(FONT_FAMILY, 9)).grid(row=0, column=0, sticky="w", padx=(0, 2))
        Entry(frame, textvariable=image_var, width=10, bg=PANEL_BG, height=30).grid(
            row=0, column=1, sticky="ew", padx=(2, 4))
        row = {"frame": frame, "label_var": label_var, "image": image_var, "x": x_var,
               "y": y_var, "width": width_var, "height": height_var, "page": page_var,
               "below": below_var, "preset_key": data.get("preset_key"),
               "preset_role": data.get("preset_role")}
        Button(frame, text="换图…", command=lambda r=row: self.choose_stamp_image(r), kind="secondary",
               bg=PANEL_BG, height=28, font_size=9, padx=8).grid(row=0, column=2, padx=(0, 4), sticky="w")
        for col, key in ((3, "x"), (4, "y"), (5, "width"), (6, "height"), (7, "page")):
            Entry(frame, textvariable=row[key], width=6, bg=PANEL_BG, height=30).grid(
                row=0, column=col, sticky="ew", padx=(0, 4))
        ttk.Checkbutton(frame, variable=below_var, style="Card.TCheckbutton",
                        command=self.schedule_stamp_preview).grid(row=0, column=8, padx=(0, 4))
        Button(frame, text="删", command=lambda r=row: self.remove_stamp_row(r), kind="quiet",
               bg=PANEL_BG, height=28, font_size=9, padx=6).grid(row=0, column=9, sticky="w")
        self.stamp_overlays.append(row)
        self.renumber_stamp_rows()
        for variable in (x_var, y_var, width_var, height_var):
            bind_numeric_sanitizer(variable, decimal=True)
        bind_numeric_sanitizer(page_var, decimal=False)
        for variable in (image_var, x_var, y_var, width_var, height_var, page_var, below_var):
            variable.trace_add("write", lambda *_: self.schedule_stamp_preview())
        self.schedule_stamp_preview()

    def renumber_stamp_rows(self):
        for index, row in enumerate(self.stamp_overlays, 1):
            role = row.get("preset_role")
            role_text = {"qr": "二维码", "stamp": "公章"}.get(role) or f"图片{index}"
            row["label_var"].set(role_text)

    def remove_stamp_row(self, row):
        if row in self.stamp_overlays:
            self.stamp_overlays.remove(row)
        try:
            row["frame"].destroy()
        except tk.TclError:
            pass
        self.renumber_stamp_rows()
        self.schedule_stamp_preview()
        self.save_stamp_settings()

    def stamp_config(self):
        overlays = []
        for row in self.stamp_overlays:
            overlays.append({"image": row["image"].get().strip(), "x": row["x"].get().strip(),
                             "y": row["y"].get().strip(), "width": row["width"].get().strip(),
                             "height": row["height"].get().strip(),
                             "page": row["page"].get().strip(),
                             "layer": "below" if row["below"].get() else "above"})
        return {"pdf_dir": self.stamp_pdf_dir.get().strip(),
                "output_dir": self.stamp_output_dir.get().strip(),
                "unit_short": self.stamp_unit_short.get().strip(),
                "make_zip": bool(self.stamp_make_zip.get()),
                "preview_page": self.stamp_preview_page.get().strip(),
                "overlays": overlays}

    def load_stamp_settings(self):
        data = load_settings().get("pdf_stamp")
        data = data if isinstance(data, dict) else {}
        self.stamp_pdf_dir.set(str(data.get("pdf_dir") or ""))
        self.stamp_output_dir.set(str(data.get("output_dir") or ""))
        self._suppress_stamp_auto = True
        try:
            self.stamp_unit_short.set(str(data.get("unit_short") or ""))
            self.stamp_make_zip.set(bool(data.get("make_zip", True)))
        finally:
            self._suppress_stamp_auto = False
        self._stamp_unit_auto = not bool(str(data.get("unit_short") or "").strip())
        self.stamp_preview_page.set(str(data.get("preview_page") or "1"))
        # 旧配置只有全局「叠图范围」：scope=single 时把旧页码迁移到各图的「仅第」上
        legacy_single = data.get("scope") == "single"
        legacy_page = str(data.get("page") or "").strip()
        items = data.get("overlays")
        if not isinstance(items, list) or not items:
            items = [{}, {}]
        for item in items:
            item = dict(item) if isinstance(item, dict) else {}
            if legacy_single and not str(item.get("page") or "").strip():
                item["page"] = legacy_page
            self.add_stamp_row(item)
        self.renumber_stamp_rows()
        preset_keys = {row.get("preset_key") for row in self.stamp_overlays if row.get("preset_key")}
        if len(preset_keys) == 1:
            try:
                self.stamp_preset_choice.set(stamp_presets.preset_full_label(next(iter(preset_keys))))
            except ValueError:
                pass
        self.schedule_stamp_preview()

    def save_stamp_settings(self):
        if not hasattr(self, "stamp_rows_frame"):
            return
        try:
            settings = load_settings()
            settings["pdf_stamp"] = self.stamp_config()
            row_cfgs = [{"image": row["image"].get(), "preset_key": row.get("preset_key"),
                         "preset_role": row.get("preset_role")} for row in self.stamp_overlays]
            stamp_presets.remember_preset_images(settings, row_cfgs, self.stamp_overlays)
            save_settings(settings)
        except Exception:
            logging.exception("failed to save pdf stamp settings")

    def _refresh_stamp_preset_role_pickers(self):
        """兼容保留：旧的上方重复选图槽位已合并进下方唯一表格，无需单独刷新。"""
        return

    def choose_stamp_preset_role_image(self, key, spec, var):
        path = filedialog.askopenfilename(
            parent=self, title=f"选择「{spec['role_label']}」图片（建议透明 PNG）",
            filetypes=[("图片", "*.png *.jpg *.jpeg *.bmp *.gif *.webp"), ("PNG 图片", "*.png"),
                       ("所有文件", "*.*")])
        if not path:
            return
        image = str(Path(path).resolve())
        var.set(image)
        settings = load_settings()
        stamp_presets.save_preset_role_image(settings, key, spec["role"], image)
        save_settings(settings)
        # 若下方列表里已有该险种该角色的行，只改对应那一行的图片，位置/尺寸/页码不动
        updated_rows = []
        for idx, row in enumerate(self.stamp_overlays, 1):
            if row.get("preset_key") == key and row.get("preset_role") == spec["role"]:
                row["image"].set(image)
                updated_rows.append(idx)
        self.save_stamp_settings()
        self.schedule_stamp_preview()
        if updated_rows:
            self.status.set(f"已只替换下方第 {'、'.join(map(str, updated_rows))} 行（{spec['role_label']}）的图片，位置尺寸未动，并已记住")
        else:
            self.status.set(f"已记住该险种「{spec['role_label']}」用图，点「套用预设」时生效")

    def reset_stamp_preset_role_image(self, key, spec, default_image):
        settings = load_settings()
        stamp_presets.save_preset_role_image(settings, key, spec["role"], "")
        save_settings(settings)
        self._refresh_stamp_preset_role_pickers()
        for row in self.stamp_overlays:
            if row.get("preset_key") == key and row.get("preset_role") == spec["role"]:
                row["image"].set(default_image)
        self.save_stamp_settings()
        self.schedule_stamp_preview()
        self.status.set(f"已把该险种「{spec['role_label']}」恢复为内置默认图片")

    def apply_stamp_preset(self, confirm=True, use_default_images=None):
        """填入所选险种的章/二维码位置预设，并沿用该险种上次改过的图片路径。

        用户在界面主动切换下拉框时走 confirm=False 直接生效；程序化调用默认可保持旧确认行为。
        """
        full_label = stamp_presets.preset_full_label(self.stamp_preset_choice.get())
        self.stamp_preset_choice.set(full_label)  # 兼容外部传入旧标签时同步显示为险种全称
        key = stamp_presets.preset_key_for_label(full_label)
        use_default = (bool(self.stamp_preset_default_img.get())
                       if use_default_images is None else bool(use_default_images))
        non_empty = [row for row in self.stamp_overlays if row["image"].get().strip()]
        already_this_preset = bool(non_empty) and all(row.get("preset_key") == key for row in non_empty)
        if confirm and non_empty and not already_this_preset:
            new_specs = stamp_presets.preset_item_specs(key)
            lines = []
            for spec in new_specs:
                where = f"只放第 {spec['page']} 页" if spec["page"] else "每页都放"
                lines.append(f"  - {spec['role_label']}：{where}，X={spec['x']}、Y={spec['y']}")
            use_img_note = ("本次使用默认内置图片填入（不会抹掉已记忆的自定义图）。"
                            if use_default
                            else "图片自动使用该险种上次换过的图（没换过则用默认图）。")
            if not ask_yes_no(
                    "套用险种预设",
                    f"切换为「{full_label}」后，图片列表会变成：\n"
                    + "\n".join(lines) + "\n\n"
                    f"当前已填的 {len(non_empty)} 行会被替换（位置坐标自动填好）。\n"
                    + use_img_note + "\n\n是否替换？",
                    parent=self, confirm_text="替换并套用"):
                return
        for row in list(self.stamp_overlays):
            self.stamp_overlays.remove(row)
            try:
                row["frame"].destroy()
            except tk.TclError:
                pass
        saved = stamp_presets.saved_images_for(load_settings(), key)
        rows = stamp_presets.preset_overlay_rows(
            key, saved_images=saved, use_default_images=use_default)
        for item in rows:
            self.add_stamp_row(item)
        self.renumber_stamp_rows()
        self.schedule_stamp_preview()
        self.save_stamp_settings()
        self.status.set(f"已按「{full_label}」填好 {len(rows)} 项图片与位置；换公司换章点对应行的「换图…」即可")

    def reset_stamp_positions(self):
        """恢复当前险种预设的位置尺寸，保留当前已换好的图片。"""
        try:
            key = stamp_presets.preset_key_for_label(self.stamp_preset_choice.get())
        except ValueError:
            return
        specs = {(s["role"]): s for s in stamp_presets.preset_item_specs(key)}
        touched = 0
        for row in self.stamp_overlays:
            spec = specs.get(row.get("preset_role")) if row.get("preset_key") == key else None
            if spec:
                for field_name in ("x", "y", "width", "height", "page"):
                    row[field_name].set(str(spec[field_name]))
                touched += 1
        if not touched:
            self.apply_stamp_preset(confirm=False, use_default_images=False)
            return
        self.schedule_stamp_preview()
        self.save_stamp_settings()
        self.status.set("已恢复默认位置尺寸（当前图片保持不变）")

    def reset_stamp_default_images(self):
        """把当前险种的章/二维码恢复为默认图片，并清除该险种记住的自定义图片路径；坐标不动。"""
        try:
            key = stamp_presets.preset_key_for_label(self.stamp_preset_choice.get())
        except ValueError:
            return
        specs = {s["role"]: s for s in stamp_presets.preset_item_specs(key)}
        settings = load_settings()
        for role in specs:
            stamp_presets.save_preset_role_image(settings, key, role, "")
        save_settings(settings)
        touched = 0
        for row in self.stamp_overlays:
            spec = specs.get(row.get("preset_role")) if row.get("preset_key") == key else None
            if spec:
                row["image"].set(stamp_presets.default_preset_image(spec["file"]))
                touched += 1
        if not touched:
            self.apply_stamp_preset(confirm=False, use_default_images=True)
            return
        self.schedule_stamp_preview()
        self.save_stamp_settings()
        self.status.set("已恢复默认章和二维码图片（位置尺寸未动，同时清除了本险种之前记住的自定义图）")

    def choose_stamp_pdf_dir(self):
        directory = filedialog.askdirectory(parent=self, title="选择包含 PDF 的文件夹")
        if directory:
            self.stamp_pdf_dir.set(directory)
            self.schedule_stamp_preview()
            self._refresh_stamp_insights(reset_unit=True)
            self.save_stamp_settings()

    def choose_stamp_pdf_file(self):
        path = filedialog.askopenfilename(parent=self, title="选择单个 PDF 文件",
                                          filetypes=[("PDF 文件", "*.pdf")])
        if path:
            self.stamp_pdf_dir.set(str(Path(path).resolve()))
            self.schedule_stamp_preview()
            self._refresh_stamp_insights(reset_unit=True)
            self.save_stamp_settings()

    def choose_stamp_output_dir(self):
        directory = filedialog.askdirectory(
            parent=self, title="选择保存位置（自动在其下新建「…_叠图版」批次文件夹与同名 ZIP，不改动源 PDF）")
        if directory:
            self.stamp_output_dir.set(directory)
            self._refresh_stamp_folder_preview()
            self.save_stamp_settings()

    def _on_stamp_unit_var_change(self):
        if not self._suppress_stamp_auto:
            self._stamp_unit_auto = False
        self._refresh_stamp_folder_preview()

    def _set_stamp_unit(self, value: str, auto: bool = True):
        self._suppress_stamp_auto = True
        try:
            self.stamp_unit_short.set(value)
        finally:
            self._suppress_stamp_auto = False
        self._stamp_unit_auto = auto
        self._refresh_stamp_folder_preview()

    def _stamp_source_pdfs(self) -> list[Path]:
        from .pdf_stamp import list_pdfs
        text = self.stamp_pdf_dir.get().strip()
        if not text:
            return []
        path = Path(text)
        if path.is_file():
            return [path.resolve()] if path.suffix.lower() == ".pdf" else []
        if path.is_dir():
            return list_pdfs(path)
        return []

    def _refresh_stamp_insights(self, reset_unit: bool = False):
        pdfs = self._stamp_source_pdfs()
        fallback_pair = export_naming.insurance_pair(self.stamp_preset_choice.get())
        try:
            insights = [export_naming.inspect_pdf_for_naming(p, fallback_pair) for p in pdfs]
        except Exception:
            logging.exception("failed to inspect stamp PDFs")
            insights = []
        self._stamp_insights = insights
        if insights and (reset_unit or self._stamp_unit_auto or not self.stamp_unit_short.get().strip()):
            auto_unit = next((item["unit_short"] for item in insights if item.get("unit_short")), "")
            if auto_unit:
                self._set_stamp_unit(auto_unit, auto=True)
            elif not self.stamp_unit_short.get().strip():
                self._set_stamp_unit("", auto=True)
        self._refresh_stamp_folder_preview()

    def _refresh_stamp_folder_preview(self):
        if not hasattr(self, "stamp_folder_preview"):
            return
        groups = export_naming.group_insights_by_insurance(getattr(self, "_stamp_insights", []))
        unit = export_naming.sanitize_component(self.stamp_unit_short.get().strip(), "单位简称")
        if not groups:
            self.stamp_folder_preview.set("自动在上方目录下新建「单位_险种_起止月份_叠图版」文件夹")
            return
        names = []
        for group in groups:
            start = group["start"] or "YYYYMM"
            end = group["end"] or "YYYYMM"
            names.append(export_naming.batch_folder_name(unit, group["full"] or group["short"],
                                                         start, end, "叠图版"))
        zip_word = f"和 {len(names)} 个同名 ZIP" if (self.stamp_make_zip.get() and len(names) > 1) else (
            "（附同名 ZIP）" if self.stamp_make_zip.get() else "")
        if len(names) == 1:
            self.stamp_folder_preview.set(names[0] + zip_word)
        else:
            self.stamp_folder_preview.set(
                f"按险种各建一套：共 {len(names)} 个文件夹{zip_word}\n例如：{names[0]}")

    def choose_stamp_image(self, row):
        path = filedialog.askopenfilename(
            parent=self, title="选择要叠加的图片（建议透明 PNG）",
            filetypes=[("图片", "*.png *.jpg *.jpeg *.bmp *.gif *.webp"), ("PNG 图片", "*.png"),
                       ("所有文件", "*.*")])
        if path:
            row["image"].set(str(Path(path).resolve()))
            self.schedule_stamp_preview()
            self.save_stamp_settings()
            self._refresh_stamp_preset_role_pickers()
            self.status.set("已更换该图片（位置尺寸未动）；若属于预设险种，下次套用时会自动记住这张图")

    def schedule_stamp_preview(self):
        if not hasattr(self, "stamp_preview_widget"):
            return
        if self._stamp_preview_job is not None:
            try:
                self.after_cancel(self._stamp_preview_job)
            except tk.TclError:
                pass
        self._stamp_preview_job = self.after(300, self.refresh_stamp_preview)

    def _on_stamp_preview_box_configure(self, event):
        last_w, last_h = getattr(self, "_stamp_preview_last_box", (0, 0))
        if event.width < 120 or event.height < 120:
            return
        if abs(event.width - last_w) >= 16 or abs(event.height - last_h) >= 16:
            self.schedule_stamp_preview()

    def step_stamp_preview_page(self, delta):
        try:
            current = int(self.stamp_preview_page.get().strip() or "1")
        except ValueError:
            current = 1
        self.stamp_preview_page.set(str(max(1, current + int(delta))))

    def _stamp_preview_source(self):
        """返回 (pdf_path 或 None, 来源说明文字)，供右侧小图与大图预览共用。"""
        from .pdf_stamp import list_pdfs

        pdf_path = None
        label = "横版 A4 空白页位置示意（未选 PDF，选后显示实际页面）"
        source_text = self.stamp_pdf_dir.get().strip()
        if source_text:
            source_path = Path(source_text)
            pdfs = list_pdfs(source_path) if source_path.exists() else []
            if pdfs:
                pdf_path = pdfs[0]
                label = f"{pdfs[0].name}"
            elif source_path.is_file():
                label = "所选文件不是 PDF，按横版 A4 示意"
            elif source_path.is_dir():
                label = "文件夹里没有 PDF，按横版 A4 示意"
            else:
                label = "路径不存在，按横版 A4 示意"
        return pdf_path, label

    @staticmethod
    def _stamp_pdf_page_count(pdf_path):
        if not pdf_path:
            return None
        document = None
        try:
            import pymupdf
            document = pymupdf.open(pdf_path)
            return document.page_count
        except Exception:
            return None
        finally:
            if document is not None:
                document.close()

    def refresh_stamp_preview(self):
        from PIL import ImageTk
        from .pdf_stamp import render_preview

        self._stamp_preview_job = None
        try:
            page_number = int(self.stamp_preview_page.get().strip())
        except ValueError:
            page_number = 0
        if page_number < 1:
            self._stamp_preview_photo = None
            self.stamp_preview_widget.configure(image="", text="预览页码需填写从 1 开始的整数")
            self.stamp_preview_label.set("")
            return
        pdf_path, source_label = self._stamp_preview_source()
        page_count = self._stamp_pdf_page_count(pdf_path)
        label = (f"预览：{source_label} · 第 {page_number}" + (f"/{page_count} 页" if page_count else " 页")) \
            if pdf_path else source_label
        overlays = self.stamp_config()["overlays"]
        has_overlay = False
        for item in overlays:
            try:
                if (item["image"] and Path(item["image"]).is_file()
                        and float(item["width"]) > 0 and float(item["height"]) > 0):
                    has_overlay = True
                    break
            except (ValueError, TypeError):
                continue
        if not has_overlay:
            label += " · 填好图片与宽/高后显示盖章加图效果"
        try:
            box = getattr(self, "stamp_preview_box", None)
            box_w = box.winfo_width() if box is not None else 0
            box_h = box.winfo_height() if box is not None else 0
            self._stamp_preview_last_box = (box_w, box_h)
            max_width = int(box_w - 20) if box_w > 150 else 424
            max_height = int(box_h - 20) if box_h > 150 else 580
            image = render_preview(pdf_path, overlays,
                                   max_width=max(240, min(max_width, 1400)),
                                   max_height=max(240, min(max_height, 1600)),
                                   page_number=page_number)
            self._stamp_preview_photo = ImageTk.PhotoImage(image)
            self.stamp_preview_widget.configure(image=self._stamp_preview_photo, text="")
            self.stamp_preview_label.set(label)
        except Exception as exc:
            self._stamp_preview_photo = None
            self.stamp_preview_widget.configure(image="", text=f"无法预览：{exc}")
            self.stamp_preview_label.set(label)

    def open_stamp_preview_window(self):
        """打开可缩放、拖动平移、翻页的大图预览窗口（按矢量重新渲染，放大后文字不糊）。"""
        from PIL import ImageTk  # noqa: F401 - 确保 PIL 可用
        existing = getattr(self, "_stamp_big_state", None)
        if existing is not None and existing.get("win") is not None:
            try:
                if existing["win"].winfo_exists():
                    # 同步当前页码与最新叠图参数后聚焦已有窗口
                    existing["page_var"].set(self.stamp_preview_page.get())
                    existing["win"].lift()
                    existing["win"].focus_force()
                    self._schedule_big_stamp_preview()
                    return
            except tk.TclError:
                pass

        win = tk.Toplevel(self)
        win.title("盖章加图放置预览（大图 · Ctrl+滚轮缩放 · 拖动平移）")
        screen_w, screen_h = win.winfo_screenwidth(), win.winfo_screenheight()
        win.geometry(f"{min(1220, screen_w - 80)}x{min(880, screen_h - 100)}")
        win.minsize(820, 560)
        win.configure(bg=WINDOW_BG)

        state = {"win": win, "fit": True, "zoom": 1.0, "photo": None, "job": None,
                 "last_canvas": (0, 0), "page_var": tk.StringVar(value=self.stamp_preview_page.get())}
        self._stamp_big_state = state

        bar = tk.Frame(win, bg=PANEL_BG, highlightbackground=BORDER_SOFT, highlightthickness=1)
        bar.pack(fill="x", padx=12, pady=(10, 8))
        bar_inner = tk.Frame(bar, bg=PANEL_BG)
        bar_inner.pack(fill="x", padx=10, pady=8)

        def step_page(delta):
            try:
                cur = int(state["page_var"].get().strip() or "1")
            except ValueError:
                cur = 1
            state["page_var"].set(str(max(1, cur + delta)))

        Button(bar_inner, text="‹ 上一页", command=lambda: step_page(-1), kind="secondary",
               bg=PANEL_BG, height=28, font_size=9).pack(side="left")
        tk.Label(bar_inner, text="第", bg=PANEL_BG, fg=MUTED, font=BODY_FONT).pack(side="left", padx=(8, 2))
        Entry(bar_inner, textvariable=state["page_var"], width=5, bg=PANEL_BG, height=28).pack(side="left")
        state["total_var"] = tk.StringVar(value="页")
        tk.Label(bar_inner, textvariable=state["total_var"], bg=PANEL_BG, fg=MUTED,
                 font=BODY_FONT).pack(side="left", padx=(4, 8))
        Button(bar_inner, text="下一页 ›", command=lambda: step_page(1), kind="secondary",
               bg=PANEL_BG, height=28, font_size=9).pack(side="left")

        tk.Frame(bar_inner, bg=CARD_DIVIDER, width=1, height=22).pack(side="left", padx=12)

        def zoom_by(factor):
            state["fit"] = False
            state["zoom"] = max(0.25, min(5.0, state["zoom"] * factor))
            self._schedule_big_stamp_preview()

        def reset_fit():
            state["fit"] = True
            state["zoom"] = 1.0
            self._schedule_big_stamp_preview()

        Button(bar_inner, text="－", command=lambda: zoom_by(1 / 1.2), kind="secondary",
               bg=PANEL_BG, height=28, font_size=10, padx=8).pack(side="left")
        state["zoom_var"] = tk.StringVar(value="适应")
        tk.Label(bar_inner, textvariable=state["zoom_var"], bg=PANEL_BG, fg=TEXT_STRONG,
                 font=(FONT_FAMILY, 9), width=10, anchor="center").pack(side="left", padx=4)
        Button(bar_inner, text="＋", command=lambda: zoom_by(1.2), kind="secondary",
               bg=PANEL_BG, height=28, font_size=10, padx=8).pack(side="left")
        Button(bar_inner, text="恢复适应", command=reset_fit, kind="secondary",
               bg=PANEL_BG, height=28, font_size=9).pack(side="left", padx=(8, 0))

        state["info_var"] = tk.StringVar(value="")
        tk.Label(bar_inner, textvariable=state["info_var"], bg=PANEL_BG, fg=MUTED,
                 font=(FONT_FAMILY, 8), anchor="e", justify="right").pack(side="right")

        canvas_wrap = tk.Frame(win, bg="#E2E8F0", highlightbackground=BORDER_SOFT, highlightthickness=1)
        canvas_wrap.pack(fill="both", expand=True, padx=12, pady=(0, 12))
        canvas = tk.Canvas(canvas_wrap, bg="#E2E8F0", highlightthickness=0, bd=0)
        vbar = ttk.Scrollbar(canvas_wrap, orient="vertical", command=canvas.yview)
        hbar = ttk.Scrollbar(canvas_wrap, orient="horizontal", command=canvas.xview)
        canvas.configure(yscrollcommand=vbar.set, xscrollcommand=hbar.set)
        vbar.pack(side="right", fill="y")
        hbar.pack(side="bottom", fill="x")
        canvas.pack(side="left", fill="both", expand=True)
        state["canvas"] = canvas

        canvas.bind("<ButtonPress-1>", lambda e: canvas.scan_mark(e.x, e.y))
        canvas.bind("<B1-Motion>", lambda e: canvas.scan_dragto(e.x, e.y, gain=1))
        canvas.bind("<MouseWheel>", lambda e: (
            zoom_by(1.2 if e.delta > 0 else 1 / 1.2) if (e.state & 0x0004) else
            canvas.yview_scroll(int(-e.delta / 120) or (-1 if e.delta > 0 else 1), "units")))
        canvas.bind("<Shift-MouseWheel>",
                    lambda e: canvas.xview_scroll(int(-e.delta / 120) or (-1 if e.delta > 0 else 1), "units"))

        def on_configure(event):
            last_w, last_h = state["last_canvas"]
            state["last_canvas"] = (event.width, event.height)
            if event.width > 200 and event.height > 200 and (
                    abs(event.width - last_w) >= 24 or abs(event.height - last_h) >= 24):
                self._schedule_big_stamp_preview()

        canvas.bind("<Configure>", on_configure)
        state["page_var"].trace_add("write", lambda *_: self._schedule_big_stamp_preview())
        win.protocol("WM_DELETE_WINDOW", lambda: self._close_big_stamp_preview(state))
        win.bind("<Destroy>", lambda e: self._forget_big_stamp_preview(e, state))
        self._schedule_big_stamp_preview()

    def _close_big_stamp_preview(self, state):
        try:
            if state.get("job") is not None:
                self.after_cancel(state["job"])
                state["job"] = None
            state["win"].destroy()
        except tk.TclError:
            pass

    def _forget_big_stamp_preview(self, event, state):
        if event.widget is state.get("win") and self._stamp_big_state is state:
            state["job"] = None
            self._stamp_big_state = None

    def _schedule_big_stamp_preview(self):
        state = getattr(self, "_stamp_big_state", None)
        if not state:
            return
        try:
            if not state["win"].winfo_exists():
                return
        except tk.TclError:
            return
        if state.get("job") is not None:
            try:
                self.after_cancel(state["job"])
            except tk.TclError:
                pass
        state["job"] = self.after(200, self._render_big_stamp_preview)

    def _render_big_stamp_preview(self):
        from PIL import ImageTk
        from .pdf_stamp import render_preview

        state = getattr(self, "_stamp_big_state", None)
        if not state:
            return
        state["job"] = None
        try:
            canvas = state["canvas"]
            page_number = int(state["page_var"].get().strip())
        except (tk.TclError, ValueError):
            return
        pdf_path, source_label = self._stamp_preview_source()
        page_count = self._stamp_pdf_page_count(pdf_path)
        state["total_var"].set(f"/ {page_count} 页" if page_count else "页")
        canvas_w = max(400, canvas.winfo_width() - 48)
        canvas_h = max(300, canvas.winfo_height() - 48)
        zoom = 1.0 if state["fit"] else state["zoom"]
        max_w, max_h = canvas_w * zoom, canvas_h * zoom
        # 限制单次渲染的最大像素边长，避免高倍放大占满内存
        shrink = min(1.0, 3200 / max(max_w, max_h))
        max_w, max_h = int(max_w * shrink), int(max_h * shrink)
        try:
            image = render_preview(pdf_path, self.stamp_config()["overlays"],
                                   max_width=max(200, max_w), max_height=max(200, max_h),
                                   page_number=page_number)
            state["photo"] = ImageTk.PhotoImage(image)
            canvas.delete("all")
            pad = 16
            iw, ih = image.size
            canvas.create_rectangle(pad - 2, pad - 2, pad + iw + 6, pad + ih + 6,
                                    fill="#CBD5E1", outline="", tags="page")
            canvas.create_rectangle(pad, pad, pad + iw + 4, pad + ih + 4,
                                    fill="white", outline="#94A3B8", width=1, tags="page")
            canvas.create_image(pad + 2, pad + 2, image=state["photo"], anchor="nw")
            canvas.configure(scrollregion=(0, 0, iw + 2 * pad + 8, ih + 2 * pad + 8))
            state["zoom_var"].set("适应" if state["fit"] else f"{int(round(zoom * 100))}%")
            state["info_var"].set(f"{source_label} · 点击拖动可平移")
        except Exception as exc:
            state["photo"] = None
            canvas.delete("all")
            canvas.create_text(30, 30, anchor="nw", fill=DANGER_TEXT,
                               font=BODY_FONT, text=f"无法预览：{exc}")
            state["info_var"].set(source_label)

    def run_stamp(self):
        if not self.editable():
            return
        config = self.stamp_config()
        if not config["pdf_dir"] or not config["output_dir"]:
            show_warning("请选择来源与保存位置", "请先选择 PDF 来源（文件夹或单个 PDF）和保存位置。", parent=self)
            return
        if not config["overlays"]:
            show_warning("请添加图片", "请至少添加一张要叠加的图片。", parent=self)
            return
        from .pdf_stamp import list_pdfs, normalize_overlay_configs, stamp_directory
        try:
            normalize_overlay_configs(config["overlays"])
        except ValueError as exc:
            show_warning("盖章加图参数有误", str(exc), parent=self)
            return
        source, output_root = Path(config["pdf_dir"]).resolve(), Path(config["output_dir"]).resolve()
        if not source.exists():
            show_warning("来源无效", f"PDF 文件或文件夹不存在：{source}", parent=self)
            return
        pdfs = [source] if source.is_file() else (list_pdfs(source) if source.is_dir() else [])
        if not pdfs:
            show_warning("没有 PDF", "所选路径里没有 PDF 文件。", parent=self)
            return

        # 解析命名要素（险种 / 月份 / 单位简称），并允许在导出前修改单位简称
        fallback_pair = export_naming.insurance_pair(self.stamp_preset_choice.get())
        cached = {str(item["path"]): item for item in getattr(self, "_stamp_insights", [])}
        insights = [cached.get(str(p.resolve())) or export_naming.inspect_pdf_for_naming(p, fallback_pair)
                    for p in pdfs]
        auto_unit = next((item["unit_short"] for item in insights if item.get("unit_short")), "")
        unit_text = self.stamp_unit_short.get().strip()
        if self._stamp_unit_auto and auto_unit and not unit_text:
            unit_text = auto_unit
            self._set_stamp_unit(unit_text, auto=True)
        unit_short = export_naming.sanitize_component(unit_text)
        if not unit_short:
            typed = simpledialog.askstring(
                "填写单位简称", "未能从 PDF 自动识别出单位简称。\n请输入单位简称（用于批次文件夹与 ZIP 命名）：",
                parent=self)
            unit_short = export_naming.sanitize_component(typed or "")
            if not unit_short:
                self.status.set("已取消导出：未填写单位简称。")
                return
            self._set_stamp_unit(unit_short, auto=False)

        groups = export_naming.group_insights_by_insurance(insights)
        # 若某组完全没识别出月份，在主线程请用户补一次月份，保证文件夹与文件名都是 YYYYMM 格式
        for group in groups:
            if not group["months"]:
                typed_month = simpledialog.askstring(
                    "确认月份",
                    f"「{group['full'] or group['short']}」的文件名和首页未能识别费款月份。\n请输入该批月份（YYYYMM，如 202605）：",
                    parent=self)
                month_code = export_naming.normalize_yyyymm(typed_month or "") or export_naming.extract_month(typed_month or "")
                if len(month_code) != 6:
                    show_warning("月份无效", "月份需为 6 位数字（YYYYMM，如 202605），本次导出已取消。", parent=self)
                    return
                for item in group["items"]:
                    item["month"] = month_code
                group["months"] = [month_code]
                group["start"] = group["end"] = month_code
        self._stamp_insights = insights
        self.save_stamp_settings()
        overlays = config["overlays"]
        make_zip = bool(config.get("make_zip", True))

        def work(progress):
            all_results = []
            directories = []
            zips = []
            totals = {"total": 0, "success": 0, "failed": 0, "cancelled": 0, "pages": 0, "stamped_pages": 0}
            total_groups = len(groups)
            for g_index, group in enumerate(groups, 1):
                if self.cancel_event.is_set():
                    break
                group_items = group["items"]
                short_ins = group["short"] if group["short"] in export_naming.INSURANCE_ORDER else group["short"]
                raw_stems = [
                    (export_naming.monthly_file_stem(short_ins, item["month"]) if item.get("month")
                     else export_naming.sanitize_component(item["path"].stem, "PDF"))
                    for item in group_items
                ]
                stems = export_naming.unique_stems(raw_stems)
                stem_map = {str(item["path"]): stem for item, stem in zip(group_items, stems)}
                base_name = export_naming.batch_folder_name(
                    unit_short, group["full"] or short_ins, group["start"], group["end"], "叠图版")
                batch_dir = export_naming.allocate_batch_dir(output_root, base_name, with_zip=make_zip)
                batch_dir.mkdir(parents=True, exist_ok=True)
                group_pdfs = [item["path"] for item in group_items]
                label = f"（{g_index}/{total_groups} 组：{base_name}）" if total_groups > 1 else ""

                def group_progress(text, _prefix=label):
                    if progress is not None:
                        progress((_prefix + " " if _prefix else "") + text)

                res = stamp_directory(
                    source, batch_dir, overlays, progress=group_progress,
                    cancel_event=self.cancel_event,
                    target_stem_for=lambda p, m=stem_map: m[str(Path(p))],
                    only_pdfs=group_pdfs)
                for key in totals:
                    totals[key] += int(res.get(key, 0))
                all_results.extend(res["results"])
                if res["success"] == 0 and not any(batch_dir.iterdir()):
                    batch_dir.rmdir()
                    continue
                directories.append(str(batch_dir))
                if make_zip and res["success"] > 0:
                    zip_path = export_naming.create_zip_archive(batch_dir)
                    zips.append(str(zip_path))
            return {**totals, "results": all_results, "directories": directories,
                    "zips": zips, "output_dir": directories[0] if directories else str(output_root)}

        def complete(result):
            pages = f"共叠加 {result['stamped_pages']} 页"
            self.status.set(f"处理成功 {result['success']} 份；失败 {result['failed']} 份；"
                            f"叠加 {result['stamped_pages']} 页。")
            dir_lines = "\n".join(f"· {folder}" for folder in result["directories"][:10]) or "（无输出）"
            if len(result["directories"]) > 10:
                dir_lines += f"\n… 另有 {len(result['directories']) - 10} 个文件夹"
            message = (f"处理成功 {result['success']} 份，失败 {result['failed']} 份；{pages}。\n"
                       f"导出文件夹：\n{dir_lines}")
            if result["zips"]:
                message += f"\n同名 ZIP 已生成在文件夹同级（共 {len(result['zips'])} 个）。"
            if result["cancelled"]:
                message += f"\n已取消，剩余 {result['cancelled']} 份未处理。"
            failures = [item for item in result["results"] if item["status"] != "成功"]
            if failures:
                message += "\n\n失败项：\n" + "\n".join(
                    f"{item['file']}：{item['error']}" for item in failures[:8])
                if len(failures) > 8:
                    message += f"\n… 另有 {len(failures) - 8} 份失败"
            if failures or result["cancelled"]:
                show_warning("盖章加图结果", message, parent=self)
            else:
                show_info("盖章加图结果", message, parent=self)

        self.run_job(work, complete)

    def _build_batch_detail_tab(self):
        """「明细批量导出」页签：卡片式分区、默认首页，先校验再导出。"""
        self.batch_input_dir = tk.StringVar(value="")
        self.batch_output_dir = tk.StringVar(value="")
        self.batch_recursive = tk.BooleanVar(value=True)
        self.batch_template_choice = tk.StringVar(value=detail_batch.AUTO_TEMPLATE)
        self.batch_export_format = tk.StringVar(value="both")
        self.batch_detail_summary = tk.StringVar(value="选择源文件夹后自动扫描校验；全部通过才会导出")
        self.batch_items: list = []
        self._batch_output_auto = True
        self.batch_unit_short = tk.StringVar(value="")
        self.batch_folder_preview = tk.StringVar(value="选择源文件夹后自动生成「单位_险种_起止月份_明细表」文件夹")
        self.batch_make_zip = tk.BooleanVar(value=True)
        self._batch_unit_auto = True
        self._suppress_batch_unit = False

        self._page_header(
            self.batch_detail_tab,
            "明细批量导出",
            "一个源 Excel 生成一份标准缴费明细表；自动识别险种与单位信息，双击行可核对修改。",
            "功能说明：按文件名 / 文件夹名自动识别养老、工伤、医保、生育模板，自动从源表表头提取单位名称、社保编码/单位编号、"
            "经办/打印日期、险种类型、缴费期间等。双击任意行（或选中后点右侧「查看 / 编辑单位信息」）可查看提取值并修改，"
            "空字段标红；支持「应用到全部文件（同单位）」一键同步。医保文件若混入生育/大额行，默认只保留职工基本医疗行。"
            "全部文件通过校验后才会导出。导出时在「保存位置」下按险种分别新建「单位简称_险种_起止月份_明细表」文件夹"
            "（内文件名为「险种简称_YYYYMM」，不生成核对表 CSV，同名冲突自动加时间避免覆盖），可勾选同时生成同名 ZIP。")

        _card1, dirs = self._card(self.batch_detail_tab, "来源与输出")
        dirs.columnconfigure(1, weight=1)
        label_kw = dict(bg=PANEL_BG, fg=TEXT, font=BODY_FONT)
        tk.Label(dirs, text="源文件夹", **label_kw).grid(row=0, column=0, sticky="w", pady=5)
        Entry(dirs, textvariable=self.batch_input_dir, width=30, bg=PANEL_BG).grid(
            row=0, column=1, sticky="ew", padx=(12, 8), pady=5)
        input_side = tk.Frame(dirs, bg=PANEL_BG)
        input_side.grid(row=0, column=2, sticky="w", pady=5)
        Button(input_side, text="选文件夹…", command=self.choose_batch_input_dir, kind="secondary",
               bg=PANEL_BG, height=30, font_size=9).pack(side="left")
        ttk.Checkbutton(input_side, text="包含子文件夹", variable=self.batch_recursive,
                        style="Card.TCheckbutton",
                        command=self.on_batch_scan_option_change).pack(side="left", padx=(10, 0))

        tk.Label(dirs, text="保存到目录", **label_kw).grid(row=1, column=0, sticky="w", pady=5)
        Entry(dirs, textvariable=self.batch_output_dir, width=30, bg=PANEL_BG).grid(
            row=1, column=1, sticky="ew", padx=(12, 8), pady=5)
        Button(dirs, text="选择位置…", command=self.choose_batch_output_dir, kind="secondary",
               bg=PANEL_BG, height=30, font_size=9).grid(row=1, column=2, sticky="w", pady=5)

        tk.Label(dirs, text="匹配模板", **label_kw).grid(row=2, column=0, sticky="w", pady=5)
        tpl_row = tk.Frame(dirs, bg=PANEL_BG)
        tpl_row.grid(row=2, column=1, columnspan=2, sticky="w", pady=5)
        self.batch_template_box = Combobox(tpl_row, textvariable=self.batch_template_choice, values=(),
                                           width=22, bg=PANEL_BG, state="readonly")
        self.batch_template_box.pack(side="left")
        self.batch_template_box.bind("<<ComboboxSelected>>", lambda _event: self.on_batch_scan_option_change())
        Button(tpl_row, text="重新扫描校验", command=self.scan_batch_detail, kind="secondary",
               bg=PANEL_BG, height=30, font_size=9).pack(side="left", padx=(8, 8))
        tk.Label(tpl_row, text="一般保持「按文件名自动识别」即可", bg=PANEL_BG, fg=MUTED,
                 font=(FONT_FAMILY, 9)).pack(side="left")

        tk.Label(dirs, text="单位简称", **label_kw).grid(row=3, column=0, sticky="w", pady=5)
        Entry(dirs, textvariable=self.batch_unit_short, width=30, bg=PANEL_BG).grid(
            row=3, column=1, sticky="ew", padx=(12, 8), pady=5)
        ttk.Checkbutton(dirs, text="同时打包同名 ZIP", variable=self.batch_make_zip,
                        style="Card.TCheckbutton",
                        command=self._refresh_batch_folder_preview).grid(row=3, column=2, sticky="w", pady=5)
        self.batch_unit_short.trace_add("write", lambda *_: self._on_batch_unit_var_change())

        tk.Label(dirs, text="新建文件夹", **label_kw).grid(row=4, column=0, sticky="nw", pady=(2, 5))
        tk.Label(dirs, textvariable=self.batch_folder_preview, bg=PANEL_BG, fg=TEXT_STRONG,
                 font=(FONT_FAMILY, 9), anchor="w", justify="left", wraplength=820).grid(
            row=4, column=1, columnspan=2, sticky="ew", padx=(12, 8), pady=(2, 5))
        self.refresh_batch_template_choices()

        # 文件列表卡片：占满剩余高度，底部固定操作栏
        list_card, body = self._card(self.batch_detail_tab, None, expand=True)

        bottom_bar = tk.Frame(body, bg=PANEL_BG)
        bottom_bar.pack(side="bottom", fill="x", pady=(10, 0))
        tk.Frame(bottom_bar, bg=DIVIDER, height=1).pack(fill="x", pady=(0, 10))
        bottom_row = tk.Frame(bottom_bar, bg=PANEL_BG)
        bottom_row.pack(fill="x")
        Button(bottom_row, text="开始批量导出", command=self.run_batch_export, kind="primary",
               bg=PANEL_BG, height=34, padx=20).pack(side="left")
        tk.Label(bottom_row, text="导出格式", bg=PANEL_BG, fg=TEXT,
                 font=(FONT_FAMILY, 9)).pack(side="left", padx=(16, 6))
        for value, label in (("pdf", "仅 PDF"), ("xlsx", "仅 xlsx"), ("both", "全部导出（xlsx + PDF）")):
            ttk.Radiobutton(bottom_row, text=label, value=value,
                            variable=self.batch_export_format,
                            style="Card.TRadiobutton").pack(side="left", padx=(0, 4))
        Button(bottom_row, text="查看 / 编辑单位信息", command=self.open_batch_item_editor,
               kind="secondary", bg=PANEL_BG, height=32, font_size=9).pack(side="right")

        toolbar = tk.Frame(body, bg=PANEL_BG)
        toolbar.pack(side="top", fill="x", pady=(0, 8))
        tk.Label(toolbar, textvariable=self.batch_detail_summary, bg=PANEL_BG, fg=MUTED,
                 font=(FONT_FAMILY, 9), anchor="w").pack(side="left", fill="x", expand=True)
        tk.Label(toolbar, text="双击行可修改单位信息", bg=PANEL_BG, fg=WEAK,
                 font=(FONT_FAMILY, 9)).pack(side="right", padx=(10, 0))

        tree_wrap = tk.Frame(body, bg=PANEL_BG, highlightbackground=BORDER_SOFT, highlightthickness=1)
        tree_wrap.pack(side="top", fill="both", expand=True)
        tree_wrap.rowconfigure(0, weight=1)
        tree_wrap.columnconfigure(0, weight=1)
        columns = ("file", "template", "unit", "code", "period", "rows", "amount", "pages", "status")
        self.batch_tree = ttk.Treeview(tree_wrap, columns=columns, show="headings", selectmode="browse")
        for key, label, width, stretch in (
                ("file", "源文件", 230, True), ("template", "模板", 96, False),
                ("unit", "单位名称", 190, True), ("code", "社保编码/单位编号", 175, False),
                ("period", "费款所属期", 150, False), ("rows", "人数", 52, False),
                ("amount", "合计金额", 96, False), ("pages", "页数", 50, False),
                ("status", "校验结果", 250, True)):
            self.batch_tree.heading(key, text=label)
            self.batch_tree.column(key, width=width, minwidth=40, stretch=stretch,
                                   anchor="w" if key in ("file", "unit", "status") else "center")
        scroll_y = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.batch_tree.yview)
        scroll_x = ttk.Scrollbar(tree_wrap, orient="horizontal", command=self.batch_tree.xview)
        self.batch_tree.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        self.batch_tree.grid(row=0, column=0, sticky="nsew")
        scroll_y.grid(row=0, column=1, sticky="ns")
        scroll_x.grid(row=1, column=0, sticky="ew")
        self.batch_tree.tag_configure("odd", background=PANEL_RAISED)
        self.batch_tree.tag_configure("even", background=PANEL_BG)
        self.batch_tree.tag_configure("bad", foreground=DANGER_TEXT)
        self.batch_tree.tag_configure("ok", foreground=SUCCESS_TEXT)
        self.batch_tree.tag_configure("muted", foreground=WARNING_TEXT)
        self.batch_tree.bind("<Double-1>", self._on_batch_tree_double)

    def detail_batch_templates(self):
        return [(config, path) for config, path in self.templates
                if isinstance(config, dict) and config.get("kind") == "detail"]

    def refresh_batch_template_choices(self):
        if not hasattr(self, "batch_template_box"):
            return
        names = [detail_batch.AUTO_TEMPLATE] + [str(config.get("name") or "")
                                                for config, _ in self.detail_batch_templates()]
        self.batch_template_box["values"] = names
        if self.batch_template_choice.get() not in names:
            self.batch_template_choice.set(detail_batch.AUTO_TEMPLATE)

    def choose_batch_input_dir(self):
        directory = filedialog.askdirectory(parent=self, title="选择包含客户 Excel 的源文件夹")
        if not directory:
            return
        folder = Path(directory).resolve()
        self.batch_input_dir.set(str(folder))
        if self._batch_output_auto or not self.batch_output_dir.get().strip():
            # 「保存位置」是父目录：默认放在源文件夹同级目录下，自动在其下创建规范命名的批次文件夹
            self.batch_output_dir.set(str(folder.parent))
            self._batch_output_auto = True
        self._batch_unit_auto = True
        self.scan_batch_detail()

    def choose_batch_output_dir(self):
        directory = filedialog.askdirectory(
            parent=self, title="选择批次文件夹与 ZIP 的保存位置（自动在其下新建规范命名的子文件夹）")
        if directory:
            self.batch_output_dir.set(str(Path(directory).resolve()))
            self._batch_output_auto = False
            self._refresh_batch_folder_preview()

    def _on_batch_unit_var_change(self):
        if not self._suppress_batch_unit:
            self._batch_unit_auto = False
        self._refresh_batch_folder_preview()

    def _set_batch_unit(self, value: str, auto: bool = True):
        self._suppress_batch_unit = True
        try:
            self.batch_unit_short.set(value)
        finally:
            self._suppress_batch_unit = False
        self._batch_unit_auto = auto
        self._refresh_batch_folder_preview()

    @staticmethod
    def _item_month_code(item) -> str:
        code = str(getattr(item, "period_code", "") or "").strip()
        if len(code) == 6 and code.isdigit():
            return code
        return export_naming.extract_month(getattr(item, "period", ""))

    def _batch_export_groups(self, items=None) -> list[dict]:
        """按险种分组（养老/工伤/医保/生育优先），组内按费款所属月份 YYYYMM 升序排列。"""
        items = list(self.batch_items if items is None else items)
        groups: dict[tuple[str, str], list] = {}
        labels: dict[tuple[str, str], tuple[str, str]] = {}
        for item in items:
            pair = export_naming.insurance_pair(item.template_name or (item.config or {}).get("name"))
            if pair:
                key = (pair[1], pair[0])
                # labels 统一存 (险种简称, 险种全称)
                labels[key] = (pair[1], pair[0])
            else:
                label = export_naming.sanitize_component(item.template_name, "明细")
                key = (label, label)
                labels[key] = (label, label)
            groups.setdefault(key, []).append(item)
        order_index = {short: idx for idx, short in enumerate(export_naming.INSURANCE_ORDER)}

        def group_sort(pair):
            short, _full = pair
            return (order_index.get(short, len(order_index)), short)

        result = []
        for key in sorted(groups.keys(), key=group_sort):
            group_items = sorted(groups[key], key=lambda it: (self._item_month_code(it) or "999999", it.relative))
            months = sorted({code for code in (self._item_month_code(it) for it in group_items) if code})
            short_ins, full_ins = labels[key]
            result.append({
                "short": short_ins, "full": full_ins, "items": group_items,
                "start": months[0] if months else "", "end": months[-1] if months else "",
            })
        return result

    def _refresh_batch_folder_preview(self):
        if not hasattr(self, "batch_folder_preview"):
            return
        groups = self._batch_export_groups()
        unit = export_naming.sanitize_component(self.batch_unit_short.get().strip(), "单位简称")
        if not groups:
            self.batch_folder_preview.set("自动在上方目录下新建「单位_险种_起止月份_明细表」文件夹（按险种分组）")
            return
        names = []
        for group in groups:
            start = group["start"] or "YYYYMM"
            end = group["end"] or "YYYYMM"
            names.append(export_naming.batch_folder_name(unit, group["full"], start, end, "明细表"))
        zip_word = f"和 {len(names)} 个同名 ZIP" if (self.batch_make_zip.get() and len(names) > 1) else (
            "（附同名 ZIP）" if self.batch_make_zip.get() else "")
        if len(names) == 1:
            self.batch_folder_preview.set(names[0] + zip_word)
        else:
            kinds = "、".join(group["full"] for group in groups)
            self.batch_folder_preview.set(
                f"按险种各建一套：共 {len(names)} 个文件夹{zip_word}（{kinds}）\n例如：{names[0]}")

    def on_batch_scan_option_change(self):
        if self.batch_input_dir.get().strip():
            self.scan_batch_detail()

    def scan_batch_detail(self):
        if self.busy:
            return
        folder_text = self.batch_input_dir.get().strip()
        if not folder_text:
            show_warning("请选择源文件夹", "请先选择包含客户 Excel 的源文件夹。", parent=self)
            return
        folder = Path(folder_text)
        if not folder.is_dir():
            show_warning("源文件夹不存在", f"找不到文件夹：\n{folder}", parent=self)
            return
        templates = [(deepcopy(config), path) for config, path in self.detail_batch_templates()]
        if not templates:
            show_warning("没有明细模板", "当前没有可用的缴费明细模板（养老 / 工伤 / 医保 / 生育）。", parent=self)
            return
        names = [str(config.get("name") or "") for config, _ in templates]
        choice = self.batch_template_choice.get()
        if choice not in names:
            choice = detail_batch.AUTO_TEMPLATE
        recursive = bool(self.batch_recursive.get())
        exclude = None
        output_text = self.batch_output_dir.get().strip()
        if output_text:
            try:
                exclude = Path(output_text).resolve()
            except OSError:
                exclude = None
        self.batch_detail_summary.set("正在扫描校验…")

        def work(progress):
            files = detail_batch.list_source_files(folder, recursive=recursive, exclude=exclude)
            items = detail_batch.scan_batch(files, folder, templates, template_name=choice, progress=progress)
            return items

        def complete(items):
            self.batch_items = items
            self.populate_batch_tree()
            if self._batch_unit_auto or not self.batch_unit_short.get().strip():
                auto_unit = next(
                    (export_naming.short_unit_name(it.meta.get("单位名称", ""), Path(it.relative).name)
                     for it in items
                     if export_naming.short_unit_name(it.meta.get("单位名称", ""), Path(it.relative).name)),
                    "")
                self._set_batch_unit(auto_unit, auto=True)
            self._refresh_batch_folder_preview()
            text = self._batch_summary_text()
            self.batch_detail_summary.set(text)
            self.status.set(f"批量明细扫描完成：{text}")

        self.run_job(work, complete)

    def _batch_summary_text(self):
        items = self.batch_items
        ok = sum(1 for item in items if item.ok)
        bad = len(items) - ok
        missing = sum(1 for item in items if item.missing_fields)
        if not items:
            return "源文件夹里没有 xlsx / xlsm 文件（Excel/WPS 的 ~$ 锁文件已自动跳过）"
        text = f"共 {len(items)} 个文件：通过 {ok}，需处理 {bad}"
        if missing:
            text += f"（其中 {missing} 个缺单位信息，双击行补填）"
        text += ("；全部通过后导出" if not bad else f"；预计输出 {ok} 份明细表")
        return text

    def _batch_row_values(self, item):
        unit = item.meta.get("单位名称", "") or "（空）"
        code = (item.meta.get("社保编码") or item.meta.get("单位编号") or "") or "（空）"
        return (item.relative, item.template_name or "—", unit, code, item.period or "—",
                item.rows_count if item.rows_count else "", item.amount,
                item.pages if item.pages else "", item.status_text)

    def populate_batch_tree(self):
        tree = self.batch_tree
        selected = tree.selection()
        selected_index = int(selected[0]) if selected and str(selected[0]).isdigit() else None
        tree.delete(*tree.get_children())
        for index, item in enumerate(self.batch_items):
            tag = "ok" if item.ok else ("bad" if (item.missing_fields or item.errors) else "muted")
            parity = "odd" if index % 2 else "even"
            tree.insert("", "end", iid=str(index), values=self._batch_row_values(item), tags=(tag, parity))
        if selected_index is not None and selected_index < len(self.batch_items):
            tree.selection_set(str(selected_index))
            tree.focus(str(selected_index))

    def refresh_batch_tree_items(self):
        tree = self.batch_tree
        existing = set(tree.get_children())
        for index, item in enumerate(self.batch_items):
            iid = str(index)
            tag = "ok" if item.ok else ("bad" if (item.missing_fields or item.errors) else "muted")
            if iid in existing:
                parity = "odd" if index % 2 else "even"
                tree.item(iid, values=self._batch_row_values(item), tags=(tag, parity))
        self.batch_detail_summary.set(self._batch_summary_text())

    def _on_batch_tree_double(self, event):
        row_id = self.batch_tree.identify_row(event.y)
        if row_id:
            self.batch_tree.selection_set(row_id)
            self.batch_tree.focus(row_id)
            self.open_batch_item_editor(item=self.batch_items[int(row_id)])

    def selected_batch_item(self):
        selection = self.batch_tree.selection()
        if not selection or not str(selection[0]).isdigit():
            return None
        index = int(selection[0])
        return self.batch_items[index] if 0 <= index < len(self.batch_items) else None

    def open_batch_item_editor(self, item=None):
        """查看/编辑某个源文件自动提取的单位信息；支持一键同步到同单位全部文件。"""
        if item is None:
            item = self.selected_batch_item()
        if item is None:
            show_info("请先选择文件", "请在列表里单击或双击选择一个源文件，再查看 / 编辑单位信息。", parent=self)
            return
        if item.config is None:
            show_warning("无法编辑", "该文件尚未匹配到明细模板，无法确定需要哪些单位信息字段。\n可先调整「匹配模板」后重新扫描。", parent=self)
            return

        dialog_key = f"batch_item_editor:{item.path}"
        existing = self.dialogs.get(dialog_key)
        if existing is not None and existing.winfo_exists():
            existing.deiconify()
            existing.lift()
            return existing
        dialog = tk.Toplevel(self)
        dialog.title(f"单位信息 — {item.path.name}")
        dialog.configure(bg=DIALOG_BG)
        apply_window_theme(dialog)
        dialog.minsize(900, 520)
        dialog.geometry("940x580")
        dialog.transient(self)

        outer = tk.Frame(dialog, bg=DIALOG_BG)
        outer.pack(fill="both", expand=True, padx=20, pady=16)

        tk.Label(outer, text=f"{item.relative}　|　模板：{item.template_name}　|　"
                             f"{item.rows_count} 人，合计 {item.amount}，{item.pages} 页",
                 bg=DIALOG_BG, fg=TEXT_STRONG, font=(FONT_FAMILY, 11, "bold"), anchor="w").pack(fill="x")
        tk.Label(outer, text="可在此修改：单位名称、编号、险种类型、费款所属期、经办/打印日期等抬头信息。\n"
                             "注意：明细金额/合计不符、身份证号位数不对属于源表内容问题，需修改源 Excel 后重新扫描，本窗口改不了明细行。",
                 bg=DIALOG_BG, fg=MUTED, font=(FONT_FAMILY, 9), justify="left", anchor="w").pack(fill="x", pady=(4, 0))

        status_var = tk.StringVar()
        status_label = tk.Label(outer, textvariable=status_var, bg=DIALOG_BG, fg=DANGER_TEXT,
                                font=BODY_FONT, anchor="w", justify="left", wraplength=820)
        status_label.pack(fill="x", pady=(8, 4))
        stem_var = tk.StringVar()
        tk.Label(outer, textvariable=stem_var, bg=DIALOG_BG, fg=MUTED, font=(FONT_FAMILY, 9),
                 anchor="w").pack(fill="x", pady=(0, 6))

        from .detail_workbook import detail_rows as detail_rows_for_item
        row_ctx_parts = []
        col_vals = ((item.config.get("detail") or {}).get("columns") or {}).values()
        base_rows = detail_rows_for_item(item.records, item.config, item.meta)
        if "险种类型" not in {k for k, _l, _m in detail_batch.info_fields_for_config(item.config)} \
                and "险种类型" in col_vals and base_rows:
            kinds = sorted({str(r.get("险种类型") or "").strip() for r in base_rows if str(r.get("险种类型") or "").strip()})
            row_ctx_parts.append(f"明细行险种类型：{'、'.join(kinds[:3]) or '（空）'}")
        if row_ctx_parts:
            tk.Label(outer, text="　|　".join(row_ctx_parts) + "（随明细行自动带出）",
                     bg=DIALOG_BG, fg=MUTED, font=(FONT_FAMILY, 9), anchor="w").pack(fill="x", pady=(0, 6))

        grid = tk.Frame(outer, bg=DIALOG_BG)
        grid.pack(fill="both", expand=True)
        grid.columnconfigure(1, weight=1)

        entries = {}
        value_getters = {}
        editor_fields = list(detail_batch.info_fields_for_config(item.config))
        if "费款所属期" in col_vals:
            editor_fields.append(("费款所属期", "费款所属期（明细行）", False))
        field_labels = {key: (label, is_meta) for key, label, is_meta in editor_fields}

        def refresh_labels():
            blank_labels = [label for key, (label, _is_m) in field_labels.items()
                            if key in entries and not entries[key][0].get().strip()]
            if blank_labels:
                status_var.set(f"有字段为空：{'、'.join(blank_labels)}（点「保存到本文件」后该文件会被标红，不可导出）")
                status_label.configure(fg=DANGER_TEXT)
            else:
                status_var.set(item.status_text)
                status_label.configure(fg=DANGER_TEXT if not item.ok else SUCCESS_TEXT)
            stem_var.set(f"导出文件：{item.output_stem or '—'}.xlsx / .pdf")

        for row_index, (key, label, is_meta) in enumerate(editor_fields):
            var = tk.StringVar(value=detail_batch.current_field_value(item, key, is_meta))
            label_widget = tk.Label(grid, text=label, bg=DIALOG_BG, fg=TEXT,
                                    font=BODY_FONT, anchor="w", justify="left", wraplength=300)
            label_widget.grid(row=row_index, column=0, sticky="w", padx=(0, 12), pady=5)
            entry = tk.Entry(grid, textvariable=var, font=(FONT_FAMILY, 10), bg=PANEL_BG, fg=TEXT,
                             bd=0, highlightthickness=1, highlightbackground=BORDER,
                             highlightcolor=ACCENT, insertbackground=TEXT)
            entry.grid(row=row_index, column=1, sticky="ew", pady=5)
            orig_label = tk.Label(grid, text="", bg=DIALOG_BG, fg=MUTED,
                                  font=(FONT_FAMILY, 9), anchor="w", justify="left", wraplength=240)
            orig_label.grid(row=row_index, column=2, sticky="w", padx=(12, 0), pady=5)

            def sync_visual(v=var, e=entry, lw=label_widget, ol=orig_label, k=key, m=is_meta):
                value = v.get().strip()
                original = detail_batch.current_field_value(
                    type("RawView", (), {"meta": item.extracted_meta, "records": item.records,
                                         "config": item.config, "row_overrides": {}})(), k, m)
                if not value:
                    e.configure(bg=DANGER_BG, highlightbackground=DANGER_TEXT)
                    lw.configure(fg=DANGER_TEXT, font=(FONT_FAMILY, 10, "bold"))
                    ol.configure(text="为空！导出前必须填写", fg=DANGER_TEXT)
                else:
                    e.configure(bg=PANEL_BG, highlightbackground=BORDER)
                    lw.configure(fg=TEXT_STRONG if k in item.meta_overrides or k in item.row_overrides else TEXT,
                                 font=BODY_FONT)
                    if value != original:
                        ol.configure(text=f"已改（原：{original or '空'}）", fg=WARNING_TEXT)
                    else:
                        ol.configure(text=f"原值：{original}", fg=MUTED)

            var.trace_add("write", lambda *_args, cb=sync_visual: (cb(), refresh_labels()))
            entries[key] = (var, is_meta)
            value_getters[key] = sync_visual
            sync_visual()

        refresh_labels()

        bar = tk.Frame(outer, bg=DIALOG_BG)
        bar.pack(fill="x", pady=(12, 0))

        def collect_values():
            return {key: var.get().strip() for key, (var, _is_meta) in entries.items()}

        def after_batch_update(message):
            detail_batch.flag_duplicate_outputs(self.batch_items)
            self.refresh_batch_tree_items()
            self.status.set(message)
            refresh_labels()
            for cb in value_getters.values():
                cb()

        def save_current(close_after=True):
            detail_batch.apply_item_overrides(item, collect_values())
            after_batch_update(f"已保存 {item.path.name} 的单位信息：" + item.status_text)
            if close_after:
                dialog.destroy()
                if not item.ok:
                    show_warning("已保存，但该文件仍未通过校验",
                                 f"{item.path.name}：\n\n" + "\n".join(f"· {e}" for e in item.errors),
                                 parent=self)

        def apply_all():
            values = collect_values()
            changed = detail_batch.apply_to_same_unit(
                self.batch_items, item, values,
                include_dates=bool(sync_dates_var.get()))
            after_batch_update(f"已把单位信息应用到 {len(changed)} 个同单位文件")
            dialog.destroy()
            others = max(0, len(changed) - 1)
            scope_text = "单位名称、编号、险种类型" + ("、经办/打印日期" if sync_dates_var.get() else "")
            show_info("应用到全部文件",
                      f"已保存本文件的修改，并同步「{scope_text}」到另外 {others} 个同单位文件"
                      f"（同单位名称或同社保编码/单位编号；缴费期间与文件检验码保持各文件原值）。\n\n"
                      f"当前本批状态：{self.batch_detail_summary.get()}",
                      parent=self)

        def reset_original():
            detail_batch.reset_item_overrides(item)
            detail_batch.flag_duplicate_outputs(self.batch_items)
            for key, (var, is_meta) in entries.items():
                var.set(detail_batch.current_field_value(item, key, is_meta))
            self.refresh_batch_tree_items()
            self.status.set(f"已恢复 {item.path.name} 的源表原值")
            refresh_labels()
            for cb in value_getters.values():
                cb()

        Button(bar, text="保存到本文件", command=lambda: save_current(True), kind="primary",
               bg=DIALOG_BG, height=32).pack(side="left")
        Button(bar, text="应用到全部文件（同单位）", command=apply_all, kind="secondary",
               bg=DIALOG_BG, height=32).pack(side="left", padx=(8, 0))
        Button(bar, text="恢复源表原值", command=reset_original, kind="secondary",
               bg=DIALOG_BG, height=32).pack(side="left", padx=(8, 0))
        Button(bar, text="取消", command=dialog.destroy, kind="quiet",
               bg=DIALOG_BG, height=32).pack(side="right")

        sync_dates_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(outer, variable=sync_dates_var,
                        text="点「应用到全部文件」时，连同经办日期 / 打印日期一起同步（默认只同步单位名称、编号、险种类型）"
                        ).pack(anchor="w", pady=(8, 0))

        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        self.track_dialog(dialog_key, dialog)
        return dialog

    def run_batch_export(self):
        if not self.editable():
            return
        items = list(self.batch_items)
        if not items:
            show_warning("还没有扫描结果", "请先选择源文件夹并完成扫描校验。", parent=self)
            return
        detail_batch.revalidate_batch(items)
        self.refresh_batch_tree_items()
        invalid = [item for item in items if item.errors]
        if invalid:
            missing_summary = detail_batch.missing_info_summary(items)
            sections = []
            if missing_summary:
                missing_lines = [f"· {rel}（{next(i.template_name for i in items if i.relative == rel)}）：缺 {'、'.join(fields)}"
                                 for rel, fields in missing_summary[:12]]
                if len(missing_summary) > 12:
                    missing_lines.append(f"… 另有 {len(missing_summary) - 12} 个文件缺信息")
                sections.append(f"以下 {len(missing_summary)} 个文件缺少提取信息（请双击列表中的行补填）：\n"
                                + "\n".join(missing_lines))
            other_invalid = [item for item in invalid if not item.missing_fields or len(item.errors) > 1]
            if other_invalid:
                lines = []
                for item in other_invalid[:8]:
                    detail = [e for e in item.errors if not e.startswith("缺少表头/单位信息")]
                    lines.append(f"· {item.relative}：{detail[0] if detail else item.errors[0]}")
                if len(other_invalid) > 8:
                    lines.append(f"… 另有 {len(other_invalid) - 8} 个文件")
                sections.append(f"以下 {len(other_invalid)} 个文件存在其他校验问题：\n" + "\n".join(lines))
            show_warning("导出前检查：存在未通过的文件",
                         f"有 {len(invalid)} 个文件未通过校验，本批不会导出。\n\n"
                         + "\n\n".join(sections)
                         + "\n\n提示：单位信息可在列表中双击修改，或在弹窗里用「应用到全部文件」同步到同单位其他文件。",
                         parent=self)
            return
        output_text = self.batch_output_dir.get().strip()
        if not output_text:
            show_warning("请选择保存位置", "请先选择批次文件夹与 ZIP 的保存位置（父目录）。", parent=self)
            return
        try:
            output_root = Path(output_text).resolve()
        except OSError as exc:
            show_warning("保存位置无效", str(exc), parent=self)
            return

        unit_short = export_naming.sanitize_component(self.batch_unit_short.get().strip())
        if not unit_short:
            typed = simpledialog.askstring(
                "填写单位简称", "未能从源 Excel 自动识别出单位简称。\n请输入单位简称（用于批次文件夹与 ZIP 命名）：",
                parent=self)
            unit_short = export_naming.sanitize_component(typed or "")
            if not unit_short:
                self.status.set("已取消导出：未填写单位简称。")
                return
            self._set_batch_unit(unit_short, auto=False)
        else:
            self._set_batch_unit(unit_short, auto=self._batch_unit_auto)

        groups = self._batch_export_groups(items)
        # 月份范围兜底（个别文件缺 period_code 时补一次提示）
        for group in groups:
            if not group["start"]:
                typed_month = simpledialog.askstring(
                    "确认月份", f"「{group['full']}」未能识别费款月份，请输入月份（YYYYMM）：", parent=self)
                month_code = export_naming.extract_month(typed_month or "")
                if not month_code:
                    show_warning("月份无效", "月份需为 YYYYMM（如 202605），本次导出已取消。", parent=self)
                    return
                group["start"] = group["end"] = month_code

        export_format = self.batch_export_format.get()
        format_label = detail_batch.EXPORT_FORMAT_LABELS.get(export_format, export_format)
        make_zip = bool(self.batch_make_zip.get())

        want_pdf_export = export_format in ("both", "pdf")

        def work(progress):
            all_results = []
            directories = []
            stamp_candidates = []
            zips = []
            totals = {"total": 0, "success": 0, "failed": 0, "cancelled": 0}
            total_groups = len(groups)
            for g_index, group in enumerate(groups, 1):
                if self.cancel_event.is_set():
                    break
                group_items = group["items"]
                # 组内已按月份升序；同月重复文件追加 _2 兜底防止互相覆盖
                raw_stems = []
                for it in group_items:
                    code = self._item_month_code(it)
                    raw_stems.append(export_naming.monthly_file_stem(group["short"], code)
                                     if code else export_naming.sanitize_component(Path(it.relative).stem))
                stems = export_naming.unique_stems(raw_stems)
                stems_by_id = {id(it): stem for it, stem in zip(group_items, stems)}
                base_name = export_naming.batch_folder_name(
                    unit_short, group["full"], group["start"], group["end"], "明细表")
                batch_dir = export_naming.allocate_batch_dir(output_root, base_name, with_zip=make_zip)
                batch_dir.mkdir(parents=True, exist_ok=True)
                prefix = f"[{g_index}/{total_groups} {group['full']}] " if total_groups > 1 else ""

                def group_progress(text, _p=prefix):
                    if progress is not None:
                        progress(_p + text)

                res = detail_batch.export_batch_items(
                    group_items, batch_dir, progress=group_progress,
                    cancel_event=self.cancel_event, export_format=export_format,
                    file_stem_for=lambda it, m=stems_by_id: m[id(it)],
                    write_report=False)
                for key in totals:
                    totals[key] += int(res.get(key, 0))
                all_results.extend(res["results"])
                if res["success"] == 0 and not any(batch_dir.iterdir()):
                    batch_dir.rmdir()
                    continue
                directories.append(str(batch_dir))
                if want_pdf_export and res["success"] > 0:
                    stamp_candidates.append({"dir": str(batch_dir), "ins_full": group["full"]})
                if make_zip and res["success"] > 0:
                    zips.append(str(export_naming.create_zip_archive(batch_dir)))
            return {**totals, "results": all_results, "directories": directories,
                    "stamp_candidates": stamp_candidates,
                    "zips": zips, "directory": directories[0] if directories else str(output_root),
                    "report": ""}

        def complete(result):
            by_source = {entry["relative"]: entry for entry in result["results"]}
            tree = self.batch_tree
            ok_label = {"pdf": "已导出 PDF", "xlsx": "已导出 xlsx"}.get(export_format, "已导出")
            for row_id, item in zip(tree.get_children(), items):
                entry = by_source.get(item.relative)
                if entry is None:
                    continue
                if entry["status"] == "成功":
                    label, tag = f"{ok_label}（{entry['pages']} 页）", "ok"
                elif entry["status"] == "已取消":
                    label, tag = "已取消", "muted"
                else:
                    label, tag = f"{entry['status']}：{entry['reason']}", "bad"
                tree.set(row_id, "status", label)
                tree.item(row_id, tags=(tag, "odd" if int(row_id) % 2 else "even"))
            self.batch_detail_summary.set(f"导出完成：成功 {result['success']}，失败 {result['failed']}，"
                                   f"已取消 {result['cancelled']}（共 {result['total']} 份）")
            self.status.set(f"批量明细导出：成功 {result['success']}；失败 {result['failed']}；"
                            f"已取消 {result['cancelled']}。")
            dir_lines = "\n".join(f"· {folder}" for folder in result["directories"][:10]) or "（无输出）"
            if len(result["directories"]) > 10:
                dir_lines += f"\n… 另有 {len(result['directories']) - 10} 个文件夹"
            message = (f"{format_label}：成功 {result['success']} 份，失败 {result['failed']} 份"
                       + (f"，已取消 {result['cancelled']} 份" if result["cancelled"] else "")
                       + f"。\n导出文件夹：\n{dir_lines}")
            if result["zips"]:
                message += f"\n同名 ZIP 已生成在文件夹同级（共 {len(result['zips'])} 个）。"
            failures = [entry for entry in result["results"] if entry["status"] != "成功"]
            if failures:
                message += "\n\n未成功项：\n" + "\n".join(
                    f"{entry['template']} {entry['period']}：{entry['status']} {entry['reason']}".strip()
                    for entry in failures[:8])
                if len(failures) > 8:
                    message += f"\n… 另有 {len(failures) - 8} 份"
            candidates = list(result.get("stamp_candidates") or [])
            if not candidates:
                if failures:
                    show_warning("批量导出结果", message, parent=self)
                else:
                    show_info("批量导出结果", message, parent=self)
                return
            # 提供一键接力：省去用户重新切页、重新找文件夹、手动套险种的步骤
            cand = candidates[0]
            more_note = (f"\n（本批共 {len(candidates)} 个险种文件夹，本次先带入「{cand['ins_full']}」；"
                         "其余险种可在盖章页手动选择对应文件夹。）" if len(candidates) > 1 else "")
            go = ask_yes_no(
                "批量导出结果",
                message + more_note + "\n\n是否现在直接给刚导出的 PDF 盖章加图？\n"
                "（自动带入 PDF 文件夹、单位简称和对应险种的位置预设，保存位置与上方一致）",
                parent=self, confirm_text="去盖章加图", cancel_text="暂不")
            if go:
                self.handoff_to_stamp(cand["dir"], output_root, unit_short, cand["ins_full"])

        self.run_job(work, complete)

    def handoff_to_stamp(self, pdf_dir, output_root, unit_short: str, ins_full: str = ""):
        """明细导出后跳转到 PDF 盖章加图页，自动带好 PDF 来源、保存位置、单位简称与险种预设。"""
        self.switch_page("stamp")
        self.stamp_pdf_dir.set(str(pdf_dir))
        self.stamp_output_dir.set(str(output_root))
        self.stamp_preview_page.set("1")
        self._set_stamp_unit(unit_short, auto=False)
        self._refresh_stamp_insights(reset_unit=False)
        self._set_stamp_unit(unit_short, auto=False)
        if ins_full:
            try:
                self.stamp_preset_choice.set(stamp_presets.preset_full_label(ins_full))
            except ValueError:
                pass
        self.apply_stamp_preset(confirm=False, use_default_images=False)
        self.save_stamp_settings()
        self.schedule_stamp_preview()
        self.status.set(f"已带入刚导出的 PDF（{Path(pdf_dir).name}）与「{ins_full or self.stamp_preset_choice.get()}」位置；"
                        "确认预览后点「开始盖章加图」")

    def hover_page(self, key, entering):
        """页签悬停：非当前页悬停变主色蓝。"""
        if key == self.current_page:
            return
        self.page_labels[key].configure(fg=ACCENT if entering else MUTED)

    def switch_page(self, key):
        """切换一级页：批量做单（work）或工具箱（tools）。

        兼容旧键：fill → 批量做单(银行回单/流水)；batch → 批量做单(社保缴费明细)；stamp → 工具箱。
        """
        mode = getattr(self, "work_mode", "receipt")
        if key == "fill":
            page, mode = "work", "receipt"
        elif key == "batch":
            page, mode = "work", "detail"
        elif key in ("work", "convert"):
            page = "work"
        elif key in ("tools", "stamp"):
            page = "tools"
        else:
            page = "work"

        self.current_page = page
        for name, label in self.page_labels.items():
            active = name == page
            label.configure(fg=ACCENT if active else MUTED,
                            font=(FONT_FAMILY, 10, "bold" if active else "normal"))
            self.page_underlines[name].configure(bg=ACCENT if active else HEADER_BG)
        self.convert_tab.pack_forget()
        for name, frame in (("work", self.work_tab), ("tools", self.tools_tab)):
            if name == page:
                frame.pack(fill="both", expand=True)
            else:
                frame.pack_forget()

        if page == "work":
            self.set_work_mode(mode)
            if not self.progress_button.winfo_manager():
                self.progress_button.pack(side="right")
            if not self.work_settings_button.winfo_manager():
                self.work_settings_button.pack(side="right", before=self.progress_button, padx=(0, 8))
        else:
            self.progress_button.pack_forget()
            self.work_settings_button.pack_forget()
            self.select_tool(getattr(self, "current_tool", "stamp"))

        if not getattr(self, "busy", False) and hasattr(self, "status"):
            if page == "tools":
                self.status.set("工具箱：PDF 盖章加图等辅助工具集中在这里，日常批量做单请切回「批量做单」。")
            elif self.work_mode == "detail":
                self.status.set("批量做单 · 社保缴费明细表：选源文件夹自动扫描校验，全部通过后一键批量导出。")
            else:
                self.status.set("批量做单 · 银行回单/流水：统一导入数据，按客户方案自动分模板，可同时附带对账单 PDF。")

    def set_work_mode(self, mode: str):
        """切换「批量做单」内的业务模式：receipt（银行回单/流水）或 detail（社保缴费明细表）。"""
        mode = "detail" if mode == "detail" else "receipt"
        self.work_mode = mode
        if not hasattr(self, "work_body"):
            return
        for m, lbl in self.work_mode_labels.items():
            active = m == mode
            lbl.configure(fg=ACCENT if active else MUTED,
                          font=(FONT_FAMILY, 10, "bold" if active else "normal"))
        self.receipt_options.pack_forget()
        self.detail_options.pack_forget()
        opts = self.receipt_options if mode == "receipt" else self.detail_options
        self._work_mode_sep.pack_forget()
        self._work_mode_sep.pack(side="left", padx=(0, 10))
        opts.pack(side="left")

        self.fill_tab.pack_forget()
        self.batch_detail_tab.pack_forget()
        if mode == "detail":
            self.batch_detail_tab.pack(fill="both", expand=True, padx=16, pady=(8, 10))
        else:
            self.fill_tab.pack(fill="both", expand=True)
        if not getattr(self, "busy", False) and getattr(self, "current_page", "work") == "work" and hasattr(self, "status"):
            self.status.set("批量做单 · 社保缴费明细表：先选源文件夹自动扫描校验，全部通过后再导出。"
                            if mode == "detail" else
                            "批量做单 · 银行回单/流水：支持单个/多选/文件夹导入 Excel，按客户方案分流模板并可附带对账单。")

    def select_tool(self, tool_key: str):
        """工具箱内选择要使用的工具（当前内置 PDF 盖章加图，后续新增工具在此扩展）。"""
        self.current_tool = tool_key or "stamp"
        self.stamp_tab.pack_forget()
        if self.current_tool == "stamp":
            self.stamp_tab.pack(fill="both", expand=True, padx=8, pady=6)
        self.tool_stamp_btn.set_kind("primary" if self.current_tool == "stamp" else "secondary")

    def work_import_menu(self, anchor=None):
        """工作台统一导入入口：一个按钮收纳所有数据来源方式。"""
        anchor = anchor or self.work_import_button
        MenuPopup.toggle(anchor, [
            menu_group("银行流水 / 回单（进入记录列表）"),
            menu_item("多选 Excel 文件批量导入…",
                      lambda: (self.set_work_mode("receipt"), self.import_bank_excel_batch("files"))),
            menu_item("选择流水文件夹批量导入…",
                      lambda: (self.set_work_mode("receipt"), self.import_bank_excel_batch("folder"))),
            menu_item("导入单个客户 Excel…",
                      lambda: (self.set_work_mode("receipt"), self.import_excel())),
            menu_sep(),
            menu_group("社保缴费明细（按文件出明细表）"),
            menu_item("选择社保明细源文件夹扫描校验…", self._import_social_detail_folder),
            menu_sep(),
            menu_item("打开已有工作进度…", self.open_session),
        ], align="left", min_width=260)

    def _import_social_detail_folder(self):
        self.set_work_mode("detail")
        self.choose_batch_input_dir()

    def run_work_export(self):
        if getattr(self, "work_mode", "receipt") == "detail":
            self.run_batch_export()
        else:
            self.export_batch()

    def _refresh_work_company_values(self):
        if not hasattr(self, "work_company_box"):
            return
        companies = sorted({template_company(cfg) for cfg, _p in self.templates if isinstance(cfg, dict)},
                           key=lambda name: (_COMPANY_SORT_ORDER.get(name, 99), name))
        values = ["自动识别"] + companies
        self.work_company_box["values"] = values
        if self.work_company_var.get() not in values:
            self.work_company_var.set("自动识别")

    def on_work_company_change(self, _event=None):
        val = self.work_company_var.get()
        if val == "社保缴费":
            self.set_work_mode("detail")
        elif val and val != "自动识别":
            self.set_work_mode("receipt")
            self.bank_auto_route.set(True)
            cur_idx = self.current_template()
            cur_company = self.templates[cur_idx][0].get("company") if cur_idx is not None else None
            if cur_company != val:
                pick = next((i for i, (cfg, _p) in enumerate(self.templates)
                             if template_company(cfg) == val and cfg.get("kind") == "receipt"), None)
                if pick is not None:
                    self.template_index = pick
                    self.refresh_records()
        self.update_template_hint()

    # ------------------------------------------------------------------
    # 本机模板备份（供定期上传云）
    # ------------------------------------------------------------------
    def sync_template_backup(self, quiet: bool = True):
        try:
            items = []
            for i, (cfg, _asset) in enumerate(self.templates):
                jp = (self.template_paths[i] if i < len(self.template_paths)
                      else Path(f"{cfg.get('name', 'template')}.json"))
                items.append((cfg, jp))
            return backup_templates(items)
        except Exception as exc:
            if not quiet:
                show_warning("模板备份失败", str(exc), parent=self)
            elif hasattr(self, "status"):
                self.status.set(f"模板已加载，但同步到本机备份目录失败：{exc}")
            return None

    def backup_templates_now(self):
        summary = self.sync_template_backup(quiet=False)
        if summary:
            self.status.set(f"已备份 {summary['count']} 个模板到本机目录：{summary['backup_dir']}")
            show_info(
                "模板已备份到本机",
                f"已把 {summary['count']} 个模板（含映射、分流规则和底图/底版）备份到：\n{summary['backup_dir']}\n\n"
                f"分组统计：{summary['company_counts']}\n\n后期定期把该文件夹压缩上传到云即可。",
                parent=self)

    def open_template_backup_folder(self):
        summary = self.sync_template_backup(quiet=True)
        folder = Path(summary["backup_dir"]) if summary else default_backup_root()
        folder.mkdir(parents=True, exist_ok=True)
        if hasattr(os, "startfile"):
            os.startfile(str(folder))

    def change_template_backup_folder(self):
        current = str(default_backup_root())
        chosen = filedialog.askdirectory(parent=self, title="选择本机模板备份专用目录",
                                         initialdir=current if Path(current).is_dir() else None)
        if not chosen:
            return
        try:
            set_backup_root(chosen)
            summary = self.sync_template_backup(quiet=False)
            if summary:
                self.status.set(f"模板备份位置已更新：{summary['backup_dir']}")
        except Exception as exc:
            show_warning("设置备份位置失败", str(exc), parent=self)

    @staticmethod
    def _page_header(parent, title, subtitle, help_text):
        """页面标题 + 一句话副标题 + 可展开「使用说明」，不再把大段说明堆在顶部。"""
        top = tk.Frame(parent, bg=WINDOW_BG)
        top.pack(fill="x", pady=(0, 8))
        titles = tk.Frame(top, bg=WINDOW_BG)
        titles.pack(side="left", fill="x", expand=True)
        tk.Label(titles, text=title, bg=WINDOW_BG, fg=TEXT_STRONG,
                 font=(FONT_FAMILY, 13, "bold"), anchor="w").pack(anchor="w")
        tk.Label(titles, text=subtitle, bg=WINDOW_BG, fg=MUTED,
                 font=(FONT_FAMILY, 9), anchor="w").pack(anchor="w", pady=(2, 0))
        slot = tk.Frame(parent, bg=WINDOW_BG)
        slot.pack(fill="x")
        banner = tk.Frame(slot, bg=ACCENT_SOFT_BG, highlightbackground=ACCENT_DIM,
                          highlightthickness=1)
        state = {"open": False}

        def toggle():
            state["open"] = not state["open"]
            if state["open"]:
                banner.pack(fill="x", pady=(0, 10))
                btn.configure(text="收起说明 ▴")
            else:
                banner.pack_forget()
                btn.configure(text="使用说明 ▾")

        btn = Button(top, text="使用说明 ▾", kind="quiet", command=toggle, height=26, font_size=9)
        btn.pack(side="right", anchor="n")
        tk.Label(banner, text=help_text, bg=ACCENT_SOFT_BG, fg=TEXT,
                 font=(FONT_FAMILY, 9), justify="left", anchor="w", wraplength=1060,
                 padx=12, pady=9).pack(fill="x")

    @staticmethod
    def _card(parent, title=None, expand=False):
        """纯白卡片：1px 浅灰边框，可选卡片标题；expand=True 时纵向吃满剩余空间。"""
        card = tk.Frame(parent, bg=PANEL_BG, highlightbackground=BORDER_SOFT, highlightthickness=1)
        card.pack(fill="both", expand=expand, pady=(0, 10))
        if title:
            tk.Label(card, text=title, bg=PANEL_BG, fg=TEXT_STRONG,
                     font=(FONT_FAMILY, 10, "bold"), anchor="w").pack(
                         fill="x", padx=14, pady=(10, 6))
        body = tk.Frame(card, bg=PANEL_BG)
        body.pack(fill="both", expand=expand,
                  padx=14, pady=(0, 12) if title else 12)
        if expand:
            card.rowconfigure(len(card.winfo_children()) - 1, weight=1)
            card.columnconfigure(0, weight=1)
        return card, body

    def progress_menu(self):
        """工作进度的打开 / 保存入口，挂在按钮下方，不再跟着鼠标跑。"""
        MenuPopup.toggle(self.progress_button, [
            menu_item("打开工作进度…", self.open_session),
            menu_item("保存工作进度…", self.save_session),
        ], align="right")

    def more_menu(self):
        """低频操作统一收在这里，不占表格空间。"""
        MenuPopup.toggle(self.more_button, [
            menu_group("本批数据"),
            menu_item("导入客户 Excel…", self.import_excel),
            menu_item("批量导入流水（多选文件）…", lambda: self.import_bank_excel_batch("files")),
            menu_item("按文件夹导入流水…", lambda: self.import_bank_excel_batch("folder")),
            menu_item("清空当前批次…", self.clear_batch, enabled=bool(self.records)),
            menu_item("字段对应…", self.mapping),
            menu_item("本方信息…", self.edit_common),
            menu_sep(),
            menu_group("输出与记录"),
            menu_item("模板设置…", self.template_settings_menu),
            menu_item("导出选中记录", self.export_selected, enabled=bool(self.records)),
            menu_item("导出 PDF（选中）", self.export_pdf_selected, enabled=bool(self.records)),
            menu_item("指定记录使用的模板…", self.assign_records_template_dialog, enabled=bool(self.records)),
            menu_item("重置导出状态（全部重新导出）", self.reset_export_flags, enabled=bool(self.records)),
            menu_item("查看 / 修改记录…", self.edit_record, enabled=bool(self.records)),
            menu_sep(),
            menu_group("批量处理"),
            menu_item("批量确认汇入", lambda: self.confirm_direction("汇入"), enabled=bool(self.records)),
            menu_item("批量确认汇出", lambda: self.confirm_direction("汇出"), enabled=bool(self.records)),
            menu_item("跳过 / 恢复", self.skip_records, enabled=bool(self.records)),
            menu_item("重试失败项", lambda: self.export_batch(True), enabled=bool(self.records)),
            menu_item("重试 PDF 失败项", lambda: self.export_pdf_batch(True), enabled=bool(self.records)),
        ], align="right")

    def template_settings_menu(self, anchor=None):
        """模板选择、维护与本机备份放在一处；模板较多时走「按公司/类型展开」选择窗，避免菜单超长。"""
        current_name = (self.templates[self.template_index][0]["name"]
                        if 0 <= self.template_index < len(self.templates) else "未选择")
        cur_cfg = self.templates[self.template_index][0] if 0 <= self.template_index < len(self.templates) else {}
        items = [
            menu_group("当前输出模板"),
            menu_item(f"当前：{current_name}", self.open_template_picker, enabled=False),
            menu_item("选择输出模板（按公司 / 类型展开）…", self.open_template_picker),
        ]
        if is_pdf_template(cur_cfg):
            items.append(menu_item("预览当前 PDF 模板效果与坐标…", self.preview_pdf_template))
        items += [
            menu_sep(),
            menu_group("维护"),
            menu_item("导入 XLSX 模板…", self.import_xlsx_template),
            menu_item("加载模板配置…", self.add_template),
            menu_item("新建汇入 / 汇出模板", self.default_templates),
            menu_item("编辑当前模板布局…", self.edit_template),
            menu_item("删除当前模板…", self.delete_template),
            menu_item("导出文件名…", self.edit_filename),
            menu_sep(),
            menu_group("模板本机备份（供定期上传云）"),
            menu_item(f"立即备份全部模板到本机（{len(self.templates)} 个）", self.backup_templates_now),
            menu_item("打开本机模板备份文件夹", self.open_template_backup_folder),
            menu_item("更改模板备份位置…", self.change_template_backup_folder),
        ]
        target_anchor = anchor or (self.more_button if self.more_button.winfo_manager() else self.work_settings_button)
        MenuPopup.toggle(target_anchor, items, align="right", min_width=280)

    def open_template_picker(self):
        """按「公司 / 类型」可展开树选择输出模板，支持关键字筛选、默认全部展开。"""
        if not self.templates:
            show_info("暂无模板", "尚未加载任何模板。", parent=self)
            return
        if not self.claim_dialog("template_picker", "选择输出模板"):
            return
        dialog = tk.Toplevel(self)
        self.track_dialog("template_picker", dialog)
        apply_window_theme(dialog)
        dialog.title("选择输出模板（可展开分类）")
        dialog.geometry("640x560")
        dialog.minsize(540, 440)
        dialog.transient(self)

        top = tk.Frame(dialog, bg=DIALOG_BG)
        top.pack(fill="x", padx=14, pady=(12, 4))
        group_var = tk.StringVar(value="company")
        keyword_var = tk.StringVar(value="")
        tk.Label(top, text="分类方式：", bg=DIALOG_BG, fg=TEXT, font=(FONT_FAMILY, 10)).pack(side="left")
        ttk.Radiobutton(top, text="按公司分类", variable=group_var, value="company",
                        command=lambda: rebuild()).pack(side="left", padx=(0, 10))
        ttk.Radiobutton(top, text="按类型分类", variable=group_var, value="type",
                        command=lambda: rebuild()).pack(side="left")

        search_row = tk.Frame(dialog, bg=DIALOG_BG)
        search_row.pack(fill="x", padx=14, pady=(2, 6))
        tk.Label(search_row, text="搜索模板：", bg=DIALOG_BG, fg=MUTED, font=(FONT_FAMILY, 9)).pack(side="left")
        Entry(search_row, textvariable=keyword_var, bg=DIALOG_BG).pack(side="left", fill="x", expand=True)

        tree_frame = tk.Frame(dialog, bg=DIALOG_BG)
        tree_frame.pack(fill="both", expand=True, padx=14, pady=4)
        tree = ttk.Treeview(tree_frame, show="tree", selectmode="browse")
        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        bottom_info = tk.StringVar(value="分组节点：单击左侧三角展开/收起，双击叶子项直接选用；可按公司或类型切换分组。")
        tk.Label(dialog, textvariable=bottom_info, bg=DIALOG_BG, fg=MUTED,
                 font=(FONT_FAMILY, 9), anchor="w").pack(fill="x", padx=14, pady=(4, 0))

        def rebuild():
            tree.delete(*tree.get_children())
            groups = template_group_tree(self.templates, group_by=group_var.get(), keyword=keyword_var.get())
            current_idx = self.template_index
            leaf_count = 0
            for g_idx, group in enumerate(groups):
                total_in_group = sum(len(c["indices"]) for c in group["children"])
                g_node = tree.insert("", "end", text=f"{group['label']}（{total_in_group}）", open=True)
                for s_idx, child in enumerate(group["children"]):
                    s_node = tree.insert(g_node, "end", text=f"{child['label']}（{len(child['indices'])}）", open=True)
                    for i in child["indices"]:
                        cfg = self.templates[i][0]
                        mark = "● " if i == current_idx else "　"
                        tree.insert(s_node, "end", iid=f"tpl_{i}", text=f"{mark}{cfg['name']}")
                        leaf_count += 1
            if not leaf_count:
                bottom_info.set("没有匹配搜索关键字的模板。")

        def selected_template_index():
            sel = tree.selection()
            if not sel or not sel[0].startswith("tpl_"):
                return None
            try:
                return int(sel[0].split("_", 1)[1])
            except ValueError:
                return None

        def on_tree_select(_event=None):
            idx = selected_template_index()
            if idx is not None and 0 <= idx < len(self.templates):
                cfg = self.templates[idx][0]
                bottom_info.set(f"已选中：{template_company(cfg)} / {template_category(cfg)} — {cfg['name']}"
                                f"（{template_kind_hint(self.templates, cfg['name'])}）")
            else:
                bottom_info.set("分组节点：单击左侧三角展开/收起，双击叶子项直接选用。")

        def confirm(_event=None):
            idx = selected_template_index()
            if idx is None or not (0 <= idx < len(self.templates)):
                show_info("请选择模板", "请点击展开某个分类下的具体模板名称后再确定。", parent=dialog)
                return
            self.choose_template(idx)
            dialog.destroy()

        def on_double_click(event):
            item_id = tree.identify_row(event.y)
            if item_id.startswith("tpl_"):
                confirm()
            elif item_id:
                tree.item(item_id, open=not tree.item(item_id, "open"))

        tree.bind("<<TreeviewSelect>>", on_tree_select)
        tree.bind("<Double-1>", on_double_click)
        keyword_var.trace_add("write", lambda *_a: rebuild())
        rebuild()

        bar = tk.Frame(dialog, bg=DIALOG_BG)
        bar.pack(fill="x", padx=14, pady=(8, 12))
        Button(bar, text="全部展开", command=lambda: [tree.item(n, open=True) for g in tree.get_children()
                                                     for n in [g, *tree.get_children(g)]],
               kind="quiet", bg=DIALOG_BG, height=28).pack(side="left")
        Button(bar, text="取消", command=dialog.destroy, kind="quiet", bg=DIALOG_BG, height=30).pack(side="right", padx=(8, 0))
        Button(bar, text="使用此模板", command=confirm, kind="primary", bg=DIALOG_BG, height=30).pack(side="right")
        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)

    def preview_pdf_template(self):
        """预览 PDF 坐标模板效果（有记录时取第一条试填，否则显示无底章空白底版）与字段坐标表。"""
        import base64
        import tempfile
        import pymupdf as fitz
        from .pdf_template import render_pdf_receipt, render_pdf_statement, validate_pdf_record

        index = self.current_template()
        if index is None:
            show_info("未选择模板", "请先选择一个模板。", parent=self)
            return
        config, bg_path = self.templates[index]
        if not is_pdf_template(config):
            self.edit_template()
            return
        if not self.claim_dialog("pdf_tpl_preview", "PDF 模板预览"):
            return
        dialog = tk.Toplevel(self)
        self.track_dialog("pdf_tpl_preview", dialog)
        apply_window_theme(dialog)
        dialog.title(f"模板效果预览 — {config['name']}（无底章）")
        dialog.geometry("1080x780")
        dialog.minsize(920, 620)
        dialog.transient(self)

        pdf_bytes = None
        note_text = ""
        sample_values = {}
        try:
            with tempfile.TemporaryDirectory(prefix="pdf_tpl_prev_") as tmp:
                tmp_pdf = Path(tmp) / "preview.pdf"
                target_record = next((r for r in self.records if not r.skipped), None) if self.records else None
                if is_pdf_statement(config):
                    stmt_recs = []
                    for r in self.records or []:
                        if r.skipped:
                            continue
                        try:
                            assigned = self.config_for(r)
                            if assigned and assigned[0].get("name") == config.get("name"):
                                stmt_recs.append(r)
                        except Exception:
                            pass
                    if not stmt_recs and self.records:
                        stmt_recs = [r for r in self.records if not r.skipped]
                    if stmt_recs:
                        render_pdf_statement(stmt_recs, config, bg_path, self.common, tmp_pdf)
                        note_text = f"已用当前批次 {len(stmt_recs)} 条记录试填对账单首页预览（未带印章）；各页自动按每页 30 行分页。"
                    else:
                        from .pdf_template import _open_bg
                        bg_doc = _open_bg(bg_path)
                        bg_doc.save(str(tmp_pdf))
                        bg_doc.close()
                        note_text = "当前尚未导入记录，显示无底章空白底版与表头结构。导入流水数据后此处会显示试填效果。"
                elif target_record is not None:
                    _, sample_values, val_issues = validate_pdf_record(target_record, config, self.common)
                    if not val_issues:
                        render_pdf_receipt(target_record, config, bg_path, self.common, tmp_pdf)
                        note_text = f"已用第 1 条记录试填预览（未带印章）；目标位置以原稿坐标精确对齐。"
                    else:
                        from .pdf_template import _open_bg
                        bg_doc = _open_bg(bg_path)
                        bg_doc.save(str(tmp_pdf))
                        bg_doc.close()
                        note_text = f"首条记录暂不满足试填条件（{'；'.join(val_issues)}），显示无底章空白底版。"
                else:
                    from .pdf_template import _open_bg
                    bg_doc = _open_bg(bg_path)
                    bg_doc.save(str(tmp_pdf))
                    bg_doc.close()
                    note_text = "当前尚未导入记录，显示无底章空白底版与坐标位置。导入数据后此处会显示首条试填效果。"
                doc = fitz.open(tmp_pdf)
                try:
                    if is_pdf_statement(config):
                        pix = doc[0].get_pixmap(matrix=fitz.Matrix(1.0, 1.0),
                                               clip=fitz.Rect(10, 8, 585, 590), alpha=False)
                    else:
                        pix = doc[0].get_pixmap(matrix=fitz.Matrix(1.22, 1.22),
                                               clip=fitz.Rect(10, 8, 585, 295), alpha=False)
                    pdf_bytes = pix.tobytes("png")
                finally:
                    doc.close()
        except Exception as exc:
            dialog.destroy()
            show_error("预览失败", str(exc), parent=self)
            return

        tk.Label(dialog, text=note_text, bg=WINDOW_BG, fg=MUTED, font=(FONT_FAMILY, 9),
                 wraplength=1040, justify="left", anchor="w").pack(fill="x", padx=12, pady=(10, 4))
        body = tk.Frame(dialog, bg=WINDOW_BG)
        body.pack(fill="both", expand=True, padx=12, pady=(4, 8))
        # 先固定右侧坐标表宽度，避免左侧大图把坐标表挤出可视区域
        right = tk.Frame(body, bg=WINDOW_BG, width=316)
        right.pack(side="right", fill="y", padx=(10, 0))
        right.pack_propagate(False)
        left = tk.Frame(body, bg=PANEL_BG, highlightthickness=1, highlightbackground=BORDER)
        left.pack(side="left", fill="both", expand=True)
        photo = tk.PhotoImage(data=base64.b64encode(pdf_bytes).decode("ascii"))
        lbl = tk.Label(left, image=photo, bg=PANEL_BG)
        lbl.image = photo
        lbl.pack(padx=6, pady=6)
        tk.Label(right, text="模板字段与坐标（pt）", bg=WINDOW_BG, fg=TEXT_STRONG,
                 font=(FONT_FAMILY, 10, "bold"), anchor="w").pack(fill="x")
        cols = ("field", "pos", "value")
        ftree = ttk.Treeview(right, columns=cols, show="headings", height=24)
        ftree.heading("field", text="字段")
        ftree.heading("pos", text="X, Y")
        ftree.heading("value", text="试填值")
        ftree.column("field", width=76)
        ftree.column("pos", width=82)
        ftree.column("value", width=140)
        ftree.pack(fill="both", expand=True, pady=(4, 6))
        pdf_cfg = config["pdf"]
        if is_pdf_statement(config):
            for c_idx, col in enumerate(pdf_cfg["table"]["columns"]):
                ftree.insert("", "end", values=(col["key"], f"第{c_idx + 1}列", col.get("header", "")))
        else:
            for field, spec in pdf_cfg.get("positions", {}).items():
                ftree.insert("", "end", values=(field, f"{spec['x']:.1f}, {spec['y']:.1f}",
                                                 str(sample_values.get(field, "") or "")[:20]))
        bar = tk.Frame(dialog, bg=WINDOW_BG)
        bar.pack(fill="x", padx=12, pady=(0, 10))
        Button(bar, text="关闭", command=dialog.destroy, kind="quiet", bg=WINDOW_BG, height=30).pack(side="right")

        def go_mapping():
            dialog.destroy()
            self.mapping()

        Button(bar, text="调整字段对应…", command=go_mapping, kind="secondary", bg=WINDOW_BG, height=30).pack(side="right", padx=(0, 8))
        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)

    def choose_template(self, index):
        if not (0 <= index < len(self.templates)):
            return
        self.template_index = index
        self.status.set(f"输出模板已切换为：{self.templates[index][0]['name']}")
        self.refresh_empty_template_selector()
        self.refresh_records()

    def refresh_empty_template_selector(self):
        """空状态的输出模板下拉与当前模板保持同步，并标明是回单还是明细表。"""
        names = template_names(self.templates)
        self.empty_template_box["values"] = names
        index = self.current_template()
        self.empty_template.set(names[index] if index is not None and index < len(names) else "")
        hint = getattr(self, "empty_template_kind", None)
        if hint is not None and hasattr(hint, "set"):
            hint.set(template_kind_hint(self.templates, self.empty_template.get()))

    def on_empty_template_selected(self, _event=None):
        index = self.empty_template_box.current()
        if not (0 <= index < len(self.templates)):
            names = template_names(self.templates)
            name = self.empty_template.get()
            index = names.index(name) if name in names else -1
        if 0 <= index < len(self.templates):
            self.choose_template(index)
        hint = getattr(self, "empty_template_kind", None)
        if hint is not None and hasattr(hint, "set"):
            hint.set(template_kind_hint(self.templates, self.empty_template.get()))

    def unexported_record_count(self):
        auto_skipped = set()
        for record in self.records:
            config = self.config_for(record)
            if detail_total_record(record, config[0] if config else None, self.common):
                auto_skipped.add(record.id)
        return count_unexported_records(self.records, auto_skipped)

    def clear_batch(self):
        """清空当前批次记录，回到空状态；模板、本方信息与提取页保持不变。"""
        if not self.editable() or not self.records:
            return
        message = clear_batch_message(len(self.records), self.unexported_record_count())
        if not ask_yes_no("清空当前批次", message, parent=self, confirm_text="清空"):
            return
        self.reset_batch()

    def reset_batch(self):
        self.records.clear()
        if getattr(self, "record_templates", None) is not None:
            self.record_templates.clear()
        if getattr(self, "record_exported_tpl", None) is not None:
            self.record_exported_tpl.clear()
        self.imported = keep_page_imports(self.imported)
        self.session_path = None
        self.pending_only = False
        self.filter_button.set_text("只看待核对")
        editor = self.dialogs.get("record_edit")
        if editor is not None and editor.winfo_exists():
            editor.destroy()
        self.refresh_records()
        self.status.set("已清空当前批次，可重新导入客户 Excel。")

    def toggle_pending_filter(self):
        """只看待核对 / 查看全部；只影响屏幕显示，不改数据。"""
        self.pending_only = not self.pending_only
        self.filter_button.set_text("查看全部" if self.pending_only else "只看待核对")
        self.refresh_records()

    def _poll(self):
        try:
            while True:
                try:
                    kind, payload = self.events.get_nowait()
                except queue.Empty:
                    break
                if kind == "status":
                    self.status.set(payload)
                elif kind == "done":
                    self._end_job()
                    callback, result = payload
                    try:
                        callback(result)
                    except Exception as exc:
                        logging.exception("task callback failed")
                        show_error("操作失败", f"结果处理出现异常：{exc}", parent=self)
                elif kind == "error":
                    self._end_job()
                    self.status.set("操作失败，请检查提示后重试")
                    show_error("操作失败", payload, parent=self)
            self._check_job_watchdog()
        except Exception:
            # 任何单条消息处理异常都不能让 _poll 的 after 链断掉（否则后续 done/error 无人消费，
            # 界面会永久停在“正在停止当前任务”且取消无效）
            logging.exception("poll loop failed")
        finally:
            self.after(100, self._poll)

    def _check_job_watchdog(self):
        """看门狗：防止任务线程已退出但界面 busy 不复位，或取消请求卡在底层调用里永远停不下来。"""
        if not self.busy:
            self._cancel_requested_at = None
            self._dead_thread_ticks = 0
            return
        # 1) 取消超过 15 秒仍未结束：中断活跃 PDF 转换并强制恢复界面可操作
        requested_at = getattr(self, "_cancel_requested_at", None)
        if requested_at is not None and time.monotonic() - requested_at > 15.0:
            try:
                detail_batch.abort_active_converters()
            except Exception:
                logging.exception("abort active converters failed")
            self._cancel_requested_at = None
            self._end_job()
            self.status.set("取消超时，已强制停止任务等待；已处理完的文件会保留，可继续操作。")
            return
        # 2) 工作线程已退出、结果队列也为空，但界面仍是 busy（消息丢失或回调异常中断）：
        #    连续约 300ms 确认后自动恢复，杜绝假死
        thread = getattr(self, "_job_thread", None)
        if thread is not None and not thread.is_alive() and self.events.empty():
            self._dead_thread_ticks = getattr(self, "_dead_thread_ticks", 0) + 1
            if self._dead_thread_ticks >= 3:
                self._dead_thread_ticks = 0
                self._cancel_requested_at = None
                self._end_job()
                self.status.set("后台任务已结束，已恢复可操作状态（请核对输出目录中的文件）。")
        else:
            self._dead_thread_ticks = 0

    def _end_job(self):
        self.busy = False
        self.progress.stop()
        self.progress.pack_forget()
        self.status_dot.itemconfigure(self._status_dot_id, fill=WEAK, outline=WEAK)
        self._cancel_requested_at = None
        try:
            self.cancel_button.set_text("取消任务")
            self.cancel_button.pack_forget()
        except Exception:
            pass

    def run_job(self, work, callback):
        if self.busy:
            show_info("处理中", "请等待当前任务结束，完成后可继续修改。", parent=self)
            return
        self.busy = True
        self.cancel_event.clear()
        self._cancel_requested_at = None
        self._dead_thread_ticks = 0
        self.status_dot.itemconfigure(self._status_dot_id, fill=ACCENT, outline=ACCENT)
        self.progress.pack(side="right")
        self.progress.start()
        try:
            self.cancel_button.set_text("取消任务")
            self.cancel_button.pack(side="right", padx=(0, 8))
        except Exception:
            pass
        def worker():
            try:
                result = work(lambda msg: self.events.put(("status", msg)))
                self.events.put(("done", (callback, result)))
            except Exception as exc:
                self.events.put(("error", str(exc)))
        self._job_thread = threading.Thread(target=worker, daemon=True)
        self._job_thread.start()

    def cancel_job(self):
        if not self.busy:
            return
        self.cancel_event.set()
        if getattr(self, "_cancel_requested_at", None) is None:
            self._cancel_requested_at = time.monotonic()
        try:
            self.cancel_button.set_text("正在取消…")
        except Exception:
            pass
        self.status.set("正在取消：当前这一份处理完后立即停止剩余任务（长时间未响应将自动恢复）…")

    def editable(self):
        if self.busy:
            show_info("处理中", "当前任务完成后再修改，避免覆盖核对结果。", parent=self)
            return False
        return True

    def import_documents(self):
        if not self.editable():
            return
        kinds = [("PDF", "*.pdf")] if not self.ocr else [
            ("图片与 PDF", "*.jpg *.jpeg *.png *.bmp *.tif *.tiff *.pdf")]
        paths = filedialog.askopenfilenames(parent=self, title="选择资料", filetypes=kinds)
        paths = [Path(path).resolve() for path in paths if str(Path(path).resolve()) not in self.imported]
        if not paths:
            return
        def work(progress):
            pages, successes, errors = [], [], []
            for path in paths:
                try:
                    pages.extend(self.recognizer.pages(path, progress))
                    successes.append(str(path))
                except Exception as exc:
                    errors.append(f"{path.name}：{exc}")
            return pages, successes, errors
        def complete(result):
            pages, successes, errors = result
            self.pages.extend(pages)
            self.imported.update(successes)
            self.refresh_pages()
            self.status.set(f"导入成功 {len(successes)} 个文件、{len(pages)} 页；失败 {len(errors)} 个。")
            if errors:
                show_warning("导入失败项（可重新导入）", "\n".join(errors), parent=self)
        self.run_job(work, complete)

    def refresh_pages(self):
        self.page_tree.delete(*self.page_tree.get_children())
        for i, page in enumerate(self.pages):
            low = sum(t.confidence < .85 and not t.excluded for t in page.texts)
            self.page_tree.insert("", "end", iid=str(i), values=(Path(page.source).name, page.number, len(page.texts),
                                    f"{low} 处低置信度，需人工核对" if low else "请核对提取内容和来源位置"))

    def selected_pages(self):
        return [self.pages[int(index)] for index in self.page_tree.selection()]

    def edit_page(self):
        if not self.editable() or not self.selected_pages():
            return
        page = self.selected_pages()[0]
        key = f"page:{id(page)}"
        if not self.claim_dialog(key, "识别校正"):
            return
        self.track_dialog(key, PageEditor(self, page, self.refresh_pages))

    def split_page(self):
        if not self.editable() or not self.selected_pages():
            return
        page = self.selected_pages()[0]
        y = ask_integer("拆分单据", f"水平分界线 y（原图高 {page.height} 像素）：", initialvalue=page.height // 2,
                        minvalue=1, maxvalue=page.height - 1, parent=self)
        if y is None:
            return
        index = self.pages.index(page)
        outputs = []
        for top, bottom in ((0, y), (y, page.height)):
            part = deepcopy(page)
            part.height = bottom - top
            part.texts = [deepcopy(t) for t in page.texts if top <= (t.bbox[1] + t.bbox[3]) / 2 < bottom]
            for text in part.texts:
                text.bbox[1] -= top
                text.bbox[3] -= top
            for key in ("cells", "graphics"):
                setattr(part, key, [[b[0], max(b[1], top) - top, b[2], min(b[3], bottom) - top]
                                   for b in getattr(page, key) if b[1] >= top and b[3] <= bottom])
            original = page.crop or [0, 0, page.width, page.height]
            part.crop = [original[0], original[1] + top, original[2], original[1] + bottom]
            outputs.append(part)
        self.pages[index:index + 1] = outputs
        self.refresh_pages()

    def join_pages(self):
        if not self.editable():
            return
        pages = self.selected_pages()
        if len(pages) < 2:
            return
        if any(p.graphics for p in pages):
            show_info("跨页表格", "含图片区域的页面请先分别导出，避免丢失图片。纯表格页面可合并。", parent=self)
            return
        if not ask_yes_no("确认跨页合并", "按列表顺序纵向拼接到一张工作表，保留重复表头供人工校正。继续？", parent=self):
            return
        joined = deepcopy(pages[0])
        offset = pages[0].height
        for page in pages[1:]:
            for text in page.texts:
                text = deepcopy(text)
                text.bbox[1] += offset
                text.bbox[3] += offset
                joined.texts.append(text)
            joined.cells.extend([[b[0], b[1] + offset, b[2], b[3] + offset] for b in page.cells])
            offset += page.height
        joined.height = offset
        joined.width = max(p.width for p in pages)
        joined.source = pages[0].source
        joined.tables = []
        # Joined pages have multi-page provenance; original pages remain available for review.
        self.pages.append(joined)
        self.refresh_pages()
        self.status.set("跨页表格已追加，导出时请选择合并项；原始页保留供核对。")

    def export_direct(self):
        if not self.editable():
            return
        selected = self.selected_pages() or self.pages
        directory = filedialog.askdirectory(parent=self, title="输出目录（已有文件不会覆盖）")
        if not directory or not selected:
            return
        pages = deepcopy(selected)
        def work(progress):
            grouped = {}
            for page in pages:
                grouped.setdefault(page.source, []).append(page)
            success, errors = [], []
            for source, group in grouped.items():
                try:
                    progress(f"转换 {Path(source).name}")
                    success.append(export_pages(group, Path(directory), Path(source).stem))
                except Exception as exc:
                    errors.append(f"{Path(source).name}：{exc}")
            return success, errors
        def complete(result):
            success, errors = result
            self.status.set(f"直接转换成功 {len(success)}；失败 {len(errors)}。输出：{directory}")
            show_info("转换结果", self.status.get() + ("\n" + "\n".join(errors) if errors else ""), parent=self)
        self.run_job(work, complete)

    def pages_to_records(self):
        if not self.editable():
            return
        for page in self.selected_pages():
            self.records.append(page_record(page))
        self.refresh_records()
        self.switch_page("fill")

    def import_excel(self):
        if not self.editable():
            return
        path = filedialog.askopenfilename(parent=self, title="选择 Excel 数据源", filetypes=[("Excel", "*.xlsx *.xlsm")])
        if not path:
            return
        path = Path(path).resolve()
        try:
            metadata = inspect_excel(path)
        except Exception as exc:
            show_error("无法读取", str(exc), parent=self)
            return
        if not self.claim_dialog("import_preview", "导入客户明细"):
            return
        template_index = self.current_template()
        template_config = self.templates[template_index][0] if template_index is not None else {}
        template_key = template_import_key(template_config)
        import_defaults = template_config.get("import_defaults") if isinstance(template_config, dict) else None
        remembered = remembered_import_range(load_settings(), template_key)
        dialog = tk.Toplevel(self)
        self.track_dialog("import_preview", dialog)
        apply_window_theme(dialog)
        dialog.title("导入客户明细：核对表头和数据范围")
        dialog.geometry("1180x620")
        dialog.minsize(900, 480)
        ttk.Label(dialog, text="选择要导入的工作表", font=("Microsoft YaHei UI", 11, "bold")).pack(anchor="w", padx=14, pady=(12, 2))
        selected_sheet = tk.StringVar(value=next(iter(metadata)))
        combo = Combobox(dialog, textvariable=selected_sheet, values=list(metadata), state="readonly", width=30, bg=WINDOW_BG)
        combo.pack(anchor="w", padx=14, pady=(2, 8))
        ttk.Label(dialog, text="表格预览（仅展示前 8 条示例；点击导入后会读取下方范围内的全部数据）",
                  foreground=MUTED).pack(anchor="w", padx=14, pady=(2, 5))
        preview_frame = ttk.Frame(dialog)
        preview_frame.pack(fill="both", expand=True, padx=14)
        max_columns = max(info["columns"] for info in metadata.values())
        preview_columns = ("source_row", *(f"c{i}" for i in range(1, max_columns + 1)))
        preview = ttk.Treeview(preview_frame, columns=preview_columns, show="headings", height=9)
        preview.heading("source_row", text="原表行号")
        preview.column("source_row", width=65, minwidth=60, stretch=False, anchor="center")
        for i in range(1, max_columns + 1):
            key = f"c{i}"
            preview.heading(key, text=f"第{i}列")
            preview.column(key, width=135, minwidth=90, stretch=False)
        preview_y = ttk.Scrollbar(preview_frame, orient="vertical", command=preview.yview)
        preview_x = ttk.Scrollbar(dialog, orient="horizontal", command=preview.xview)
        preview.configure(yscrollcommand=preview_y.set, xscrollcommand=preview_x.set)
        preview.pack(side="left", fill="both", expand=True)
        preview_y.pack(side="right", fill="y")
        preview_x.pack(fill="x", padx=14)
        ttk.Label(dialog, text="确认数据范围", font=("Microsoft YaHei UI", 11, "bold")).pack(anchor="w", padx=14, pady=(10, 2))
        inputs = ttk.Frame(dialog, padding=(14, 4, 14, 12))
        inputs.pack(fill="x")
        duplicate_hint = tk.StringVar()
        ttk.Label(dialog, textvariable=duplicate_hint, foreground=WARNING_TEXT,
                  wraplength=1100, justify="left").pack(anchor="w", padx=14)
        range_hint = tk.StringVar()
        range_hint_label = tk.Label(dialog, textvariable=range_hint, bg=WINDOW_BG, fg=MUTED,
                                    wraplength=1140, justify="left", anchor="w")
        range_hint_label.pack(anchor="w", padx=14)
        append_hint = tk.StringVar(value=imported_batch_hint(len(self.records)))
        append_hint_label = tk.Label(dialog, textvariable=append_hint, bg=WINDOW_BG, fg=MUTED,
                                     wraplength=1140, justify="left", anchor="w")
        if append_hint.get():
            append_hint_label.pack(anchor="w", padx=14)
        header, start, end = tk.StringVar(value="1"), tk.StringVar(value="2"), tk.StringVar()
        summary = tk.StringVar()
        def refresh_preview(*args):
            info = metadata[selected_sheet.get()]
            preview.delete(*preview.get_children())
            header_row = int(header.get()) if header.get().isdigit() else 0
            headers = info["preview"][header_row - 1] if 0 < header_row <= len(info["preview"]) else []
            for column in range(1, max_columns + 1):
                name = headers[column - 1].strip() if column <= len(headers) else ""
                preview.heading(f"c{column}", text=name or f"第{column}列")
            candidate_set = set(info["candidate_rows"])
            first = int(start.get()) if start.get().isdigit() else 1
            sample_rows = [row_number for row_number in sorted(candidate_set)
                           if first <= row_number <= info["last_data_row"]][:8]
            for row_number in sample_rows:
                values = info["preview"][row_number - 1] if row_number <= len(info["preview"]) else []
                preview.insert("", "end", values=(row_number, *(values + [""] * (max_columns - len(values)))))
        def update_preview(*args):
            info = metadata[selected_sheet.get()]
            header_row, first_row, last_row, source = resolve_import_range(info, import_defaults, remembered)
            labels = {
                "remembered": "已预填该模板上次成功导入的参数",
                "defaults": "已按模板预置预填首次默认值",
                "guess": "已按表头预览自动猜测",
            }
            range_hint.set(f"{labels[source]}：表头第 {header_row} 行，数据第 {first_row}–{last_row} 行（仍可修改）。")
            header.set(str(header_row))
            start.set(str(first_row))
            end.set(str(last_row))
            refresh_preview()
            update_summary()
        combo.bind("<<ComboboxSelected>>", update_preview)
        def update_summary(*args):
            refresh_preview()
            try:
                same_file = any(key.startswith(f"{path}|") for key in self.imported)
                hint = imported_batch_hint(len(self.records), same_file)
                append_hint.set(hint)
                if hint and not append_hint_label.winfo_manager():
                    append_hint_label.pack(anchor="w", padx=14)
                elif not hint and append_hint_label.winfo_manager():
                    append_hint_label.pack_forget()
            except Exception:
                pass
            info = metadata[selected_sheet.get()]
            try:
                first, last = int(start.get()), int(end.get())
                if first < 1 or last < first:
                    raise ValueError
                total = sum(first <= row <= last for row in info["candidate_rows"])
                summary.set(f"预计导入 {total} 条（第 {first}–{last} 行；空行和只有说明文字的行不计入预估）")
                header_row = int(header.get()) if header.get().isdigit() else 0
                names = []
                if 0 < header_row <= len(info["preview"]):
                    names = [str(value).strip() for value in info["preview"][header_row - 1]
                             if str(value).strip()]
                repeated = sorted({name for name in names if names.count(name) > 1})
                if repeated:
                    duplicate_hint.set("表头存在重复列名：" + "、".join(repeated[:5])
                                       + "。导入时会自动编号为「列名 (2)」，请在字段对应里确认，或先修改表头再导入。")
                else:
                    duplicate_hint.set("")
            except ValueError:
                summary.set("请检查起始行和结束行，结束行必须大于或等于起始行。")
        for variable in (header, start, end):
            variable.trace_add("write", update_summary)
        ttk.Label(inputs, text="表头所在行").pack(side="left", padx=(0, 4))
        Entry(inputs, textvariable=header, width=7, bg=WINDOW_BG).pack(side="left", padx=(0, 12))
        ttk.Label(inputs, text="第一条数据行").pack(side="left", padx=(0, 4))
        Entry(inputs, textvariable=start, width=7, bg=WINDOW_BG).pack(side="left", padx=(0, 12))
        ttk.Label(inputs, text="最后一条数据行").pack(side="left", padx=(0, 4))
        Entry(inputs, textvariable=end, width=7, bg=WINDOW_BG).pack(side="left", padx=(0, 12))
        ttk.Label(inputs, textvariable=summary, foreground=ACCENT).pack(side="left", padx=8)
        def submit():
            try:
                params = selected_sheet.get(), int(header.get()), int(start.get()), int(end.get())
                if not summary.get().startswith("预计导入"):
                    raise ValueError("请先确认有效的数据范围")
                key = f"{path}|{params}"
                if key in self.imported:
                    raise ValueError("该文件和数据范围已经导入")
            except ValueError as exc:
                show_error("范围错误", str(exc), parent=dialog)
                return
            dialog.destroy()
            def complete(records):
                self.set_work_mode("receipt")
                self.records.extend(records)
                self.imported.add(key)
                if records and template_key:
                    try:
                        save_settings(remember_import_range(
                            load_settings(), template_key, params[1], params[2], params[3]))
                    except Exception:
                        logging.exception("failed to remember import range")
                self.refresh_records()
                index = self.current_template()
                confirmed = bool(index is not None
                                 and self.templates[index][0].get("mappings_confirmed"))
                base = imported_batch_status(len(records), len(self.records))
                if confirmed:
                    self.status.set(f"{base}，字段对应已就绪，可直接批量导出。")
                else:
                    self.status.set(f"{base}。请先点击“字段对应”，再逐条核对业务冲突。")
            def work(progress):
                progress("正在读取工作簿…")
                return read_excel(path, *params, progress=progress)
            self.run_job(work, complete)
        Button(inputs, text="导入预计条数", command=submit, kind="primary", bg=WINDOW_BG, height=30).pack(side="right")
        update_preview()

    def default_templates(self):
        if not self.editable():
            return
        directory = filedialog.askdirectory(parent=self, title="保存可复用回单模板")
        if directory:
            for direction in ("汇入", "汇出"):
                self._load_template(create_receipt_template(Path(directory), direction))
            self.refresh_templates()
            self.status.set("已建立汇入、汇出两个可编辑模板。请先完成字段对应，再填写公共信息和逐条核对。")

    def _load_template(self, path):
        path = Path(path).resolve()
        config, book_path = load_template(path)
        if path in self.template_paths:
            self.templates[self.template_paths.index(path)] = (config, book_path)
        else:
            self.template_paths.append(path)
            self.templates.append((config, book_path))

    def load_bundled_templates(self):
        from .runtime import resource_root
        directory = resource_root() / "templates"
        custom_directory = user_root() / "templates"
        portable = portable_templates_root()
        for path in sorted(directory.glob("*.json")):
            try:
                user_path = persist_bundled_template(path, custom_directory)
                self._load_template(user_path)
            except Exception as exc:
                show_error("随程序提供的模板不可用", f"{path.name}：{exc}", parent=self)
        # 程序目录旁的可编辑模板（用户可自行增删，不复制到账号目录）
        if portable.is_dir():
            for path in sorted(portable.rglob("*.json")):
                try:
                    self._load_template(path)
                except Exception as exc:
                    show_error("程序目录模板不可用", f"{path.name}：{exc}", parent=self)
        for path in sorted(custom_directory.rglob("*.json")):
            if path.is_relative_to(custom_directory / "bundled"):
                continue
            if portable.is_dir() and path.is_relative_to(portable):
                continue
            try:
                self._load_template(path)
            except Exception as exc:
                show_error("自定义模板不可用", f"{path.name}：{exc}", parent=self)
        self.refresh_templates()

    def template_import_root(self):
        """导入的模板优先落在程序目录旁的 templates，跟着软件文件夹一起拷走。
        该目录不可写时（例如装进 Program Files）退回本机账号目录，避免直接失败。"""
        portable = portable_templates_root()
        try:
            portable.mkdir(parents=True, exist_ok=True)
            probe = portable / ".write_probe"
            probe.write_text("", encoding="utf-8")
            probe.unlink()
            return portable, True
        except Exception:
            return user_root() / "templates", False

    def import_xlsx_template(self):
        if not self.editable():
            return
        source = filedialog.askopenfilename(parent=self, title="导入手工绘制的 XLSX 模板",
                                            filetypes=[("Excel 工作簿", "*.xlsx")])
        if not source:
            return
        try:
            root, portable = self.template_import_root()
            path = import_template(Path(source), root)
            self._load_template(path)
            self.refresh_templates()
            self.template_index = self.template_paths.index(path.resolve())
            self.mapping()
            where = (f"程序目录（{root}），跟着软件文件夹走" if portable
                     else f"本机目录（{root}），换机器或重装需手动复制")
            if self.templates[self.current_template()][0].get("fields"):
                self.status.set(f"模板已导入到{where}；确认字段对应后即可用于本批导出。")
            else:
                self.status.set(f"模板已导入到{where}；请在字段对应中逐项添加字段和目标单元格。")
        except Exception as exc:
            show_error("模板导入失败", str(exc), parent=self)

    def add_template(self):
        if not self.editable():
            return
        paths = filedialog.askopenfilenames(parent=self, title="加载模板配置（可多选汇入/汇出）", filetypes=[("模板配置", "*.json")])
        loaded = []
        for path in paths:
            try:
                loaded.append(self._persist_template(Path(path)))
            except Exception as exc:
                show_error("模板无效", f"{Path(path).name}：{exc}", parent=self)
        self.refresh_templates()
        if loaded:
            # 加载后直接切到新模板，避免用户以为没加载成功而导出成旧模板
            self.template_index = self.template_paths.index(loaded[-1])
            self.refresh_records()
        if loaded:
            self.sync_template_backup(quiet=True)

    def _persist_template(self, path: Path) -> Path:
        """把外部模板（json + 工作簿）复制进用户模板目录并载入，保证重启后仍在。"""
        path = path.resolve()
        config, book_path = load_template(path)
        templates_root = (user_root() / "templates").resolve()
        portable = portable_templates_root().resolve()
        if path.is_relative_to(templates_root) or (portable.is_dir() and path.is_relative_to(portable)):
            self._load_template(path)
            return path
        digest = hashlib.sha1(str(path).encode("utf-8")).hexdigest()[:8]
        safe = "".join(ch if ch.isalnum() or ch in "-_（）()" else "_" for ch in config["name"])[:40]
        folder = templates_root / f"{safe}_{digest}"
        folder.mkdir(parents=True, exist_ok=True)
        target_json = folder / "template.json"
        shutil.copy2(path, target_json)
        if config.get("workbook"):
            target_book = folder / book_path.name
            shutil.copy2(book_path, target_book)
            data = json.loads(target_json.read_text(encoding="utf-8"))
            data["workbook"] = book_path.name
            target_json.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        bg_rel = (config.get("pdf") or {}).get("background")
        if bg_rel:
            src_bg = (path.parent / bg_rel).resolve()
            if src_bg.is_file():
                dst_bg = folder / bg_rel
                dst_bg.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(src_bg, dst_bg)
        self._load_template(target_json)
        return target_json

    def _pattern_preview(self, pattern: str) -> str:
        if not self.records:
            return "（导入数据后这里显示真实文件名）"
        record = self.records[0]
        config, _ = self.config_for(record) or (None, None)
        direction, values = "", {}
        if config:
            try:
                direction, values, _ = validate_record(record, config, self.common)
            except Exception:
                pass
        return build_export_name(pattern, values, direction, record, 1, config or {}) + ".xlsx"

    def _insert_pattern(self, entry, variable, text: str):
        field = getattr(entry, "_field", None)
        try:
            position = field.index("insert") if field is not None else len(variable.get())
        except Exception:
            position = len(variable.get())
        current = variable.get()
        variable.set(current[:position] + text + current[position:])
        try:
            field.icursor(position + len(text))
            field.focus_set()
        except Exception:
            pass

    def edit_filename(self):
        if not self.editable():
            return
        if not self.claim_dialog("filename", "导出文件名规则"):
            return
        dialog = tk.Toplevel(self)
        self.track_dialog("filename", dialog)
        apply_window_theme(dialog)
        dialog.title("导出文件名规则")
        dialog.geometry("820x340")
        dialog.minsize(680, 320)
        dialog.configure(bg=DIALOG_BG)

        tk.Label(dialog, text="文件名由变量拼接，对所有模板生效；留空时使用默认规则。",
                 bg=DIALOG_BG, fg=MUTED, font=(FONT_FAMILY, 9)).pack(anchor="w", padx=16, pady=(14, 6))
        pattern_var = tk.StringVar(value=self.filename_pattern)
        entry = Entry(dialog, textvariable=pattern_var, width=96, bg=DIALOG_BG)
        entry.pack(fill="x", padx=16)

        chips = tk.Frame(dialog, bg=DIALOG_BG)
        chips.pack(fill="x", padx=16, pady=(10, 2))
        tk.Label(chips, text="插入变量：", bg=DIALOG_BG, fg=TEXT, font=(FONT_FAMILY, 9)).grid(
            row=0, column=0, rowspan=2, sticky="w", padx=(0, 6))
        for index, name in enumerate(FILENAME_FIELDS):
            Button(chips, text=name, kind="secondary", bg=DIALOG_BG, height=26,
                   command=lambda n=name: self._insert_pattern(entry, pattern_var, "{" + n + "}")
                   ).grid(row=index // 5, column=index % 5 + 1, sticky="w", padx=2, pady=2)

        tk.Label(dialog, text="序号可写成 {序号:03d} 补足三位；金额可写成 {金额:,.2f} 加千分位。",
                 bg=DIALOG_BG, fg=MUTED, font=(FONT_FAMILY, 8)).pack(anchor="w", padx=16, pady=(6, 0))

        preview_var = tk.StringVar()
        tk.Label(dialog, text="预览（第一条记录）：", bg=DIALOG_BG, fg=TEXT,
                 font=(FONT_FAMILY, 9)).pack(anchor="w", padx=16, pady=(12, 2))
        tk.Label(dialog, textvariable=preview_var, bg=DIALOG_BG, fg=ACCENT,
                 font=(FONT_FAMILY, 10)).pack(anchor="w", padx=16)

        def refresh_preview(*_args):
            preview_var.set(self._pattern_preview(pattern_var.get()))

        pattern_var.trace_add("write", refresh_preview)
        refresh_preview()

        actions = tk.Frame(dialog, bg=DIALOG_BG)
        actions.pack(side="bottom", fill="x", padx=16, pady=16)
        Button(actions, text="恢复默认", kind="quiet", bg=DIALOG_BG, height=30,
               command=lambda: pattern_var.set(DEFAULT_FILENAME_PATTERN)).pack(side="left")
        def save():
            value = pattern_var.get().strip() or DEFAULT_FILENAME_PATTERN
            self.filename_pattern = value
            settings = load_settings()
            settings["filename_pattern"] = value
            try:
                save_settings(settings)
            except Exception as exc:
                show_error("保存失败", str(exc), parent=dialog)
                return
            self.status.set(f"导出文件名规则已保存：{value}")
            dialog.destroy()
        Button(actions, text="保存", command=save, kind="primary", bg=DIALOG_BG, height=30).pack(side="right")
        Button(actions, text="取消", command=dialog.destroy, kind="secondary",
               bg=DIALOG_BG, height=30).pack(side="right", padx=(0, 8))

    def delete_template(self):
        if not self.editable():
            return
        index = self.current_template()
        if index is None:
            show_info("删除模板", "当前没有选中的模板。", parent=self)
            return
        config, path = self.templates[index]
        if not ask_yes_no("删除模板",
                          f"确定删除当前模板「{config['name']}」？\n\n{path}\n\n模板会移到回收目录，可手动恢复。",
                          parent=self):
            return
        resolved = path.resolve()
        templates_root = (user_root() / "templates").resolve()
        portable = portable_templates_root().resolve()
        if resolved.is_relative_to(templates_root / "bundled"):
            show_info("删除模板", "这是随程序提供的模板，不能删除。", parent=self)
            return
        del self.templates[index]
        del self.template_paths[index]
        # 不直接删除：移到回收目录，误删可恢复
        recycle = user_root() / "deleted_templates"
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        moved = None
        try:
            if resolved.is_relative_to(templates_root) or (portable.is_dir() and resolved.is_relative_to(portable)):
                folder = resolved.parent
                recycle.mkdir(parents=True, exist_ok=True)
                if folder.name in ("templates", "portable_templates"):
                    target = recycle / f"{resolved.stem}_{stamp}{resolved.suffix}"
                    shutil.move(str(resolved), str(target))
                else:
                    target = recycle / f"{folder.name}_{stamp}"
                    shutil.move(str(folder), str(target))
                moved = target
        except Exception as exc:
            show_error("删除模板", f"模板已从列表移除，但文件移动失败：{exc}", parent=self)
        self.refresh_templates()
        if moved:
            self.status.set(f"已删除模板：{config['name']}（备份在回收目录）")
            show_info("已删除模板", f"模板已移到：\n{moved}\n\n需要恢复时把文件夹移回原处即可。", parent=self)
        else:
            self.status.set(f"已删除模板：{config['name']}")

    def refresh_templates(self):
        old = self.template_index
        if self.templates:
            if old is None or old < 0:
                # 首次加载默认选第一个「回单」类模板，避免排在首位的缴费明细被误当回单默认输出
                old = next((i for i, (cfg, _p) in enumerate(self.templates)
                            if isinstance(cfg, dict) and cfg.get("kind") == "receipt"), 0)
            self.template_index = min(max(0, old), len(self.templates) - 1)
        else:
            self.template_index = -1
        self.refresh_empty_template_selector()
        self.refresh_batch_template_choices()
        self._refresh_work_company_values()
        self.refresh_records()

    def reload_templates(self):
        for path in list(self.template_paths):
            self._load_template(path)
        self.refresh_templates()
        self.sync_template_backup(quiet=True)

    def current_template(self):
        index = self.template_index
        return index if 0 <= index < len(self.templates) else None

    def edit_template(self):
        if not self.editable():
            return
        index = self.current_template()
        if index is not None:
            config, path = self.templates[index]
            if is_pdf_template(config):
                self.preview_pdf_template()
                return
            key = f"template:{self.template_paths[index]}"
            if not self.claim_dialog(key, "模板校正"):
                return
            page = Page.from_dict(config["source_page"]) if config.get("source_page") else None
            self.track_dialog(key, WorkbookEditor(self, path, self.template_paths[index], page,
                                                  self.reload_templates))

    def common_editor_keys(self):
        """本方信息对话框显示：固定 7 项 + 当前模板 fields / first_fields / tail_fields 涉及的公共字段。"""
        keys = ["本方户名", "本方账号", "本方开户行", "本方开户行号",
                "单位编号", "单位名称", "打印日期"]
        index = self.current_template()
        if index is not None:
            config = self.templates[index][0]
            for part in ("fields", "first_fields", "tail_fields"):
                for field in (config.get(part) or {}):
                    if field in self.common and field not in keys:
                        keys.append(field)
        return keys

    def edit_common(self):
        if not self.editable():
            return
        if not self.claim_dialog("common", "本批公共信息"):
            return
        dialog = tk.Toplevel(self)
        self.track_dialog("common", dialog)
        apply_window_theme(dialog)
        dialog.title("本批公共信息")
        dialog.configure(bg=DIALOG_BG)
        variables = {}
        for i, key in enumerate(self.common_editor_keys()):
            tk.Label(dialog, text=key, bg=DIALOG_BG, fg=TEXT, font=BODY_FONT).grid(row=i, column=0, padx=(16, 8), pady=8)
            variables[key] = tk.StringVar(value=self.common.get(key, ""))
            Entry(dialog, textvariable=variables[key], width=55, bg=DIALOG_BG).grid(row=i, column=1, padx=(0, 16))
        def save():
            updated = dict(self.common)
            updated.update({key: var.get() for key, var in variables.items()})
            self.common = updated
            for record in self.records:
                record.output = record.error = record.pdf_output = record.pdf_error = ""
            self.refresh_records()
            dialog.destroy()
        Button(dialog, text="用于本批", command=save, kind="primary", bg=DIALOG_BG, height=30).grid(
            row=len(variables), column=1, sticky="e", padx=(0, 16), pady=12)

    def bank_import_menu(self, anchor):
        MenuPopup.toggle(anchor, [
            menu_item("多选 Excel 文件批量导入…", lambda: self.import_bank_excel_batch("files")),
            menu_item("选择整个流水文件夹导入…", lambda: self.import_bank_excel_batch("folder")),
        ])

    def reset_export_flags(self):
        if not self.records:
            return
        for r in self.records:
            r.output = r.pdf_output = r.error = r.pdf_error = ""
        self.record_exported_tpl.clear()
        self.refresh_records()
        self.status.set("已重置本批导出标记（磁盘上已生成的文件不受影响），可直接重新导出。")

    def assign_records_template_dialog(self):
        """给选中记录或整批记录手动指定输出模板（优先于自动分流与当前模板）。"""
        if not self.templates:
            show_info("暂无模板", "尚未加载任何模板。", parent=self)
            return
        selected = self.selected_records()
        dialog = tk.Toplevel(self)
        self.track_dialog("assign_tpl", dialog)
        apply_window_theme(dialog)
        dialog.title("指定记录使用的输出模板")
        dialog.geometry("480x440")
        dialog.minsize(420, 380)
        dialog.transient(self)
        tk.Label(dialog, text=f"当前选中 {len(selected)} 条记录，整批共 {len(self.records)} 条。\n"
                            "手动指定的记录会优先使用指定模板；未指定且开启自动分流时按业务类型匹配。",
                 bg=DIALOG_BG, fg=MUTED, font=(FONT_FAMILY, 9), justify="left", anchor="w").pack(
            fill="x", padx=16, pady=(14, 8))
        names = [c["name"] for c, _ in self.templates]
        lb = tk.Listbox(dialog, activestyle="dotbox", exportselection=False, font=(FONT_FAMILY, 10))
        for n in names:
            lb.insert("end", n)
        lb.pack(fill="both", expand=True, padx=16, pady=(0, 10))
        cur_idx = self.current_template()
        if cur_idx is not None and 0 <= cur_idx < len(names):
            lb.selection_set(cur_idx)
            lb.see(cur_idx)

        def chosen_name():
            sel = lb.curselection()
            if not sel:
                show_info("请选择模板", "请先在列表中点击选择一个模板。", parent=dialog)
                return None
            return names[sel[0]]

        def apply_selected():
            name = chosen_name()
            if not name or not selected:
                return
            for r in selected:
                self.record_templates[r.id] = name
            self.refresh_records()
            self.status.set(f"已将 {len(selected)} 条记录指定为「{name}」。")
            dialog.destroy()

        def apply_all():
            name = chosen_name()
            if not name:
                return
            for r in self.records:
                self.record_templates[r.id] = name
            self.bank_auto_route.set(False)
            self.refresh_records()
            self.status.set(f"整批 {len(self.records)} 条记录已统一指定为「{name}」（已关闭自动分流）。")
            dialog.destroy()

        def clear_manual():
            if selected:
                for r in selected:
                    self.record_templates.pop(r.id, None)
            else:
                self.record_templates.clear()
            self.refresh_records()
            self.status.set("已清除手动指定的模板，恢复跟随当前模板 / 自动分流。")
            dialog.destroy()

        bar1 = tk.Frame(dialog, bg=DIALOG_BG)
        bar1.pack(fill="x", padx=16, pady=(0, 6))
        Button(bar1, text=f"应用到选中记录（{len(selected)} 条）", command=apply_selected,
               kind="primary", bg=DIALOG_BG, height=30).pack(side="left", padx=(0, 8))
        Button(bar1, text="应用到整批全部记录", command=apply_all,
               kind="secondary", bg=DIALOG_BG, height=30).pack(side="left")
        bar2 = tk.Frame(dialog, bg=DIALOG_BG)
        bar2.pack(fill="x", padx=16, pady=(0, 14))
        Button(bar2, text="清除手动指定（选中项/整批）", command=clear_manual,
               kind="quiet", bg=DIALOG_BG, height=28).pack(side="left")
        Button(bar2, text="关闭", command=dialog.destroy,
               kind="quiet", bg=DIALOG_BG, height=28).pack(side="right")
        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)

    def import_bank_excel_batch(self, mode="files"):
        """银行流水批量导入：支持多选 Excel 或整个文件夹，各文件按表头自动识别范围后合并进当前批次。"""
        if not self.editable():
            return
        if mode == "folder":
            folder = filedialog.askdirectory(parent=self, title="选择包含银行流水 Excel 的文件夹")
            if not folder:
                return
            root = Path(folder).resolve()
            paths = sorted(p for p in root.rglob("*")
                           if p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm")
                           and not p.name.startswith("~$") and not p.name.startswith("."))
            if not paths:
                show_info("未找到 Excel", f"文件夹 {root.name} 下没有找到 .xlsx / .xlsm 文件。", parent=self)
                return
        else:
            selected = filedialog.askopenfilenames(
                parent=self, title="选择一个或多个银行流水 Excel（可多选）",
                filetypes=[("Excel", "*.xlsx *.xlsm")])
            paths = sorted(Path(p).resolve() for p in selected)
            if not paths:
                return

        dialog = tk.Toplevel(self)
        dialog.title("批量导入银行流水")
        dialog.configure(bg=DIALOG_BG)
        dialog.resizable(False, False)
        dialog.transient(self)
        names_preview = "\n".join(f"  · {p.name}" for p in paths[:8])
        if len(paths) > 8:
            names_preview += f"\n  …… 其余 {len(paths) - 8} 个"
        tk.Label(dialog, text=f"共 {len(paths)} 个 Excel 文件，将合并导入当前批次：\n{names_preview}",
                 bg=DIALOG_BG, fg=TEXT, font=(FONT_FAMILY, 9), justify="left", anchor="w").pack(
            fill="x", padx=18, pady=(14, 10))
        opts = tk.Frame(dialog, bg=DIALOG_BG)
        opts.pack(fill="x", padx=18)
        tk.Label(opts, text="统一表头行：", bg=DIALOG_BG, fg=TEXT, font=(FONT_FAMILY, 9)).grid(
            row=0, column=0, sticky="w", pady=4)
        header_var = tk.StringVar(value="")
        Entry(opts, textvariable=header_var, width=10, bg=DIALOG_BG).grid(row=0, column=1, sticky="w", padx=(4, 8))
        tk.Label(opts, text="留空则每个文件自动识别表头行", bg=DIALOG_BG, fg=MUTED,
                 font=(FONT_FAMILY, 9)).grid(row=0, column=2, sticky="w")
        tk.Label(opts, text="统一数据首行：", bg=DIALOG_BG, fg=TEXT, font=(FONT_FAMILY, 9)).grid(
            row=1, column=0, sticky="w", pady=4)
        start_var = tk.StringVar(value="")
        Entry(opts, textvariable=start_var, width=10, bg=DIALOG_BG).grid(row=1, column=1, sticky="w", padx=(4, 8))
        tk.Label(opts, text="留空则按各文件表头自动推算", bg=DIALOG_BG, fg=MUTED,
                 font=(FONT_FAMILY, 9)).grid(row=1, column=2, sticky="w")
        route_var = tk.BooleanVar(value=True)
        tk.Checkbutton(dialog, text="导入后开启「按业务类型分流招行模板」并默认附带导出对账单",
                       variable=route_var, bg=DIALOG_BG, activebackground=DIALOG_BG,
                       fg=TEXT, selectcolor=PANEL_BG, font=(FONT_FAMILY, 9)).pack(anchor="w", padx=18, pady=(10, 4))

        chosen = []
        bar = tk.Frame(dialog, bg=DIALOG_BG)
        bar.pack(fill="x", padx=18, pady=(8, 14))

        def confirm():
            try:
                uh = int(header_var.get()) if header_var.get().strip() else None
                us = int(start_var.get()) if start_var.get().strip() else None
                if (uh is not None and uh < 1) or (us is not None and us < 1):
                    raise ValueError
            except ValueError:
                show_warning("行号无效", "表头行和数据首行需为正整数，或留空自动识别。", parent=dialog)
                return
            chosen.append((uh, us, route_var.get()))
            dialog.destroy()

        Button(bar, text="开始导入", command=confirm, kind="primary", bg=DIALOG_BG, height=30).pack(side="right", padx=(8, 0))
        Button(bar, text="取消", command=dialog.destroy, kind="quiet", bg=DIALOG_BG, height=30).pack(side="right")
        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)
        dialog.grab_set()
        self.wait_window(dialog)
        if not chosen:
            return
        user_h, user_s, do_route = chosen[0]
        already_keys = set(self.imported)
        cur_cfg = self.templates[self.current_template()][0] if self.current_template() is not None else {}
        template_key = template_import_key(cur_cfg)
        import_defaults = cur_cfg.get("import_defaults") if isinstance(cur_cfg, dict) else None
        remembered = remembered_import_range(load_settings(), template_key)

        def work(progress):
            return read_bank_excel_files(
                paths, user_header=user_h, user_first=user_s, already_keys=already_keys,
                import_defaults=import_defaults, remembered=remembered, progress=progress)

        def complete(result):
            all_recs, keys_to_add, stats, errors, dup_count = result
            self.records.extend(all_recs)
            self.imported.update(keys_to_add)
            if do_route:
                self.bank_auto_route.set(True)
                self.bank_with_statement.set(True)
                # 若当前落在非 PDF 模板（如社保明细），切到第一个 PDF 回单模板作为未匹配行的兜底
                cur_cfg = self.templates[self.current_template()][0] if self.current_template() is not None else {}
                if not (is_pdf_template(cur_cfg) and cur_cfg.get("kind") == "receipt"):
                    pdf_idx = next((i for i, (c, _p) in enumerate(self.templates)
                                    if is_pdf_template(c) and c.get("kind") == "receipt"), None)
                    if pdf_idx is not None:
                        self.template_index = pdf_idx
                        self.refresh_empty_template_selector()
            self.set_work_mode("receipt")
            self.refresh_records()
            summary_lines = [
                f"成功导入 {len(stats)} 个文件、共 {len(all_recs)} 条流水，合计批次现有 {len(self.records)} 条。",
                f"跳过重复导入 {dup_count} 个，读取失败 {len(errors)} 个。",
            ]
            if stats:
                summary_lines.append("\n各文件导入情况（前 8 个）：")
                summary_lines += [f"· {name}：{cnt} 条（{sh}，表头第{h}行，{s}-{e}行）"
                                  for name, cnt, sh, h, s, e in stats[:8]]
            if errors:
                summary_lines.append("\n以下文件读取失败：")
                summary_lines += [f"· {name}：{err}" for name, err in errors[:5]]
            summary_lines.append(
                "\n下一步：\n"
                "1. 若表格状态显示「待字段对应」，点「更多…→字段对应…」核对来源列并保存一次即可。\n"
                "2. 已开启按业务类型分流时，点左上角「模板：自动分流 + 可指定 ▾」或展开行可看到每笔实际用哪张模板。\n"
                "3. 点「批量导出…」即可按各业务模板分别生成回单 PDF；勾选「导出时附带对账单」时会在同一文件夹多产一份对账单 PDF。")
            self.status.set(f"批量导入完成：新增 {len(all_recs)} 条流水（来自 {len(stats)} 个文件），当前批次共 {len(self.records)} 条。")
            show_info("流水批量导入结果", "\n".join(summary_lines), parent=self)

        self.run_job(work, complete)

    def mapping(self):
        if not self.editable():
            return
        index = self.current_template()
        if index is None:
            show_info("字段对应", "请先建立或加载目标模板。", parent=self)
            return
        config = self.templates[index][0]
        is_detail = config.get("kind") == "detail"
        is_pdf = is_pdf_template(config)
        mapping_only = is_detail or is_pdf
        if not self.claim_dialog("mapping", "字段对应"):
            return
        dialog = tk.Toplevel(self)
        self.track_dialog("mapping", dialog)
        apply_window_theme(dialog)
        dialog.title(f"字段对应与填写位置 — {config['name']}（需明确确认）")
        dialog.geometry("1040x750")
        picker_row = tk.Frame(dialog, bg=HEADER_BG)
        picker_row.pack(fill="x")
        tk.Label(picker_row, text="模板", bg=HEADER_BG, fg=TEXT,
                 font=(FONT_FAMILY, 9)).pack(side="left", padx=(12, 6), pady=(10, 2))
        picker = Combobox(picker_row, values=[c["name"] for c, _ in self.templates],
                          state="readonly", width=46, bg=HEADER_BG)
        picker.pack(side="left", pady=(10, 2))
        picker.current(index)

        def switch_template(_event=None):
            chosen = picker.current()
            if chosen is None or chosen < 0 or chosen == index:
                return
            self.template_index = chosen
            self.refresh_records()
            dialog.destroy()
            self.mapping()

        picker.bind("<<ComboboxSelected>>", switch_template)

        if is_pdf:
            hint = ("PDF 原稿坐标模板：版式坐标已锁定为原稿位置。逐行选中字段，在下方「来源」选择或输入对应的源 Excel 列名；"
                    "也可填 公共:本方户名 或 固定:内容。留空来源的字段会自动尝试同名/常见别名源列或模板默认值。")
        elif is_detail:
            hint = "明细表模板：表格列出全部版式明细列，逐行选中后选择对应的来源 Excel 列。无表头列显示为「列N」，可直接在来源框输入或选择；保存后写回模板 JSON。"
        elif config.get("fields"):
            hint = "已按列名预填候选对应，请逐项核对后保存。可输入 公共:本方户名 或 固定:内容；编号不会自动互相替代。"
        else:
            hint = "这是普通手绘模板，未检测到占位符。请逐项填写业务字段和目标单元格/区域，再选择来源后保存。"
        band = tk.Frame(dialog, bg=HEADER_BG)
        band.pack(fill="x")
        tk.Label(band, text=hint, bg=HEADER_BG, fg=MUTED, font=(FONT_FAMILY, 9),
                 wraplength=980, justify="left", anchor="w").pack(fill="x", padx=12, pady=8)
        tk.Frame(band, bg=BORDER, height=1).pack(fill="x")
        tree = ttk.Treeview(dialog, columns=("field", "cell", "source", "required"), show="headings")
        if is_pdf:
            columns_spec = (("field", "模板字段", 180), ("cell", "版式位置", 150),
                            ("source", "来源 Excel 列 / 公共值 / 固定值（可直接输入）", 520), ("required", "必填", 70))
        elif is_detail:
            columns_spec = (("field", "明细列", 180), ("cell", "版式列", 120),
                            ("source", "来源 Excel 列（可直接输入列名）", 520), ("required", "必填", 70))
        else:
            columns_spec = (("field", "业务字段", 180), ("cell", "目标区域", 140),
                            ("source", "来源字段 / 公共值 / 固定值", 480), ("required", "必填", 70))
        for key, label, width in columns_spec:
            tree.heading(key, text=label)
            tree.column(key, width=width)
        tree.pack(fill="both", expand=True, padx=10, pady=(10, 0))
        if is_pdf:
            if is_pdf_statement(config):
                fields = {col["key"]: f"第{i + 1}列" for i, col in enumerate(config["pdf"]["table"]["columns"])}
            else:
                fields = {field: f"({spec['x']:.1f}, {spec['y']:.1f})"
                          for field, spec in config["pdf"].get("positions", {}).items()}
        elif is_detail:
            # 明细表的版式列由模板 detail.columns 决定，这里只调整每列取哪个源列。
            fields = {field: f"{col}列"
                      for col, field in (config.get("detail", {}).get("columns", {})).items()}
        else:
            fields = dict(config["fields"])
        mappings = dict(config.get("mappings", {}))
        required = set(config.get("required", []))
        sheet_names = []
        if not mapping_only:
            try:
                book = load_workbook(self.templates[index][1], read_only=True)
                try:
                    sheet_names = list(book.sheetnames)
                finally:
                    book.close()
            except Exception as exc:
                show_error("字段对应", f"无法读取模板工作表：{exc}", parent=dialog)
                dialog.destroy()
                return
        sheet_var = tk.StringVar(value=config.get("sheet", sheet_names[0] if sheet_names else ""))
        if config.get("kind") == "receipt" and not is_pdf:
            for field in ("对方户名", "对方账号", "对方开户行", "本方户名", "本方账号", "本方开户行", "转入金额", "转出金额", "回单类型"):
                fields.setdefault(field, "")
        sources = sorted({key for record in self.records for key in record.fields})
        candidates = ["", *sources, *("公共:" + key for key in self.common)]
        for field, source in suggest_field_mappings(fields, sources, self.common).items():
            mappings.setdefault(field, source)
        if is_pdf and not is_pdf_statement(config):
            positions = config["pdf"].get("positions", {})
            for field in fields:
                if not mappings.get(field):
                    src_default = positions.get(field, {}).get("source") or (
                        "交易日期" if field == "交易日期" else "")
                    if src_default:
                        mappings[field] = src_default
        controls = ttk.Frame(dialog, padding=10)
        controls.pack(fill="x")
        name_var, cell_var, source_var, required_var = tk.StringVar(), tk.StringVar(), tk.StringVar(), tk.BooleanVar()
        Button(controls, text="应用此行", command=lambda: apply(), kind="secondary", bg=WINDOW_BG,
               height=30).pack(side="right", padx=(6, 0))
        ttk.Checkbutton(controls, text="必填", variable=required_var).pack(side="right")
        if mapping_only:
            tip_text = ("先选中模板字段，再选择来源列" if is_pdf else "先选中明细列，再选择来源列")
            tk.Label(controls, text=tip_text, bg=WINDOW_BG, fg=MUTED,
                     font=(FONT_FAMILY, 9)).pack(side="left", padx=(0, 12))
        else:
            if len(sheet_names) > 1:
                ttk.Label(controls, text="目标工作表").pack(side="left")
                Combobox(controls, textvariable=sheet_var, values=sheet_names, state="readonly",
                         width=20, bg=WINDOW_BG).pack(side="left", padx=(4, 8))
            else:
                ttk.Label(controls, text="目标工作表").pack(side="left")
                tk.Label(controls, text=sheet_names[0] if sheet_names else "—", bg=PANEL_BG, fg=TEXT,
                         padx=8, pady=2, font=(FONT_FAMILY, 9)).pack(side="left", padx=(4, 4))
                tk.Label(controls, text="(模板仅此一个)", bg=WINDOW_BG, fg=MUTED,
                         font=(FONT_FAMILY, 8)).pack(side="left", padx=(0, 8))
            for label, var, width in (("业务字段", name_var, 12), ("目标区域", cell_var, 12)):
                ttk.Label(controls, text=label).pack(side="left")
                Entry(controls, textvariable=var, width=width, bg=WINDOW_BG).pack(side="left", padx=(4, 10))
        ttk.Label(controls, text="来源").pack(side="left")
        Combobox(controls, textvariable=source_var, values=candidates, state="normal", width=16,
                 bg=WINDOW_BG).pack(side="left", padx=4, fill="x", expand=True)
        def refresh():
            tree.delete(*tree.get_children())
            for field, region in fields.items():
                source = str(mappings.get(field, "")).replace("\n", " ")
                tree.insert("", "end", iid=field, values=(field, region, source, "是" if field in required else ""))
        def select(event=None):
            if tree.selection():
                field = tree.selection()[0]
                name_var.set(field)
                cell_var.set(fields[field])
                source_var.set(mappings.get(field, ""))
                required_var.set(field in required)
        tree.bind("<<TreeviewSelect>>", select)
        def apply():
            field = name_var.get().strip()
            if not field:
                return
            if not mapping_only:
                fields[field] = cell_var.get().strip()
            mappings[field] = source_var.get().strip()
            if required_var.get():
                required.add(field)
            else:
                required.discard(field)
            refresh()
        tk.Frame(dialog, bg=CARD_DIVIDER, height=1).pack(fill="x", pady=(4, 0))
        buttons = tk.Frame(dialog, bg=WINDOW_BG)
        buttons.pack(fill="x", padx=8, pady=8)
        def suggest():
            mappings.update(suggest_field_mappings(fields, sources, self.common))
            refresh()
        def delete():
            for field in tree.selection():
                fields.pop(field, None)
                mappings.pop(field, None)
                required.discard(field)
            refresh()
        def save():
            if is_pdf:
                missing = missing_required_mappings(required, mappings)
                if missing:
                    show_warning("字段对应未完成", "以下必需字段尚未指定来源：\n" + "、".join(missing) +
                                 "\n\n请在表格中选中该字段，选择或输入来源 Excel 列名后再保存。", parent=dialog)
                    return
                try:
                    updated = deepcopy(config)
                    updated["mappings"] = {key: value for key, value in mappings.items() if value}
                    updated["required"] = sorted(required)
                    updated["mappings_confirmed"] = True
                    temporary = self.template_paths[index].with_suffix(".validate.json")
                    try:
                        save_json(temporary, updated)
                        load_template(temporary)
                    finally:
                        temporary.unlink(missing_ok=True)
                    save_json(self.template_paths[index], updated)
                    self.reload_templates()
                    for record in self.records:
                        record.output = record.error = record.pdf_output = record.pdf_error = ""
                    dialog.destroy()
                    self.refresh_records()
                    self.status.set("字段对应已保存，已写回 PDF 模板配置。")
                except Exception as exc:
                    show_error("字段对应无效", str(exc), parent=dialog)
                return
            if is_detail:
                missing = missing_required_mappings(required, mappings)
                if missing:
                    show_warning("字段对应未完成", "以下必需明细列尚未指定来源：\n" + "、".join(missing) +
                                 "\n\n请在表格中选中该列，选择或输入来源 Excel 列名后再保存。", parent=dialog)
                    return
                try:
                    updated = detail_mapping_config(config, mappings, required)
                    temporary = self.template_paths[index].with_suffix(".validate.json")
                    try:
                        save_json(temporary, updated)
                        load_template(temporary)
                    finally:
                        temporary.unlink(missing_ok=True)
                    save_json(self.template_paths[index], updated)
                    self.reload_templates()
                    for record in self.records:
                        record.output = record.error = record.pdf_output = record.pdf_error = ""
                    dialog.destroy()
                    self.refresh_records()
                    self.status.set("字段对应已保存，已写回明细模板配置。")
                except Exception as exc:
                    show_error("字段对应无效", str(exc), parent=dialog)
                return
            configured_fields = {key: region for key, region in fields.items() if region}
            if not configured_fields:
                show_warning("字段对应未完成", "请至少添加一个业务字段，并填写目标单元格或区域，例如 B5 或 C8:D8。", parent=dialog)
                return
            if sheet_var.get().strip() not in sheet_names:
                show_warning("字段对应未完成", "请选择有效的目标工作表。", parent=dialog)
                return
            edited_config = {**config, "sheet": sheet_var.get().strip(), "fields": fields, "required": sorted(required)}
            missing = missing_template_mappings(edited_config, required, mappings)
            if missing:
                show_warning("字段对应未完成", "以下必需业务字段尚未指定来源：\n" + "、".join(missing) +
                             "\n\n请在表格中选择来源列，或填写公共值/固定值后再保存。", parent=dialog)
                return
            try:
                targets = related_receipt_template_indices(self.templates, index)
                updated_configs = []
                for target in targets:
                    updated = deepcopy(self.templates[target][0])
                    if target == index:
                        updated["fields"] = {key: region for key, region in fields.items() if region}
                        updated["required"] = sorted(required)
                    updated["mappings"] = {key: value for key, value in mappings.items() if value}
                    updated["mappings_confirmed"] = True
                    temporary = self.template_paths[target].with_suffix(".validate.json")
                    try:
                        save_json(temporary, updated)
                        load_template(temporary)
                    finally:
                        temporary.unlink(missing_ok=True)
                    updated_configs.append((target, updated))
                for target, updated in updated_configs:
                    save_json(self.template_paths[target], updated)
                self.reload_templates()
                for record in self.records:
                    record.output = record.error = record.pdf_output = record.pdf_error = ""
                dialog.destroy()
                self.refresh_records()
                if len(targets) == 2:
                    self.status.set("字段对应已保存，并同步到汇入、汇出模板。")
            except Exception as exc:
                show_error("字段对应无效", str(exc), parent=dialog)
        if not mapping_only:
            Button(buttons, text="填入同名候选（仍需核对）", command=suggest, kind="secondary", bg=WINDOW_BG, height=30).pack(side="left")
            Button(buttons, text="删除字段", command=delete, kind="secondary", bg=WINDOW_BG, height=30).pack(side="left", padx=8)
            Button(buttons, text="按列名重新匹配", command=suggest, kind="secondary", bg=WINDOW_BG, height=30).pack(side="left", padx=8)
        Button(buttons, text="确认对应并保存", command=save, kind="primary", bg=WINDOW_BG, height=30).pack(side="right")
        if not mapping_only:
            for field, source in suggest_field_mappings(fields, sources, self.common).items():
                mappings.setdefault(field, source)
        refresh()

    def config_for(self, record):
        # 1) 记录被手动指定了模板时优先（按模板名匹配，兼容内置模板复制目录）
        manual_name = getattr(self, "record_templates", {}).get(record.id, "")
        if manual_name:
            for cfg, path in self.templates:
                if cfg.get("name") == manual_name:
                    return cfg, path
        # 2) 开启「按业务类型自动分模板」时，仅对有把握的 PDF 回单按客户方案匹配（限定同公司防串用）
        auto_var = getattr(self, "bank_auto_route", None)
        if auto_var is not None and auto_var.get():
            company = ""
            wc_var = getattr(self, "work_company_var", None)
            if wc_var is not None:
                wcv = wc_var.get()
                if wcv and wcv not in ("自动识别", "社保缴费"):
                    company = wcv
            if not company:
                cur_idx = self.current_template()
                if cur_idx is not None:
                    cur_cfg = self.templates[cur_idx][0]
                    if is_pdf_template(cur_cfg) and cur_cfg.get("company"):
                        company = cur_cfg["company"]
            routed_name = bank_route_template_name(record, [t[0] for t in self.templates], company=company)
            if routed_name:
                for cfg, path in self.templates:
                    if cfg.get("name") == routed_name:
                        return cfg, path
        index = self.current_template()
        if index is None:
            return None
        config, path = self.templates[index]
        # 通用回单模板（direction 为空）按用户选择直接使用；
        # 只有模板本身限定了方向（内置汇入/汇出）时，才按记录方向择一。
        if config.get("kind") == "receipt" and config.get("direction"):
            direction, _, _ = direction_and_issues(record, config.get("mappings", {}), self.common)
            for candidate, candidate_path in self.templates:
                if candidate.get("kind") == "receipt" and candidate.get("direction") == direction:
                    return candidate, candidate_path
        return config, path

    def update_template_hint(self):
        """底栏只说这一批会用哪张模板；具体一笔用了哪张，在该行展开里看。"""
        index = self.current_template()
        picker_btn = getattr(self, "template_picker_button", None)
        if picker_btn is not None:
            try:
                if index is not None and 0 <= index < len(self.templates):
                    if self.bank_auto_route.get() and self.records:
                        picker_btn.set_text("模板：自动分流 + 可指定 ▾")
                    else:
                        cfg_name = self.templates[index][0]["name"]
                        short_name = cfg_name if len(cfg_name) <= 18 else cfg_name[:17] + "…"
                        picker_btn.set_text(f"模板：{short_name} ▾")
            except Exception:
                pass
        if not self.records:
            self.template_hint.set("")
            return
        if index is None:
            self.template_hint.set("输出模板：尚未选择")
            return
        config = self.templates[index][0]
        if is_pdf_template(config):
            if self.bank_auto_route.get():
                self.template_hint.set(f"输出模板：按业务类型自动分流（未匹配时兜底：{config['name']}）")
            else:
                self.template_hint.set(f"输出模板：{config['name']}（{template_category(config)}）")
        elif config.get("kind") != "receipt":
            self.template_hint.set(f"输出模板：{config['name']}")
        elif not config.get("mappings_confirmed"):
            self.template_hint.set("输出模板：请先完成字段对应")
        elif config.get("direction"):
            self.template_hint.set("输出模板：按收支方向自动匹配")
        else:
            self.template_hint.set(f"输出模板：{config['name']}（汇入汇出共用）")

    def update_batch_title(self):
        """批次标题显示当前批次名。右上角「工作进度」按钮不跟着变。"""
        self.batch_name.set(self.batch_title_text())

    def batch_title_text(self):
        """优先进度文件名，其次来源文件名，多来源显示「当前批次」。"""
        if self.session_path:
            return Path(self.session_path).stem
        sources: list[str] = []
        for record in self.records:
            for value in record.fields.values():
                source = (getattr(value, "source", "") or "").split("|")[0].strip()
                if source:
                    name = Path(source).stem
                    if name and name not in sources:
                        sources.append(name)
                    break
        if len(sources) == 1:
            return sources[0]
        if self.records:
            # 有记录就一定不是空表：手动新增或页面转来的记录没有来源文件名，
            # 这时回落到「当前批次」，不能退回空状态那句「开始填写回单」
            return "当前批次"
        return "回单批量导出"

    def refresh_records(self):
        self.update_template_hint()
        rows = []
        counts = {"待字段对应": 0, "待核对": 0, "可导出": 0, "已导出": 0, "已跳过": 0, "导出失败": 0}
        for i, record in enumerate(self.records, 1):
            config = self.config_for(record)
            direction, amount, issues = "", "", ["请配置目标模板"]
            mappings_ready = False
            if config:
                try:
                    mappings_ready = bool(config[0].get("mappings_confirmed"))
                    direction, values, issues = validate_record(record, config[0], self.common)
                    amount = str(values.get("金额", "") or "")
                except Exception as exc:
                    issues = [str(exc)]
            auto_skipped = detail_total_record(record, config[0] if config else None, self.common)
            out_ov = None
            if config and is_pdf_template(config[0]) and record.output:
                if self.record_exported_tpl.get(record.id) not in (None, "", config[0].get("name")):
                    out_ov = ""  # 上次是用另一张 PDF 模板导出的，切模板后重新视为可导出
            status, _tag = record_status(record, issues, mappings_ready, auto_skipped, output_override=out_ov)
            if status.startswith("待核对"):
                counts["待核对"] += 1
            else:
                counts[status] = counts.get(status, 0) + 1
            if self.pending_only and not status.startswith("待核对"):
                continue
            date_text, counterparty, direction_text, amount_text, summary = record_preview(
                record, direction, amount, issues)
            rows.append((record.id, {
                "idx": f"{i:02d}", "party": counterparty, "date": date_text,
                "direction": direction_text, "amount": amount_text, "summary": summary,
                "status": status,
            }, status_kind(status)))
        self.table.set_rows(rows)
        if self.pending_only and not rows:
            self.table_hint.configure(text="这批记录已没有待核对项，切到「查看全部」可看完整明细。")
            self.table_hint.place(relx=0.5, rely=0.56, anchor="center")
        else:
            self.table_hint.place_forget()
        self.batch_summary.set(f"{len(self.records)} 笔明细 · {counts['待核对']} 笔待核对")
        self.update_batch_title()
        self.apply_empty_state(not self.records)

    def apply_empty_state(self, empty):
        """空表只留标题、说明和两个入口；导入后才出现计数、筛选、表头与导出。"""
        if empty:
            self.batch_area.pack_forget()
            self.tools_row.pack_forget()
            self.card.pack_forget()
            self.table.set_empty(True)
            self.empty_state.place(relx=0.5, rely=0.44, anchor="center")
            return
        self.empty_state.place_forget()
        if not self.card.winfo_manager():
            self.card.pack(fill="both", expand=True, padx=16, pady=(0, 10))
        if not self.batch_area.winfo_manager():
            self.batch_area.pack(fill="x", padx=16, pady=(6, 8), before=self.card)
        if not self.tools_row.winfo_manager():
            self.tools_row.pack(fill="x", padx=16, pady=(0, 8), before=self.card)
        self.table.set_empty(False)

    def selected_records(self):
        ids = set(self.table.selected_ids())
        return [record for record in self.records if record.id in ids]

    def record_by_id(self, rid):
        return next((record for record in self.records if record.id == rid), None)

    def on_row_activate(self, rid):
        """点一行就在它下面展开来源核对，不修改任何记录。"""
        self.table.toggle_detail(rid)

    def record_state(self, record):
        """按当前模板算一次：(状态文字, 问题列表, 方向, 金额, 模板对)。"""
        config = self.config_for(record)
        direction, amount, issues = "", "", ["请配置目标模板"]
        mappings_ready = False
        if config:
            try:
                mappings_ready = bool(config[0].get("mappings_confirmed"))
                direction, values, issues = validate_record(record, config[0], self.common)
                amount = str(values.get("金额", "") or "")
            except Exception as exc:
                issues = [str(exc)]
        auto_skipped = detail_total_record(record, config[0] if config else None, self.common)
        out_ov = None
        if config and is_pdf_template(config[0]) and record.output:
            if self.record_exported_tpl.get(record.id) not in (None, "", config[0].get("name")):
                out_ov = ""
        status, _tag = record_status(record, issues, mappings_ready, auto_skipped, output_override=out_ov)
        return status, issues, direction, amount, config

    @staticmethod
    def format_source(source):
        """"路径 | 工作表!坐标" → "文件名 · 工作表!坐标"。"""
        if not source:
            return ""
        if "|" in source:
            path, cell = source.split("|", 1)
            return f"{Path(path.strip()).name} · {cell.strip()}"
        return source

    def evidence(self, record, config):
        """取真正参与方向判断的那个字段：(逻辑名, 源列, 来源, 原值)。"""
        cfg = config[0] if config else {}
        mapping = cfg.get("mappings", {})
        for logical in ("转入金额", "转出金额", "回单类型", "金额"):
            column = mapping.get(logical) or logical
            value = record.fields.get(column)
            if value is not None and (value.text or "").strip():
                return logical, column, self.format_source(value.source), value.text.strip()
        return "", "", "", ""

    def build_detail(self, rid, parent):
        """行内核对区：真实来源、原值、资金流向与实际模板，加上核对动作。"""
        record = self.record_by_id(rid)
        if record is None:
            return
        status, issues, direction, _amount, config = self.record_state(record)
        logical, column, source_ref, original = self.evidence(record, config)
        template_name = config[1].stem if config and config[1] else ""

        columns = tk.Frame(parent, bg=SELECT_BG)
        columns.pack(fill="x", anchor="w")
        # 左栏留给来源信息与按钮，右栏靠中间显示流向与待处理原因
        columns.columnconfigure(0, minsize=660)

        left = tk.Frame(columns, bg=SELECT_BG)
        left.grid(row=0, column=0, sticky="nw")
        tk.Label(left, text="来源核对", bg=SELECT_BG, fg=TEXT_STRONG,
                 font=(FONT_FAMILY, 11, "bold")).pack(anchor="w")
        tk.Label(left, text="来源单元格", bg=SELECT_BG, fg=MUTED,
                 font=(FONT_FAMILY, 9)).pack(anchor="w", pady=(7, 2))
        tk.Label(left, text=source_ref or "（无来源单元格，人工补充或固定值）", bg=SELECT_BG,
                 fg=TEXT, font=(FONT_FAMILY, 10), anchor="w", justify="left").pack(anchor="w")
        if original:
            shown = record.text(column) if column else original
            if shown and shown != original:
                tk.Label(left, text=f"原值  {original}　　修正值  {shown}", bg=SELECT_BG,
                         fg=MUTED, font=(FONT_FAMILY, 9)).pack(anchor="w", pady=(5, 0))
            else:
                tk.Label(left, text=f"原值  {original}", bg=SELECT_BG, fg=MUTED,
                         font=(FONT_FAMILY, 9)).pack(anchor="w", pady=(5, 0))

        right = tk.Frame(columns, bg=SELECT_BG)
        right.grid(row=0, column=1, sticky="nw", padx=(16, 1))
        tk.Label(right, text="源表 → 回单模板", bg=SELECT_BG, fg=MUTED,
                 font=(FONT_FAMILY, 9)).pack(anchor="w", pady=(2, 0))
        flow = f"{direction or '方向待确认'} → 回单 · {template_name or '未选择模板'}"
        tk.Label(right, text=flow, bg=SELECT_BG, fg=TEXT,
                 font=(FONT_FAMILY, 10)).pack(anchor="w", pady=(7, 2))

        # 核对动作紧跟来源信息，右栏只留流向与待处理原因
        actions = tk.Frame(left, bg=SELECT_BG)
        actions.pack(anchor="w", pady=(13, 0))
        if config is None or not config[0].get("mappings_confirmed"):
            Button(actions, text="字段对应…", command=self.mapping, kind="secondary",
                   bg=SELECT_BG, height=28).pack(side="left")
        elif direction:
            Button(actions, text=f"确认{direction}并继续",
                   command=lambda: self.confirm_inline(record, direction), kind="primary",
                   bg=SELECT_BG, height=28).pack(side="left")
        else:
            Button(actions, text="确认汇入", command=lambda: self.confirm_inline(record, "汇入"),
                   kind="secondary", bg=SELECT_BG, height=28).pack(side="left")
            Button(actions, text="确认汇出", command=lambda: self.confirm_inline(record, "汇出"),
                   kind="secondary", bg=SELECT_BG, height=28).pack(side="left", padx=(6, 0))
        Button(actions, text="完整核对…", command=self.edit_record, kind="quiet",
               bg=SELECT_BG, height=28).pack(side="left", padx=(8, 0))

        if issues and config is not None and config[0].get("mappings_confirmed"):
            names = [issue.split("：")[-1] if "：" in issue else issue for issue in issues[:3]]
            tk.Label(right, text=f"仍有 {len(issues)} 项待处理", bg=SELECT_BG, fg=WARNING_TEXT,
                     font=(FONT_FAMILY, 9)).pack(anchor="w", pady=(10, 2))
            tk.Label(right, text="、".join(names), bg=SELECT_BG, fg=WARNING_TEXT,
                     font=(FONT_FAMILY, 9)).pack(anchor="w")

    def apply_direction(self, record, direction):
        """把方向写到单条记录并清掉旧导出标记（导出结果与方向相关，必须重出）。"""
        record.direction, record.direction_confirmed = direction, True
        record.output = record.error = record.pdf_output = record.pdf_error = ""

    def confirm_inline(self, record, direction):
        """行内确认只作用于展开的这一笔，通过后自动跳到下一条待核对。"""
        if not self.editable():
            return
        self.apply_direction(record, direction)
        self.refresh_records()
        self.advance_to_next(record)

    def advance_to_next(self, current):
        """按原批次顺序找下一条待核对记录并展开它；到表尾只提示，不自动导出。"""
        try:
            start = self.records.index(current)
        except ValueError:
            return
        for candidate in self.records[start + 1:] + self.records[:start]:
            status, _issues, _direction, _amount, _config = self.record_state(candidate)
            if status.startswith("待核对"):
                self.table.select(candidate.id)
                self.table.toggle_detail(candidate.id)
                return
        self.status.set("当前没有待核对记录。")

    def edit_record(self):
        if not self.editable() or not self.selected_records():
            return
        records = self.records
        record_ids = [item.id for item in records]
        record_index = record_ids.index(self.selected_records()[0].id)
        if not self.claim_dialog("record_edit", "逐条核对"):
            return
        dialog = tk.Toplevel(self)
        self.track_dialog("record_edit", dialog)
        apply_window_theme(dialog)
        dialog.title("逐条核对：修改内容与原始 Excel 对照")
        width = min(1240, max(900, self.winfo_screenwidth() - 40))
        height = min(760, max(600, self.winfo_screenheight() - 60))
        dialog.geometry(f"{width}x{height}")
        dialog.minsize(min(900, width), min(600, height))
        position = ttk.Frame(dialog, padding=(10, 8, 10, 4))
        position.pack(fill="x")
        position_text = tk.StringVar()
        ttk.Label(position, textvariable=position_text, font=("Microsoft YaHei UI", 11, "bold")).pack(side="left")
        issue_text = tk.StringVar()
        ttk.Label(dialog, textvariable=issue_text, foreground=DANGER_TEXT, wraplength=1180,
                  justify="left").pack(anchor="w", fill="x", padx=12, pady=(0, 4))
        pane = ttk.Panedwindow(dialog, orient="horizontal")
        pane.pack(fill="both", expand=True, padx=10, pady=6)
        review_side = ttk.Frame(pane, padding=5)
        source_side = ttk.Frame(pane, padding=5)
        pane.add(review_side, weight=3)
        pane.add(source_side, weight=2)
        ttk.Label(review_side, text="核对字段（双击可修改）", font=("Microsoft YaHei UI", 10, "bold")).pack(anchor="w", pady=(0, 5))
        tree = ttk.Treeview(review_side, columns=("field", "original", "current", "state"), show="headings", selectmode="extended")
        for key, label, column_width in (("field", "模板字段", 125), ("original", "导入值", 180), ("current", "核对后内容", 190), ("state", "状态", 100)):
            tree.heading(key, text=label)
            tree.column(key, width=column_width, minwidth=75, stretch=key in ("original", "current"))
        tree.pack(fill="both", expand=True)
        ttk.Label(source_side, text="原始 Excel 当前行（只读）", font=("Microsoft YaHei UI", 10, "bold")).pack(anchor="w", pady=(0, 5))
        source_location = tk.StringVar()
        ttk.Label(source_side, textvariable=source_location, foreground=MUTED, wraplength=430).pack(anchor="w", pady=(0, 5))
        raw_tree = ttk.Treeview(source_side, columns=("field", "value"), show="headings")
        raw_tree.heading("field", text="原表列名")
        raw_tree.heading("value", text="原始单元格内容")
        raw_tree.column("field", width=135, minwidth=90, stretch=False)
        raw_tree.column("value", width=285, minwidth=140, stretch=True)
        raw_tree.pack(fill="both", expand=True)
        def refresh():
            record = records[record_index]
            tree.delete(*tree.get_children())
            for field in dict.fromkeys([*record.fields, *record.edits]):
                value = record.fields.get(field, Value())
                state = "人工修改" if field in record.edits else (
                    "空值已确认" if field in record.confirmed and not record.text(field).strip() else
                    "已核对" if field in record.confirmed else value.state)
                tree.insert("", "end", iid=field, values=(field, value.text, record.text(field),
                                                        state))
            raw_tree.delete(*raw_tree.get_children())
            for field, value in record.fields.items():
                raw_tree.insert("", "end", values=(field, value.text))
            source = next((value.source for value in record.fields.values() if value.source), "人工补充")
            source_location.set(source)
            position_text.set(f"第 {record_index + 1} / {len(records)} 条　·　{record_preview(record)[1]}")
            config = self.config_for(record)
            issue_text.set(review_issue_summary(record, config[0] if config else None, self.common))
            self.refresh_records()
        def edit():
            if tree.selection():
                record = records[record_index]
                field = tree.selection()[0]
                value = ask_text("人工修正", field, initialvalue=record.text(field), parent=dialog)
                if value is not None:
                    record.edit(field, value)
                    refresh()
        def confirm():
            record = records[record_index]
            fields = tree.selection()
            if any(record.fields.get(key, Value()).state in ("formula_missing", "error", "precision") for key in fields):
                show_info("请补充数据", "公式缓存缺失、错误或精度已丢失的值必须补充，不能仅点击确认。", parent=dialog)
                return
            record.confirmed.update(fields)
            record.output = record.error = record.pdf_output = record.pdf_error = ""
            refresh()
        def add():
            record = records[record_index]
            field = ask_text("补充字段", "字段名称：", parent=dialog)
            if field and field not in record.fields:
                record.fields[field] = Value("", "人工补充", "blank")
                refresh()
        def finish():
            record = records[record_index]
            config = self.config_for(record)
            if config and not config[0].get("mappings_confirmed"):
                self.status.set("逐条核对已保存；还需回主界面完成“字段对应”，外部状态才会从“待字段对应”变为“待核对”。")
            self.refresh_records()
            dialog.destroy()
        bar = ttk.Frame(dialog, padding=10)
        bar.pack(fill="x")
        def move(offset):
            nonlocal record_index
            record_index = max(0, min(len(records) - 1, record_index + offset))
            refresh()
        Button(bar, text="上一条", command=lambda: move(-1), kind="secondary", bg=WINDOW_BG, height=30).pack(side="left", padx=(0, 6))
        Button(bar, text="下一条", command=lambda: move(1), kind="secondary", bg=WINDOW_BG, height=30).pack(side="left", padx=(0, 6))
        for label, command in (("修改选中字段", edit), ("确认选中字段", confirm), ("补充字段", add)):
            Button(bar, text=label, command=command, kind="secondary", bg=WINDOW_BG, height=30).pack(side="left", padx=(0, 6))
        Button(bar, text="导出当前记录", command=lambda: self._export_records([records[record_index]]),
               kind="secondary", bg=WINDOW_BG, height=30).pack(side="left", padx=(0, 6))
        Button(bar, text="完成核对", command=finish, kind="primary", bg=WINDOW_BG, height=30).pack(side="right")
        tree.bind("<Double-1>", lambda event: edit())
        dialog.protocol("WM_DELETE_WINDOW", finish)
        refresh()

    def confirm_direction(self, direction):
        if self.editable():
            for record in self.selected_records():
                record.direction, record.direction_confirmed = direction, True
                record.output = record.error = record.pdf_output = record.pdf_error = ""
            self.refresh_records()

    def skip_records(self):
        if self.editable():
            for record in self.selected_records():
                record.skipped = not record.skipped
            self.refresh_records()

    def export_selected(self):
        if not self.editable():
            return
        selected = self.selected_records()
        if len(selected) != 1:
            show_info("单条导出", "请先在列表中选中一条记录。", parent=self)
            return
        self._export_records(selected)

    def export_batch(self, retry=False):
        self._export_records(None, retry)

    def export_pdf_selected(self):
        if not self.editable():
            return
        selected = self.selected_records()
        if len(selected) != 1:
            show_info("PDF 导出", "请先在列表中选中一条记录。", parent=self)
            return
        self._export_pdfs(selected)

    def export_pdf_batch(self, retry=False):
        self._export_pdfs(None, retry)

    def _ask_receipt_batch_folder(self, parent_dir, jobs, common, kind_label: str) -> Path | None:
        """回单导出前：自动推导单位简称/险种/月份范围，显示最终文件夹名并允许修改；确认后分配新目录。

        只创建新的批次文件夹（重名自动追加时间），不移动、不重命名任何已有历史文件。
        """
        unit_full = str(common.get("单位名称") or common.get("本方户名") or "").strip()
        unit_short = export_naming.short_unit_name(unit_full, "")
        ins_candidates = []
        months = []
        for _index, record, template in jobs:
            tpl_name = (template[0].get("name") or "") if template and template[0] else ""
            pair = export_naming.insurance_pair(tpl_name)
            if pair is None and hasattr(record, "text"):
                pair = export_naming.insurance_pair(record.text("摘要"))
            if pair:
                ins_candidates.append(pair)
            if hasattr(record, "fields"):
                for field_key, field_val in record.fields.items():
                    if any(word in field_key for word in ("所属期", "期间", "日期", "时间")):
                        raw = getattr(field_val, "text", None) or str(field_val or "")
                        month = export_naming.extract_month(raw) or export_naming.normalize_yyyymm(raw)
                        if month and len(month) == 6:
                            months.append(month)
        if common.get("缴费期间"):
            month = export_naming.extract_month(common["缴费期间"])
            if month:
                months.append(month)
        job_cfgs = [(t[0] or {}) for _i, _r, t in jobs if t]
        is_pure_statement = bool(job_cfgs) and all(c.get("kind") == "statement" for c in job_cfgs)
        is_pure_bank_pdf = bool(job_cfgs) and all(is_pdf_template(c) for c in job_cfgs)
        if ins_candidates:
            ins_full = ins_candidates[0][0]
        elif is_pure_statement:
            ins_full = "银行流水"
        elif is_pure_bank_pdf:
            ins_full = "银行回单"
        else:
            ins_full = "社保回单"
        months.sort()
        span_default = f"{months[0]}-{months[-1]}" if months else ""

        dialog = tk.Toplevel(self)
        dialog.title("导出前确认批次文件夹与 ZIP 名称")
        dialog.configure(bg=DIALOG_BG)
        dialog.resizable(False, False)
        dialog.transient(self)
        tk.Label(dialog, text="导出将自动新建以下批次文件夹，并在其同级生成同名 ZIP；单位简称等可直接修改。",
                 bg=DIALOG_BG, fg=MUTED, font=(FONT_FAMILY, 9), wraplength=560, justify="left").grid(
            row=0, column=0, columnspan=2, sticky="w", padx=18, pady=(14, 8))

        unit_var = tk.StringVar(value=unit_short)
        ins_var = tk.StringVar(value=ins_full)
        span_var = tk.StringVar(value=span_default)
        preview_var = tk.StringVar(value="")

        def computed_folder_name() -> str:
            span_text = span_var.get().strip()
            parts = span_text.split("-", 1)
            start = export_naming.extract_month(parts[0]) or (parts[0].strip() if parts[0].strip() else "YYYYMM")
            end = (export_naming.extract_month(parts[1]) if len(parts) > 1 else "") or start
            return export_naming.batch_folder_name(unit_var.get().strip() or "单位",
                                                   ins_var.get().strip() or "险种", start, end, kind_label)

        def refresh_preview(*_args):
            preview_var.set(computed_folder_name())

        type_label = "险种" if ins_candidates else ("业务类型" if is_pure_bank_pdf else "险种")
        for offset, (label, var) in enumerate((("单位简称", unit_var), (type_label, ins_var),
                                               ("月份范围", span_var)), start=1):
            tk.Label(dialog, text=label, bg=DIALOG_BG, fg=TEXT, font=(FONT_FAMILY, 10)).grid(
                row=offset, column=0, sticky="w", padx=(18, 10), pady=5)
            entry = Entry(dialog, textvariable=var, width=38, bg=DIALOG_BG)
            entry.grid(row=offset, column=1, sticky="ew", padx=(0, 18), pady=5)
            var.trace_add("write", refresh_preview)
        tk.Label(dialog, text="最终文件夹 / ZIP 名", bg=DIALOG_BG, fg=TEXT, font=(FONT_FAMILY, 10)).grid(
            row=4, column=0, sticky="nw", padx=(18, 10), pady=(8, 4))
        tk.Label(dialog, textvariable=preview_var, bg=DIALOG_BG, fg=ACCENT, font=(FONT_FAMILY, 10, "bold"),
                 wraplength=430, justify="left", anchor="w").grid(row=4, column=1, sticky="ew", padx=(0, 18), pady=(8, 4))
        refresh_preview()

        chosen: list[str] = []

        def confirm():
            folder_name = computed_folder_name()
            if not unit_var.get().strip():
                show_warning("请填写单位简称", "单位简称不能为空。", parent=dialog)
                return
            chosen.append(folder_name)
            dialog.destroy()

        bar = tk.Frame(dialog, bg=DIALOG_BG)
        bar.grid(row=5, column=0, columnspan=2, sticky="e", padx=18, pady=(10, 14))
        Button(bar, text="确定导出", command=confirm, kind="primary", bg=DIALOG_BG, height=30).pack(side="left", padx=(0, 8))
        Button(bar, text="取消", command=dialog.destroy, kind="quiet", bg=DIALOG_BG, height=30).pack(side="left")
        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)
        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        dialog.grab_set()
        self.wait_window(dialog)
        if not chosen:
            return None
        return export_naming.allocate_batch_dir(Path(parent_dir), chosen[0], with_zip=True)

    def _export_pdfs(self, selected=None, retry=False):
        if not self.editable() or not self.records:
            return
        source_records = selected if selected is not None else self.records
        jobs, skipped, blocked = [], 0, {}
        common = dict(self.common)
        manifest_snapshots = []
        for index, record in enumerate(source_records, 1):
            template = self.config_for(record)
            manifest_snapshots.append(manifest_record_snapshot(index, record, template, common))
            if record.skipped or record.pdf_output or (retry and not record.pdf_error):
                skipped += 1
                continue
            if not template:
                blocked[record.id] = "没有可用的输出模板"
            elif is_pdf_template(template[0]):
                # PDF 原稿坐标模板直接生成矢量 PDF，无需先导出 XLSX 或经过 WPS
                jobs.append((index, deepcopy(record), deepcopy(template)))
            elif not record.output or not Path(record.output).is_file():
                blocked[record.id] = "请先导出 XLSX，再转换 PDF"
            else:
                jobs.append((index, deepcopy(record), deepcopy(template)))
        if not jobs:
            show_warning("暂不能导出 PDF", "\n".join(dict.fromkeys(blocked.values())) or "没有待导出的记录。", parent=self)
            return
        directory = filedialog.askdirectory(parent=self, title="选择回单 PDF 保存位置（自动新建批次文件夹与同名 ZIP）")
        if not directory:
            return
        pure_stmt_pdf = bool(jobs) and all(t and is_pdf_statement(t[0]) for _i, _r, t in jobs)
        batch_dir = self._ask_receipt_batch_folder(directory, jobs, common, "对账单PDF" if pure_stmt_pdf else "回单PDF")
        if batch_dir is None:
            self.status.set("已取消导出（未确认文件夹命名）。")
            return
        batch_dir.mkdir(parents=True, exist_ok=True)
        from .pdf_export import convert_excel_to_pdf
        def work(progress):
            results = []
            cancelled = 0
            # PDF 对账单模板整批合并为一份多页 PDF
            stmt_jobs = [(i, r, t) for i, r, t in jobs if t and is_pdf_statement(t[0])]
            handled_ids = set()
            for _st, _records in (group_detail_jobs(stmt_jobs) if stmt_jobs else []):
                try:
                    _cfg, _bg = _st[0], _st[1]
                    stmt_pdf, _summary = export_pdf_statement(
                        _records, _cfg, _bg, batch_dir, common, stem=_cfg.get("name"))
                    for rec in _records:
                        results.append((rec.id, str(stmt_pdf), ""))
                        handled_ids.add(rec.id)
                except Exception as exc:
                    for rec in _records:
                        results.append((rec.id, "", str(exc)))
                        handled_ids.add(rec.id)
            for index, record, template in jobs:
                if record.id in handled_ids:
                    continue
                if self.cancel_event.is_set():
                    cancelled = len(jobs) - len(results)
                    break
                progress(f"转换第 {index} 条 PDF")
                destination = batch_dir / f"{index:03d}_{record.id[:8]}.pdf"
                try:
                    if template and is_pdf_template(template[0]):
                        pattern = self.filename_pattern
                        if pattern == DEFAULT_FILENAME_PATTERN:
                            pattern = "{模板名}_{序号:03d}"
                        output = export_record(record, template[0], template[1], batch_dir, common, index,
                                               pattern=pattern)
                    else:
                        output = convert_excel_to_pdf(record.output, destination)
                    results.append((record.id, str(output), ""))
                except Exception as exc:
                    results.append((record.id, "", str(exc)))
            result_by_id = {record_id: (output, error) for record_id, output, error in results}
            manifest_items = []
            for item in manifest_snapshots:
                record = item["record"]
                output, error = result_by_id.get(record.id, (record.pdf_output, record.pdf_error))
                status = "成功" if output and not error else "失败" if error else "待配置" if record.id in blocked else "已跳过"
                manifest_items.append({**item, "status": status,
                                       "reason": error or blocked.get(record.id, ""),
                                       "pdf_output": output, "pdf_status": status})
            try:
                manifest = str(build_batch_manifest(manifest_items, batch_dir))
            except Exception as exc:
                manifest = f"清单生成失败：{exc}"
            zip_path = str(export_naming.create_zip_archive(batch_dir))
            return results, manifest, cancelled, zip_path
        def complete(result):
            results, manifest, cancelled, zip_path = result
            by_id = {record.id: record for record in self.records}
            for record_id, output, error in results:
                by_id[record_id].pdf_output, by_id[record_id].pdf_error = output, error
            successful = sum(bool(output) for _, output, _ in results)
            failed = len(results) - successful
            tail = f"；已取消 {cancelled} 条未处理" if cancelled else ""
            self.status.set(f"PDF 成功 {successful}；失败 {failed}；待配置 {len(blocked)}；跳过 {skipped}{tail}。"
                            f"\n输出文件夹：{batch_dir}\n同名 ZIP：{Path(zip_path).name}")
            show_info("PDF 转换结果", self.status.get(), parent=self)
        self.run_job(work, complete)

    def _export_records(self, selected=None, retry=False):
        if not self.editable() or not self.records:
            return
        source_records = selected if selected is not None else self.records
        common = dict(self.common)
        jobs = []
        skipped = 0
        blocked = []
        auto_skipped = set()
        manifest_snapshots = []
        for index, record in enumerate(source_records, 1):
            template = self.config_for(record)
            manifest_snapshots.append(manifest_record_snapshot(index, record, template, common))
            if record.skipped or (retry and not record.error):
                skipped += 1
                continue
            if template and is_pdf_template(template[0]):
                # PDF 坐标模板换另一张模板重出（如先出对账单再出回单）时不被旧产出路径拦截
                last_tpl = self.record_exported_tpl.get(record.id)
                if record.output and (last_tpl is None or last_tpl == template[0].get("name")):
                    skipped += 1
                    continue
            elif record.output:
                skipped += 1
                continue
            if not template:
                blocked.append((record.id, "没有可用的输出模板"))
                continue
            if not template[0].get("mappings_confirmed"):
                blocked.append((record.id, "字段对应关系尚未确认，请先点击“字段对应”"))
                continue
            if detail_total_record(record, template[0], common):
                auto_skipped.add(record.id)
                skipped += 1
                continue
            jobs.append((index, deepcopy(record), deepcopy(template)))
        if blocked and not jobs:
            reasons = dict.fromkeys(reason for _, reason in blocked)
            message = "\n".join(f"{reason}（{sum(item_reason == reason for _, item_reason in blocked)} 条）" for reason in reasons)
            show_warning("暂不能导出", message + "\n\n请先完成字段对应或选择有效模板，再重新导出。", parent=self)
            self.status.set(f"导出已停止：{len(blocked)} 条记录存在配置问题，未生成失败文件。")
            return
        missing_common = missing_batch_common(
            [template[0].get("mappings", {}) for record in source_records
             if (template := self.config_for(record)) and template[0].get("mappings_confirmed")],
            common)
        if missing_common:
            show_warning("请填写本方公共信息", "本批还缺少：\n" + "、".join(missing_common) +
                         "\n\n点击“本方信息”补齐后再导出。", parent=self)
            self.status.set("导出已停止：本方公共信息不完整，未生成失败文件。")
            return
        directory = filedialog.askdirectory(
            parent=self, title="选择回单保存位置（自动在其下新建规范命名的批次文件夹与同名 ZIP）")
        if not directory:
            return
        pure_stmt_jobs = bool(jobs) and all(t and is_pdf_statement(t[0]) for _i, _r, t in jobs)
        batch_dir = self._ask_receipt_batch_folder(directory, jobs, common, "对账单" if pure_stmt_jobs else "回单")
        if batch_dir is None:
            self.status.set("已取消导出（未确认文件夹命名）。")
            return
        batch_dir.mkdir(parents=True, exist_ok=True)
        tpl_name_by_id = {r.id: t[0].get("name", "") for _i, r, t in jobs if t}
        # 同一数据源出回单时附带一份合并对账单（仅 PDF 回单批次且未整批本身就是对账单时）
        extra_stmt = None
        pdf_receipt_cfgs = [t[0] for _i, _r, t in jobs if t and is_pdf_template(t[0]) and t[0].get("kind") != "statement"]
        if pdf_receipt_cfgs and self.bank_with_statement.get() and not pure_stmt_jobs:
            comp = pdf_receipt_cfgs[0].get("company") or ""
            stmt_candidates = [(c, p) for c, p in self.templates
                               if is_pdf_statement(c) and (not comp or c.get("company") == comp)]
            if not stmt_candidates:
                stmt_candidates = [(c, p) for c, p in self.templates if is_pdf_statement(c)]
            if stmt_candidates:
                stmt_cfg, stmt_bg = stmt_candidates[0]
                stmt_recs = [deepcopy(r) for r in source_records if not r.skipped]
                if stmt_recs:
                    extra_stmt = (deepcopy(stmt_cfg), stmt_bg, stmt_recs)

        def work(progress):
            results = []
            result_by_id = {}
            cancelled = 0
            detail_jobs = [(i, r, t) for i, r, t in jobs if t and t[0].get("kind") == "detail"]
            detail_exports = []
            statement_jobs = [(i, r, t) for i, r, t in jobs if t and is_pdf_statement(t[0])]
            for _st_tpl, _st_records in (group_detail_jobs(statement_jobs) if statement_jobs else []):
                progress("导出银行对账单 PDF")
                _cfg, _bg = _st_tpl[0], _st_tpl[1]
                try:
                    month = ""
                    for r in _st_records:
                        if hasattr(r, "fields"):
                            for k, f in r.fields.items():
                                if any(w in k for w in ("日期", "时间")):
                                    month = export_naming.extract_month(str(getattr(f, "text", "") or "")) or (
                                        export_naming.normalize_yyyymm(str(getattr(f, "text", "") or "")))
                                    if month:
                                        break
                        if month:
                            break
                    stem = f"{_cfg.get('name', '账务明细清单')}_{month}" if month else _cfg.get("name", "账务明细清单")
                    stmt_pdf, summary = export_pdf_statement(_st_records, _cfg, _bg, batch_dir, common, stem=stem)
                    detail_exports.append({
                        "label": "对账单",
                        "template": _cfg.get("name", ""),
                        "template_path": str(_bg),
                        "xlsx": "", "pdf": str(stmt_pdf),
                        "status": "成功", "pdf_status": "成功", "pdf_error": "",
                        "records": len(_st_records), "rows": summary.get("rows", len(_st_records)),
                        "amount": "", "totals": {},
                    })
                    for record in _st_records:
                        result = (record.id, str(stmt_pdf), "", str(stmt_pdf), "")
                        results.append(result)
                        result_by_id[record.id] = result
                except Exception as exc:
                    detail_exports.append({
                        "label": "对账单",
                        "template": _cfg.get("name", ""),
                        "template_path": "",
                        "xlsx": "", "pdf": "", "status": "失败", "reason": str(exc),
                        "pdf_status": "失败", "pdf_error": str(exc),
                        "records": len(_st_records), "rows": 0,
                        "amount": "", "totals": {},
                    })
                    for record in _st_records:
                        result = (record.id, "", str(exc), "", "")
                        results.append(result)
                        result_by_id[record.id] = result
            if detail_jobs:
                # 明细表按模板分组：每组整批填一份 xlsx 工作簿，再经 pdf_export 整簿转 PDF。
                progress("导出明细表")
                from .detail_workbook import export_detail_workbook
                for detail_template, detail_records in group_detail_jobs(detail_jobs):
                    detail_config, detail_template_path = detail_template[0], detail_template[1]
                    try:
                        pair = export_naming.insurance_pair(detail_config.get("name", ""))
                        month = ""
                        for r in detail_records:
                            if not hasattr(r, "fields"):
                                continue
                            for k, f in r.fields.items():
                                if any(w in k for w in ("所属期", "期间", "日期", "时间")):
                                    raw_val = str(getattr(f, "text", "") or "")
                                    month = export_naming.extract_month(raw_val)
                                    if month:
                                        break
                            if month:
                                break
                        stem = export_naming.monthly_file_stem(pair[1], month) if (pair and month) else None
                        xlsx_path, pdf_path, summary = export_detail_workbook(
                            detail_records, detail_config, detail_template_path, batch_dir, common, stem=stem)
                        pdf_error = str(summary.get("pdf_error", ""))
                        detail_exports.append({
                            "template": detail_config.get("name", ""),
                            "template_path": str(detail_template_path),
                            "xlsx": str(xlsx_path), "pdf": str(pdf_path),
                            "status": "成功", "pdf_status": "成功" if pdf_path else "失败",
                            "pdf_error": pdf_error,
                            "records": len(detail_records), "rows": summary["rows"],
                            "amount": summary["amount"], "totals": summary["totals"],
                        })
                        for record in detail_records:
                            result = (record.id, str(xlsx_path), "", str(pdf_path), pdf_error)
                            results.append(result)
                            result_by_id[record.id] = result
                    except Exception as exc:
                        detail_exports.append({
                            "template": detail_config.get("name", ""),
                            "template_path": str(detail_template_path),
                            "xlsx": "", "pdf": "", "status": "失败", "reason": str(exc),
                            "pdf_status": "未导出", "pdf_error": "",
                            "records": len(detail_records), "rows": 0,
                            "amount": "", "totals": {},
                        })
                        for record in detail_records:
                            result = (record.id, "", str(exc), "", "")
                            results.append(result)
                            result_by_id[record.id] = result
            for index, record, template in jobs:
                if template and (template[0].get("kind") == "detail" or is_pdf_statement(template[0])):
                    continue
                if self.cancel_event.is_set():
                    cancelled = len(jobs) - len(results)
                    break
                progress(f"导出第 {index} 条")
                try:
                    if not template:
                        path = export_extracted(record, batch_dir, index)
                    else:
                        pattern = self.filename_pattern
                        if pattern == DEFAULT_FILENAME_PATTERN and is_pdf_template(template[0]):
                            pattern = "{模板名}_{序号:03d}"
                        path = export_record(record, template[0], template[1], batch_dir, common, index,
                                             pattern=pattern)
                    if template and is_pdf_template(template[0]):
                        result = (record.id, str(path), "", str(path), "")
                    else:
                        result = (record.id, str(path), "", "")
                except Exception as exc:
                    result = (record.id, "", str(exc), "")
                results.append(result)
                result_by_id[record.id] = result
            if extra_stmt is not None and not self.cancel_event.is_set():
                stmt_cfg, stmt_bg, stmt_recs = extra_stmt
                progress("附带导出对账单 PDF")
                try:
                    month = ""
                    for r in stmt_recs:
                        for k, f in r.fields.items():
                            if any(w in k for w in ("日期", "时间")):
                                raw = str(getattr(f, "text", "") or "")
                                month = export_naming.extract_month(raw) or export_naming.normalize_yyyymm(raw)
                                if month:
                                    break
                        if month:
                            break
                    stem = f"{stmt_cfg.get('name', '账务明细清单')}_{month}" if month else stmt_cfg.get("name", "账务明细清单")
                    stmt_pdf, summary = export_pdf_statement(stmt_recs, stmt_cfg, stmt_bg, batch_dir, common, stem=stem)
                    detail_exports.append({
                        "label": "附带对账单", "template": stmt_cfg.get("name", ""),
                        "template_path": str(stmt_bg), "xlsx": "", "pdf": str(stmt_pdf),
                        "status": "成功", "pdf_status": "成功", "pdf_error": "",
                        "records": len(stmt_recs), "rows": summary.get("rows", len(stmt_recs)),
                        "amount": "", "totals": {},
                    })
                except Exception as exc:
                    detail_exports.append({
                        "label": "附带对账单", "template": stmt_cfg.get("name", ""),
                        "template_path": "", "xlsx": "", "pdf": "", "status": "失败",
                        "reason": str(exc), "pdf_status": "失败", "pdf_error": str(exc),
                        "records": len(stmt_recs), "rows": 0, "amount": "", "totals": {},
                    })
            detail_ids = {record.id for _, record, _ in detail_jobs} | {record.id for _, record, _ in statement_jobs}
            manifest_items = []
            for item in manifest_snapshots:
                record = item["record"]
                if record.id in detail_ids:
                    continue
                if record.id in result_by_id:
                    _, output, error = result_by_id[record.id][:3]
                    state = "成功" if output else "失败"
                    reason = error
                elif record.id in dict(blocked):
                    state, reason, output = "待配置", dict(blocked)[record.id], ""
                elif record.skipped:
                    state, reason, output = "已跳过", "记录已标记跳过", ""
                elif record.id in auto_skipped:
                    state, reason, output = "已跳过", "明细表合计行，不计入明细", ""
                else:
                    state, reason, output = "已跳过", "已导出或本次重试未选择", record.output
                manifest_items.append({**item, "status": state, "reason": reason,
                                       "output": output,
                                       "pdf_status": "成功" if (result_by_id.get(record.id, ("", "", "", ""))[3] or record.pdf_output) else "失败" if record.pdf_error else "未导出",
                                       "pdf_output": result_by_id.get(record.id, ("", "", "", ""))[3] or record.pdf_output})
            try:
                manifest = str(build_batch_manifest(manifest_items, batch_dir,
                                                   detail_exports=detail_exports))
            except Exception as exc:
                manifest = f"清单生成失败：{exc}"
            zip_path = str(export_naming.create_zip_archive(batch_dir))
            return results, manifest, cancelled, detail_exports, zip_path
        def complete(result):
            results, manifest, cancelled, detail_exports, zip_path = result
            by_id = {record.id: record for record in self.records}
            for id_, output, error, *pdf in results:
                by_id[id_].output, by_id[id_].error = output, error
                if output and id_ in tpl_name_by_id:
                    self.record_exported_tpl[id_] = tpl_name_by_id[id_]
                if pdf and pdf[0]:
                    by_id[id_].pdf_output, by_id[id_].pdf_error = pdf[0], ""
                elif len(pdf) > 1 and pdf[1]:
                    by_id[id_].pdf_output, by_id[id_].pdf_error = "", pdf[1]
            successful = sum(bool(result[1]) for result in results)
            failed = len(results) - successful
            self.refresh_records()
            manifest_text = f"；批次清单：{manifest}" if not manifest.startswith("清单生成失败：") else f"；{manifest}"
            tail = f"；已取消 {cancelled} 条未处理" if cancelled else ""
            detail_pdf_failed = [entry for entry in detail_exports if entry.get("pdf_status") == "失败"]
            pdf_text = ""
            if detail_exports:
                pdf_text = f"；PDF 成功 {len(detail_exports) - len(detail_pdf_failed)}；PDF 失败 {len(detail_pdf_failed)}"
                if detail_pdf_failed:
                    pdf_text += "（" + "；".join(
                        f"{entry.get('template', '明细表')}：{entry.get('pdf_error', '')}"
                        for entry in detail_pdf_failed) + "）"
            self.status.set(f"导出成功 {successful}；失败 {failed}；待配置 {len(blocked)}；跳过 {skipped}{tail}{pdf_text}。"
                            f"\n输出文件夹：{batch_dir}{manifest_text}\n同名 ZIP：{Path(zip_path).name}")
            details = {}
            for _, _, error, *_ in results:
                if error:
                    details[error] = details.get(error, 0) + 1
            for entry in detail_pdf_failed:
                reason = f"PDF 转换：{entry.get('pdf_error', '')}"
                details[reason] = details.get(reason, 0) + 1
            details.update({reason: details.get(reason, 0) + sum(item_reason == reason for _, item_reason in blocked)
                            for reason in dict.fromkeys(reason for _, reason in blocked)})
            causes = "\n".join(f"{reason}（{count} 条）" for reason, count in list(details.items())[:5])
            message = self.status.get()
            if causes:
                message += "\n\n主要原因：\n" + causes
            message += "\n\n修正后可使用“导出选中”或重试失败项。"
            show_info("导出结果", message, parent=self)
        self.run_job(work, complete)

    def save_session(self):
        if not self.editable():
            return
        path = filedialog.asksaveasfilename(parent=self, title="保存本机工作进度（包含业务资料，请保存在公司授权目录）", defaultextension=".json", filetypes=[("工作进度", "*.json")])
        if path:
            try:
                save_json(Path(path), {"version": 1, "pages": [p.to_dict() for p in self.pages],
                                      "records": [record_dict(r) for r in self.records], "common": self.common,
                                      "templates": [str(p) for p in self.template_paths], "imported": sorted(self.imported)})
                self.session_path = Path(path)
                self.status.set("工作进度已保存，人工修正与原始值分别保留。")
            except Exception as exc:
                show_error("保存失败", str(exc), parent=self)

    def open_session(self):
        if not self.editable():
            return
        path = filedialog.askopenfilename(parent=self, title="打开工作进度", filetypes=[("工作进度", "*.json")])
        if not path:
            return
        if (self.records or self.pages) and not ask_yes_no("打开进度", "当前未保存的工作内容将被替换。继续？", parent=self):
            return
        try:
            data = json.loads(Path(path).read_text(encoding="utf-8"))
            if data.get("version") != 1:
                raise ValueError("工作进度版本不匹配")
            pages = [Page.from_dict(item) for item in data.get("pages", [])]
            records = [record_from_dict(item) for item in data.get("records", [])]
            # 单个模板文件被移动/删除时不应让整份进度打不开，跳过后逐个提示
            templates, missing = [], []
            for item in data.get("templates", []):
                try:
                    candidate = Path(item)
                    templates.append((candidate, load_template(candidate)))
                except Exception:
                    missing.append(Path(item).name)
            self.pages, self.records = pages, records
            self.record_templates.clear()
            self.record_exported_tpl.clear()
            self.common = {**self.common, **data.get("common", {})}
            self.imported = set(data.get("imported", []))
            self.template_paths = [item[0] for item in templates]
            self.templates = [item[1] for item in templates]
            self.refresh_templates()
            self.refresh_pages()
            if missing:
                self.status.set(f"已恢复进度；{len(missing)} 个模板文件缺失，已跳过")
                show_warning("部分模板未能加载",
                             "以下模板文件已被移动或删除，请重新「加载模板配置」：\n" + "\n".join(missing),
                             parent=self)
            else:
                self.status.set("已恢复进度；原资料路径需仍然可访问。")
        except Exception as exc:
            show_error("打开失败", str(exc), parent=self)

    def close(self):
        if self.busy:
            if not ask_yes_no("仍在处理",
                              "当前任务尚未完成。现在退出会中断处理：已经写出的文件可能不完整，"
                              "未处理的记录需要重新导出。\n\n建议等任务结束后再退出。确定现在退出？",
                              parent=self):
                return
        if (self.pages or self.records) and not ask_yes_no("退出", "退出前请保存需要保留的工作进度。现在退出？", parent=self):
            return
        self.save_stamp_settings()
        self.destroy()


def main():
    from .single_instance import acquire_single_instance
    if not acquire_single_instance():
        return
    enforce_offline()
    App().mainloop()
