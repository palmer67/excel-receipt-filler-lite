from __future__ import annotations

from copy import copy
from hashlib import sha256
import json
from pathlib import Path
import re
import shutil
import uuid
from xml.etree import ElementTree
from zipfile import ZipFile

from openpyxl import load_workbook


TOKEN = re.compile(r"^\{\{(.+?)\}\}$")
FIELD = re.compile(r"^\*?[^{}|:]+$")
FORMATTED = {"金额", "大写"}
SHAPE_TAGS = {
    "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}sp",
    "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}cxnSp",
}


def reject_unsupported_shapes(workbook_path: Path):
    """Prevent openpyxl from silently dropping DrawingML shapes and text boxes."""
    try:
        with ZipFile(workbook_path) as archive:
            drawing_files = [name for name in archive.namelist()
                             if name.startswith("xl/drawings/") and name.endswith(".xml")]
            for name in drawing_files:
                root = ElementTree.fromstring(archive.read(name))
                if any(root.find(f".//{tag}") is not None for tag in SHAPE_TAGS):
                    raise ValueError(
                        "模板含有 Excel 文本框或形状，当前工具无法保留这些绘图对象。"
                        "请将内容改为单元格文字，或移除文本框/形状后重新导入。"
                    )
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError(f"无法检查模板绘图对象：{exc}") from exc


def _parse_token(token: str, coordinate: str):
    body = token[2:-2].strip()
    if body.startswith("章:"):
        raise ValueError(f"{coordinate}：不支持印章占位符，PDF 由客户自行打印签字")
    if "|" in body:
        parts = [part.strip() for part in body.split("|")]
        if len(parts) != 2 or not parts[0] or parts[1] not in FORMATTED:
            raise ValueError(f"{coordinate}：未知占位符格式 {body}")
        return parts[0], parts[1]
    if not FIELD.fullmatch(body) or not body.lstrip("*").strip():
        raise ValueError(f"{coordinate}：未知占位符格式 {body}")
    return body.lstrip("*").strip(), "field"


def _anchor_cell(sheet, cell):
    for merged in sheet.merged_cells.ranges:
        if cell.coordinate in merged:
            return sheet.cell(merged.min_row, merged.min_col)
    return cell


def _safe_name(source: Path):
    name = re.sub(r"[^\w\-\u4e00-\u9fff]+", "_", source.stem).strip("_") or "自定义模板"
    return name[:50]


def import_template(source: Path, destination_root: Path):
    """Copy a hand-drawn workbook and generate its editable template configuration."""
    source = Path(source).resolve()
    destination_root = Path(destination_root)
    digest_before = sha256(source.read_bytes()).hexdigest()
    reject_unsupported_shapes(source)
    book = load_workbook(source)
    try:
        fields, required, transforms = {}, set(), {}
        anchors = {}
        target_sheets = set()
        placeholder_seen = False
        for sheet in book.worksheets:
            for row in sheet.iter_rows():
                for cell in row:
                    if not isinstance(cell.value, str) or "{{" not in cell.value and "}}" not in cell.value:
                        continue
                    placeholder_seen = True
                    match = TOKEN.fullmatch(cell.value.strip())
                    coordinate = f"{sheet.title}!{cell.coordinate}"
                    anchor = _anchor_cell(sheet, cell)
                    if not match:
                        raise ValueError(f"{coordinate}：占位符必须独占单元格，不能混合普通文字")
                    if cell.coordinate != anchor.coordinate:
                        raise ValueError(f"{coordinate}：合并区域占位符必须放在左上角 {anchor.coordinate}")
                    field, kind = _parse_token(match.group(), coordinate)
                    key = ("field", field)
                    if key in anchors:
                        raise ValueError(f"{coordinate}：字段“{field}”重复（首次位于 {anchors[key]}）")
                    anchors[key] = coordinate
                    fields[field] = anchor.coordinate
                    if kind in ("金额", "大写"):
                        transforms[field] = kind
                    target_sheets.add(sheet.title)
                    if match.group(1).strip().startswith("*"):
                        required.add(field)
                    anchor.value = None
        if fields and len(target_sheets) != 1:
            locations = "、".join(sorted(target_sheets))
            raise ValueError(f"字段占位符分布在多个工作表（{locations}），当前配置要求字段位于同一工作表")
        if fields:
            sheet = book[target_sheets.pop()]
        else:
            if placeholder_seen:
                raise ValueError("未找到可填充字段占位符")
            sheet = book.worksheets[0]

        destination_root.mkdir(parents=True, exist_ok=True)
        folder = destination_root / f"{_safe_name(source)}_{uuid.uuid4().hex[:8]}"
        folder.mkdir()
        workbook_name = f"{_safe_name(source)}.xlsx"
        workbook_path = folder / workbook_name
        config_path = folder / "template.json"
        try:
            book.save(workbook_path)
            config = {
                "name": source.stem,
                "kind": "custom",
                "workbook": workbook_name,
                "sheet": sheet.title,
                "required": sorted(required),
                "fields": fields,
                "transforms": transforms,
                "mappings": {},
                "mappings_confirmed": False,
            }
            config_path.write_text(json.dumps(config, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception:
            shutil.rmtree(folder, ignore_errors=True)
            raise
    finally:
        book.close()
    if sha256(source.read_bytes()).hexdigest() != digest_before:
        raise RuntimeError("导入过程中源模板发生变化")
    return config_path
