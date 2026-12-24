from __future__ import annotations

from decimal import Decimal
from pathlib import Path
import json
import sys
from zipfile import ZipFile, ZIP_DEFLATED

import pytest
from openpyxl import Workbook, load_workbook
from PIL import Image, ImageDraw

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from excel_entry.domain import Record, Value, direction_and_issues, money, record_dict, record_from_dict, uppercase_money
from excel_entry.excel_input import inspect_excel, read_excel
from excel_entry.recognition import Page, TextBox, page_record
from excel_entry.workbooks import create_receipt_template, export_pages, export_record, load_template, validate_record


@pytest.mark.parametrize("value,expected", [
    ("0", "零元整"), ("0.01", "零元壹分"), ("0.10", "零元壹角"), ("1.01", "壹元零壹分"),
    ("1001.11", "壹仟零壹元壹角壹分"), ("10000", "壹万元整"),
    ("100000001", "壹亿零壹元整"), ("100010001", "壹亿零壹万零壹元整"),
    ("100100000", "壹亿零壹拾万元整"), ("1000000000000", "壹万亿元整"),
    ("999999999999.99", "玖仟玖佰玖拾玖亿玖仟玖佰玖拾玖万玖仟玖佰玖拾玖元玖角玖分"),
])
def test_money_uppercase_boundaries(value, expected):
    assert uppercase_money(Decimal(value)) == expected


@pytest.mark.parametrize("text", ["-1", "NaN", "Infinity", "1.001", "=1+1"])
def test_invalid_money(text):
    with pytest.raises(ValueError):
        money(text)


def sample_record(direction="汇入"):
    values = {"对方单位": "合成测试公司", "对方账号": "001234567890123456789", "对方行名": "测试银行",
              "转入金额": "10.01" if direction == "汇入" else "0", "转出金额": "0" if direction == "汇入" else "10.01",
              "交易时间": "2026-07-01 12:34", "回单类型": direction, "摘要": "=1+1"}
    return Record({key: Value(value, "合成资料!A5") for key, value in values.items()})


def test_record_preview_uses_transaction_fields_and_short_status():
    from excel_entry.app import record_preview, record_status

    record = sample_record("汇出")
    preview = record_preview(record)
    assert preview == ("2026-07-01 12:34", "合成测试公司", "汇出", "10.01", "=1+1")
    assert record_status(record, ["缺少对方账号", "金额方向冲突"], True) == ("待核对 · 2 项", "problem")
    assert record_status(record, [], False) == ("待字段对应", "problem")
    record.output = "D:/result.xlsx"
    assert record_status(record, [], True) == ("已导出", "success")


def test_review_summary_keeps_missing_public_fields_visible(tmp_path):
    from excel_entry.app import review_issue_summary

    config, _ = configured_template(tmp_path)
    record = sample_record()

    summary = review_issue_summary(record, config, {"本方户名": "", "本方账号": "", "本方开户行": ""})
    assert summary.startswith("仍有 3 项待处理：")
    assert summary.count("缺少必填字段") == 3
    assert review_issue_summary(record, config, COMMON) == "当前记录已满足导出条件。"


def test_unconfirmed_mapping_does_not_expand_into_false_record_issues(tmp_path):
    from excel_entry.app import review_issue_summary

    config, _ = configured_template(tmp_path)
    config["mappings_confirmed"] = False
    config["mappings"] = {}
    record = sample_record()
    _, values, issues = validate_record(record, config, COMMON)

    assert values == {}
    assert issues == ["模板字段对应尚未确认：请先点击主界面的“字段对应”并确认保存"]
    assert "逐条核对不能代替这一步" in review_issue_summary(record, config, COMMON)


def test_receipt_mapping_suggestions_cover_customer_excel_headers():
    from excel_entry.app import missing_receipt_mappings, suggest_field_mappings

    sources = {"交易时间", "对方单位", "对方账号", "对方行名", "转入金额", "转出金额", "回单类型", "摘要", "用途"}
    fields = {"对方户名", "对方账号", "对方开户行", "本方户名", "本方账号", "本方开户行",
              "转入金额", "转出金额", "时间戳", "摘要", "用途"}
    mappings = suggest_field_mappings(fields, sources, {"本方户名", "本方账号", "本方开户行"})

    assert mappings["对方户名"] == "对方单位"
    assert mappings["对方开户行"] == "对方行名"
    assert mappings["时间戳"] == "交易时间"
    assert mappings["本方账号"] == "公共:本方账号"
    assert missing_receipt_mappings({}) == ["对方户名", "对方账号", "对方开户行", "本方户名", "本方账号",
                                          "本方开户行", "转入金额", "转出金额", "时间戳"]
    assert not missing_receipt_mappings(mappings)

    standard_sources = {"时间戳", "对方户名", "对方账号", "对方开户行", "转入金额", "转出金额", "回单类型"}
    standard = suggest_field_mappings(fields, standard_sources, {"本方户名", "本方账号", "本方开户行"})
    assert standard["对方户名"] == "对方户名"
    assert standard["对方开户行"] == "对方开户行"
    assert standard["时间戳"] == "时间戳"


def test_mapping_requirements_follow_template_kind_and_current_required_set():
    from excel_entry.app import missing_template_mappings

    custom = {"kind": "custom"}
    assert missing_template_mappings(custom, {"客户名称"}, {}) == ["客户名称"]
    assert missing_template_mappings(custom, set(), {}) == []
    assert missing_template_mappings(custom, {"客户名称"}, {"客户名称": "客戶列"}) == []
    assert missing_template_mappings({"kind": "receipt"}, set(), {}) == [
        "对方户名", "对方账号", "对方开户行", "本方户名", "本方账号", "本方开户行",
        "转入金额", "转出金额", "时间戳",
    ]


def test_build_version_metadata_falls_back_to_development_and_reports_release(tmp_path, monkeypatch):
    from excel_entry import __version__, version

    monkeypatch.setattr(version, "resource_root", lambda: tmp_path)
    assert version.app_version() == __version__
    assert version.build_label() == "开发版"
    (tmp_path / "build-info.json").write_text('{"built_at":"2026-11-17T16:20:00+08:00"}', encoding="utf-8")
    assert version.build_label() == "正式版"


def make_placeholder_template(path, multi_sheet=False):
    from openpyxl.styles import PatternFill

    book = Workbook()
    sheet = book.active
    sheet.title = "回执"
    sheet.merge_cells("A1:B1")
    sheet["A1"] = "{{*客户名称}}"
    sheet["C1"] = "{{金额|金额}}"
    sheet["D1"] = "{{金额大写|大写}}"
    sheet["E1"] = "客户打印后签字盖章"
    sheet["A1"].fill = PatternFill("solid", fgColor="DDEEFF")
    sheet.print_area = "A1:E5"
    if multi_sheet:
        book.create_sheet("说明")["A1"] = "保留的说明"
    book.save(path)
    book.close()


def test_import_template_copies_workbook_and_builds_config(tmp_path):
    from hashlib import sha256
    from excel_entry.template_import import import_template

    source = tmp_path / "手工模板.xlsx"
    make_placeholder_template(source, multi_sheet=True)
    before = sha256(source.read_bytes()).hexdigest()
    config_path = import_template(source, tmp_path / "user_templates")
    config = json.loads(config_path.read_text(encoding="utf-8"))
    copied = config_path.parent / config["workbook"]
    book = load_workbook(copied)

    assert sha256(source.read_bytes()).hexdigest() == before
    assert config["required"] == ["客户名称"]
    assert config["fields"] == {"客户名称": "A1", "金额": "C1", "金额大写": "D1"}
    assert config["transforms"] == {"金额": "金额", "金额大写": "大写"}
    assert book.sheetnames == ["回执", "说明"]
    assert book["回执"]["A1"].value is None
    assert book["回执"]["A1"].fill.fgColor.rgb.endswith("DDEEFF")
    assert "A1:B1" in {str(item) for item in book["回执"].merged_cells.ranges}
    assert book["回执"].print_area == "'回执'!$A$1:$E$5"
    assert book["说明"]["A1"].value == "保留的说明"
    book.close()


def test_import_plain_template_without_placeholders_keeps_layout(tmp_path):
    from hashlib import sha256
    from excel_entry.template_import import import_template

    source = tmp_path / "普通手绘模板.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "回单"
    sheet["A1"] = "客户回单"
    sheet["B5"] = "这里填写客户名称"
    sheet["C5"] = "这里填写金额"
    book.create_sheet("说明")["A1"] = "保留说明页"
    book.save(source)
    book.close()
    before = sha256(source.read_bytes()).hexdigest()

    config_path = import_template(source, tmp_path / "user_templates")
    config = json.loads(config_path.read_text(encoding="utf-8"))
    copied = config_path.parent / config["workbook"]
    result = load_workbook(copied, data_only=False)

    assert sha256(source.read_bytes()).hexdigest() == before
    assert config["kind"] == "custom"
    assert config["sheet"] == "回单"
    assert config["fields"] == {}
    assert config["mappings_confirmed"] is False
    assert result["回单"]["A1"].value == "客户回单"
    assert result["回单"]["B5"].value == "这里填写客户名称"
    assert result["说明"]["A1"].value == "保留说明页"
    result.close()


def test_import_template_rejects_drawingml_shapes_without_losing_them(tmp_path):
    from excel_entry.template_import import import_template

    source = tmp_path / "含文本框.xlsx"
    book = Workbook()
    book.active["A1"] = "模板"
    book.save(source)
    book.close()

    rewritten = source.with_suffix(".rewritten.xlsx")
    drawing = (
        b'<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">'
        b'<xdr:sp><xdr:nvSpPr/></xdr:sp></xdr:wsDr>'
    )
    with ZipFile(source) as original, ZipFile(rewritten, "w", ZIP_DEFLATED) as output:
        for entry in original.infolist():
            output.writestr(entry, original.read(entry.filename))
        output.writestr("xl/drawings/drawing1.xml", drawing)
    rewritten.replace(source)

    with pytest.raises(ValueError, match="文本框或形状"):
        import_template(source, tmp_path / "user_templates")


def test_bundled_template_configuration_is_copied_once_to_user_directory(tmp_path):
    from excel_entry.app import persist_bundled_template

    bundled = tmp_path / "bundle" / "templates"
    bundled.mkdir(parents=True)
    book = Workbook()
    book.save(bundled / "汇入.xlsx")
    book.close()
    bundled_config = {"name": "汇入", "workbook": "汇入.xlsx", "mappings": {"客户": "客户列"}}
    (bundled / "汇入.json").write_text(json.dumps(bundled_config), encoding="utf-8")
    user_templates = tmp_path / "local" / "templates"

    persisted = persist_bundled_template(bundled / "汇入.json", user_templates)
    user_config = json.loads(persisted.read_text(encoding="utf-8"))
    user_config["mappings"]["客户"] = "用户修改列"
    persisted.write_text(json.dumps(user_config, ensure_ascii=False), encoding="utf-8")
    again = persist_bundled_template(bundled / "汇入.json", user_templates)

    assert again == persisted
    assert json.loads(again.read_text(encoding="utf-8"))["mappings"]["客户"] == "用户修改列"
    assert (persisted.parent / "汇入.xlsx").is_file()
    assert json.loads((bundled / "汇入.json").read_text(encoding="utf-8")) == bundled_config


def test_bundled_template_refreshes_when_shipped_definition_changes(tmp_path):
    from excel_entry.app import persist_bundled_template

    bundled = tmp_path / "bundle" / "templates"
    bundled.mkdir(parents=True)
    book = Workbook()
    book.save(bundled / "明细.xlsx")
    book.close()
    source = bundled / "明细.json"
    source.write_text(json.dumps({"name": "明细", "workbook": "明细.xlsx",
                                  "mappings": {"人员姓名": "列3"}}, ensure_ascii=False), encoding="utf-8")
    user_templates = tmp_path / "local" / "templates"

    persisted = persist_bundled_template(source, user_templates)
    # 用户在本机改过映射，源定义未变时保留
    local = json.loads(persisted.read_text(encoding="utf-8"))
    local["mappings"]["人员姓名"] = "列9"
    persisted.write_text(json.dumps(local, ensure_ascii=False), encoding="utf-8")
    persist_bundled_template(source, user_templates)
    assert json.loads(persisted.read_text(encoding="utf-8"))["mappings"]["人员姓名"] == "列9"

    # 随程序定义升级后刷新本地副本，预置映射与导入默认值随更新下发
    source.write_text(json.dumps({"name": "明细", "workbook": "明细.xlsx",
                                  "mappings": {"人员姓名": "人员姓名"},
                                  "import_defaults": {"header_row": 6, "first_row": 8}}, ensure_ascii=False),
                      encoding="utf-8")
    persist_bundled_template(source, user_templates)
    refreshed = json.loads(persisted.read_text(encoding="utf-8"))
    assert refreshed["mappings"]["人员姓名"] == "人员姓名"
    assert refreshed["import_defaults"] == {"header_row": 6, "first_row": 8}


def test_bundled_template_refreshes_when_shipped_workbook_changes(tmp_path):
    from excel_entry.app import persist_bundled_template

    bundled = tmp_path / "bundle" / "templates"
    bundled.mkdir(parents=True)
    book = Workbook()
    book.active["A1"] = "旧版页脚"
    book.save(bundled / "明细.xlsx")
    book.close()
    source = bundled / "明细.json"
    source.write_text(json.dumps({"name": "明细", "workbook": "明细.xlsx"}, ensure_ascii=False), encoding="utf-8")
    user_templates = tmp_path / "local" / "templates"

    persisted = persist_bundled_template(source, user_templates)
    local_book = persisted.parent / "明细.xlsx"
    assert load_workbook(local_book).active["A1"].value == "旧版页脚"

    book = Workbook()
    book.active["A1"] = "新版无水印"
    book.save(bundled / "明细.xlsx")
    book.close()
    persist_bundled_template(source, user_templates)
    assert load_workbook(local_book).active["A1"].value == "新版无水印"


def test_both_detail_presets_persist_to_distinct_bundled_directories(tmp_path):
    from excel_entry.app import persist_bundled_template

    bundled = Path(__file__).resolve().parents[1] / "templates"
    user_templates = tmp_path / "local" / "templates"
    medical = persist_bundled_template(bundled / "医保缴费明细.json", user_templates)
    maternity = persist_bundled_template(bundled / "生育缴费明细.json", user_templates)

    assert medical != maternity
    assert medical.parent.name == "医保缴费明细" and maternity.parent.name == "生育缴费明细"
    assert (medical.parent / "医保缴费明细.xlsx").is_file()
    assert (maternity.parent / "生育缴费明细.xlsx").is_file()
    assert json.loads(medical.read_text(encoding="utf-8"))["name"] == "医保缴费明细"
    assert json.loads(maternity.read_text(encoding="utf-8"))["name"] == "生育缴费明细"


def test_plain_template_manual_field_configuration_exports_values(tmp_path):
    from excel_entry.template_import import import_template

    source = tmp_path / "普通模板导出.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "回单"
    sheet["A1"] = "客户回单"
    sheet["B5"] = "客户名称"
    sheet["C5"] = "金额"
    book.create_sheet("说明")["A1"] = "打印说明"
    book.save(source)
    book.close()

    config_path = import_template(source, tmp_path / "user_templates")
    config = json.loads(config_path.read_text(encoding="utf-8"))
    config.update({
        "fields": {"客户名称": "B5", "金额": "C5"},
        "mappings": {"客户名称": "客户", "金额": "数值"},
        "mappings_confirmed": True,
    })
    record = Record({"客户": Value("合成公司", "数据!A2"), "数值": Value("12.30", "数据!B2")})
    output = export_record(record, config, config_path.parent / config["workbook"], tmp_path / "out", {}, 1)
    result = load_workbook(output, data_only=False)

    assert result["回单"]["B5"].value == "合成公司"
    assert result["回单"]["C5"].value == "12.30"
    assert result["说明"]["A1"].value == "打印说明"
    result.close()


@pytest.mark.parametrize("value,expected", [
    (None, ""), ("", ""), ("12.30", Decimal("12.30")),
])
def test_custom_template_amount_transform_preserves_blanks(value, expected):
    from excel_entry.domain import transform_template_values

    assert transform_template_values({"金额": value}, {"金额": "金额"})["金额"] == expected
    assert transform_template_values({"金额": value}, {"金额": "大写"})["金额"] == (
        "壹拾贰元叁角" if value == "12.30" else ""
    )


@pytest.mark.parametrize("cell_value,error", [
    ("前缀{{客户}}", "混合普通文字"), ("{{未知|格式}}", "未知占位符格式"),
])
def test_import_template_rejects_invalid_placeholders_with_location(tmp_path, cell_value, error):
    from excel_entry.template_import import import_template

    source = tmp_path / "错误模板.xlsx"
    book = Workbook()
    book.active["B3"] = cell_value
    book.save(source)
    book.close()
    with pytest.raises(ValueError, match=error):
        import_template(source, tmp_path / "user_templates")


def test_import_template_rejects_duplicate_and_cross_sheet_fields(tmp_path):
    from excel_entry.template_import import import_template

    duplicate = tmp_path / "重复.xlsx"
    book = Workbook()
    book.active["A1"] = "{{客户}}"
    book.active["A2"] = "{{客户}}"
    book.save(duplicate)
    book.close()
    with pytest.raises(ValueError, match="A2.*重复"):
        import_template(duplicate, tmp_path / "user_templates")

    cross_sheet = tmp_path / "跨表.xlsx"
    book = Workbook()
    book.active["A1"] = "{{客户}}"
    book.create_sheet("第二页")["A1"] = "{{金额}}"
    book.save(cross_sheet)
    book.close()
    with pytest.raises(ValueError, match="多个工作表"):
        import_template(cross_sheet, tmp_path / "user_templates")


def test_imported_custom_template_exports_and_preserves_other_sheets(tmp_path):
    from excel_entry.template_import import import_template

    source = tmp_path / "模板.xlsx"
    make_placeholder_template(source, multi_sheet=True)
    config_path = import_template(source, tmp_path / "user_templates")
    config = json.loads(config_path.read_text(encoding="utf-8"))
    config.update({"mappings": {"客户名称": "客户", "金额": "数值", "金额大写": "数值"}, "mappings_confirmed": True})
    record = Record({"客户": Value("合成公司", "数据!A2"), "数值": Value("12.30", "数据!B2")})
    output = export_record(record, config, config_path.parent / config["workbook"], tmp_path / "out", {}, 1)
    result = load_workbook(output, data_only=False)
    assert result.sheetnames == ["回执", "说明"]
    assert result["回执"]["A1"].value == "合成公司"
    assert Decimal(str(result["回执"]["C1"].value)) == Decimal("12.30")
    assert result["回执"]["D1"].value == "壹拾贰元叁角"
    assert result["回执"]["E1"].value == "客户打印后签字盖章"
    assert result["说明"]["A1"].value == "保留的说明"
    result.close()


def test_custom_template_import_rejects_legacy_stamp_placeholder(tmp_path):
    from excel_entry.template_import import import_template

    source = tmp_path / "带章占位符.xlsx"
    book = Workbook()
    book.active["A1"] = "{{章:审核人}}"
    book.save(source)
    book.close()
    with pytest.raises(ValueError, match="不支持印章占位符"):
        import_template(source, tmp_path / "user_templates")


def test_pdf_export_uses_copy_and_never_overwrites_existing_pdf(tmp_path, monkeypatch):
    import sys
    import types
    from hashlib import sha256
    from excel_entry.pdf_export import convert_excel_to_pdf

    source = tmp_path / "record.xlsx"
    source.write_bytes(b"synthetic xlsx")
    original_hash = sha256(source.read_bytes()).hexdigest()
    calls = []

    class FakeDocument:
        def ExportAsFixedFormat(self, kind, path):
            calls.append((kind, Path(path).parent != source.parent))
            Path(path).write_bytes(b"%PDF-1.4 synthetic")

        def Close(self, SaveChanges=False):
            calls.append(("closed", SaveChanges))

    class FakeWorkbooks:
        WorkbookProgID = "ket.Application"

        def Open(self, path, **kwargs):
            calls.append((Path(path).read_bytes(), kwargs.get("ReadOnly")))
            return FakeDocument()

    class FakeApplication:
        Workbooks = FakeWorkbooks()

        def Quit(self):
            calls.append(("quit",))

    client_module = types.ModuleType("win32com.client")
    def dispatch(prog_id):
        FakeWorkbooks.WorkbookProgID = prog_id
        return FakeApplication()
    client_module.DispatchEx = dispatch
    win32_module = types.ModuleType("win32com")
    win32_module.client = client_module
    pythoncom_module = types.ModuleType("pythoncom")
    pythoncom_module.CoInitialize = lambda: None
    pythoncom_module.CoUninitialize = lambda: None
    monkeypatch.setitem(sys.modules, "win32com", win32_module)
    monkeypatch.setitem(sys.modules, "win32com.client", client_module)
    monkeypatch.setitem(sys.modules, "pythoncom", pythoncom_module)

    first = convert_excel_to_pdf(source, tmp_path / "out.pdf")
    second = convert_excel_to_pdf(source, tmp_path / "out.pdf")
    assert first.read_bytes().startswith(b"%PDF")
    assert second.name == "out_2.pdf"
    assert sha256(source.read_bytes()).hexdigest() == original_hash
    assert (0, True) in calls
    assert FakeWorkbooks.WorkbookProgID == "ket.Application"
    assert (b"synthetic xlsx", True) in calls
    assert ("closed", False) in calls
    assert ("quit",) in calls


def test_pdf_export_reports_missing_local_com_dependencies(tmp_path, monkeypatch):
    import builtins
    import sys
    from excel_entry.pdf_export import convert_excel_to_pdf

    original_import = builtins.__import__
    def import_without_com(name, *args, **kwargs):
        if name in {"win32com.client", "pythoncom"}:
            raise ImportError(name)
        return original_import(name, *args, **kwargs)
    monkeypatch.setattr(builtins, "__import__", import_without_com)
    source = tmp_path / "record.xlsx"
    source.write_bytes(b"synthetic xlsx")
    with pytest.raises(RuntimeError, match="pywin32"):
        convert_excel_to_pdf(source, tmp_path / "out.pdf")


def test_batch_manifest_tracks_status_provenance_hashes_and_amounts_without_values(tmp_path):
    from hashlib import sha256
    from excel_entry.batch_manifest import build_batch_manifest, parse_source

    source_file = tmp_path / "客户资料.xlsx"
    source_file.write_bytes(b"synthetic source")
    template_file = tmp_path / "模板.xlsx"
    template_file.write_bytes(b"synthetic template")
    parsed = parse_source(f"{source_file} | 交易明细!C12")
    assert parsed == (str(source_file), "交易明细", 12)

    exported = sample_record()
    exported.edits["对方单位"] = "修正值不写入清单"
    exported.fields["对方单位"].source = f"{source_file} | 交易明细!C12"
    failed = sample_record("汇出")
    failed.fields["对方单位"].source = f"{source_file} | 交易明细!C13"
    manifest = build_batch_manifest([
        {"index": 1, "record": exported, "status": "成功", "output": "out.xlsx", "template": "模板A",
         "template_path": str(template_file), "amount": "10.01"},
        {"index": 2, "record": failed, "status": "失败", "reason": "合成失败", "template": "模板A",
         "template_path": str(template_file), "amount": "2.50"},
    ], tmp_path / "manifest")
    book = load_workbook(manifest, data_only=True)
    summary = {row[0]: row[1] for row in book["批次汇总"].iter_rows(min_row=2, values_only=True)}
    rows = list(book["导出明细"].iter_rows(min_row=2, values_only=True))
    assert summary["总记录数"] == 2
    assert summary["状态-成功"] == 1
    assert summary["状态-失败"] == 1
    assert summary["金额合计"] == "12.51"
    assert rows[0][1:5] == ("成功", None, "out.xlsx", "模板A")
    assert rows[0][5] == sha256(template_file.read_bytes()).hexdigest()
    assert rows[0][6:9] == (str(source_file), "交易明细", 12)
    assert rows[0][9] == sha256(source_file.read_bytes()).hexdigest()
    assert rows[0][11] == "对方单位"
    assert "修正值不写入清单" not in {str(cell.value) for row in book["导出明细"] for cell in row}
    book.close()


def test_pdf_manifest_snapshot_keeps_selected_template_and_amount(tmp_path):
    from excel_entry.app import manifest_record_snapshot

    record = sample_record("汇入")
    incoming = {"name": "汇入模板", "kind": "receipt", "direction": "汇入",
                "mappings_confirmed": True,
                "mappings": {"转入金额": "转入金额", "转出金额": "转出金额", "回单类型": "回单类型"}}
    selected_template = (incoming, tmp_path / "incoming.json")

    snapshot = manifest_record_snapshot(1, record, selected_template, {})
    incoming["name"] = "后续变更"
    record.fields["转入金额"].text = "999"

    assert snapshot["template"] == "汇入模板"
    assert snapshot["template_path"] == str(tmp_path / "incoming.json")
    assert snapshot["amount"] == Decimal("10.01")
    assert snapshot["record"].fields["转入金额"].text == "10.01"


def test_record_pdf_status_is_independent_and_backward_compatible():
    record = sample_record()
    record.output = "receipt.xlsx"
    record.pdf_error = "PDF 转换失败"
    record.pdf_output = "receipt.pdf"
    record.edit("摘要", "已修改")
    assert record.output == record.error == record.pdf_output == record.pdf_error == ""
    record.output = "receipt.xlsx"
    record.pdf_error = "PDF 转换失败"
    restored = record_from_dict(record_dict(record))
    assert restored.output == "receipt.xlsx"
    assert restored.error == ""
    assert restored.pdf_output == ""
    assert restored.pdf_error == "PDF 转换失败"
    old_data = record_dict(record)
    old_data.pop("pdf_output")
    old_data.pop("pdf_error")
    assert record_from_dict(old_data).pdf_output == ""


def test_receipt_mapping_confirmation_targets_both_direction_templates(tmp_path):
    from excel_entry.app import related_receipt_template_indices

    incoming_path = create_receipt_template(tmp_path / "templates", "汇入")
    outgoing_path = create_receipt_template(tmp_path / "templates", "汇出")
    incoming, _ = load_template(incoming_path)
    outgoing, _ = load_template(outgoing_path)
    templates = [(incoming, incoming_path), (outgoing, outgoing_path)]

    assert related_receipt_template_indices(templates, 0) == (0, 1)
    assert related_receipt_template_indices(templates, 1) == (1, 0)
    assert related_receipt_template_indices([templates[0]], 0) == (0,)


def test_bundled_receipt_templates_use_confirmed_standard_headers():
    template_dir = Path(__file__).resolve().parents[1] / "templates"
    expected = {
        "摘要": "摘要", "用途": "用途", "时间戳": "时间戳",
        "对方户名": "对方户名", "对方账号": "对方账号", "对方开户行": "对方开户行",
        "本方户名": "公共:本方户名", "本方账号": "公共:本方账号", "本方开户行": "公共:本方开户行",
        "转入金额": "转入金额", "转出金额": "转出金额", "回单类型": "回单类型",
    }
    for direction in ("汇入", "汇出"):
        config, _ = load_template(template_dir / f"{direction}.json")
        assert config["mappings_confirmed"] is True
        assert config["mappings"] == expected


def configured_template(tmp_path, direction="汇入"):
    path = create_receipt_template(tmp_path / "templates", direction)
    config, book = load_template(path)
    config["mappings"] = {"对方户名": "对方单位", "对方账号": "对方账号", "对方开户行": "对方行名",
                          "本方户名": "公共:本方户名", "本方账号": "公共:本方账号", "本方开户行": "公共:本方开户行",
                          "转入金额": "转入金额", "转出金额": "转出金额", "时间戳": "交易时间", "回单类型": "回单类型", "摘要": "摘要"}
    config["mappings_confirmed"] = True
    return config, book


COMMON = {"本方户名": "合成公司", "本方账号": "000000000012345678901", "本方开户行": "合成银行"}


def test_conflicts_missing_and_modifications():
    record = sample_record()
    mappings = {"转入金额": "转入金额", "转出金额": "转出金额", "回单类型": "回单类型"}
    record.fields["回单类型"].text = "汇出"
    assert any("冲突" in issue for issue in direction_and_issues(record, mappings, {})[2])
    record.direction, record.direction_confirmed = "汇入", True
    assert not direction_and_issues(record, mappings, {})[2]
    record.fields["转入金额"].state = "formula_missing"
    record.fields["转入金额"].text = ""
    assert any("formula_missing" in issue for issue in direction_and_issues(record, mappings, {})[2])
    record.edit("转入金额", "12.34")
    assert direction_and_issues(record, mappings, {})[1]["金额"] == Decimal("12.34")
    restored = record_from_dict(json.loads(json.dumps(record_dict(record), ensure_ascii=False)))
    assert restored.text("转入金额") == "12.34"
    assert restored.fields["转入金额"].text == ""


def test_excel_formulas_identifiers_and_repeated_headers(tmp_path):
    path = tmp_path / "中文输入.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["账号", "金额", "说明", "说明"])
    sheet.append(["001234567890123456789", "=1+1", "", "文本"])
    sheet.append(["账号", "金额", "说明", "说明"])
    sheet.append([12, 0, None, None])
    sheet["A4"].number_format = "00000"
    book.save(path)
    records = read_excel(path, "Sheet", 1)
    assert len(records) == 2
    assert records[0].text("账号") == "001234567890123456789"
    assert records[0].fields["金额"].state == "formula_missing"
    assert records[0].text("说明 (2)") == "文本"
    assert records[1].text("账号") == "00012"
    assert records[1].text("金额") == "0"


def test_excel_import_skips_blank_rows_and_single_cell_footer(tmp_path):
    path = tmp_path / "带说明的客户明细.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["流水号", "金额", "摘要"])
    sheet.append(["001", "12.50", "测试交易"])
    sheet.append([None, None, None])
    sheet.append(["重要提示：本明细仅供查询使用"])
    book.save(path)

    records = read_excel(path, "Sheet", 1, 2, 4)
    metadata = inspect_excel(path)["Sheet"]

    assert len(records) == 1
    assert records[0].text("流水号") == "001"
    assert metadata["last_data_row"] == 2
    assert metadata["candidate_rows"] == [1, 2]


def test_excel_import_keeps_sparse_long_text_records(tmp_path):
    path = tmp_path / "稀疏记录.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["编号", "金额", "摘要", "备注"])
    sheet.append(["001", "12.50", "常规记录", ""])
    sheet.append(["002", "", "客户提供的详细业务说明" * 8, ""])
    sheet.append(["003", "9.50", "后续正常记录", ""])
    book.save(path)
    book.close()

    records = read_excel(path, "Sheet", 1, 2, 4)

    assert len(records) == 3
    assert records[1].text("编号") == "002"
    assert len(records[1].text("摘要")) >= 80
    assert records[2].text("编号") == "003"


def test_excel_import_trims_only_trailing_sparse_long_note(tmp_path):
    path = tmp_path / "末尾说明.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["编号", "金额", "摘要", "备注"])
    sheet.append(["001", "12.50", "第一条正常记录", ""])
    sheet.append(["002", "8.00", "第二条正常记录", ""])
    sheet.append(["银行说明：" + "此处为不属于业务记录的汇总说明。" * 8, "", "", ""])
    book.save(path)
    book.close()

    metadata = inspect_excel(path)["Sheet"]
    records = read_excel(path, "Sheet", 1, 2, metadata["last_data_row"] + 1)

    assert metadata["last_data_row"] == 3
    assert metadata["candidate_rows"] == [1, 2, 3]
    assert len(records) == 2
    assert [record.text("编号") for record in records] == ["001", "002"]


def test_excel_import_keeps_trailing_row_with_amount(tmp_path):
    """末尾行即使含长说明，只要带金额/日期就必须当数据保留，不能静默丢弃。"""
    path = tmp_path / "末尾带金额.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["编号", "金额", "摘要", "备注"])
    sheet.append(["001", "12.50", "第一条正常记录", ""])
    sheet.append(["说明：" + "此行含金额，属于业务记录而不是页脚说明。" * 5, "20.50", "", ""])
    book.save(path)
    book.close()

    metadata = inspect_excel(path)["Sheet"]
    records = read_excel(path, "Sheet", 1, 2, metadata["last_data_row"])

    assert len(records) == 2
    assert records[1].text("金额") == "20.50"


def test_excel_import_handles_worksheet_without_dimension(tmp_path):
    path = tmp_path / "无范围声明.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["编号", "金额", "摘要"])
    sheet.append(["001", "12.50", "第一条"])
    sheet.append(["002", "8.00", "第二条"])
    book.save(path)
    book.close()

    rewritten = path.with_suffix(".rewritten.xlsx")
    with ZipFile(path) as source, ZipFile(rewritten, "w", ZIP_DEFLATED) as target:
        for entry in source.infolist():
            content = source.read(entry.filename)
            if entry.filename == "xl/worksheets/sheet1.xml":
                content = content.replace(b'<dimension ref="A1:C3"/>', b"")
            target.writestr(entry, content)
    rewritten.replace(path)

    metadata = inspect_excel(path)["Sheet"]
    records = read_excel(path, "Sheet", 1, 2, 3)

    assert metadata["rows"] == 3
    assert metadata["columns"] == 3
    assert metadata["last_data_row"] == 3
    assert [record.text("编号") for record in records] == ["001", "002"]


def test_batch_100_nonoverwrite_and_failure_isolation(tmp_path):
    config, template = configured_template(tmp_path)
    outputs = []
    for i in range(100):
        record = sample_record()
        outputs.append(export_record(record, config, template, tmp_path / "输出", COMMON, i + 1))
    assert len(set(outputs)) == 100
    output = outputs[0]
    book = load_workbook(output)
    assert book.sheetnames == ["汇入"]
    sheet = book.active
    assert sheet["C4"].value == "合成测试公司"
    assert sheet["C5"].value == "001234567890123456789"
    assert sheet["I5"].value == "000000000012345678901"
    assert sheet["C7"].value == 10.01
    assert sheet["C7"].data_type == "n"
    assert sheet["C8"].value == "=1+1" and sheet["C8"].data_type == "s"
    assert sheet["D3"].value is None
    assert sheet["C10"].value is None
    assert sheet["I10"].value == "2026-07-01 12:34"
    assert "C4:F4" in {str(region) for region in sheet.merged_cells.ranges}
    assert sheet.print_area and str(sheet.page_setup.paperSize) == sheet.PAPERSIZE_A4
    original = output.read_bytes()
    record = sample_record()
    # Same filename stem deliberately reused: no existing output may be overwritten.
    record.id = output.stem.rsplit("_", 1)[-1] + "0000"
    second = export_record(record, config, template, output.parent, COMMON, 1)
    assert second != output and output.read_bytes() == original
    bad = sample_record()
    bad.edit("转入金额", "invalid")
    with pytest.raises(ValueError):
        export_record(bad, config, template, output.parent, COMMON, 101)
    export_record(sample_record(), config, template, output.parent, COMMON, 102)


def test_reconstruction_editability_graphic_and_correction(tmp_path):
    source = tmp_path / "合成.png"
    image = Image.new("RGB", (600, 400), "white")
    draw = ImageDraw.Draw(image)
    draw.text((200, 10), "测试数据", fill="black")
    image.save(source)
    page = Page(str(source), 1, 600, 400, [TextBox("表单", [200, 10, 300, 40], 1, "表单"),
        TextBox("00123", [240, 95, 350, 130], .7, "OO123")])
    record = page_record(page)
    assert record.text("文字002") == "00123"
    assert record.fields["文字002"].text == "OO123"
    output = export_pages([page], tmp_path, "合成转表")
    book = load_workbook(output)
    values = [cell.value for row in book.active for cell in row if cell.value is not None]
    assert "00123" in values and "表单" in values
    assert book.active["A1"].value == "序号"
    assert book.active["B2"].value == "表单"
    assert book.active["C2"].data_type == "s"


def test_extracted_export_is_literal_and_keeps_source(tmp_path):
    from excel_entry.workbooks import export_extracted
    record = Record({"文字001": Value('=HYPERLINK("x")', "图片.png | 第1页 | 区域 1,2,3,4", "uncertain", .4)})
    path = export_extracted(record, tmp_path, 1)
    book = load_workbook(path, data_only=False)
    assert book.active["B2"].value == '=HYPERLINK("x")'
    assert book.active["B2"].data_type == "s"
    assert book.active["D2"].value.startswith("图片.png")


def test_runtime_stages_model_out_of_unicode_bundle_path(tmp_path, monkeypatch):
    import hashlib
    import excel_entry.runtime as runtime

    files = {name: b"model fixture: " + name.encode("ascii") for name in
             ("inference.json", "inference.pdiparams", "inference.yml")}
    hashes = {}
    for name, content in files.items():
        hashes[name] = hashlib.sha256(content).hexdigest()
    manifest = {"text_detection": {"name": "PP-OCRv5_mobile_det", "path": "中文模型目录/det", "sha256": hashes},
                "text_recognition": {"name": "PP-OCRv5_mobile_rec", "path": "中文模型目录/rec", "sha256": hashes}}
    for entry in manifest.values():
        folder = tmp_path / "models" / entry["path"]
        folder.mkdir(parents=True)
        for name, content in files.items():
            (folder / name).write_bytes(content)
    manifest_path = tmp_path / "models" / "manifest.json"
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(json.dumps(manifest), encoding="utf-8")
    monkeypatch.setattr(runtime, "resource_root", lambda: tmp_path)
    monkeypatch.setattr(runtime, "user_root", lambda: tmp_path / "local-data")

    options = runtime.model_options()

    for role in ("text_detection", "text_recognition"):
        staged = Path(options[f"{role}_model_dir"])
        assert str(staged).isascii()
        assert {path.name for path in staged.iterdir()} == set(files)


def test_receipt_amount_transform_joins_currency_words_and_number():
    """回单的金额格是「人民币+大写+RMB+数字」，一次转换拼好，空值不变成零。"""
    from excel_entry.domain import transform_template_values

    value = transform_template_values({"金额": "2,899,490.00"}, {"金额": "回单金额"})["金额"]
    assert value == "人民币贰佰捌拾玖万玖仟肆佰玖拾元整RMB2,899,490.00"
    assert transform_template_values({"金额": ""}, {"金额": "回单金额"})["金额"] == ""
    with pytest.raises(ValueError):
        transform_template_values({"金额": "不是数字"}, {"金额": "回单金额"})


def test_direction_pairs_bank_branch_code_with_the_same_side():
    """开户行号必须和户名/账号/开户行一起按方向互换，否则两端会串位。"""
    mappings = {"转入金额": "转入金额", "转出金额": "转出金额",
                "对方开户行号": "对方开户行号", "本方开户行号": "公共:本方开户行号"}
    common = {"本方开户行号": "725111"}

    incoming = sample_record("汇入")
    incoming.fields["对方开户行号"] = Value("308332014073", "合成资料!A6")
    direction, values, _ = direction_and_issues(incoming, mappings, common)
    assert direction == "汇入"
    assert values["付款人开户行号"] == "308332014073"
    assert values["收款人开户行号"] == "725111"

    outgoing = sample_record("汇出")
    outgoing.fields["对方开户行号"] = Value("308332014073", "合成资料!A6")
    direction, values, _ = direction_and_issues(outgoing, mappings, common)
    assert direction == "汇出"
    assert values["付款人开户行号"] == "725111"
    assert values["收款人开户行号"] == "308332014073"


def test_export_prefixes_keep_label_inside_value_cell(tmp_path):
    """标签和值同格时，导出写入的是「标签+值」，标签不会被冲掉。"""
    config, template = configured_template(tmp_path)
    config["prefixes"] = {"摘要": "摘要或附言：", "交易流水号": "流水号："}
    record = sample_record()
    output = export_record(record, config, template, tmp_path / "输出", COMMON, 1)
    book = load_workbook(output)
    try:
        sheet = book["汇入"]
        assert sheet["C8"].value == "摘要或附言：=1+1"
        # 未映射的字段只留标签，和空白模板看起来一致
        assert sheet["C10"].value == "流水号："
    finally:
        book.close()


def test_receipt_amount_transform_joins_currency_words_and_number():
    """回单的金额格是「人民币+大写+RMB+数字」，一次转换拼好，空值不变成零。"""
    from excel_entry.domain import transform_template_values

    value = transform_template_values({"金额": "2,899,490.00"}, {"金额": "回单金额"})["金额"]
    assert value == "人民币贰佰捌拾玖万玖仟肆佰玖拾元整RMB2,899,490.00"
    assert transform_template_values({"金额": ""}, {"金额": "回单金额"})["金额"] == ""
    with pytest.raises(ValueError):
        transform_template_values({"金额": "不是数字"}, {"金额": "回单金额"})


def test_direction_pairs_bank_branch_code_with_the_same_side():
    """开户行号必须和户名/账号/开户行一起按方向互换，否则两端会串位。"""
    mappings = {"转入金额": "转入金额", "转出金额": "转出金额",
                "对方开户行号": "对方开户行号", "本方开户行号": "公共:本方开户行号"}
    common = {"本方开户行号": "725111"}

    incoming = sample_record("汇入")
    incoming.fields["对方开户行号"] = Value("308332014073", "合成资料!A6")
    direction, values, _ = direction_and_issues(incoming, mappings, common)
    assert direction == "汇入"
    assert values["付款人开户行号"] == "308332014073"
    assert values["收款人开户行号"] == "725111"

    outgoing = sample_record("汇出")
    outgoing.fields["对方开户行号"] = Value("308332014073", "合成资料!A6")
    direction, values, _ = direction_and_issues(outgoing, mappings, common)
    assert direction == "汇出"
    assert values["付款人开户行号"] == "725111"
    assert values["收款人开户行号"] == "308332014073"


def test_export_prefixes_keep_label_inside_value_cell(tmp_path):
    """标签和值同格时，导出写入的是「标签+值」，标签不会被冲掉。"""
    config, template = configured_template(tmp_path)
    config["prefixes"] = {"摘要": "摘要或附言：", "交易流水号": "流水号："}
    record = sample_record()
    output = export_record(record, config, template, tmp_path / "输出", COMMON, 1)
    book = load_workbook(output)
    try:
        sheet = book["汇入"]
        assert sheet["C8"].value == "摘要或附言：=1+1"
        # 未映射的字段只留标签，和空白模板看起来一致
        assert sheet["C10"].value == "流水号："
    finally:
        book.close()


def test_batch_common_check_only_blocks_core_fields():
    """附加公共字段（如开户行号）缺值只留空，不阻断整批导出。"""
    from excel_entry.app import missing_batch_common

    mappings = [{"对方户名": "对方户名", "本方户名": "公共:本方户名",
                 "本方开户行": "公共:本方开户行", "本方开户行号": "公共:本方开户行号"}]
    assert missing_batch_common(mappings, {"本方户名": "甲", "本方开户行": "乙"}) == []
    assert missing_batch_common(mappings, {"本方户名": "", "本方开户行": "乙"}) == ["本方户名"]
    assert missing_batch_common(mappings, {}) == ["本方开户行", "本方户名"]
    assert missing_batch_common([{"摘要": "摘要"}], {}) == []


@pytest.mark.parametrize("text,expected", [
    (None, 0.0), ("", 0.0),
    ("中文", 2.0), ("AB12", 2.0), ("宁波123", 3.5), ("（）", 2.0),
])
def test_text_em_width_counts_full_and_half_width(text, expected):
    from excel_entry.workbooks import text_em_width

    assert text_em_width(text) == expected


@pytest.mark.parametrize("text,usable,base,minimum,expected", [
    ("示例公司", 176, 8.25, 3.5, 8.25),        # 远小于可用宽度，保持上限
    ("中" * 21, 176, 8.25, 3.5, 8.25),         # 176/21=8.38，仍不超上限
    ("中" * 22, 176, 8.25, 3.5, 8.00),         # 176/22=8.00
    ("中" * 26, 176, 8.25, 3.5, 6.75),         # 176/26=6.77 -> 6.75
    ("中" * 60, 176, 8.25, 3.5, 3.50),         # 低于下限时取下限，避免缩成不可读
    ("", 176, 8.25, 3.5, 8.25),
])
def test_fit_font_size_takes_largest_quarter_point_that_fits(text, usable, base, minimum, expected):
    from excel_entry.workbooks import fit_font_size

    assert fit_font_size(text, usable, base, minimum) == expected


def test_autofit_sets_size_and_disables_shrink_only_for_configured_fields(tmp_path):
    from openpyxl.styles import Alignment, Font

    from excel_entry.workbooks import apply_autofit

    book = Workbook()
    sheet = book.active
    sheet.title = "回单"
    sheet.column_dimensions["B"].width = 30
    for coord in ("B1", "B2"):
        sheet[coord] = "占位"
        sheet[coord].font = Font(name="仿宋", size=8.25)
        sheet[coord].alignment = Alignment(horizontal="left", vertical="center", shrink_to_fit=True)
    sheet["B2"].font = Font(name="仿宋", size=12)
    sheet["B1"] = "中" * 22
    sheet["B2"] = "1" * 19
    config = {
        "fields": {"名称": "B1", "账号": "B2"},
        "autofit": {"名称": {"base": 8.25, "usable": 176, "min": 3.5}},
    }

    apply_autofit(sheet, config)

    assert sheet["B1"].font.sz == 8.00
    assert sheet["B1"].font.name == "仿宋"
    assert sheet["B1"].alignment.horizontal == "left"
    assert sheet["B1"].alignment.shrink_to_fit is not True
    # 未配置的字段保持模板原字号与 shrink 行为
    assert sheet["B2"].font.sz == 12.0
    assert sheet["B2"].alignment.shrink_to_fit is True
    book.close()


def test_export_record_applies_autofit_to_template_cell(tmp_path):
    from openpyxl.styles import Alignment, Font

    template = tmp_path / "自适应模板.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "回单"
    sheet["A1"] = "名称"
    sheet["B1"] = "占位"
    sheet["B1"].font = Font(name="仿宋", size=8.25)
    sheet["B1"].alignment = Alignment(horizontal="left", vertical="center", shrink_to_fit=True)
    sheet.column_dimensions["B"].width = 30
    book.save(template)
    book.close()

    config = {
        "name": "自适应", "kind": "form", "sheet": "回单", "workbook": template.name,
        "fields": {"名称": "B1"},
        "mappings": {"名称": "客户名称"},
        "mappings_confirmed": True,
        "autofit": {"名称": {"base": 8.25, "usable": 176, "min": 3.5}},
    }
    record = Record({"客户名称": Value("中" * 26, "数据!A2")})
    output = export_record(record, config, template, tmp_path / "out", {}, 1)

    result = load_workbook(output)
    try:
        cell = result["回单"]["B1"]
        assert cell.value == "中" * 26
        assert cell.font.sz == 6.75
        assert cell.alignment.shrink_to_fit is not True   # openpyxl 存盘后 False 读回为 None
    finally:
        result.close()


def test_export_record_without_autofit_keeps_template_font(tmp_path):
    from openpyxl.styles import Alignment, Font

    template = tmp_path / "普通模板.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "回单"
    sheet["A1"] = "名称"
    sheet["B1"] = "占位"
    sheet["B1"].font = Font(name="仿宋", size=9)
    sheet["B1"].alignment = Alignment(vertical="center", shrink_to_fit=True)
    book.save(template)
    book.close()

    config = {
        "name": "普通", "kind": "form", "sheet": "回单", "workbook": template.name,
        "fields": {"名称": "B1"},
        "mappings": {"名称": "客户名称"},
        "mappings_confirmed": True,
    }
    record = Record({"客户名称": Value("中" * 30, "数据!A2")})
    output = export_record(record, config, template, tmp_path / "out", {}, 1)

    result = load_workbook(output)
    try:
        cell = result["回单"]["B1"]
        assert cell.font.sz == 9.0            # 未启用 autofit，沿用模板字号
        assert cell.alignment.shrink_to_fit is True
    finally:
        result.close()


def test_ocr_available_requires_local_model_manifest(tmp_path, monkeypatch):
    from excel_entry import runtime

    monkeypatch.setattr(runtime, "resource_root", lambda: tmp_path)
    monkeypatch.delenv("EXCEL_ENTRY_NO_OCR", raising=False)
    monkeypatch.setattr(runtime, "_OCR_AVAILABLE", None)
    assert runtime.ocr_available() is False

    models = tmp_path / "models"
    models.mkdir()
    (models / "manifest.json").write_text("{}", encoding="utf-8")
    monkeypatch.setattr(runtime, "_OCR_AVAILABLE", None)
    assert runtime.ocr_available() is True


def test_ocr_available_can_be_forced_off_by_env(tmp_path, monkeypatch):
    from excel_entry import runtime

    models = tmp_path / "models"
    models.mkdir()
    (models / "manifest.json").write_text("{}", encoding="utf-8")
    monkeypatch.setattr(runtime, "resource_root", lambda: tmp_path)
    monkeypatch.setattr(runtime, "_OCR_AVAILABLE", None)
    monkeypatch.setenv("EXCEL_ENTRY_NO_OCR", "1")
    assert runtime.ocr_available() is False


def test_recognizer_refuses_when_ocr_unavailable(monkeypatch):
    from excel_entry import recognition

    monkeypatch.setattr(recognition, "ocr_available", lambda: False)
    with pytest.raises(RuntimeError, match="精简版"):
        recognition.Recognizer().engine()


def test_build_label_reports_lite_edition(tmp_path, monkeypatch):
    from excel_entry import version

    monkeypatch.setattr(version, "resource_root", lambda: tmp_path)
    (tmp_path / "build-info.json").write_text(
        '{"built_at":"2026-11-20T16:30:00+08:00","edition":"lite"}', encoding="utf-8")
    assert version.build_label() == "精简版"


def test_ocr_available_requires_local_model_manifest(tmp_path, monkeypatch):
    from excel_entry import runtime

    monkeypatch.setattr(runtime, "resource_root", lambda: tmp_path)
    monkeypatch.delenv("EXCEL_ENTRY_NO_OCR", raising=False)
    monkeypatch.setattr(runtime, "_OCR_AVAILABLE", None)
    assert runtime.ocr_available() is False

    models = tmp_path / "models"
    models.mkdir()
    (models / "manifest.json").write_text("{}", encoding="utf-8")
    monkeypatch.setattr(runtime, "_OCR_AVAILABLE", None)
    assert runtime.ocr_available() is True


def test_ocr_available_can_be_forced_off_by_env(tmp_path, monkeypatch):
    from excel_entry import runtime

    models = tmp_path / "models"
    models.mkdir()
    (models / "manifest.json").write_text("{}", encoding="utf-8")
    monkeypatch.setattr(runtime, "resource_root", lambda: tmp_path)
    monkeypatch.setattr(runtime, "_OCR_AVAILABLE", None)
    monkeypatch.setenv("EXCEL_ENTRY_NO_OCR", "1")
    assert runtime.ocr_available() is False


def test_recognizer_refuses_when_ocr_unavailable(monkeypatch):
    from excel_entry import recognition

    monkeypatch.setattr(recognition, "ocr_available", lambda: False)
    with pytest.raises(RuntimeError, match="精简版"):
        recognition.Recognizer().engine()


def test_build_label_reports_lite_edition(tmp_path, monkeypatch):
    from excel_entry import version

    monkeypatch.setattr(version, "resource_root", lambda: tmp_path)
    (tmp_path / "build-info.json").write_text(
        '{"built_at":"2026-11-20T16:30:00+08:00","edition":"lite"}', encoding="utf-8")
    assert version.build_label() == "精简版"


def test_clear_batch_helpers_report_unexported_and_keep_page_imports():
    from excel_entry.app import (clear_batch_message, count_unexported_records,
                                 imported_batch_status, keep_page_imports)

    exported = sample_record()
    exported.output = "out/001.xlsx"
    skipped = sample_record()
    skipped.skipped = True
    failed = sample_record()
    failed.error = "写入失败"
    pending = sample_record()
    auto_total = sample_record()
    records = [exported, skipped, failed, pending, auto_total]

    # 导出的、主动跳过的、明细合计自动跳过的都不算未导出；失败与待处理算
    assert count_unexported_records(records) == 3
    assert count_unexported_records(records, {auto_total.id}) == 2

    message = clear_batch_message(len(records), 2)
    assert "5 条记录" in message and "2 条尚未导出" in message
    assert "重新导入" in message
    without_unexported = clear_batch_message(3, 0)
    assert "尚未导出" not in without_unexported

    status = imported_batch_status(29, 58)
    assert "追加" in status and "29" in status and "58" in status

    imported = {"C:/data/医保.xlsx|('Sheet1', 1, 2, 30)", "C:/资料/回单.pdf"}
    assert keep_page_imports(imported) == {"C:/资料/回单.pdf"}


def test_reset_batch_clears_records_imported_and_pending_filter():
    from types import SimpleNamespace
    from excel_entry.app import App

    record = sample_record()
    closed = []

    class Filter:
        def __init__(self):
            self.text = "查看全部"

        def set_text(self, text):
            self.text = text

    class Window:
        def winfo_exists(self):
            return True

        def destroy(self):
            closed.append(True)

    dummy = SimpleNamespace(
        records=[record], imported={"C:/a.xlsx|('S', 1, 2, 3)", "C:/b.pdf"},
        session_path=Path("批次.json"), pending_only=True, filter_button=Filter(),
        dialogs={"record_edit": Window()}, status=SimpleNamespace(value="", set=lambda v: None),
        refreshed=False,
    )
    dummy.status.set = lambda value: setattr(dummy.status, "value", value)
    dummy.refresh_records = lambda: setattr(dummy, "refreshed", True)

    App.reset_batch(dummy)

    assert dummy.records == []
    assert dummy.imported == {"C:/b.pdf"}
    assert dummy.session_path is None
    assert dummy.pending_only is False
    assert dummy.filter_button.text == "只看待核对"
    assert closed == [True]
    assert dummy.refreshed is True
    assert "已清空当前批次" in dummy.status.value


def test_import_range_prefill_prefers_remembered_then_template_defaults_then_guess():
    from excel_entry.app import resolve_import_range

    info = {"rows": 40, "last_data_row": 36, "preview": [["标题"], ["", "", "a"], ["x", "y"], ["1", "2"]]}
    medical_defaults = {"header_row": 6, "first_row": 8}
    maternity_defaults = {"header_row": 4, "first_row": 6}

    assert resolve_import_range(info, medical_defaults) == (6, 8, 36, "defaults")
    assert resolve_import_range(info, maternity_defaults) == (4, 6, 36, "defaults")
    remembered = {"header_row": 5, "first_row": 7, "last_row": 30}
    assert resolve_import_range(info, medical_defaults, remembered) == (5, 7, 30, "remembered")
    # 记住的末行超出当前工作表时退回本表最后一条数据行，表头与首行仍沿用
    stale = {"header_row": 5, "first_row": 7, "last_row": 99}
    assert resolve_import_range(info, medical_defaults, stale) == (5, 7, 36, "remembered")
    # 记住的表头/首行非法时降级到模板预置
    assert resolve_import_range(info, medical_defaults, {"header_row": 8, "first_row": 8}) == (6, 8, 36, "defaults")
    # 无预置也无记忆时沿用原自动猜测：非空最多的预览行作表头
    assert resolve_import_range(info) == (3, 4, 36, "guess")


def test_empty_state_template_selector_lists_and_switches_template():
    from types import SimpleNamespace
    from excel_entry.app import App, template_names

    templates = [({"name": "医保缴费明细"}, Path("medical.json")),
                 ({"name": "生育缴费明细"}, Path("birth.json"))]
    assert template_names(templates) == ["医保缴费明细", "生育缴费明细"]

    class Box:
        def __init__(self, index):
            self.index, self.values = index, []

        def current(self):
            return self.index

        def __setitem__(self, key, value):
            if key == "values":
                self.values = list(value)

    class Variable:
        def __init__(self):
            self.value = ""

        def get(self):
            return self.value

        def set(self, value):
            self.value = value

    dummy = SimpleNamespace(templates=templates, empty_template_box=Box(1),
                            empty_template=Variable(), chosen=[])
    dummy.current_template = lambda: 0
    dummy.choose_template = lambda index: dummy.chosen.append(index)

    App.refresh_empty_template_selector(dummy)
    assert dummy.empty_template_box.values == ["医保缴费明细", "生育缴费明细"]
    assert dummy.empty_template.value == "医保缴费明细"

    App.on_empty_template_selected(dummy)
    assert dummy.chosen == [1]

    # 下拉未记录索引时按显示名回退匹配
    dummy.empty_template_box = Box(-1)
    dummy.empty_template.set("生育缴费明细")
    App.on_empty_template_selected(dummy)
    assert dummy.chosen == [1, 1]


def test_remember_import_range_is_per_template_and_does_not_mutate_input():
    from excel_entry.app import remembered_import_range, remember_import_range

    settings = {"filename_pattern": "{序号}"}
    updated = remember_import_range(settings, "医保缴费明细", 6, 8, 36)
    updated = remember_import_range(updated, "生育缴费明细", 4, 6, 33)

    assert settings == {"filename_pattern": "{序号}"}
    assert updated["filename_pattern"] == "{序号}"
    assert updated["import_ranges"] == {
        "医保缴费明细": {"header_row": 6, "first_row": 8, "last_row": 36},
        "生育缴费明细": {"header_row": 4, "first_row": 6, "last_row": 33},
    }
    assert remembered_import_range(updated, "生育缴费明细") == {
        "header_row": 4, "first_row": 6, "last_row": 33}
    assert remembered_import_range(updated, "未配置模板") is None
    assert remembered_import_range({}, "医保缴费明细") is None
    assert remembered_import_range(updated, "") is None


def test_detail_total_row_is_auto_skipped_and_not_counted():
    from excel_entry.app import detail_total_record

    config, _ = load_template(Path(__file__).resolve().parents[1] / "templates" / "医保缴费明细.json")
    total = Record({"列1": Value("合计："), "人员类型": Value("职工在职"),
                    "缴费总金额": Value("24350.43")})
    normal = Record({"列1": Value("1"), "人员姓名": Value("蔡伟祥"),
                     "证件号码": Value("350500199104274013")})
    assert detail_total_record(total, config, {}) is True
    assert detail_total_record(normal, config, {}) is False
    assert detail_total_record(total, {"kind": "receipt"}, {}) is False


def test_detail_mapping_config_only_changes_mappings_and_required():
    from excel_entry.app import detail_mapping_config

    config = {
        "name": "医保缴费明细", "kind": "detail",
        "fields": {"单位编号": "A3", "单位名称": "E3", "打印日期": "K21"},
        "detail": {"rows_per_page": 12, "start_row": 6, "total_marker_field": "序号",
                   "columns": {"A": "序号", "B": "人员姓名", "C": "证件号码", "J": "个人实缴金额"}},
        "mappings": {"人员姓名": "人员姓名", "证件号码": "证件号码", "个人实缴金额": "列13"},
        "required": ["人员姓名", "证件号码", "个人实缴金额"], "mappings_confirmed": True,
    }
    updated = detail_mapping_config(
        config, {"人员姓名": "列3", "证件号码": "列5", "个人实缴金额": "列12", "序号": ""},
        {"证件号码", "人员姓名", "个人实缴金额"})
    assert updated["mappings"] == {"人员姓名": "列3", "证件号码": "列5", "个人实缴金额": "列12"}
    assert updated["required"] == ["个人实缴金额", "人员姓名", "证件号码"]
    assert updated["detail"] == config["detail"] and updated["fields"] == config["fields"]
    assert config["mappings"]["人员姓名"] == "人员姓名"  # 原配置不被就地修改


def test_pdf_export_falls_back_to_excel_when_wps_missing(tmp_path, monkeypatch):
    import sys
    import types
    from excel_entry.pdf_export import convert_excel_to_pdf

    source = tmp_path / "record.xlsx"
    source.write_bytes(b"synthetic xlsx")
    calls = []

    class FakeDocument:
        def ExportAsFixedFormat(self, kind, path):
            Path(path).write_bytes(b"%PDF-1.4 synthetic")

        def Close(self, SaveChanges=False):
            pass

    class FakeApplication:
        Visible = True
        DisplayAlerts = True
        AskToUpdateLinks = True
        Workbooks = types.SimpleNamespace(Open=lambda path, **kw: FakeDocument())

        def Quit(self):
            pass

    client_module = types.ModuleType("win32com.client")

    def dispatch(prog_id):
        calls.append(prog_id)
        if prog_id == "ket.Application":
            raise OSError("无效的类字符串")
        return FakeApplication()

    client_module.DispatchEx = dispatch
    win32_module = types.ModuleType("win32com")
    win32_module.client = client_module
    pythoncom_module = types.ModuleType("pythoncom")
    pythoncom_module.CoInitialize = lambda: None
    pythoncom_module.CoUninitialize = lambda: None
    monkeypatch.setitem(sys.modules, "win32com", win32_module)
    monkeypatch.setitem(sys.modules, "win32com.client", client_module)
    monkeypatch.setitem(sys.modules, "pythoncom", pythoncom_module)

    output = convert_excel_to_pdf(source, tmp_path / "out.pdf")
    assert output.read_bytes().startswith(b"%PDF")
    assert calls == ["ket.Application", "Excel.Application"]


def test_pdf_export_excel_com_fallback_page_count(tmp_path, monkeypatch):
    import sys
    import types
    import pytest
    from excel_entry.pdf_export import convert_excel_to_pdf

    pymupdf = pytest.importorskip("pymupdf")
    source = tmp_path / "detail.xlsx"
    source.write_bytes(b"synthetic xlsx")
    calls = []

    class FakeDocument:
        def ExportAsFixedFormat(self, kind, path):
            doc = pymupdf.open()
            for _ in range(3):  # 三项明细工作簿每表一页
                doc.new_page(width=841.85, height=595.25)
            doc.save(path)
            doc.close()

        def Close(self, SaveChanges=False):
            pass

    class FakeApplication:
        Visible = True
        DisplayAlerts = True
        AskToUpdateLinks = True
        Workbooks = types.SimpleNamespace(Open=lambda path, **kw: FakeDocument())

        def Quit(self):
            pass

    client_module = types.ModuleType("win32com.client")

    def dispatch(prog_id):
        calls.append(prog_id)
        if prog_id == "ket.Application":
            raise OSError("WPS 未安装")
        return FakeApplication()

    client_module.DispatchEx = dispatch
    win32_module = types.ModuleType("win32com")
    win32_module.client = client_module
    pythoncom_module = types.ModuleType("pythoncom")
    pythoncom_module.CoInitialize = lambda: None
    pythoncom_module.CoUninitialize = lambda: None
    monkeypatch.setitem(sys.modules, "win32com", win32_module)
    monkeypatch.setitem(sys.modules, "win32com.client", client_module)
    monkeypatch.setitem(sys.modules, "pythoncom", pythoncom_module)

    output = convert_excel_to_pdf(source, tmp_path / "out.pdf")
    assert calls == ["ket.Application", "Excel.Application"]
    doc = pymupdf.open(output)
    assert len(doc) == 3
    doc.close()
