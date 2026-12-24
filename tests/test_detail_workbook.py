from __future__ import annotations

import sys
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from excel_entry import detail_workbook
from excel_entry.domain import Record, Value
from excel_entry.workbooks import load_template

ROOT = Path(__file__).resolve().parents[1]


def detail_config():
    return load_template(ROOT / "templates" / "医保缴费明细.json")


def sample_records(count=29):
    records = []
    for i in range(1, count + 1):
        values = {"列1": str(i), "人员姓名": f"测试{i}", "证件号码": "35050019900101001X",
                  "人员类型": "职工在职", "险种类型": "生育保险", "费款所属\n期": "202605",
                  "账目年月": "202605-202605", "单位缴费基数": "4433",
                  "职工基本医疗保险缴费": "22.17", "列13": "0",
                  "缴费总金额": "22.17", "划拨金额": "0"}
        records.append(Record({k: Value(v, "合成资料") for k, v in values.items()}))
    records.append(Record({"列1": Value("合计：", "合成资料"),
                           "缴费总金额": Value("99999", "合成资料")}))
    return records


def test_build_detail_workbook_paginates_totals_and_page_numbers(tmp_path):
    config, template_path = detail_config()
    rows = detail_workbook.detail_rows(sample_records(), config, {})
    destination = tmp_path / "医保缴费明细.xlsx"
    summary = detail_workbook.build_detail_workbook(
        rows, config, template_path, destination,
        {"单位编号": "123", "单位名称": "合成单位", "打印日期": "2026年05月05日"})

    assert destination.is_file()
    assert summary["rows"] == 29 and summary["pages"] == 3
    assert summary["totals"] == {
        "单位实缴金额": "642.93", "个人实缴金额": "0.00",
        "缴费总金额": "642.93", "划拨金额": "0.00"}
    assert summary["amount"] == "642.93"

    book = load_workbook(destination)
    assert book.sheetnames == ["第1页", "第2页", "第3页"]
    first, second, last = (book[name] for name in book.sheetnames)
    assert first["A3"].value == "单位编号：123"
    assert first["E3"].value == "    单位名称：合成单位"
    assert first["F18"].value == "第1页" and first["G18"].value == "共3页"
    assert first["A18"].value is None  # 非尾页已删合计行
    assert first["B6"].value == "测试1"
    assert first["C6"].value == "35050019900101001X"
    assert first["C6"].font.sz == 8.25  # autofit 证件号连续缩字号
    assert second["B6"].value == "测试13" and second["F18"].value == "第2页"
    assert last["B6"].value == "测试25" and last["B10"].value == "测试29"
    assert last["A11"].value == "合计：" and last["D11"].value == "职工在职"
    assert float(last["I11"].value) == 642.93
    assert float(last["K11"].value) == 642.93
    assert last["F12"].value == "第3页" and last["G12"].value == "共3页"
    assert last["I14"].value.endswith("2026年05月05日")  # 打印日期随删行上移
    assert "99999" not in {str(cell.value) for ws in book.worksheets for row in ws.iter_rows() for cell in row if cell.value is not None}
    for ws in book.worksheets:
        assert ws.oddFooter.right.text == "内部整理版（无章）  "
        assert ws._images == []
    assert first.print_area.split("!")[-1].replace("$", "") == "A1:L20"
    assert last.print_area.split("!")[-1].replace("$", "") == "A1:L14"
    merged_last = {str(item) for item in last.merged_cells.ranges}
    assert "A11:C11" in merged_last and "E11:H11" in merged_last
    book.close()


def test_build_detail_workbook_single_short_page(tmp_path):
    config, template_path = detail_config()
    rows = detail_workbook.detail_rows(sample_records(5), config, {})
    destination = tmp_path / "one.xlsx"
    summary = detail_workbook.build_detail_workbook(rows, config, template_path, destination, {})
    assert summary["pages"] == 1 and summary["rows"] == 5
    book = load_workbook(destination)
    assert book.sheetnames == ["第1页"]
    sheet = book["第1页"]
    assert sheet["B6"].value == "测试1" and sheet["B10"].value == "测试5"
    assert sheet["A11"].value == "合计：" and float(sheet["K11"].value) == 110.85
    assert sheet["F12"].value == "第1页" and sheet["G12"].value == "共1页"
    book.close()


def test_export_detail_workbook_outputs_one_workbook_and_one_pdf(tmp_path, monkeypatch):
    config, template_path = detail_config()
    calls = []

    def fake_convert(xlsx, pdf):
        calls.append((Path(xlsx), Path(pdf)))
        Path(pdf).write_bytes(b"%PDF-1.4 synthetic")
        return Path(pdf)

    monkeypatch.setattr(detail_workbook, "convert_excel_to_pdf", fake_convert)
    monkeypatch.setattr(detail_workbook, "_validate_detail_pdf", lambda *args: None)
    xlsx, pdf, summary = detail_workbook.export_detail_workbook(
        sample_records(), config, template_path, tmp_path,
        {"单位编号": "123", "单位名称": "合成单位", "打印日期": "2026年05月05日"})

    assert xlsx.name == "医保缴费明细.xlsx" and pdf.name == "医保缴费明细.pdf"
    assert sorted(item.name for item in tmp_path.iterdir()) == ["医保缴费明细.pdf", "医保缴费明细.xlsx"]
    assert len(calls) == 1 and calls[0][0] == xlsx
    assert summary["rows"] == 29 and summary["pages"] == 3
    assert summary["amount"] == "642.93"


def test_manifest_records_detail_output_as_summary(tmp_path):
    from excel_entry.batch_manifest import build_batch_manifest

    _, template_path = detail_config()
    manifest = build_batch_manifest([], tmp_path, detail_exports=[{
        "template": "医保缴费明细", "template_path": str(template_path),
        "xlsx": str(tmp_path / "医保缴费明细.xlsx"), "pdf": str(tmp_path / "医保缴费明细.pdf"),
        "status": "成功", "pdf_status": "成功", "records": 29, "rows": 29,
        "amount": "24,350.43",
        "totals": {"单位实缴金额": "19,224.03", "个人实缴金额": "5,126.40",
                   "缴费总金额": "24,350.43", "划拨金额": "5,126.40"},
    }])
    book = load_workbook(manifest, data_only=True)
    summary = {row[0]: row[1] for row in book["批次汇总"].iter_rows(min_row=2, values_only=True)}
    rows = list(book["导出明细"].iter_rows(min_row=2, values_only=True))
    assert summary["总记录数"] == 29
    assert summary["状态-成功"] == 29
    assert summary["金额合计"] == "24350.43"
    assert summary["明细表-产出文件"].endswith("医保缴费明细.xlsx")
    assert summary["明细表-PDF文件"].endswith("医保缴费明细.pdf")
    assert summary["明细表-明细行数"] == 29
    assert summary["明细表-合计金额"] == "24,350.43"
    assert summary["明细表-合计-缴费总金额"] == "24,350.43"
    assert len(rows) == 1  # 一份产出只记一行，不再 29 行共用 output
    assert rows[0][1] == "成功" and rows[0][3].endswith("医保缴费明细.xlsx")
    assert rows[0][13].endswith("医保缴费明细.pdf")
    assert rows[0][14] == 29 and rows[0][15] == "24,350.43"
    book.close()
