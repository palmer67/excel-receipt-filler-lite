from __future__ import annotations

import sys
from pathlib import Path

import pytest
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


def test_detail_template_uses_detail_section_without_layout():
    config, workbook = detail_config()
    assert config["kind"] == "detail"
    assert "layout" not in config
    assert config["detail"]["columns"]["C"] == "证件号码"
    assert config["detail"]["total_marker_field"] == "序号"
    assert workbook.is_file() and workbook.suffix == ".xlsx"


def test_medical_and_maternity_detail_presets_are_independent():
    medical, medical_book = load_template(ROOT / "templates" / "医保缴费明细.json")
    maternity, maternity_book = load_template(ROOT / "templates" / "生育缴费明细.json")

    assert medical["name"] == "医保缴费明细" and maternity["name"] == "生育缴费明细"
    assert medical_book.name == "医保缴费明细.xlsx" and maternity_book.name == "生育缴费明细.xlsx"
    assert medical_book.is_file() and maternity_book.is_file()
    assert medical_book.read_bytes() == maternity_book.read_bytes()

    assert medical["mappings"] == {
        **maternity["mappings"],
        "人员姓名": "人员姓名", "证件号码": "证件号码", "个人实缴金额": "列13",
    }
    assert maternity["mappings"]["人员姓名"] == "列3"
    assert maternity["mappings"]["证件号码"] == "列5"
    assert maternity["mappings"]["个人实缴金额"] == "列12"
    assert medical["import_defaults"] == {"header_row": 6, "first_row": 8}
    assert maternity["import_defaults"] == {"header_row": 4, "first_row": 6}
    # 除名称、工作簿文件名、三处映射和首次导入默认值外，其余配置完全一致
    for key in set(medical) | set(maternity):
        if key in ("name", "workbook", "mappings", "import_defaults"):
            continue
        assert medical.get(key) == maternity.get(key), key


def test_detail_template_first_page_header_matches_official_positions():
    _, workbook_path = detail_config()
    book = load_workbook(workbook_path)
    first = book["首页"]
    # 对齐官方样张：行 1 留空作顶部间距，小抬头与居中标题在行 2 顶端平齐
    assert first["A1"].value is None
    assert first["A2"].value == "表:医保网上办事大厅"
    assert first["F2"].value == "单位缴费明细表"
    assert first["A2"].alignment.horizontal == "left" and first["A2"].alignment.vertical == "top"
    assert first["F2"].alignment.horizontal == "center" and first["F2"].alignment.vertical == "top"
    merged = {str(item) for item in first.merged_cells.ranges}
    assert "A2:C2" in merged and "F2:G2" in merged
    # 页眉三行总高保持 70.5pt，表格顶位置不动
    assert sum(first.row_dimensions[r].height for r in (1, 2, 3)) == pytest.approx(70.5)
    # 单位信息仍在第 3 行（与模板 JSON 的 fields 坐标 A3 / E3 一致）
    assert first["A3"].value == "单位编号："
    assert first["E3"].value == "单位名称："
    # 续页不重复小抬头与标题
    nxt = book["续页"]
    assert nxt["A2"].value is None and nxt["F2"].value is None
    book.close()


def test_maternity_preset_reads_mapped_columns_end_to_end(tmp_path):
    config, template_path = load_template(ROOT / "templates" / "生育缴费明细.json")
    records = [
        Record({"列1": Value("1", "合成资料"), "列3": Value("测试甲", "合成资料"),
                "列5": Value("35050019900101001X", "合成资料"), "人员类型": Value("职工在职", "合成资料"),
                "险种类型": Value("生育保险", "合成资料"), "费款所属\n期": Value("202605", "合成资料"),
                "账目年月": Value("202605-202605", "合成资料"), "单位缴费基数": Value("4433", "合成资料"),
                "职工基本医疗保险缴费": Value("22.17", "合成资料"), "列12": Value("5.50", "合成资料"),
                "缴费总金额": Value("27.67", "合成资料"), "划拨金额": Value("0", "合成资料")}),
        Record({"列1": Value("合计：", "合成资料"), "人员类型": Value("职工在职", "合成资料"),
                "缴费总金额": Value("99999", "合成资料")}),
    ]
    rows = detail_workbook.detail_rows(records, config, {})
    destination = tmp_path / "生育缴费明细.xlsx"
    summary = detail_workbook.build_detail_workbook(
        rows, config, template_path, destination, {"打印日期": "2026年05月05日"})
    assert summary["rows"] == 1 and summary["pages"] == 1
    assert summary["totals"] == {
        "单位实缴金额": "22.17", "个人实缴金额": "5.50",
        "缴费总金额": "27.67", "划拨金额": "0.00"}
    book = load_workbook(destination)
    sheet = book["第1页"]
    assert sheet["B6"].value == "测试甲"
    assert sheet["C6"].value == "35050019900101001X"
    assert float(sheet["I6"].value) == 22.17
    assert float(sheet["J6"].value) == 5.5
    assert sheet["A7"].value == "合计："
    assert float(sheet["I7"].value) == 22.17
    assert float(sheet["J7"].value) == 5.5
    book.close()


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
    assert first["E3"].value == "单位名称：合成单位"
    assert first["E3"].alignment.indent == 1  # 单位名称缩进在模板单元格上
    assert first["I20"].value == "打印日期:"
    assert first["J20"].value is None  # 标签溢出用的空列
    assert first["K20"].value == "2026年05月05日"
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
    assert last["I14"].value == "打印日期:"
    assert last["K14"].value == "2026年05月05日"  # 打印日期值随删行上移到 K14
    assert "99999" not in {str(cell.value) for ws in book.worksheets for row in ws.iter_rows()
                           for cell in row if cell.value is not None}
    for ws in book.worksheets:
        assert not (ws.oddFooter.right.text or "").strip()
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
    summary = detail_workbook.build_detail_workbook(
        rows, config, template_path, destination, {"打印日期": "2026年05月05日"})
    assert summary["pages"] == 1 and summary["rows"] == 5
    book = load_workbook(destination)
    assert book.sheetnames == ["第1页"]
    sheet = book["第1页"]
    assert sheet["B6"].value == "测试1" and sheet["B10"].value == "测试5"
    assert sheet["A11"].value == "合计：" and float(sheet["K11"].value) == 110.85
    assert sheet["F12"].value == "第1页" and sheet["G12"].value == "共1页"
    assert sheet["K14"].value == "2026年05月05日"
    book.close()


def test_total_row_only_checks_marker_column():
    config, _ = detail_config()
    assert detail_workbook.is_total_row({"序号": "合计：", "人员姓名": "职工"}, config) is True
    assert detail_workbook.is_total_row({"序号": "1", "人员姓名": "合计测试"}, config) is False
    # 源表其它列出现「合计」也不算合计行，只看 total_marker_field 指定的列
    rows = detail_workbook.detail_rows([
        Record({"列1": Value("1"), "人员姓名": Value("合计测试"), "证件号码": Value("X"),
                "人员类型": Value("职工"), "险种类型": Value("生育保险"), "费款所属\n期": Value("202605"),
                "账目年月": Value("202605"), "单位缴费基数": Value("4433"),
                "职工基本医疗保险缴费": Value("1"), "列13": Value("0"),
                "缴费总金额": Value("1"), "划拨金额": Value("0")}),
        Record({"列1": Value("合计："), "人员姓名": Value("合计行")}),
    ], config, {})
    assert len(rows) == 1 and rows[0]["人员姓名"] == "合计测试"


def test_group_detail_jobs_by_template():
    from excel_entry.app import group_detail_jobs

    record_a, record_b = Record({}), Record({})
    record_a.id, record_b.id = "a", "b"
    template_a = ({"name": "模板A"}, Path("a.xlsx"))
    template_b = ({"name": "模板B"}, Path("b.xlsx"))
    groups = group_detail_jobs([
        (1, record_a, template_a), (2, record_b, template_b), (3, record_a, template_a)])
    assert [template for template, _ in groups] == [template_a, template_b]
    assert [record.id for record in groups[0][1]] == ["a", "a"]
    assert [record.id for record in groups[1][1]] == ["b"]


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
    assert summary["amount"] == "642.93" and summary["pdf_error"] == ""


def _write_pdf(path, pages, width=300, height=200):
    pymupdf = pytest.importorskip("pymupdf")
    doc = pymupdf.open()
    for _ in range(pages):
        doc.new_page(width=width, height=height)
    doc.save(path)
    doc.close()


def test_pdf_validation_checks_page_count_only_and_retries(tmp_path, monkeypatch):
    pytest.importorskip("pymupdf")
    config, template_path = detail_config()
    attempts = []

    def flaky_convert(xlsx, pdf):
        attempts.append(Path(pdf))
        _write_pdf(pdf, 1 if len(attempts) == 1 else 3)
        return Path(pdf)

    monkeypatch.setattr(detail_workbook, "convert_excel_to_pdf", flaky_convert)
    xlsx, pdf, summary = detail_workbook.export_detail_workbook(
        sample_records(), config, template_path, tmp_path, {})
    assert len(attempts) == 2
    assert pdf.is_file() and summary["pdf_error"] == ""
    doc = pytest.importorskip("pymupdf").open(pdf)
    assert len(doc) == 3  # 页数校验通过；页面尺寸不写死（这里故意用 300x200）
    assert doc[0].rect.width == 300
    doc.close()


def test_pdf_failure_keeps_xlsx_and_reports_error(tmp_path, monkeypatch):
    pytest.importorskip("pymupdf")
    config, template_path = detail_config()

    def wrong_pages(xlsx, pdf):
        _write_pdf(pdf, 1)
        return Path(pdf)

    monkeypatch.setattr(detail_workbook, "convert_excel_to_pdf", wrong_pages)
    xlsx, pdf, summary = detail_workbook.export_detail_workbook(
        sample_records(), config, template_path, tmp_path, {})
    assert xlsx.is_file() and xlsx.name == "医保缴费明细.xlsx"
    assert pdf == "" and "页数异常" in summary["pdf_error"]
    assert [item.name for item in tmp_path.iterdir()] == ["医保缴费明细.xlsx"]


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
    assert summary["明细表-PDF状态"] == "成功"
    assert summary["明细表-合计-缴费总金额"] == "24,350.43"
    assert len(rows) == 1  # 一份产出只记一行，不再 29 行共用 output
    assert rows[0][1] == "成功" and rows[0][3].endswith("医保缴费明细.xlsx")
    assert rows[0][13].endswith("医保缴费明细.pdf")
    assert rows[0][14] == 29 and rows[0][15] == "24,350.43"
    book.close()


def test_manifest_detail_pdf_failure_is_reported_separately(tmp_path):
    from excel_entry.batch_manifest import build_batch_manifest

    manifest = build_batch_manifest([], tmp_path, detail_exports=[{
        "template": "医保缴费明细", "template_path": "", "xlsx": str(tmp_path / "表.xlsx"),
        "pdf": "", "status": "成功", "pdf_status": "失败", "pdf_error": "Com 错误",
        "records": 29, "rows": 29, "amount": "100.00", "totals": {"缴费总金额": "100.00"},
    }])
    book = load_workbook(manifest, data_only=True)
    summary = {row[0]: row[1] for row in book["批次汇总"].iter_rows(min_row=2, values_only=True)}
    assert summary["状态-成功"] == 29
    assert summary["明细表-产出文件"].endswith("表.xlsx")
    assert summary["明细表-PDF文件"] in (None, "")
    assert summary["明细表-PDF状态"] == "失败"
    assert summary["明细表-PDF失败原因"] == "Com 错误"
    book.close()
