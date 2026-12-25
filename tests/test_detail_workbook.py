from __future__ import annotations

import re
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


def test_detail_template_data_fonts_and_official_alignment():
    """整表（表头+数据）统一用官方原版字体 Adobe 宋体 Std L（=STSong-Light）；证件号码/账目年月按官方顶端对齐。"""
    for name in ("医保缴费明细", "生育缴费明细"):
        config, workbook_path = load_template(ROOT / "templates" / f"{name}.json")
        # 原版字体 9pt 的 18 位证件号实测 74.8pt、17 位+X 74.5~77.7pt，usable 82 保证不再被缩到 8.25
        assert config["autofit"]["证件号码"] == {"base": 9, "usable": 82, "min": 6}
        book = load_workbook(workbook_path)
        for sheet_name in ("首页", "续页"):
            sheet = book[sheet_name]
            for col in "ABCDEFGHIJKL":
                cell = sheet[f"{col}6"]
                assert cell.font.name == "Adobe 宋体 Std L", (name, sheet_name, col)
                # 与官方原版一致：证件号码/账目年月顶端对齐、其余居中（不是为好看改居中）
                expected_vertical = "top" if col in "CG" else "center"
                assert cell.alignment.vertical == expected_vertical, (name, sheet_name, col)
            # 字号保持原样：序号/中文列 9pt，费款所属期/账目年月/金额列 8pt
            assert sheet["A6"].font.sz == 9 and sheet["B6"].font.sz == 9 and sheet["C6"].font.sz == 9
            assert sheet["F6"].font.sz == 8 and sheet["G6"].font.sz == 8 and sheet["I6"].font.sz == 8
            # 续页 13 行数据（首页 12 行）：续页模板的合计行/页码行比首页下移 1 行
            total_row = 18 if sheet_name == "首页" else 19
            # 合计行数据字体同数据区（合计文字与金额数字收窄，与官方一致）
            assert sheet[f"A{total_row}"].font.name == "Adobe 宋体 Std L" and sheet[f"D{total_row}"].font.name == "Adobe 宋体 Std L"
            assert all(sheet[f"{col}{total_row}"].font.name == "Adobe 宋体 Std L" for col in "IJKL")
            # 金额列数字格式：去千分位（0.00 而非 #,##0.00）+ 尾部两个空格留白（右对齐距右边框约 4.8pt）
            assert sheet["H6"].number_format == '0.00"  "' and sheet["I6"].number_format == '0.00"  "'
            assert sheet[f"I{total_row}"].number_format == '0.00"  "' and sheet[f"L{total_row}"].number_format == '0.00"  "'
            # 左对齐列用文本格式的前导空格 + hair space 补左边距（9pt 列 1 空格 2 hair、8pt 列 2 空格 1 hair，
            # 约 5.5~5.9pt 与官方一致），值本身不带空格
            assert sheet["B6"].number_format == '" \u200a\u200a"@' and sheet["C6"].number_format == '" \u200a\u200a"@'
            assert sheet["F6"].number_format == '"  \u200a"@' and sheet["G6"].number_format == '"  \u200a"@'
            # 表头与页眉同样用官方原版字体（STSong-Light → Adobe 宋体 Std L）
            official = "Adobe 宋体 Std L"
            assert sheet["C4"].font.name == official and sheet["G4"].font.name == official
            assert sheet["I4"].font.name == official and sheet["I5"].font.name == official
            assert sheet["A3"].font.name == official and sheet["E3"].font.name == official
            footer_row = 19 if sheet_name == "首页" else 20
            assert sheet[f"F{footer_row}"].font.name == official
            # 页码「第N页」「共M页」按官方位置左对齐，用文本格式前导 en/thin space 定位到
            # x≈327.1 / 404.75（官方 327.25 / 404.75），字体同正文 9pt 常规、无加粗放大
            assert sheet[f"F{footer_row}"].value == "第1页" and sheet[f"G{footer_row}"].value == "共1页"
            assert sheet[f"F{footer_row}"].alignment.horizontal == "left"
            assert sheet[f"G{footer_row}"].alignment.horizontal == "left"
            assert sheet[f"F{footer_row}"].number_format == '"\u2002"@'
            assert sheet[f"G{footer_row}"].number_format == ('"\u2002\u2002\u2002\u2002'
                                                               '\u2002\u2002\u2002\u2002\u2009"@')
            assert sheet[f"F{footer_row}"].font.sz == 9 and sheet[f"G{footer_row}"].font.sz == 9
            if sheet_name == "首页":
                assert sheet["F2"].font.name == official
            # 两行表头（费款所属期 / 单位缴费基数）首行留空，复现官方在合并格内偏下的位置
            assert sheet["F4"].value.startswith("\n费款所属") and sheet["H4"].value.startswith("\n单位缴费基")
        # 分页：首页 12 条、续页每页 13 条
        assert config["detail"]["rows_per_page"] == 12 and config["detail"]["next_rows_per_page"] == 13
        # 官方医保 / 生育明细纸型为 750×595pt（264.6×210mm），会裁掉 A4 左右多出的边距
        assert config["pdf_page"] == {"width_pt": 750, "height_pt": 595}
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
    # 官方原版字体 Adobe 宋体 Std L 9pt 整号放下（usable 82）
    assert first["C6"].font.name == "Adobe 宋体 Std L" and first["C6"].font.sz == 9.0
    # 29 条按 首页 12 + 续页 13 + 续页 4（尾页）分页：第 2 页 13 条（测试13~测试25），页码行在 19
    assert second["B6"].value == "测试13" and second["A18"].value == "25"
    assert second["F19"].value == "第2页" and second["G19"].value == "共3页"
    # 尾页 4 条：删除 9 个空白数据行后合计行落第 10 行、页码第 11 行、打印日期第 13 行
    assert last["B6"].value == "测试26" and last["B9"].value == "测试29"
    assert last["A10"].value == "合计：" and last["D10"].value == "职工在职"
    assert float(last["I10"].value) == 642.93
    assert float(last["K10"].value) == 642.93
    assert last["F11"].value == "第3页" and last["G11"].value == "共3页"
    assert last["I13"].value == "打印日期:"
    assert last["K13"].value == "2026年05月05日"  # 打印日期值随删行上移到 K13
    assert "99999" not in {str(cell.value) for ws in book.worksheets for row in ws.iter_rows()
                           for cell in row if cell.value is not None}
    for ws in book.worksheets:
        assert not (ws.oddFooter.right.text or "").strip()
        assert ws._images == []
    assert first.print_area.split("!")[-1].replace("$", "") == "A1:L20"
    assert last.print_area.split("!")[-1].replace("$", "") == "A1:L13"
    merged_last = {str(item) for item in last.merged_cells.ranges}
    assert "A10:C10" in merged_last and "E10:H10" in merged_last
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


def test_wps_zero_width_hairline_stroke_rewritten_to_half_point(tmp_path):
    pymupdf = pytest.importorskip("pymupdf")
    from excel_entry.pdf_export import normalize_hairline_strokes

    path = tmp_path / "hairline.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=200, height=100)
    page.draw_line(pymupdf.Point(20, 20), pymupdf.Point(180, 20), color=(0, 0, 0), width=1)
    xref = page.get_contents()[0]
    doc.update_stream(xref, doc.xref_stream(xref) + b"\nq 0 w 20 60 m 180 60 l S Q\n")
    # WPS 的 thin 边框：0.96pt 厚的填充矩形（横线由宽而薄的 re f* 画成）
    doc.update_stream(xref, doc.xref_stream(xref) + b"\nq 0 0 0 rg 20 70 160 0.96 re f* Q\n")
    doc.save(path)
    doc.close()

    assert normalize_hairline_strokes(path) is True
    doc = pymupdf.open(path)
    strokes = [round(item.get("width") or 0, 3) for item in doc[0].get_drawings()
               if item.get("width") is not None]
    fills = [item["rect"] for item in doc[0].get_drawings() if item.get("width") is None]
    content = doc[0].read_contents()
    doc.close()
    assert strokes == [1.0, 0.5]
    assert b"0.5 w" in content
    # 填充矩形线厚收缩到 0.5pt，中心线不动（PDF 坐标 y 向上：100 - 70.48 = 29.52）
    assert len(fills) == 1 and round(fills[0].height, 3) == 0.5
    assert round((fills[0].y0 + fills[0].y1) / 2, 3) == 29.52
    assert round(fills[0].width, 2) == 160.0
    # 再次处理不应重复改写；不存在的文件保持安静
    assert normalize_hairline_strokes(path) is False
    assert normalize_hairline_strokes(tmp_path / "missing.pdf") is False


def test_trim_pdf_pages_to_official_paper_size_keeps_content_centered(tmp_path):
    pymupdf = pytest.importorskip("pymupdf")
    from excel_entry.pdf_export import trim_pdf_pages

    path = tmp_path / "wide.pdf"
    doc = pymupdf.open()
    for _ in range(2):
        page = doc.new_page(width=841.85, height=595.25)
        page.insert_text((100, 100), "marker", fontsize=10)
    doc.save(path)
    doc.close()

    assert trim_pdf_pages(path, 750, 595) is True
    doc = pymupdf.open(path)
    for page in doc:
        assert round(page.rect.width, 2) == 750.0 and round(page.rect.height, 2) == 595.0
        x0 = page.search_for("marker")[0].x0
        # 841.85 → 750 水平居中裁剪，左移 (841.85-750)/2 = 45.925pt
        assert x0 == pytest.approx(100 - 45.925, abs=0.05)
    doc.close()
    # 已是目标尺寸时不再改；只缩小不放大
    assert trim_pdf_pages(path, 750, 595) is False
    assert trim_pdf_pages(path, 900, 700) is False
    assert trim_pdf_pages(tmp_path / "missing.pdf", 750, 595) is False


def test_export_detail_pdf_uses_template_pdf_page_size(tmp_path, monkeypatch):
    pymupdf = pytest.importorskip("pymupdf")
    config, template_path = detail_config()
    assert config["pdf_page"] == {"width_pt": 750, "height_pt": 595}

    def fake_convert(xlsx, pdf):
        doc = pymupdf.open()
        for _ in range(3):
            page = doc.new_page(width=841.85, height=595.25)
            page.draw_line(pymupdf.Point(65.4, 71.5), pymupdf.Point(776.9, 71.5),
                           color=(0, 0, 0), width=1)
        doc.save(pdf)
        doc.close()
        return Path(pdf)

    monkeypatch.setattr(detail_workbook, "convert_excel_to_pdf", fake_convert)
    xlsx, pdf, summary = detail_workbook.export_detail_workbook(
        sample_records(), config, template_path, tmp_path, {})
    assert summary["pdf_error"] == ""
    doc = pymupdf.open(pdf)
    assert len(doc) == 3
    for page in doc:
        assert round(page.rect.width, 2) == 750.0 and round(page.rect.height, 2) == 595.0
        # 表格左缘 65.4 → 19.48（官方 20），右缘 776.9 → 730.98（官方 730）
        ys = sorted({round(item["rect"].y0, 1) for item in page.get_drawings()})
        xs0 = min(item["rect"].x0 for item in page.get_drawings())
        xs1 = max(item["rect"].x1 for item in page.get_drawings())
        assert xs0 == pytest.approx(19.48, abs=0.1) and xs1 == pytest.approx(730.98, abs=0.1)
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


def social_config(name="养老缴费明细"):
    return load_template(ROOT / "templates" / f"{name}.json")


def social_rows(count):
    rows = []
    for i in range(1, count + 1):
        rows.append({
            "序号": str(i), "居民身份证号码": "35050019900101001X", "姓名": f"测试{i}",
            "本期正常实缴月数": "1", "本期正常缴费基数": "4000", "险种类型": "企业职工基本养老保险",
            "本期单位缴费金额": "10", "本期个人缴费金额": "5", "本期补缴月数": "0",
            "本期补缴基数": "0", "本期政策性月数": "0", "本期政策性基数": "0",
            "本期缴费月数合计": "1", "本期缴费基数合计": "4000",
        })
    return rows


# 右侧标签在 K 列内向右微移，对齐官方 x≈609（WPS 会裁掉普通前导空格，用 en/thin space）
SOCIAL_SHIFT = "\u2002\u2009"

SOCIAL_META = {
    "单位名称": "合成公司", "社保编码": "202101062439", "经办日期": "2026年06月03日",
    "文件检验码": "ABC123", "缴费期间": "2026年05月至2026年05月",
    "险种类型": "企业养老[√]工伤保险[ ]",
}


def test_social_pension_and_injury_presets_are_independent():
    pension, pension_book = social_config("养老缴费明细")
    injury, injury_book = social_config("工伤缴费明细")
    assert pension_book.name == "养老缴费明细.xlsx" and injury_book.name == "工伤缴费明细.xlsx"
    assert pension_book.read_bytes() == injury_book.read_bytes()
    assert pension_book.is_file() and injury_book.is_file()
    for config in (pension, injury):
        assert config["detail"]["rows_per_page"] == 14
        assert config["detail"]["start_row"] == 11 and config["detail"]["total_row"] == 25
        assert config["detail"]["trailing_rows"] == 2
        assert list(config["detail"]["columns"]) == list("ABCDEFGHIJKLMN")
        assert set(config["first_fields"]) == {"文件检验码", "缴费期间"}
        assert set(config["tail_fields"]) == {"缴费单位负责人", "经办人", "缴费单位"}
        assert config["import_defaults"] == {"header_row": 6, "first_row": 8}
        assert config["meta_aliases"] == {"缴费单位负责人": "单位名称", "经办人": "单位名称", "缴费单位": "单位名称"}
    assert pension["meta"]["险种类型"] == "企业养老[√]工伤保险[ ]"
    assert injury["meta"]["险种类型"] == "企业养老[ ]工伤保险[√]"
    assert pension["mappings"]["本期个人缴费金额"] == "列8"
    assert injury["mappings"]["本期个人缴费金额"] == "列9"
    assert pension["mappings"]["姓名"] == injury["mappings"]["姓名"] == "姓名"
    assert pension["mappings"]["本期正常实缴月数"] == "本期正常\n实缴月数"


def test_social_workbook_pagination_tail_fields_and_signatures(tmp_path):
    config, template_path = social_config()
    assert config.get("mappings_confirmed")

    # 24 人 → 2 页：首页 14 行（中间页），续页 10 行（尾页）
    destination = tmp_path / "养老24.xlsx"
    summary = detail_workbook.build_detail_workbook(
        social_rows(24), config, template_path, destination, SOCIAL_META)
    assert summary["pages"] == 2 and summary["rows"] == 24
    assert summary["amount"] == "240.00"
    assert summary["totals"]["本期单位缴费金额"] == "240.00"
    book = load_workbook(destination)
    assert book.sheetnames == ["第1页", "第2页"]
    first, last = book["第1页"], book["第2页"]

    # 仅首页字段：标题（期间 + suffix）与文件检验码（prefix）
    assert first["A2"].value == "2026年05月至2026年05月社会保险缴费明细表"
    assert first["A3"].value == "文件检验码：ABC123"
    # 公共字段：首页与续页同一坐标
    assert first["A7"].value == "社保编码：\u2009202101062439"
    assert first["K7"].value == SOCIAL_SHIFT + "经办日期：\u20092026年06月03日"
    assert first["A8"].value == "单位名称：\u2009合成公司"
    assert first["K8"].value == SOCIAL_SHIFT + "险种类型：\u2009企业养老[√]工伤保险[ ]"
    # 中间页删除合计行与两行签名（trailing_rows=2）
    assert first["A11"].value == "1" and first["A24"].value == "14"
    assert not any(cell.value and ("或访问" in str(cell.value) or "zwfw.rst.fujian.gov.cn" in str(cell.value))
                   for row in first.iter_rows() for cell in row)
    # 本期正常缴费基数 E 列按整数格式写入（不显示小数，原版官方 PDF 为整数），且存为数值而非文本
    assert first["E11"].number_format == "0" and float(first["E11"].value) == 4000.0
    assert not isinstance(first["E11"].value, str) and first["E14"].number_format == "0"
    assert "合计" not in {cell.value for row in first.iter_rows() for cell in row}
    assert first["A26"].value is None and first["A27"].value is None
    assert first.print_area.split("!")[-1].replace("$", "") == "A1:N24"

    # 尾页（续页）：不再写标题 / 检验码
    assert last["A2"].value is None and last["A3"].value is None
    assert last["K5"].value == SOCIAL_SHIFT + "经办机构(签章)："
    assert "K5:N6" in {str(item) for item in last.merged_cells.ranges}
    assert last["A8"].value == "单位名称：\u2009合成公司"
    assert last["K8"].value == SOCIAL_SHIFT + "险种类型：\u2009企业养老[√]工伤保险[ ]"
    assert last["A11"].value == "15" and last["C11"].value == "测试15"
    assert last["A20"].value == "24"
    # 未用 4 行明细删除后：合计行 25→21，签名 26/27→22/23
    assert last["B21"].value == "合计"
    assert float(last["G21"].value) == 240.0 and float(last["H21"].value) == 120.0
    assert float(last["N21"].value) == 96000.0 and float(last["M21"].value) == 24.0
    # 合计行的本期正常缴费基数同样按整数格式显示（不显示小数）
    assert last["E21"].number_format == "0" and float(last["E21"].value) == 96000.0
    # 尾页字段：meta_aliases 把「单位名称」复制到三个签名格
    assert last["A22"].value == "缴费单位负责人：\u2009\u2009合成公司"
    assert last["J22"].value == "经办人：  合成公司"
    assert last["A23"].value == "缴费单位：合成公司"
    assert last.print_area.split("!")[-1].replace("$", "") == "A1:N23"
    # 页脚：页码由工作表页脚自动生成；页码数字用官方原样的 Arial Regular 10pt（WPS 导出 ArialMT 9.95，
    # 对应官方 Helvetica 10pt 常规；不再是粗体大号），汉字宋体 11pt（原始 XML 里带字体切换码）
    import zipfile
    with zipfile.ZipFile(destination) as archive:
        sheet_xml = "".join(archive.read(name).decode("utf-8") for name in archive.namelist()
                            if name.startswith("xl/worksheets/sheet"))
    assert "&amp;P" in sheet_xml and "&amp;N" in sheet_xml
    assert 'Arial,Regular"&amp;10&amp;P' in sheet_xml and 'Arial,Regular"&amp;10&amp;N' in sheet_xml
    assert 'Arial,Bold' not in sheet_xml.split("<oddFooter>")[-1]
    assert '宋体,Regular"&amp;11' in sheet_xml
    # 页脚间距按官方实测排布：第后 3 空格、数字后 3 空格+thin+2 hair、页与共之间 1 空格、
    # 共后 3 空格+hair、末数字后 3 空格+hair（字符落点对齐官方 YD PDF）
    assert '第   &amp;"Arial,Regular"&amp;10&amp;P&amp;"宋体,Regular"&amp;11   \u2009\u200a\u200a页 共   \u200a' in sheet_xml
    assert '&amp;"Arial,Regular"&amp;10&amp;N&amp;"宋体,Regular"&amp;11   \u200a页' in sheet_xml
    book.close()


def test_social_workbook_single_page_keeps_total_and_signatures(tmp_path):
    config, template_path = social_config("工伤缴费明细")
    destination = tmp_path / "工伤5.xlsx"
    summary = detail_workbook.build_detail_workbook(
        social_rows(5), config, template_path, destination,
        {**SOCIAL_META, "险种类型": "企业养老[ ]工伤保险[√]"})
    assert summary["pages"] == 1 and summary["rows"] == 5
    book = load_workbook(destination)
    sheet = book["第1页"]
    assert sheet["A2"].value == "2026年05月至2026年05月社会保险缴费明细表"
    assert sheet["K8"].value == SOCIAL_SHIFT + "险种类型：\u2009企业养老[ ]工伤保险[√]"
    assert sheet["A11"].value == "1" and sheet["A15"].value == "5"
    assert sheet["B16"].value == "合计" and float(sheet["G16"].value) == 50.0
    assert sheet["A17"].value == "缴费单位负责人：\u2009\u2009合成公司"
    assert sheet["A18"].value == "缴费单位：合成公司"
    assert sheet.print_area.split("!")[-1].replace("$", "") == "A1:N18"
    book.close()


def test_social_workbook_empty_first_fields_when_meta_blank(tmp_path):
    config, template_path = social_config()
    destination = tmp_path / "养老2.xlsx"
    detail_workbook.build_detail_workbook(
        social_rows(2), config, template_path, destination,
        {"单位名称": "合成公司"})
    book = load_workbook(destination)
    first = book["第1页"]
    # 未填期间时标题只剩 suffix；文件检验码留空时自动生成 UUID v4（32 位大写无横杠）；险种类型取模板 meta 默认
    assert first["A2"].value == "社会保险缴费明细表"
    code = first["A3"].value
    assert re.fullmatch(r"文件检验码：[0-9A-F]{32}", code)
    assert code.split("：", 1)[1][12] == "4" and code.split("：", 1)[1][16] in "89AB"
    assert first["K8"].value == SOCIAL_SHIFT + "险种类型：\u2009企业养老[√]工伤保险[ ]"
    assert first["A8"].value == "单位名称：\u2009合成公司"
    book.close()


def test_file_check_code_auto_generates_uuid4_without_hyphens(tmp_path):
    """文件检验码留空时按 UUID v4 生成 32 位大写无横杠；手填值优先保留。"""
    config, template_path = social_config()
    codes = []
    for name in ("一", "二"):
        destination = tmp_path / f"{name}.xlsx"
        detail_workbook.build_detail_workbook(
            social_rows(2), config, template_path, destination, {"单位名称": "合成公司"})
        book = load_workbook(destination)
        value = book["第1页"]["A3"].value
        book.close()
        assert re.fullmatch(r"文件检验码：[0-9A-F]{32}", value)
        raw = value.split("：", 1)[1]
        assert raw[12] == "4" and raw[16] in "89AB"  # UUID v4 的版本位与变体位
        codes.append(raw)
    assert codes[0] != codes[1]  # 每次导出独立生成

    destination = tmp_path / "custom.xlsx"
    detail_workbook.build_detail_workbook(
        social_rows(2), config, template_path, destination,
        {"单位名称": "合成公司", "文件检验码": "CUSTOM123"})
    book = load_workbook(destination)
    assert book["第1页"]["A3"].value == "文件检验码：CUSTOM123"
    book.close()


def test_social_template_header_layout_fonts_and_borders_match_official():
    """首页行高/字体保证标题与左上两行完整且宽度贴近官方；无网址行；边框 hair；右侧标签用微移空格对齐。"""
    for name in ("养老缴费明细", "工伤缴费明细"):
        config, template_path = social_config(name)
        book = load_workbook(template_path)
        first = book["首页"]
        heights = {r: first.row_dimensions[r].height for r in range(1, 9)}
        # 行 3 = STSong 9.8pt（需 ≥12.3）、行 4 = 宋体 10pt（需 ≥12.05）、行 5 空行保留原高度 13.0
        assert heights[3] >= 12.9 and heights[4] >= 12.2 and heights[5] == pytest.approx(13.0, abs=0.05), name
        # 标题底对齐行 2 底部：行 1 + 行 2 保持 67.5pt，标题垂直位置不变
        assert heights[1] + heights[2] == pytest.approx(67.5)
        # 行 1–8 合计保持 162.75pt，表格顶线位置不变
        assert sum(heights.values()) == pytest.approx(162.75)
        # 行 6 压到 8.4（让 K5:N6 底部对齐的经办机构落到官方 y≈103，行 7 起点上提）、
        # 行 7 撑到 20.0（社保编码/经办日期居中落 y≈120，两行间距拉回官方 18）、行 8 28.65
        assert heights[6] == pytest.approx(8.4, abs=0.05)
        assert heights[7] == pytest.approx(20.0, abs=0.05)
        assert heights[8] == pytest.approx(28.65, abs=0.05)
        # 左上两行：校验码行 STSong 9.8 防止右端顶到 16pt 标题左端，真伪提示宋体 10pt；
        # 原第 3 行网址「或访问 https://…」已去掉：A5 为空、不合并，模板里不再出现该网址
        assert first["A3"].font.name == "STSong" and first["A3"].font.sz == 9.8
        assert first["A4"].font.name == "宋体" and first["A4"].font.sz == 10
        assert first["A5"].value is None
        merged = {str(item) for item in first.merged_cells.ranges}
        assert "A5:E5" not in merged
        assert not any(cell.value and ("或访问" in str(cell.value) or "zwfw.rst.fujian.gov.cn" in str(cell.value))
                       for row in first.iter_rows() for cell in row)
        # 经办机构标签跨行 5–6 合并：首页底部对齐（落 y≈103），续页垂直居中（落 y≈45）
        assert "K5:N6" in merged and "K6:N6" not in merged
        assert first["K5"].value == SOCIAL_SHIFT + "经办机构(签章)："
        assert first["K5"].alignment.vertical == "bottom"
        # 社保编码 / 经办日期：首页垂直居中（落 y≈120），续页仍 top 对齐（y≈62）
        assert first["A7"].alignment.vertical == "center"
        assert first["K7"].alignment.vertical == "center"
        # 右侧标签前缀带 en/thin space 微移（普通前导空格会被 WPS 裁掉）
        assert config["prefixes"]["经办日期"].startswith(SOCIAL_SHIFT)
        assert config["prefixes"]["险种类型"].startswith(SOCIAL_SHIFT)
        assert not config["prefixes"]["经办日期"].startswith(" ")
        # 明细与合计行的边框为 hair（WPS 导出约 0.5pt 发丝线，thin 会导出约 0.96pt 粗线）
        for coord in ("A11", "N11", "A25", "N25"):
            cell = first[coord]
            for edge in ("left", "right", "top", "bottom"):
                assert getattr(cell.border, edge).style == "hair", (name, coord, edge)
        # 表头合并区外框同样是 hair
        for edge in ("left", "top"):
            assert getattr(first["A9"].border, edge).style == "hair"
        nxt = book["续页"]
        assert nxt["A11"].border.left.style == "hair"
        assert "K5:N6" in {str(item) for item in nxt.merged_cells.ranges}
        # 续页保持原对齐：经办机构居中、社保编码/经办日期 top（落点与官方续页一致）
        assert nxt["K5"].alignment.vertical == "center"
        assert nxt["A7"].alignment.vertical == "top" and nxt["K7"].alignment.vertical == "top"
        # 本期正常缴费基数（E 列）数据与合计行都用整数格式 0（不带小数）
        for sheet in (first, nxt):
            assert sheet["E11"].number_format == "0"
            assert sheet["E25"].number_format == "0"
        book.close()


def test_social_workbook_overflow_tail_puts_total_and_signatures_on_new_page(tmp_path):
    """养老/工伤：首页 14 条、续页满页 17 条，尾页带合计+签名最多 13 条。
    续页剩 14~17 条时：数据照常排满该页、不写合计/签名，再按续页表头格式另起一页，
    只放合计行与两行签名（空数据页）。29 条 = 14 + 15(无合计) + 合计签名页。"""
    config, template_path = social_config()
    assert config["detail"]["rows_per_page"] == 14
    assert config["detail"]["next_rows_per_page"] == 17
    assert config["detail"]["tail_rows_per_page"] == 13
    destination = tmp_path / "养老29.xlsx"
    summary = detail_workbook.build_detail_workbook(
        social_rows(29), config, template_path, destination, SOCIAL_META)
    assert summary["pages"] == 3 and summary["rows"] == 29
    assert summary["amount"] == "290.00"
    book = load_workbook(destination)
    assert book.sheetnames == ["第1页", "第2页", "第3页"]
    first, second, last = (book[name] for name in book.sheetnames)

    def has_total(sheet):
        return any(cell.value == "合计" for row in sheet.iter_rows() for cell in row)

    # 第 1 页：首页 14 条，非尾页不写合计/签名
    assert first["A11"].value == "1" and first["A24"].value == "14"
    assert not has_total(first)
    # 第 2 页：续页 15 条（15–29）排满数据区 11–25，非尾页同样不写合计/签名
    assert second["A11"].value == "15" and second["A25"].value == "29"
    assert second["G11"].number_format == "0.00" and second["H11"].number_format == "#,##0.00"
    assert not has_total(second)
    # 第 3 页：续页表头格式 + 空数据区，只写合计行（模板 28 行上移 17 行→11）与签名（12/13）
    assert last["A11"].value is None and last["C11"].value is None
    assert last["B11"].value == "合计"
    assert float(last["G11"].value) == 290.0 and float(last["H11"].value) == 145.0
    assert float(last["E11"].value) == 116000.0 and float(last["N11"].value) == 116000.0
    assert last["E11"].number_format == "0"
    assert last["A12"].value == "缴费单位负责人：\u2009\u2009合成公司"
    assert last["J12"].value == "经办人：  合成公司"
    assert last["A13"].value == "缴费单位：合成公司"
    # 续页表头（经办机构/社保编码/单位名称/险种类型）保留在合计页上方
    assert last["K5"].value == SOCIAL_SHIFT + "经办机构(签章)："
    assert last["A7"].value == "社保编码：\u2009202101062439"
    assert last["A8"].value == "单位名称：\u2009合成公司"
    assert "K5:N6" in {str(item) for item in last.merged_cells.ranges}
    assert last.print_area.split("!")[-1].replace("$", "") == "A1:N13"
    book.close()


def test_social_workbook_pagination_boundaries_with_summary_page(tmp_path):
    """边界：续页剩 1~13 条时合计与数据同页；剩 14~17 条时数据整页 + 合计另页。
    27→2 页；28/29/30/31（续页余 14~17）→3 页；32/33（余 1/2）→3 页；44→3 页；45→4 页。"""
    config, template_path = social_config()
    expected_pages = {27: 2, 28: 3, 29: 3, 30: 3, 31: 3, 32: 3, 33: 3, 44: 3, 45: 4}
    books = {}
    for count, pages in expected_pages.items():
        destination = tmp_path / f"养老{count}.xlsx"
        summary = detail_workbook.build_detail_workbook(
            social_rows(count), config, template_path, destination, SOCIAL_META)
        assert summary["pages"] == pages and summary["rows"] == count, count
        book = load_workbook(destination)
        books[count] = book
        sheets = book.worksheets
        # 首页与中间页都没有合计，末页一定有合计
        for sheet in sheets[:-1]:
            assert not any(c.value == "合计" for row in sheet.iter_rows() for c in row), count
        last = sheets[-1]
        assert any(c.value == "合计" for row in last.iter_rows() for c in row), count

    # 27：续页尾页 13 条与合计同页（合计在 24 行），不是空合计页
    b27 = books[27]
    assert b27["第2页"]["A11"].value == "15" and b27["第2页"]["A23"].value == "27"
    assert b27["第2页"]["B24"].value == "合计" and b27["第2页"]["A11"].value is not None
    # 28~31：续页数据页分别 14/15/16/17 条且无合计，末页为空数据合计页
    for count, rows_on_data_page in ((28, 14), (29, 15), (30, 16), (31, 17)):
        data_page = books[count]["第2页"]
        assert data_page["A11"].value == "15"
        assert data_page[f"A{10 + rows_on_data_page}"].value == str(count)
        summary_page = books[count]["第3页"]
        assert summary_page["A11"].value is None and summary_page["B11"].value == "合计"
    # 32：14 + 17（15..31 整页无合计）+ 尾页 1 条（32）与合计同页（合计上移到 12 行）
    b32 = books[32]
    assert b32["第2页"]["A11"].value == "15" and b32["第2页"]["A27"].value == "31"
    tail32 = b32["第3页"]
    assert tail32["A11"].value == "32" and tail32["B12"].value == "合计"
    # 45：14 + 17 + 14（数据整页无合计）+ 空数据合计页
    b45 = books[45]
    assert b45["第3页"]["A11"].value == "32" and b45["第3页"]["A24"].value == "45"
    assert b45["第4页"]["A11"].value is None and b45["第4页"]["B11"].value == "合计"
    for book in books.values():
        book.close()
