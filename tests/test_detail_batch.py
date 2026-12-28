from __future__ import annotations

import csv
import sys
import threading
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from excel_entry import detail_batch, detail_workbook
from excel_entry.workbooks import load_template

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE_NAMES = ("养老缴费明细", "工伤缴费明细", "医保缴费明细", "生育缴费明细")


def load_templates():
    return [load_template(ROOT / "templates" / f"{name}.json") for name in TEMPLATE_NAMES]


def template_map():
    return {config["name"]: (config, path) for config, path in load_templates()}


def _row(ws, row, values):
    for column, value in values.items():
        ws[f"{column}{row}"] = value


def write_injury_source(path: Path, month=5, count=15, file_code="39BAC7E2E9E74755876E92336A4D4BB5",
                        total_delta=Decimal("0"), with_total=True, insurance="企业养老[ ]工伤保险[ √]",
                        kind="工伤保险"):
    """按官方 GH 导出格式写一份养老/工伤源表（工伤列布局；A..O 列，表头 6、数据 8 起）。"""
    ws = Workbook().active
    ws.title = "Sheet1"
    ws["A1"] = f"2026年{month:02d}月至2026年{month:02d}月社会保险缴费明细表"
    ws["A2"] = f"文件检验码：{file_code}"
    ws["A3"] = "此件真伪，可通扫描上方二维码进行校验"
    ws["L3"] = "\n经办机构(签章)："
    ws["A4"] = "社保编码：  202101062439"
    ws["L4"] = "经办日期： 2026年06月12日"
    ws["A5"] = "单位名称：  泉州市测试用品有限公司"
    ws["L5"] = f"险种类型： {insurance}"
    _row(ws, 6, {"A": "序号", "B": "居民身份证号码", "C": None, "D": "姓名", "E": "本期正常\n实缴月数",
                 "F": "本期正常缴费基数", "G": "险种类型", "H": "缴费金额", "I": None,
                 "J": "本期补缴\n月数", "K": "本期补缴基数", "L": "本期政策\n性月数",
                 "M": "本期政策性基数", "N": "本期缴费\n月数合计", "O": "本期缴费基数合计"})
    _row(ws, 7, {"H": "单位", "I": "个人"})
    total_base = total_amount = Decimal("0")
    for index in range(1, count + 1):
        base = Decimal(5000 + index * 10)
        amount = Decimal("11.72") + index
        total_base += base
        total_amount += amount
        _row(ws, 7 + index, {"A": index, "B": f"35050019900101{index:04d}", "D": f"测试{index}",
                             "E": 1, "F": base, "G": kind, "H": amount, "I": 0, "J": 0, "K": 0,
                             "L": 0, "M": 0, "N": 1, "O": base})
    if with_total:
        _row(ws, 8 + count, {"A": "合计", "E": count, "F": total_base, "H": total_amount + total_delta,
                             "I": 0, "J": 0, "K": 0, "L": 0, "M": 0, "N": count, "O": total_base})
    ws[f"A{10 + count}"] = "缴费单位负责人：  泉州市测试用品有限公司"
    wb = ws.parent
    wb.save(path)
    return {"rows": count, "base": total_base, "amount": total_amount}


def write_medical_source(path: Path, month=5, count=13, total_delta=Decimal("0"),
                         file_code_label="2026年06月03日", extra_period=None):
    """按官方 GH 格式写一份医保源表（A..O 列，表头 6、数据 8 起）。"""
    code = f"2026{month:02d}"
    ws = Workbook().active
    ws.title = "Sheet1"
    ws["A1"] = "表:医保网上办事大厅"
    ws["A4"] = " 单位编号：35050000000000322162"
    ws["J4"] = "    单位名称：泉州市测试用品有限公司"
    _row(ws, 6, {"B": "人员姓名", "D": "证件号码", "F": "人员类型", "G": "险种类型",
                 "H": "\n费款所属\n期", "J": "账目年月", "K": "\n单位缴费基数",
                 "L": "职工基本医疗保险缴费", "N": "缴费总金额", "O": "划拨金额"})
    _row(ws, 7, {"L": "单位实缴金额", "M": "个人实缴金额"})
    total_unit = total_personal = Decimal("0")
    for index in range(1, count + 1):
        unit = Decimal("100.00") + index
        personal = Decimal("20.00") + index
        period_value = extra_period if (extra_period and index == count) else code
        _row(ws, 7 + index, {"A": index, "B": f"测试{index}", "D": f"35050019900101{index:04d}",
                             "F": "职工在职", "G": " 职工基本医疗保", "H": period_value,
                             "J": f"{code}-{code}", "K": 7000 + index, "L": unit, "M": personal,
                             "N": unit + personal, "O": personal})
        total_unit += unit
        total_personal += personal
    _row(ws, 8 + count, {"A": "合计：", "F": "职工在职", "L": total_unit,
                         "M": total_personal, "N": total_unit + total_personal + total_delta,
                         "O": total_personal})
    ws[f"H{10 + count}"] = "第3页  共3页"
    ws[f"B{11 + count}"] = "打印人:"
    ws[f"L{12 + count}"] = f"打印日期:                 {file_code_label}"
    ws.parent.save(path)
    return {"rows": count, "amount": total_unit + total_personal}


def write_maternity_source(path: Path, month=5, count=3):
    code = f"2026{month:02d}"
    ws = Workbook().active
    ws.title = "Sheet1"
    ws["A1"] = "表:医保网上办事大厅"
    ws["A3"] = "单位编号：35050000000000322162                    单位名称：泉州市测试用品有限公司"
    _row(ws, 4, {"B": "人员姓名", "D": "证件号码", "F": "人员类型", "G": "险种类型",
                 "H": "\n费款所属\n期", "I": "账目年月", "J": "\n单位缴费基数",
                 "K": "职工基本医疗保险缴费", "M": "缴费总金额", "N": "划拨金额"})
    _row(ws, 5, {"K": "单位实缴金额", "L": "个人实缴金额"})
    total = Decimal("0")
    for index in range(1, count + 1):
        unit = Decimal("22.17") + index
        total += unit
        _row(ws, 5 + index, {"A": index, "C": f"生育{index}", "E": f"35050019900101{index:04d}",
                             "F": "职工在职", "G": " 生育保险", "H": code, "I": f"{code}-{code}",
                             "J": 4433, "K": unit, "L": 0, "M": unit, "N": 0})
    _row(ws, 6 + count, {"A": "合计：", "F": "职工在职", "K": total, "L": 0, "M": total, "N": 0})
    ws[f"A{8 + count}"] = f"打印日期：          {code[:4]}年{month:02d}月05日"
    ws.parent.save(path)
    return {"rows": count, "amount": total}


def test_template_keywords_and_auto_match():
    templates = template_map()
    assert detail_batch.template_keywords(templates["养老缴费明细"][0]) == ("养老",)
    assert detail_batch.template_keywords(templates["工伤缴费明细"][0]) == ("工伤",)
    assert detail_batch.template_keywords(templates["医保缴费明细"][0]) == ("医疗", "医保")
    assert detail_batch.template_keywords(templates["生育缴费明细"][0]) == ("生育",)

    ordered = load_templates()
    for relative, expected in (("养老保险/焦点202605养老保险GH.xlsx", "养老缴费明细"),
                               ("工伤保险/焦点202605工伤保险-GH.xlsx", "工伤缴费明细"),
                               ("医疗保险/焦点202605医疗保险GH.xlsx", "医保缴费明细"),
                               ("生育保险/焦点202605生育保险缴费明细GH.xlsx", "生育缴费明细"),
                               ("2026/某公司医保明细.xlsx", "医保缴费明细")):
        matched, reason = detail_batch.match_detail_template(relative, ordered)
        assert matched is not None and matched[0]["name"] == expected and not reason
    # 文件名关键词优先于上级文件夹
    matched, _ = detail_batch.match_detail_template("养老保险/202605工伤补录.xlsx", ordered)
    assert matched[0]["name"] == "工伤缴费明细"
    assert detail_batch.match_detail_template("杂项/202605.xlsx", ordered)[0] is None
    _, reason = detail_batch.match_detail_template("202605养老工伤合并.xlsx", ordered)
    assert "同时命中多个模板" in reason


def test_scan_injury_source_passes_and_extracts_meta(tmp_path):
    config, template_path = template_map()["工伤缴费明细"]
    source = tmp_path / "焦点202605工伤保险-GH.xlsx"
    expected = write_injury_source(source)
    item = detail_batch.scan_detail_file(source, "工伤保险/焦点202605工伤保险-GH.xlsx", config, template_path)
    assert item.ok, item.errors
    assert item.template_name == "工伤缴费明细"
    assert item.period == "2026年05月至2026年05月" and item.period_code == "202605"
    assert item.rows_count == expected["rows"] and item.pages == 2  # 14 + 1，尾页同页放合计
    assert item.amount == f"{expected['amount']:,.2f}"
    assert item.output_stem == "工伤缴费明细_202605"
    assert item.meta["文件检验码"] == "39BAC7E2E9E74755876E92336A4D4BB5"
    assert item.meta["社保编码"] == "202101062439"
    assert item.meta["经办日期"] == "2026年06月12日"
    assert item.meta["单位名称"] == "泉州市测试用品有限公司"
    assert item.meta["险种类型"] == "企业养老[ ]工伤保险[√]"  # 源表 [ √] 规范为 [√]


def test_scan_medical_and_maternity_extract_company_period_and_print_date(tmp_path):
    templates = template_map()
    medical_path = tmp_path / "焦点202605医疗保险GH.xlsx"
    expected = write_medical_source(medical_path)
    config, template_path = templates["医保缴费明细"]
    medical = detail_batch.scan_detail_file(medical_path, "医疗保险/焦点202605医疗保险GH.xlsx", config, template_path)
    assert medical.ok, medical.errors
    assert medical.meta == {"单位编号": "35050000000000322162", "单位名称": "泉州市测试用品有限公司",
                            "打印日期": "2026年06月03日"}
    assert medical.period == "202605" and medical.period_code == "202605"
    assert medical.rows_count == expected["rows"] and medical.pages == 2  # 12 + 1
    assert medical.amount == f"{expected['amount']:,.2f}"

    maternity_path = tmp_path / "焦点202605生育保险缴费明细GH.xlsx"
    expected = write_maternity_source(maternity_path)
    config, template_path = templates["生育缴费明细"]
    maternity = detail_batch.scan_detail_file(maternity_path, "生育保险/焦点202605生育保险缴费明细GH.xlsx",
                                              config, template_path)
    assert maternity.ok, maternity.errors
    assert maternity.meta["单位名称"] == "泉州市测试用品有限公司"
    assert maternity.meta["打印日期"] == "2026年05月05日"
    assert maternity.rows_count == 3 and maternity.pages == 1
    assert maternity.amount == f"{expected['amount']:,.2f}"


def test_scan_reports_total_mismatch_and_missing_total_row(tmp_path):
    config, template_path = template_map()["工伤缴费明细"]
    bad_total = tmp_path / "焦点202605工伤保险-GH.xlsx"
    write_injury_source(bad_total, total_delta=Decimal("1.00"))
    item = detail_batch.scan_detail_file(bad_total, "工伤保险/a.xlsx", config, template_path)
    assert not item.ok
    assert any("合计不一致" in error and "本期单位缴费金额" in error for error in item.errors)

    no_total = tmp_path / "无合计.xlsx"
    write_injury_source(no_total, with_total=False)
    item = detail_batch.scan_detail_file(no_total, "工伤保险/b.xlsx", config, template_path)
    assert not item.ok and any("未找到“合计”行" in error for error in item.errors)


def test_scan_detects_wrong_template_period_and_missing_meta(tmp_path):
    templates = template_map()
    config, template_path = templates["工伤缴费明细"]
    # 文件名月份 202606 但表内是 2026年05月
    path = tmp_path / "焦点202606工伤保险-GH.xlsx"
    write_injury_source(path, month=5)
    item = detail_batch.scan_detail_file(path, "工伤保险/x.xlsx", config, template_path)
    assert any("文件名里的月份 202606 与表内费款所属期 202605 不一致" in error for error in item.errors)

    # 养老勾选写成工伤：险种类型不符
    wrong_kind = tmp_path / "错险种.xlsx"
    write_injury_source(wrong_kind, insurance="企业养老[ √]工伤保险[ ]")
    item = detail_batch.scan_detail_file(wrong_kind, "工伤保险/x.xlsx", config, template_path)
    assert any("险种类型不符" in error for error in item.errors)

    # 缺少文件检验码（源表不写代码）
    no_code = tmp_path / "焦点202605工伤保险无码.xlsx"
    write_injury_source(no_code, file_code="")
    item = detail_batch.scan_detail_file(no_code, "工伤保险/x.xlsx", config, template_path)
    assert any("文件检验码" in error for error in item.errors)
    # 医保：费款所属期出现两个月份
    medical_path = tmp_path / "焦点202605医疗保险GH.xlsx"
    write_medical_source(medical_path, extra_period="202606")
    config, template_path = templates["医保缴费明细"]
    item = detail_batch.scan_detail_file(medical_path, "医疗保险/m.xlsx", config, template_path)
    assert any("费款所属期不一致" in error for error in item.errors)


def test_scan_detects_sequence_gap(tmp_path):
    config, template_path = template_map()["工伤缴费明细"]
    source = tmp_path / "焦点202605工伤保险-GH.xlsx"
    write_injury_source(source)
    book = load_workbook(source)
    book.active["A10"] = 99  # 第 3 行序号被改坏
    book.save(source)
    item = detail_batch.scan_detail_file(source, "工伤保险/x.xlsx", config, template_path)
    assert any("序号不连续" in error for error in item.errors)


def test_scan_batch_flags_duplicate_outputs_and_lists_files(tmp_path):
    templates = load_templates()
    root = tmp_path / "四险"
    for folder in ("工伤保险", "医疗保险"):
        (root / folder).mkdir(parents=True)
    write_injury_source(root / "工伤保险" / "焦点202605工伤保险-GH.xlsx")
    write_injury_source(root / "工伤保险" / "焦点202606工伤保险-GH.xlsx", month=6)
    write_medical_source(root / "医疗保险" / "焦点202605医疗保险GH.xlsx")
    (root / "工伤保险" / "~$焦点202605工伤保险-GH.xlsx").write_bytes(b"lock")
    (root / "工伤保险" / "说明.txt").write_text("ignore", encoding="utf-8")

    files = detail_batch.list_source_files(root, recursive=True)
    assert [path.name for path in files] == ["焦点202605医疗保险GH.xlsx", "焦点202605工伤保险-GH.xlsx",
                                             "焦点202606工伤保险-GH.xlsx"]
    items = detail_batch.scan_batch(files, root, templates)
    assert all(item.ok for item in items)
    assert [item.template_name for item in items] == ["医保缴费明细", "工伤缴费明细", "工伤缴费明细"]
    assert [item.period_code for item in items] == ["202605", "202605", "202606"]

    # 两个不同子文件夹里同模板同月份：输出同名，全部标错
    dup_root = tmp_path / "重复"
    (dup_root / "A").mkdir(parents=True)
    (dup_root / "B").mkdir(parents=True)
    write_injury_source(dup_root / "A" / "焦点202605工伤保险-GH.xlsx")
    write_injury_source(dup_root / "B" / "焦点202605工伤保险副本.xlsx")
    dup_files = detail_batch.list_source_files(dup_root, recursive=True)
    items = detail_batch.scan_batch(dup_files, dup_root, templates)
    assert all(not item.ok and any("输出文件名重复" in error for error in item.errors) for item in items)
    with pytest.raises(ValueError, match="未通过校验"):
        detail_batch.export_batch_items(items, tmp_path / "out")


def test_export_batch_items_writes_one_workbook_pdf_and_report(tmp_path, monkeypatch):
    templates = load_templates()
    root = tmp_path / "src"
    (root / "工伤保险").mkdir(parents=True)
    (root / "生育保险").mkdir(parents=True)
    write_injury_source(root / "工伤保险" / "焦点202605工伤保险-GH.xlsx", count=13)
    write_maternity_source(root / "生育保险" / "焦点202605生育保险缴费明细GH.xlsx")
    files = detail_batch.list_source_files(root, recursive=True)
    items = detail_batch.scan_batch(files, root, templates)

    class FakeConverter:
        def __init__(self):
            self.exports = []

        def open(self):
            return self

        def close(self):
            pass

        def export(self, xlsx, pdf):
            self.exports.append((Path(xlsx), Path(pdf)))
            Path(pdf).write_bytes(b"%PDF-1.4 synthetic")
            return Path(pdf)

    monkeypatch.setattr(detail_batch, "PdfConverter", FakeConverter)
    monkeypatch.setattr(detail_workbook, "_validate_detail_pdf", lambda *args, **kwargs: None)
    out = tmp_path / "out"
    result = detail_batch.export_batch_items(items, out)

    assert result["success"] == 2 and result["failed"] == 0 and result["total"] == 2
    names = sorted(path.name for path in out.iterdir())
    assert names == ["工伤缴费明细_202605.pdf", "工伤缴费明细_202605.xlsx", "批量导出核对表.csv",
                     "生育缴费明细_202605.pdf", "生育缴费明细_202605.xlsx"]
    # 生成的工作簿内容与元信息：工伤表头来自源表（经办日期/社保编码/单位名称），明细行 15 条
    book = load_workbook(out / "工伤缴费明细_202605.xlsx")
    sheet = book["第1页"]
    assert sheet["A2"].value.endswith("2026年05月至2026年05月社会保险缴费明细表")
    assert sheet["A3"].value == "文件检验码：39BAC7E2E9E74755876E92336A4D4BB5"
    assert sheet["K7"].value.replace("\u2002", "").replace("\u2009", "") == "经办日期：2026年06月12日"
    assert sheet["A8"].value == "单位名称：\u2009泉州市测试用品有限公司"
    assert sheet["K8"].value.replace("\u2002", "").replace("\u2009", "") == "险种类型：企业养老[ ]工伤保险[√]"
    assert sheet["C11"].value == "测试1" and sheet["B11"].value == "350500199001010001"
    assert sheet["B24"].value == "合计" and float(sheet["G24"].value) == pytest.approx(
        sum(float(Decimal("11.72") + i) for i in range(1, 14)))
    assert float(sheet["H24"].value) == 0
    book.close()
    # 生育：姓名/证件号映射到列3/列5，个人实缴金额取列12
    book = load_workbook(out / "生育缴费明细_202605.xlsx")
    sheet = book["第1页"]
    assert sheet["B6"].value == "生育1" and sheet["C6"].value == "350500199001010001"
    assert float(sheet["J6"].value) == 0 and sheet["E3"].value.endswith("泉州市测试用品有限公司")
    book.close()
    # 核对表
    with (out / "批量导出核对表.csv").open(encoding="utf-8-sig", newline="") as stream:
        rows = list(csv.DictReader(stream))
    assert len(rows) == 2 and {row["结果"] for row in rows} == {"成功"}
    assert {row["模板"] for row in rows} == {"工伤缴费明细", "生育缴费明细"}
    assert all(row["人数"] and row["页数"] and row["输出PDF"] for row in rows)


def test_export_batch_refuses_existing_targets_and_handles_cancel(tmp_path, monkeypatch):
    templates = load_templates()
    source = tmp_path / "src" / "焦点202605工伤保险-GH.xlsx"
    source.parent.mkdir(parents=True)
    write_injury_source(source)
    items = detail_batch.scan_batch([source], source.parent, templates)
    out = tmp_path / "out"
    out.mkdir()
    (out / "工伤缴费明细_202605.pdf").write_bytes(b"old")
    with pytest.raises(ValueError, match="已有同名文件"):
        detail_batch.export_batch_items(items, out)

    empty = tmp_path / "empty"
    cancel = threading.Event()
    cancel.set()
    result = detail_batch.export_batch_items(items, empty, cancel_event=cancel)
    assert result["success"] == 0 and result["cancelled"] == 1 and result["failed"] == 0
    assert not (empty / "工伤缴费明细_202605.xlsx").exists()
    with (empty / "批量导出核对表.csv").open(encoding="utf-8-sig", newline="") as stream:
        rows = list(csv.DictReader(stream))
    assert rows[0]["结果"] == "已取消"


def test_paginate_rows_matches_official_split_rules():
    injury, _ = template_map()["工伤缴费明细"]
    medical, _ = template_map()["医保缴费明细"]
    rows = [{} for _ in range(31)]
    assert [len(chunk) for chunk in detail_workbook.paginate_rows(rows[:29], injury)] == [14, 15, 0]
    assert [len(chunk) for chunk in detail_workbook.paginate_rows(rows[:27], injury)] == [14, 13]
    assert [len(chunk) for chunk in detail_workbook.paginate_rows(rows[:31], injury)] == [14, 17, 0]
    assert [len(chunk) for chunk in detail_workbook.paginate_rows(rows[:29], medical)] == [12, 13, 4]


class _FakePdfConverter:
    """测试用：不写真实 PDF，只写占位文件，避免启动 WPS。"""

    def open(self):
        return self

    def close(self):
        pass

    def export(self, xlsx_path, pdf_path):
        Path(pdf_path).write_bytes(b"%PDF-1.4 fake")
        return Path(pdf_path)


def test_info_fields_and_missing_fields_flagged_and_summary(tmp_path):
    config, template_path = template_map()["工伤缴费明细"]
    path = tmp_path / "焦点202605工伤保险-GH.xlsx"
    write_injury_source(path, count=3)
    # 抹掉单位名称与社保编码标签所在单元格
    book = load_workbook(path)
    sheet = book.active
    sheet["A4"] = "无标签编码文本"
    sheet["A5"] = "无标签名称文本"
    book.save(path)
    book.close()

    item = detail_batch.scan_detail_file(path, path.name, config, template_path)
    assert not item.ok
    assert "社保编码" in item.missing_fields and "单位名称" in item.missing_fields
    assert detail_batch.missing_info_summary([item]) == [(path.name, item.missing_fields)]
    assert "缺少表头/单位信息" in item.status_text and "社保编码" in item.status_text

    # 在界面里补齐后，item 立即恢复通过；未补齐其余字段时仍标缺
    detail_batch.apply_item_overrides(item, {"单位名称": "补填的单位有限公司"})
    assert item.missing_fields == ["社保编码"] and not item.ok
    detail_batch.apply_item_overrides(item, {"社保编码": "202101062439"})
    assert item.ok and item.missing_fields == [] and item.meta_overrides == {
        "单位名称": "补填的单位有限公司", "社保编码": "202101062439"}


def test_apply_item_overrides_exports_modified_date_and_unit_name(tmp_path, monkeypatch):
    monkeypatch.setattr(detail_batch, "PdfConverter", _FakePdfConverter)
    monkeypatch.setattr(detail_batch, "finalize_detail_pdf", lambda *args, **kwargs: None)
    config, template_path = template_map()["工伤缴费明细"]
    src = tmp_path / "焦点202605工伤保险-GH.xlsx"
    write_injury_source(src, count=13)
    item = detail_batch.scan_detail_file(src, src.name, config, template_path)
    assert item.ok, item.errors

    detail_batch.apply_item_overrides(
        item, {"经办日期": "2026年07月09日", "单位名称": "改过名字的有限公司"})
    assert item.ok, item.errors
    out = tmp_path / "out"
    result = detail_batch.export_batch_items([item], out)
    assert result["success"] == 1 and result["failed"] == 0

    book = load_workbook(out / f"{item.output_stem}.xlsx")
    sheet = book["第1页"]
    assert "2026年07月09日" in str(sheet["K7"].value)
    assert "改过名字的有限公司" in str(sheet["A8"].value)
    # 尾页 alias 字段（缴费单位负责人 / 经办人 / 缴费单位）跟随新单位名称
    last = book[f"第{item.pages}页"]
    last_text = " ".join(str(cell.value or "") for row in last.iter_rows() for cell in row)
    assert "改过名字的有限公司" in last_text
    book.close()

    # 清空必填项时导出整批被拦下，不产出半成品
    detail_batch.apply_item_overrides(item, {"经办日期": "   "})
    assert not item.ok and "经办日期" in item.missing_fields
    with pytest.raises(ValueError, match="未通过校验"):
        detail_batch.export_batch_items([item], tmp_path / "out_blocked")

    # 恢复源表原值后回到初始提取结果
    detail_batch.reset_item_overrides(item)
    assert item.ok and item.meta == item.extracted_meta and not item.meta_overrides


def test_medical_info_fields_are_three_header_meta_fields(tmp_path):
    config, template_path = template_map()["医保缴费明细"]
    src = tmp_path / "焦点202605医疗保险GH.xlsx"
    write_medical_source(src, count=13)
    item = detail_batch.scan_detail_file(src, src.name, config, template_path)
    assert item.ok, item.errors
    fields = detail_batch.info_fields_for_config(config)
    # 医保/生育表头单位信息就是 3 项：单位名称、单位编号、打印日期
    assert [key for key, _label, _m in fields] == ["单位名称", "单位编号", "打印日期"]
    assert all(is_meta for _k, _l, is_meta in fields)
    assert detail_batch.info_fields_for_config(
        template_map()["养老缴费明细"][0])[0:5] == [
        ("单位名称", "单位名称", True), ("社保编码", "社保编码", True),
        ("经办日期", "经办日期", True), ("险种类型", "险种类型", True),
        ("缴费期间", "缴费期间", True)]

    detail_batch.apply_item_overrides(item, {"打印日期": "2026年07月01日", "单位编号": "35050000000000999999"})
    assert item.ok, item.errors
    assert item.meta["打印日期"] == "2026年07月01日"
    assert item.meta["单位编号"] == "35050000000000999999"


def test_apply_to_same_unit_syncs_matching_files_only(tmp_path):
    injury_cfg, injury_tp = template_map()["工伤缴费明细"]
    med_cfg, med_tp = template_map()["医保缴费明细"]
    root = tmp_path
    items = []
    for name, month, cfg, tp in [
        ("a/焦点202605工伤保险-GH.xlsx", 5, injury_cfg, injury_tp),
        ("a/焦点202606工伤保险-GH.xlsx", 6, injury_cfg, injury_tp),
    ]:
        p = root / name
        p.parent.mkdir(parents=True, exist_ok=True)
        write_injury_source(p, month=month, count=3)
        items.append(detail_batch.scan_detail_file(p, name, cfg, tp))
    med = root / "b/焦点202605医疗保险GH.xlsx"
    med.parent.mkdir(parents=True, exist_ok=True)
    write_medical_source(med, count=3)
    items.append(detail_batch.scan_detail_file(med, med.relative_to(root).as_posix(), med_cfg, med_tp))

    # 另一个单位（不同单位名称，也不与源编码相同）
    other_p = root / "c/焦点202605工伤保险-GH.xlsx"
    other_p.parent.mkdir(parents=True, exist_ok=True)
    write_injury_source(other_p, month=5, count=3)
    book = load_workbook(other_p)
    book.active["A5"] = "单位名称：  另一家单位有限公司"
    book.active["A4"] = "社保编码：  202199999999"
    book.save(other_p)
    book.close()
    other_item = detail_batch.scan_detail_file(other_p, other_p.relative_to(root).as_posix(),
                                               injury_cfg, injury_tp)
    items.append(other_item)
    assert all(i.ok for i in items)

    changed = detail_batch.apply_to_same_unit(
        items, items[0],
        {"单位名称": "统一更正单位有限公司", "社保编码": "202101069999", "经办日期": "2026年09月09日"},
        include_dates=False)
    # 本文件 + 同单位工伤 1 个 + 同单位名称的医保 1 个 = 3 个；另一家单位不动
    assert len(changed) == 3 and other_item not in changed
    assert items[1].meta["单位名称"] == "统一更正单位有限公司"
    assert items[1].meta["社保编码"] == "202101069999"
    assert items[1].meta["经办日期"] != "2026年09月09日"  # 默认不连带同步日期
    # 医保的单位编号字段没有被工伤的社保编码串改
    assert items[2].meta["单位名称"] == "统一更正单位有限公司"
    assert "单位编号" in items[2].meta and items[2].meta["单位编号"] == "35050000000000322162"
    assert other_item.meta["单位名称"] == "另一家单位有限公司"
    # 期间不同，不会因同步触发输出重名
    assert items[0].output_stem != items[1].output_stem


def test_export_revalidates_stale_missing_info(tmp_path, monkeypatch):
    monkeypatch.setattr(detail_batch, "PdfConverter", _FakePdfConverter)
    monkeypatch.setattr(detail_batch, "finalize_detail_pdf", lambda *args, **kwargs: None)
    config, template_path = template_map()["工伤缴费明细"]
    src = tmp_path / "焦点202605工伤保险-GH.xlsx"
    write_injury_source(src, count=3)
    item = detail_batch.scan_detail_file(src, src.name, config, template_path)
    # 模拟绕过 apply_item_overrides 直接改了 meta 的脏状态，导出前 revalidate 也能拦住
    item.meta["单位名称"] = ""
    with pytest.raises(ValueError, match="未通过校验"):
        detail_batch.export_batch_items([item], tmp_path / "out")
    assert item.missing_fields and "单位名称" in item.missing_fields


def test_export_batch_items_xlsx_only_skips_pdf_and_converter(tmp_path, monkeypatch):
    def _forbid_converter(*args, **kwargs):
        raise AssertionError("仅导出 xlsx 时不应启动 PDF 转换器")

    monkeypatch.setattr(detail_batch, "PdfConverter", _forbid_converter)
    config, template_path = template_map()["工伤缴费明细"]
    src = tmp_path / "焦点202605工伤保险-GH.xlsx"
    write_injury_source(src, count=5)
    item = detail_batch.scan_detail_file(src, src.name, config, template_path)
    assert item.ok, item.errors

    out = tmp_path / "out_xlsx"
    result = detail_batch.export_batch_items([item], out, export_format="xlsx")
    assert result["success"] == 1 and result["failed"] == 0
    assert sorted(p.name for p in out.iterdir()) == ["工伤缴费明细_202605.xlsx", "批量导出核对表.csv"]
    assert result["results"][0]["xlsx"] == "工伤缴费明细_202605.xlsx"
    assert result["results"][0]["pdf"] == ""

    # 目录里已有同名 pdf 时不影响仅导出 xlsx 到同一目录（xlsx 需不存在）
    with pytest.raises(ValueError, match="已有同名文件"):
        detail_batch.export_batch_items([item], out, export_format="xlsx")
    with pytest.raises(ValueError, match="导出格式"):
        detail_batch.export_batch_items([item], tmp_path / "out_bad", export_format="doc")


def test_export_batch_items_pdf_only_leaves_no_xlsx_in_output(tmp_path, monkeypatch):
    seen_xlsx = []

    class _RecordingConverter(_FakePdfConverter):
        def export(self, xlsx, pdf):
            seen_xlsx.append(Path(xlsx))
            return super().export(xlsx, pdf)

    monkeypatch.setattr(detail_batch, "PdfConverter", _RecordingConverter)
    monkeypatch.setattr(detail_batch, "finalize_detail_pdf", lambda *args, **kwargs: None)
    config, template_path = template_map()["工伤缴费明细"]
    src = tmp_path / "焦点202605工伤保险-GH.xlsx"
    write_injury_source(src, count=5)
    item = detail_batch.scan_detail_file(src, src.name, config, template_path)
    assert item.ok, item.errors

    out = tmp_path / "out_pdf"
    out.mkdir()
    # 同名 xlsx 已存在也不拦仅 PDF 导出，且不会被覆盖
    (out / "工伤缴费明细_202605.xlsx").write_bytes(b"keep me")
    result = detail_batch.export_batch_items([item], out, export_format="pdf")
    assert result["success"] == 1 and result["failed"] == 0
    assert (out / "工伤缴费明细_202605.xlsx").read_bytes() == b"keep me"
    assert (out / "工伤缴费明细_202605.pdf").exists()
    assert result["results"][0]["xlsx"] == "" and result["results"][0]["pdf"] == "工伤缴费明细_202605.pdf"
    # 中间 xlsx 放在临时目录且已自动清理
    assert len(seen_xlsx) == 1 and out not in seen_xlsx[0].parents
    assert not seen_xlsx[0].exists()


def test_pdf_converter_temp_dir_outside_output(monkeypatch, tmp_path):
    from excel_entry import pdf_export

    class _FakeDoc:
        def ExportAsFixedFormat(self, _kind, target):
            Path(target).write_bytes(b"%PDF-1.4 ok")

        def Close(self, SaveChanges=False):
            pass

    class _FakeWorkbooks:
        def Open(self, *args, **kwargs):
            return _FakeDoc()

    conv = pdf_export.PdfConverter()
    conv._application = type("_App", (), {"Workbooks": _FakeWorkbooks()})()
    out_dir = tmp_path / "output"
    (tmp_path / "source.xlsx").write_bytes(b"fake xlsx")
    result = conv.export(tmp_path / "source.xlsx", out_dir / "out.pdf")
    assert result.name == "out.pdf" and result.read_bytes().startswith(b"%PDF")
    # 输出目录里没有任何临时子文件夹或残留文件
    assert [p.name for p in out_dir.iterdir()] == ["out.pdf"]
    conv._application = None
    conv.close()


def test_pdf_converter_quit_timeout_kills_own_processes(monkeypatch):
    from excel_entry import pdf_export

    release = threading.Event()
    killed = []

    class _HungApp:
        def Quit(self):
            release.wait(30)

    monkeypatch.setattr(pdf_export, "_kill_pids", lambda pids: killed.append(set(pids)))
    conv = pdf_export.PdfConverter()
    conv._own_pids = {43210}
    conv._pythoncom = None
    start = __import__("time").monotonic()
    conv._quit_with_timeout(_HungApp(), timeout=0.2)
    elapsed = __import__("time").monotonic() - start
    release.set()
    assert elapsed < 3.0, f"Quit 超时未按预期放行：{elapsed:.2f}s"
    assert killed == [{43210}]


def test_app_job_watchdog_recovers_dead_thread_and_cancel_timeout(monkeypatch):
    import queue
    import time as time_module
    from excel_entry.app import App

    class _Status:
        def __init__(self):
            self.value = ""

        def set(self, text):
            self.value = text

    class _FinishedThread:
        def is_alive(self):
            return False

    ended = []
    fake = type("FakeApp", (), {})()
    fake.busy = True
    fake.events = queue.Queue()
    fake._job_thread = _FinishedThread()
    fake.status = _Status()
    fake._end_job = lambda: (ended.append(1), setattr(fake, "busy", False))[1]

    # 线程已退出但结果消息丢失：连续确认 3 次后自动恢复 busy=False
    for _ in range(2):
        App._check_job_watchdog(fake)
    assert fake.busy is True
    App._check_job_watchdog(fake)
    assert fake.busy is False and len(ended) == 1

    # 取消后卡死超过 15 秒：触发 abort_active_converters 并强制结束 busy 状态
    aborted = []
    monkeypatch.setattr(detail_batch, "abort_active_converters", lambda: aborted.append(1) or 1)
    fake.busy = True
    fake._job_thread = type("_Alive", (), {"is_alive": lambda self: True})()
    fake._cancel_requested_at = time_module.monotonic() - 20.0
    App._check_job_watchdog(fake)
    assert aborted == [1] and fake.busy is False and len(ended) == 2


def write_yuejian_injury_source(path: Path, month=5, count=6):
    """模拟悦健工伤源表：表头第 9 行、子表头第 10 行、数据第 11 行起，G:H 合并为缴费金额，日期带空格。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["E1"] = f"  2026年{month:02d}月至2026年{month:02d}月社会保险缴费明细表"
    ws["A3"] = "     文件检验码：7CEDDFB7EBE946A8A0410144E632FF41"
    ws["A6"] = "社保编码： 202101266784"
    ws["K6"] = "  经办日期：   2026 年 06 月 01 日"
    ws["A7"] = "单位名称： 福建省悦健护理用品有限公司"
    ws["K7"] = "  险种类型：   企业养老  [   ] 工伤保险 [√]"
    top = {"A": "序号", "B": "居民身份证号码", "C": "姓名", "D": "本期正常\n实缴月数",
           "E": "本期正常缴费基\n数", "F": "险种类型", "G": "缴费金额", "I": "本期补缴\n月数",
           "J": "本期补\n缴基数", "K": "本期政策\n性月数", "L": "本期政\n策性基\n数",
           "M": "本期缴费\n月数合计", "N": "本期缴费基数合\n计"}
    for col, val in top.items():
        ws[f"{col}9"] = val
    for col in ("A", "B", "C", "D", "E", "F", "I", "J", "K", "L", "M", "N"):
        ws.merge_cells(f"{col}9:{col}10")
    ws.merge_cells("G9:H9")
    ws["G10"], ws["H10"] = "单位", "个人"
    total_u = Decimal("0")
    total_p = Decimal("0")
    for i in range(1, count + 1):
        u, p = Decimal("50.00") + i * 10, Decimal("20.00") + i * 5  # 单位与个人金额非 0 且不同
        total_u += u
        total_p += p
        vals = [i, f"35058319910212{600+i:04d}", f"员工{i}", 1, 6700, "工伤保险", u, p, 0, 0, 0, 0, 1, 6700]
        for c, v in enumerate(vals, 1):
            ws.cell(10 + i, c, v)
    tr = 11 + count
    ws.cell(tr, 1, "合计")
    for c, v in {4: count, 5: 6700 * count, 7: float(total_u), 8: float(total_p),
                 9: 0, 10: 0, 11: 0, 12: 0, 13: count, 14: 6700 * count}.items():
        ws.cell(tr, c, v)
    ws.cell(tr, 8, float(total_p) + 1e-10)  # 源表 Excel 浮点尾差
    ws.cell(tr + 2, 1, "缴费单位负责人：     福建省悦健护理用品有限公司")
    ws.parent.save(path)
    return count, total_u, total_p


def test_scan_shifted_header_and_merged_columns_yuejian_style(tmp_path):
    templates = template_map()
    cfg, tpl = templates["工伤缴费明细"]
    f = tmp_path / "悦健2026年05月工伤保险缴费明细表GH.xlsx"
    count, total_u, total_p = write_yuejian_injury_source(f)
    item = detail_batch.scan_detail_file(f, f.name, cfg, tpl)
    assert item.ok, item.errors
    assert item.first_row == 11 and item.rows_count == count
    assert item.meta["单位名称"] == "福建省悦健护理用品有限公司"
    assert item.meta["社保编码"] == "202101266784"
    assert item.meta["经办日期"] == "2026年06月01日"
    assert item.meta["险种类型"] == "企业养老[ ]工伤保险[√]"
    assert item.meta["缴费期间"] == "2026年05月至2026年05月"
    assert item.meta["文件检验码"].startswith("7CEDDFB7EB")
    rows = detail_batch.effective_rows(item)
    assert rows[0]["本期单位缴费金额"] == "60.00" or Decimal(rows[0]["本期单位缴费金额"]) == Decimal("60.00")
    assert sum(Decimal(r["本期个人缴费金额"]) for r in rows) == total_p
    assert sum(Decimal(r["本期单位缴费金额"]) for r in rows) == total_u


def test_medical_mixed_kinds_filtered_and_period_override_fixes_filename(tmp_path):
    templates = template_map()
    cfg, tpl = templates["医保缴费明细"]
    wb = Workbook()
    ws = wb.active
    ws["E6"] = None
    headers = {2: "人员姓名", 3: "证件号码", 4: "人员类型", 5: "险种类型", 6: "费款所属\n期",
               7: "账目年月", 8: "单位缴费基\n数", 9: "职工基本医疗保险缴费", 11: "缴费总金额", 12: "划拨金额"}
    for c, v in headers.items():
        ws.cell(6, c, v)
    ws.merge_cells("I6:J6")
    ws.cell(7, 9, "单位实缴金额")
    ws.cell(7, 10, "个人实缴金额")
    ws.cell(4, 1, "单位编号：35050000000000323000")
    ws.cell(4, 5, "单位名称：福建省悦健护理用品有限公司")
    # 3 人 × 3 险种（医疗、大额、生育）交错，文件名却是 09 月、表内所属期误写 202608
    r = 8
    for person in range(1, 4):
        for kind, u, p in (("职工基本医疗保", "100", "50"), ("大额医疗费用补", "0", "0"), ("生育保险", "30", "0")):
            vals = {1: r - 7, 2: f"员工{person}", 3: f"35058319910212{600+person:04d}", 4: "职工在职",
                    5: kind, 6: "202608", 7: "202608-202608", 8: 6700, 9: float(u), 10: float(p),
                    11: float(u) + float(p), 12: float(p)}
            for c, v in vals.items():
                ws.cell(r, c, v)
            r += 1
    ws.cell(r, 1, "合计：")
    ws.cell(r, 11, 390.0)  # 3 * (150 + 0 + 30) 混合合计
    ws.cell(r + 4, 9, "打印日期:          2026年09月01日")
    f = tmp_path / "悦健2026年09月医保保险缴费明细表GH.xlsx"
    wb.save(f)

    item = detail_batch.scan_detail_file(f, f.name, cfg, tpl)
    # 混合行已过滤只留 3 行基本医疗；但表内所属期 202608 与文件名 09 月不符被拦截
    assert item.rows_count == 3 and item.amount == "450.00", (item.rows_count, item.amount, item.errors)
    assert any("文件名里的月份 202609 与表内费款所属期 202608 不一致" in e for e in item.errors)
    assert item.warnings and any("已只保留职工基本医疗 3 行（剔除 6 行）" in w for w in item.warnings)
    # 修改费款所属期为 202609 后所有校验通过，账目年月同步，序号保持 1..3
    detail_batch.apply_item_overrides(item, {"费款所属期": "202609"})
    assert item.ok, item.errors
    assert item.period_code == "202609" and item.output_stem == "医保缴费明细_202609"
    rows = detail_batch.effective_rows(item)
    assert [r["序号"] for r in rows] == ["1", "2", "3"]
    assert all(r["账目年月"] == "202609-202609" for r in rows)


def test_misaligned_merged_label_finds_actual_data_column(tmp_path):
    cfg, tpl = template_map()["生育缴费明细"]
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "医疗保险缴费明细表"
    ws["A3"] = "单位编号：3505000000001   单位名称：测试公司"
    # 标签写在 B4（B4:C4 合并），但数据实际落在 C 列；D4:E4 合并标签，数据在 E 列
    ws["B4"], ws["D4"], ws["F4"], ws["G4"], ws["H4"], ws["I4"], ws["J4"], ws["K4"], ws["M4"], ws["N4"] = (
        "人员姓名", "证件号码", "人员类型", "险种类型", "费款所属\n期", "账目年月",
        "单位缴费基数", "职工基本医疗保险缴费", "缴费总金额", "划拨金额")
    ws.merge_cells("B4:C4")
    ws.merge_cells("D4:E4")
    ws["K5"], ws["L5"] = "单位实缴金额", "个人实缴金额"
    vals = {1: 1, 3: "张三", 5: "350583199102126611", 6: "职工在职", 7: "生育保险", 8: "202605",
            9: "202605-202605", 10: 5000, 11: 25, 12: 0, 13: 25, 14: 0}
    for c, v in vals.items():
        ws.cell(6, c, v)
    ws.cell(7, 1, "合计：")
    ws.cell(7, 11, 25)
    ws.cell(7, 12, 0)
    ws.cell(7, 13, 25)
    ws.cell(7, 14, 0)
    ws.cell(10, 5, "打印日期: 2026年06月01日")
    f = tmp_path / "悦健2026年05月生育保险缴费明细表GH.xlsx"
    wb.save(f)
    item = detail_batch.scan_detail_file(f, f.name, cfg, tpl)
    assert item.ok, item.errors
    rows = detail_batch.effective_rows(item)
    assert rows[0]["人员姓名"] == "张三" and rows[0]["证件号码"] == "350583199102126611"
