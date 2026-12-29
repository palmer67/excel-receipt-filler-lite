from __future__ import annotations

import re
import shutil
import sys
import zipfile
from pathlib import Path

import pymupdf
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent))
from test_detail_batch import template_map, write_maternity_source  # noqa: E402

from excel_entry import detail_batch, export_naming, pdf_stamp  # noqa: E402


def test_sanitize_component_removes_windows_invalid_chars():
    raw = r'焦点/生育\险种:2026*05?*"<>|_测试  '
    cleaned = export_naming.sanitize_component(raw)
    assert not re.search(r'[\\/:*?"<>|]', cleaned)
    assert cleaned == cleaned.strip(" .")
    assert export_naming.sanitize_component("CON") == "_CON"
    assert export_naming.sanitize_component("???", fallback="默认") != ""


def test_insurance_full_and_short_pairs():
    assert export_naming.insurance_pair("生育缴费明细") == ("生育保险", "生育")
    assert export_naming.insurance_pair("焦点202605生育保险缴费明细GH") == ("生育保险", "生育")
    assert export_naming.insurance_pair("生育_202605") == ("生育保险", "生育")
    assert export_naming.insurance_pair("医保缴费明细") == ("医疗保险", "医保")
    assert export_naming.insurance_pair("养老缴费明细_202605") == ("养老保险", "养老")
    assert export_naming.insurance_pair("工伤缴费明细") == ("工伤保险", "工伤")


def test_extract_month_prefers_period_over_print_date_and_handles_compact():
    assert export_naming.extract_month("生育_202605.pdf") == "202605"
    assert export_naming.extract_month("焦点202605生育保险缴费明细GH.xlsx") == "202605"
    assert export_naming.extract_month("生育缴费明细_202611.pdf") == "202611"
    text = "打印日期：2026年07月01日\n费款所属期：2026年05月\n"
    assert export_naming.extract_month(text) == "202605"
    # 不截断 18 位身份证号里的数字
    assert export_naming.extract_month("证件号码 35050019991107552") == ""


def test_short_unit_name_sources():
    # 文件名前缀优先（与官方源表「焦点202605…」「悦健2026年…」命名习惯一致）
    assert export_naming.short_unit_name(
        "泉州市焦点卫生用品有限公司", "焦点202605生育保险缴费明细GH.xlsx") == "焦点"
    assert export_naming.short_unit_name(
        "", "悦健2026年05月养老保险缴费明细表GH.xlsx") == "悦健"
    # 只有单位全称时剥离地域 + 公司后缀 + 行业后缀
    assert export_naming.short_unit_name("泉州市焦点卫生用品有限公司", "") == "焦点"
    # 不能把「生育保险」这类通用词当单位简称
    assert export_naming.short_unit_name("", "生育保险202605明细.xlsx") == ""
    assert export_naming.short_unit_name("", "202605明细.xlsx") == ""


def test_batch_folder_and_file_stem_examples_match_spec():
    folder_plain = export_naming.batch_folder_name("焦点", "生育保险", "202605", "202611", "明细表")
    folder_stamp = export_naming.batch_folder_name("焦点", "生育保险", "202605", "202611", "叠图版")
    assert folder_plain == "焦点_生育保险_202605-202611_明细表"
    assert folder_stamp == "焦点_生育保险_202605-202611_叠图版"
    assert folder_plain != folder_stamp
    assert export_naming.monthly_file_stem("生育", "202605") == "生育_202605"
    assert export_naming.monthly_file_stem("生育", "202611") == "生育_202611"


def test_allocate_batch_dir_only_appends_time_on_conflict(tmp_path):
    parent = tmp_path
    base = "焦点_生育保险_202605-202611_明细表"
    first = export_naming.allocate_batch_dir(parent, base)
    assert first.name == base  # 不常驻时间戳

    first.mkdir()
    sentinel = first / "生育_202605.pdf"
    sentinel.write_bytes(b"OLD-CONTENT")
    second = export_naming.allocate_batch_dir(parent, base)
    assert second != first
    assert second.name.startswith(base + "_")
    assert re.search(r"_\d{8}_\d{6}$", second.name)
    assert sentinel.read_bytes() == b"OLD-CONTENT"  # 不覆盖历史文件
    assert not first.parent.joinpath("叠图.zip").exists()

    # 即便文件夹被移走但同名 zip 仍在，也不会覆盖旧 zip
    only_zip_parent = tmp_path / "zip_conflict"
    only_zip_parent.mkdir()
    (only_zip_parent / f"{base}.zip").write_bytes(b"OLD-ZIP")
    third = export_naming.allocate_batch_dir(only_zip_parent, base, with_zip=True)
    assert third.name != base
    assert (only_zip_parent / f"{base}.zip").read_bytes() == b"OLD-ZIP"


def test_create_zip_archive_same_name_sorted_entries(tmp_path):
    batch_dir = tmp_path / "焦点_生育保险_202605-202611_叠图版"
    batch_dir.mkdir()
    # 故意先写 11 月再写 05 月
    (batch_dir / "生育_202611.pdf").write_bytes(b"NOV")
    (batch_dir / "生育_202605.pdf").write_bytes(b"MAY")

    zip_path = export_naming.create_zip_archive(batch_dir)
    assert zip_path.name == "焦点_生育保险_202605-202611_叠图版.zip"
    assert zip_path.parent == tmp_path
    with zipfile.ZipFile(zip_path) as archive:
        names = archive.namelist()
        assert names == [
            "焦点_生育保险_202605-202611_叠图版/生育_202605.pdf",
            "焦点_生育保险_202605-202611_叠图版/生育_202611.pdf",
        ]
        assert archive.read(names[0]) == b"MAY"


def _make_pdf(path: Path, text: str):
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    page.insert_text((50, 60), text, fontname="china-s")
    doc.save(path)
    doc.close()


def test_stamp_end_to_end_named_batch_and_repeat_no_overwrite(tmp_path):
    src_dir = tmp_path / "明细源"
    # 混入旧式文件名和新式文件名，顺序故意打乱
    _make_pdf(src_dir / "生育缴费明细_202611.pdf", "单位名称：泉州市焦点卫生用品有限公司\n费款所属期：2026年11月\n")
    _make_pdf(src_dir / "生育_202605.pdf", "单位名称：泉州市焦点卫生用品有限公司\n费款所属期：2026年05月\n")

    pdfs = [src_dir / "生育缴费明细_202611.pdf", src_dir / "生育_202605.pdf"]
    insights = [export_naming.inspect_pdf_for_naming(p) for p in pdfs]
    assert {i["unit_short"] for i in insights} == {"焦点"}
    groups = export_naming.group_insights_by_insurance(insights)
    assert len(groups) == 1
    group = groups[0]
    assert (group["short"], group["full"], group["start"], group["end"]) == (
        "生育", "生育保险", "202605", "202611")

    overlay_img = tmp_path / "stamp.png"
    from PIL import Image
    Image.new("RGBA", (12, 12), (220, 30, 30, 160)).save(overlay_img)
    overlays = [{"image": str(overlay_img), "x": "10", "y": "10", "width": "20",
                 "height": "20", "page": "", "layer": "below"}]

    def export_once():
        base = export_naming.batch_folder_name(
            group["unit_short"] if "unit_short" in group else "焦点",
            group["full"], group["start"], group["end"], "叠图版")
        batch_dir = export_naming.allocate_batch_dir(tmp_path / "输出", base)
        batch_dir.mkdir(parents=True)
        raw_stems = [export_naming.monthly_file_stem(item["short"], item["month"])
                     for item in group["items"]]
        stems = export_naming.unique_stems(raw_stems)
        stem_map = {str(item["path"]): stem for item, stem in zip(group["items"], stems)}
        res = pdf_stamp.stamp_directory(
            src_dir, batch_dir, overlays, only_pdfs=[item["path"] for item in group["items"]],
            target_stem_for=lambda p, m=stem_map: m[str(Path(p))])
        assert res["success"] == 2 and res["failed"] == 0
        zip_path = export_naming.create_zip_archive(batch_dir)
        return batch_dir, zip_path

    dir1, zip1 = export_once()
    dir2, zip2 = export_once()

    expected_files = ["生育_202605.pdf", "生育_202611.pdf"]
    assert sorted(p.name for p in dir1.iterdir()) == expected_files
    assert sorted(p.name for p in dir2.iterdir()) == expected_files
    assert dir1 != dir2  # 重复导出不覆盖、不混目录
    assert zip1.name == dir1.name + ".zip"
    assert zip2.name == dir2.name + ".zip"
    assert "焦点" in zip1.name and "生育保险" in zip1.name and "202605-202611" in zip1.name and "叠图版" in zip1.name

    # 两次结果一致，不留下「叠图.zip」「叠图 (2).zip」
    assert zip1.read_bytes() != b"" and zip2.exists()
    assert not (tmp_path / "输出" / "叠图.zip").exists()
    for zf in (zip1, zip2):
        with zipfile.ZipFile(zf) as archive:
            inner_names = [Path(n).name for n in archive.namelist()]
            assert inner_names == expected_files


def test_detail_batch_named_export_no_report_sorted_and_isolated(tmp_path, monkeypatch):
    monkeypatch.setattr(detail_batch, "PdfConverter", lambda *a, **k: pytest.fail("仅 xlsx 不应启动 PDF 转换"))
    config, template_path = template_map()["生育缴费明细"]
    src_root = tmp_path / "src"
    (src_root / "生育保险").mkdir(parents=True)
    # 乱序写入 11 月和 05 月源表
    write_maternity_source(src_root / "生育保险" / "焦点202611生育保险缴费明细GH.xlsx", month=11)
    write_maternity_source(src_root / "生育保险" / "焦点202605生育保险缴费明细GH.xlsx", month=5)
    files = detail_batch.list_source_files(src_root, recursive=True)
    items = detail_batch.scan_batch(files, src_root, template_map() and list(template_map().values()))
    assert all(item.ok for item in items), [item.errors for item in items]
    assert export_naming.short_unit_name(items[0].meta.get("单位名称", ""), items[0].relative) == "焦点"

    # 组内按月份排序后分配 {险种简称}_{YYYYMM} 文件名
    ordered = sorted(items, key=lambda it: it.period_code)
    stems = [export_naming.monthly_file_stem("生育", it.period_code) for it in ordered]
    stems_by_id = {id(it): s for it, s in zip(ordered, stems)}
    base = export_naming.batch_folder_name("焦点", "生育保险", ordered[0].period_code,
                                           ordered[-1].period_code, "明细表")

    parent = tmp_path / "保存位置"
    out1 = export_naming.allocate_batch_dir(parent, base)
    res1 = detail_batch.export_batch_items(
        ordered, out1, export_format="xlsx", write_report=False,
        file_stem_for=lambda it, m=stems_by_id: m[id(it)])
    assert res1["success"] == 2 and res1["report"] == ""
    assert [p.name for p in sorted(out1.iterdir())] == ["生育_202605.xlsx", "生育_202611.xlsx"]
    assert [r["stem"] for r in res1["results"]] == ["生育_202605", "生育_202611"]

    # 记录历史导出内容，重复导出到新批次目录不覆盖
    before = (out1 / "生育_202605.xlsx").read_bytes()
    out2 = export_naming.allocate_batch_dir(parent, base)
    assert out2 != out1 and out2.name != base
    res2 = detail_batch.export_batch_items(
        ordered, out2, export_format="xlsx", write_report=False,
        file_stem_for=lambda it, m=stems_by_id: m[id(it)])
    assert res2["success"] == 2
    assert (out1 / "生育_202605.xlsx").read_bytes() == before
    assert not list(parent.rglob("*.csv"))

    # 把已导出的批次目录放进源文件夹内，扫描源表时也会自动跳过「_明细表」批次目录
    shutil.copytree(out1, src_root / base)
    rescanned = detail_batch.list_source_files(src_root, recursive=True)
    assert len(rescanned) == 2
    assert all("_明细表" not in p.parent.name for p in rescanned)


def test_app_batch_export_groups_full_and_short_labels():
    """界面分组方法产出的全称/简称顺序必须正确（防元组顺序回归）。"""
    from types import SimpleNamespace
    from excel_entry.app import App

    fake_self = SimpleNamespace()
    fake_self._item_month_code = lambda it: App._item_month_code(it)
    make_item = lambda tpl, code: SimpleNamespace(template_name=tpl, period_code=code, period=code, relative=f"{tpl}{code}.xlsx")
    fake_self.batch_items = [
        make_item("生育缴费明细", "202611"), make_item("生育缴费明细", "202605"),
        make_item("医保缴费明细", "202606"), make_item("养老缴费明细", "202605"),
    ]
    groups = App._batch_export_groups(fake_self)
    # 固定险种顺序：养老 → 医保（四险顺序在养老、工伤、医保、生育中）
    assert [(g["short"], g["full"]) for g in groups] == [
        ("养老", "养老保险"), ("医保", "医疗保险"), ("生育", "生育保险")]
    assert (groups[2]["start"], groups[2]["end"]) == ("202605", "202611")
    folder = export_naming.batch_folder_name(
        "焦点", groups[2]["full"], groups[2]["start"], groups[2]["end"], "明细表")
    assert folder == "焦点_生育保险_202605-202611_明细表"
