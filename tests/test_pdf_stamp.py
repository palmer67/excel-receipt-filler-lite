from __future__ import annotations

import sys
import threading
from pathlib import Path

import pytest
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from excel_entry import pdf_stamp


def make_pdf(path: Path, pages: int = 1, width: float = 200, height: float = 200,
             fill=(0, 0, 1)) -> Path:
    import pymupdf

    document = pymupdf.open()
    for index in range(pages):
        page = document.new_page(width=width, height=height)
        page.draw_rect(page.rect, color=None, fill=fill)
        page.insert_text((20, 20), f"page {index + 1}")
    document.save(path)
    document.close()
    return path


def make_alpha_png(path: Path) -> Path:
    image = Image.new("RGBA", (100, 100), (0, 0, 0, 0))
    opaque = Image.new("RGBA", (50, 100), (255, 0, 0, 255))
    image.paste(opaque, (0, 0))
    image.save(path)
    return path


def test_overlay_rect_and_page_scope_validation():
    rect = pdf_stamp.overlay_rect_pt({"x": 10, "y": 20, "width": 25.4, "height": 12.7})
    assert rect == pytest.approx((10 * 72 / 25.4, 20 * 72 / 25.4,
                                  35.4 * 72 / 25.4, 32.7 * 72 / 25.4))
    assert pdf_stamp.normalize_page_scope("all") == ("all", None)
    assert pdf_stamp.normalize_page_scope("single", "2") == ("single", 2)
    with pytest.raises(ValueError, match="整数"):
        pdf_stamp.normalize_page_scope("single", "x")
    with pytest.raises(ValueError, match="从 1 开始"):
        pdf_stamp.normalize_page_scope("single", 0)
    with pytest.raises(ValueError, match="不支持"):
        pdf_stamp.normalize_page_scope("first")


def test_stamp_pdf_keeps_transparent_area_and_multipage(tmp_path):
    import pymupdf

    png = make_alpha_png(tmp_path / "logo.png")
    source = make_pdf(tmp_path / "src.pdf", pages=2, fill=(0, 0, 1))
    original = source.read_bytes()
    target = tmp_path / "out" / "src.pdf"
    pages = pdf_stamp.stamp_pdf(source, target, [{"image": str(png), "x": 10, "y": 10,
                                                  "width": 20, "height": 20}])
    assert pages == 2
    assert source.read_bytes() == original  # 源文件不被修改
    document = pymupdf.open(target)
    try:
        assert document.page_count == 2
        page = document[0]
        pixmap = page.get_pixmap(alpha=False)
        opaque_x, opaque_y = int(15 * 72 / 25.4), int(20 * 72 / 25.4)
        clear_x, clear_y = int(25 * 72 / 25.4), int(20 * 72 / 25.4)
        red = pixmap.pixel(opaque_x, opaque_y)
        blue = pixmap.pixel(clear_x, clear_y)
        assert red[0] > 200 and red[1] < 60 and red[2] < 60
        assert blue[2] > 200 and blue[0] < 60  # 透明区域透出原 PDF
        for index in range(2):
            assert len(document[index].get_images(full=True)) >= 1
    finally:
        document.close()


def test_stamp_directory_all_pages_and_single_page_mode(tmp_path):
    import pymupdf

    png = make_alpha_png(tmp_path / "logo.png")
    source = tmp_path / "pdfs"
    source.mkdir()
    make_pdf(source / "a.pdf", pages=3)
    make_pdf(source / "b.pdf", pages=2)
    overlay = [{"image": str(png), "x": 5, "y": 5, "width": 15, "height": 15}]

    all_out = tmp_path / "all"
    summary = pdf_stamp.stamp_directory(source, all_out, overlay)
    assert summary["total"] == 2 and summary["success"] == 2 and summary["failed"] == 0
    assert summary["pages"] == 5 and summary["stamped_pages"] == 5
    assert summary["page_mode"] == "all" and summary["page_number"] is None
    document = pymupdf.open(all_out / "a.pdf")
    try:
        assert document.page_count == 3
        assert all(len(page.get_images(full=True)) >= 1 for page in document)
    finally:
        document.close()

    single_out = tmp_path / "single"
    summary = pdf_stamp.stamp_directory(source, single_out, overlay, page_mode="single", page_number=2)
    assert summary["success"] == 2 and summary["pages"] == 5 and summary["stamped_pages"] == 2
    assert summary["page_mode"] == "single" and summary["page_number"] == 2
    document = pymupdf.open(single_out / "a.pdf")
    try:
        counts = [len(page.get_images(full=True)) > 0 for page in document]
        assert counts == [False, True, False]
    finally:
        document.close()
    document = pymupdf.open(single_out / "b.pdf")
    try:
        assert [len(page.get_images(full=True)) > 0 for page in document] == [False, True]
    finally:
        document.close()

    missing_out = tmp_path / "missing"
    make_pdf(source / "short.pdf", pages=1)
    summary = pdf_stamp.stamp_directory(source, missing_out, overlay, page_mode="single", page_number=2)
    assert summary["failed"] == 1 and summary["success"] == 2
    failed = next(item for item in summary["results"] if item["file"] == "short.pdf")
    assert failed["status"] == "失败" and "不存在第 2 页" in failed["error"]
    assert not (missing_out / "short.pdf").exists()


def test_stamp_directory_reports_broken_pdf_and_cancel(tmp_path):
    png = make_alpha_png(tmp_path / "logo.png")
    source = tmp_path / "pdfs"
    source.mkdir()
    make_pdf(source / "ok.pdf", pages=1)
    (source / "broken.pdf").write_bytes(b"not a pdf")
    (source / "readme.txt").write_text("ignore", encoding="utf-8")
    overlay = [{"image": str(png), "x": 0, "y": 0, "width": 10, "height": 10}]
    output = tmp_path / "out"
    summary = pdf_stamp.stamp_directory(source, output, overlay)
    assert summary["total"] == 2 and summary["success"] == 1 and summary["failed"] == 1
    broken = next(item for item in summary["results"] if item["file"] == "broken.pdf")
    assert broken["status"] == "失败" and broken["error"]
    assert (output / "ok.pdf").is_file() and not (output / "broken.pdf").exists()

    cancelled_out = tmp_path / "cancelled"
    event = threading.Event()
    event.set()
    summary = pdf_stamp.stamp_directory(source, cancelled_out, overlay, cancel_event=event)
    assert summary["success"] == 0 and summary["failed"] == 0 and summary["cancelled"] == 2
    assert list(cancelled_out.glob("*.pdf")) == []


def test_overlay_validation_same_dir_and_empty_dir(tmp_path):
    png = make_alpha_png(tmp_path / "logo.png")
    source = tmp_path / "pdfs"
    source.mkdir()
    good = {"image": str(png), "x": 1, "y": 1, "width": 10, "height": 10}
    with pytest.raises(ValueError, match="没有 PDF"):
        pdf_stamp.stamp_directory(source, tmp_path / "out", [good])
    make_pdf(source / "a.pdf")
    with pytest.raises(ValueError, match="不能与 PDF 源目录相同"):
        pdf_stamp.stamp_directory(source, source, [good])
    with pytest.raises(ValueError, match="未选择文件"):
        pdf_stamp.normalize_overlay_configs([{**good, "image": ""}])
    with pytest.raises(ValueError, match="不存在"):
        pdf_stamp.normalize_overlay_configs([{**good, "image": str(tmp_path / "none.png")}])
    with pytest.raises(ValueError, match="不是有效数字"):
        pdf_stamp.normalize_overlay_configs([{**good, "x": ""}])
    with pytest.raises(ValueError, match="必须大于 0"):
        pdf_stamp.normalize_overlay_configs([{**good, "width": "0"}])
    with pytest.raises(ValueError, match="不能为负"):
        pdf_stamp.normalize_overlay_configs([{**good, "y": "-1"}])
    with pytest.raises(ValueError, match="至少添加一张"):
        pdf_stamp.normalize_overlay_configs([])


def test_render_preview_uses_selected_page_and_overlay(tmp_path):
    png = make_alpha_png(tmp_path / "logo.png")
    source = make_pdf(tmp_path / "two.pdf", pages=2, fill=(0, 1, 0))
    preview = pdf_stamp.render_preview(source, [{"image": str(png), "x": 10, "y": 10,
                                                 "width": 20, "height": 20}],
                                       max_width=100, max_height=100, page_number=2)
    assert preview.mode == "RGB" and max(preview.size) <= 100
    # 图片叠在第 2 页左上区域（10mm 缩放后约 14px 起，20px 处落在不透明左半）
    sample = preview.getpixel((20, 20))
    assert sample[0] > 180 and sample[1] < 120
    with pytest.raises(ValueError, match="不存在第 3 页"):
        pdf_stamp.render_preview(source, [], page_number=3)


def test_stamp_single_pdf_file_source(tmp_path):
    png = make_alpha_png(tmp_path / "logo.png")
    source = make_pdf(tmp_path / "single.pdf", pages=2)
    original = source.read_bytes()
    overlay = [{"image": str(png), "x": 5, "y": 5, "width": 15, "height": 15}]
    output = tmp_path / "out"

    summary = pdf_stamp.stamp_directory(source, output, overlay)
    assert summary["total"] == 1 and summary["success"] == 1 and summary["failed"] == 0
    assert summary["pages"] == 2 and summary["stamped_pages"] == 2
    assert (output / "single.pdf").is_file()
    assert source.read_bytes() == original
    with pytest.raises(ValueError, match="不能与 PDF 所在目录相同"):
        pdf_stamp.stamp_directory(source, tmp_path, overlay)
