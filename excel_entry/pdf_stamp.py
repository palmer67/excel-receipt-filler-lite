"""批量给 PDF 每页叠加固定图片（透明 PNG 等）。

用于报告类 PDF 的批量叠图：给定一个 PDF 文件夹、输出目录和一组图片配置
（图片路径、左上角坐标 X/Y、固定宽高，单位均为毫米），对每份 PDF 的每一页
在相同位置叠加同一组图片，另存到输出目录，不修改源文件。
"""
from __future__ import annotations

import math
import os
from pathlib import Path

MM_TO_PT = 72.0 / 25.4
A4_PT = (595.28, 841.89)


def mm_to_pt(value) -> float:
    return float(value) * MM_TO_PT


def overlay_rect_pt(overlay: dict) -> tuple[float, float, float, float]:
    """mm 配置 → PDF 坐标 (x0, y0, x1, y1)，原点在页面左上角。"""
    x = mm_to_pt(overlay["x"])
    y = mm_to_pt(overlay["y"])
    width = mm_to_pt(overlay["width"])
    height = mm_to_pt(overlay["height"])
    return x, y, x + width, y + height


def normalize_overlay_configs(items) -> list[dict]:
    """校验并规范化图片叠加配置；坐标/尺寸单位 mm。"""
    from PIL import Image

    normalized = []
    for index, item in enumerate(items or [], 1):
        image = str(item.get("image") or "").strip()
        if not image:
            raise ValueError(f"第 {index} 张图片还未选择文件")
        image_path = Path(image)
        if not image_path.is_file():
            raise ValueError(f"第 {index} 张图片不存在：{image}")
        numbers = {}
        labels = {"x": "X", "y": "Y", "width": "宽", "height": "高"}
        for key, label in labels.items():
            raw = str(item.get(key, "")).strip()
            try:
                value = float(raw)
            except ValueError as exc:
                raise ValueError(f"第 {index} 张图片的「{label}」不是有效数字：{raw or '空'}") from exc
            if not math.isfinite(value):
                raise ValueError(f"第 {index} 张图片的「{label}」不是有效数字")
            numbers[key] = value
        if numbers["x"] < 0 or numbers["y"] < 0:
            raise ValueError(f"第 {index} 张图片的 X / Y 坐标不能为负数")
        if numbers["width"] <= 0 or numbers["height"] <= 0:
            raise ValueError(f"第 {index} 张图片的宽和高必须大于 0")
        try:
            with Image.open(image_path) as picture:
                picture.verify()
        except Exception as exc:
            raise ValueError(f"第 {index} 张图片无法读取：{image_path.name}（{exc}）") from exc
        normalized.append({"image": str(image_path), **numbers})
    if not normalized:
        raise ValueError("请至少添加一张要叠加的图片")
    return normalized


def normalize_page_scope(page_mode="all", page_number=None) -> tuple[str, int | None]:
    """叠图范围：all=每一页， single=只叠加指定页码（从 1 开始）。"""
    mode = str(page_mode or "all").strip().lower()
    if mode == "all":
        return "all", None
    if mode == "single":
        raw = "" if page_number is None else str(page_number).strip()
        try:
            number = int(raw)
        except ValueError as exc:
            raise ValueError(f"指定页码不是有效整数：{raw or '空'}") from exc
        if number < 1:
            raise ValueError("指定页码必须从 1 开始")
        return "single", number
    raise ValueError(f"不支持的叠图范围：{page_mode}")


def list_pdfs(source) -> list[Path]:
    """PDF 来源：可传文件夹（取顶层 PDF，按文件名排序）或单个 PDF 文件。"""
    path = Path(source)
    if path.is_file():
        return [path] if path.suffix.lower() == ".pdf" else []
    if not path.is_dir():
        return []
    return sorted((item for item in path.iterdir()
                   if item.is_file() and item.suffix.lower() == ".pdf" and not item.name.startswith("~$")),
                  key=lambda item: item.name.lower())


def _stamp_pdf_normalized(source: Path, destination: Path, overlays: list[dict],
                          page_scope: tuple[str, int | None] = ("all", None)) -> tuple[int, int]:
    import pymupdf

    document = pymupdf.open(source)
    try:
        if document.needs_pass:
            raise ValueError("PDF 已加密，无法处理")
        page_count = document.page_count
        if page_count < 1:
            raise ValueError("PDF 没有页面")
        mode, page_number = page_scope
        if mode == "single":
            if not (1 <= page_number <= page_count):
                raise ValueError(f"PDF 共 {page_count} 页，不存在第 {page_number} 页")
            targets = [document[page_number - 1]]
        else:
            targets = list(document)
        for page in targets:
            for overlay in overlays:
                rect = pymupdf.Rect(*overlay_rect_pt(overlay))
                page.insert_image(rect, filename=overlay["image"], overlay=True, keep_proportion=False)
        destination.parent.mkdir(parents=True, exist_ok=True)
        temporary = destination.with_name(destination.name + ".__stamp_tmp__.pdf")
        try:
            document.save(str(temporary), garbage=3, deflate=True)
        except Exception:
            if temporary.exists():
                temporary.unlink()
            raise
    finally:
        document.close()
    os.replace(temporary, destination)
    return page_count, len(targets)


def stamp_pdf(source, destination, overlays, page_mode="all", page_number=None) -> int:
    """把 overlays 叠加到单个 PDF 的每一页（或指定页），返回 PDF 总页数。"""
    source_path, destination_path = Path(source), Path(destination)
    if source_path.resolve() == destination_path.resolve():
        raise ValueError("输出文件不能覆盖源 PDF")
    scope = normalize_page_scope(page_mode, page_number)
    configs = normalize_overlay_configs(overlays)
    page_count, _stamped = _stamp_pdf_normalized(source_path, destination_path, configs, scope)
    return page_count


def stamp_directory(pdf_dir, output_dir, overlays, page_mode="all", page_number=None,
                    progress=None, cancel_event=None) -> dict:
    """批量为 pdf_dir 顶层每份 PDF 叠图（每页或指定页），输出到 output_dir。"""
    source = Path(pdf_dir).resolve()
    destination = Path(output_dir).resolve()
    if source.is_file():
        if source.suffix.lower() != ".pdf":
            raise ValueError(f"请选择 PDF 文件或包含 PDF 的文件夹：{pdf_dir}")
        pdfs = [source]
        source_dir = source.parent
    elif source.is_dir():
        pdfs = list_pdfs(source)
        source_dir = source
    else:
        raise ValueError(f"PDF 文件夹或文件不存在：{pdf_dir}")
    if not pdfs:
        raise ValueError("所选 PDF 文件夹里没有 PDF 文件")
    if destination == source_dir:
        if source.is_file():
            raise ValueError("输出目录不能与 PDF 所在目录相同，请选择新目录")
        raise ValueError("输出目录不能与 PDF 源目录相同，请选择新目录")
    configs = normalize_overlay_configs(overlays)
    scope = normalize_page_scope(page_mode, page_number)
    destination.mkdir(parents=True, exist_ok=True)
    results = []
    for index, pdf in enumerate(pdfs, 1):
        if cancel_event is not None and cancel_event.is_set():
            break
        if progress is not None:
            progress(f"正在叠图 {index}/{len(pdfs)}：{pdf.name}")
        target = destination / pdf.name
        try:
            pages, stamped = _stamp_pdf_normalized(pdf, target, configs, scope)
            results.append({"file": pdf.name, "status": "成功", "pages": pages,
                            "stamped_pages": stamped, "output": str(target), "error": ""})
        except Exception as exc:
            results.append({"file": pdf.name, "status": "失败", "pages": 0, "stamped_pages": 0,
                            "output": "", "error": str(exc)})
    successes = [item for item in results if item["status"] == "成功"]
    return {
        "total": len(pdfs),
        "success": len(successes),
        "failed": len(results) - len(successes),
        "pages": sum(item["pages"] for item in successes),
        "stamped_pages": sum(item["stamped_pages"] for item in successes),
        "page_mode": scope[0],
        "page_number": scope[1],
        "cancelled": len(pdfs) - len(results),
        "results": results,
        "output_dir": str(destination),
    }


def render_preview(pdf_path, overlays, max_width=300, max_height=430, page_number=1):
    """渲染指定页并叠加图片，供界面预览（返回 PIL.Image，单位换算与导出相同）。"""
    from PIL import Image, ImageDraw
    import pymupdf

    page_width_pt, page_height_pt = A4_PT
    base = None
    if pdf_path:
        path = Path(pdf_path)
        if path.is_file():
            document = pymupdf.open(path)
            try:
                if document.page_count < 1 or document.needs_pass:
                    raise ValueError("无法预览该 PDF")
                if not (1 <= int(page_number) <= document.page_count):
                    raise ValueError(f"PDF 共 {document.page_count} 页，不存在第 {page_number} 页")
                page = document[int(page_number) - 1]
                page_width_pt, page_height_pt = page.rect.width, page.rect.height
                zoom = min(max_width / page_width_pt, max_height / page_height_pt)
                pixmap = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
                base = Image.frombytes("RGB", (pixmap.width, pixmap.height), pixmap.samples).convert("RGBA")
            finally:
                document.close()
    if base is None:
        zoom = min(max_width / page_width_pt, max_height / page_height_pt)
        size = (max(1, round(page_width_pt * zoom)), max(1, round(page_height_pt * zoom)))
        base = Image.new("RGBA", size, "white")
        draw = ImageDraw.Draw(base)
        draw.rectangle((0, 0, size[0] - 1, size[1] - 1), outline="#DCDED5")
    scale = base.width / page_width_pt
    for overlay in overlays or []:
        try:
            image_path = Path(str(overlay.get("image") or ""))
            if not image_path.is_file():
                continue
            x = mm_to_pt(float(overlay.get("x", 0))) * scale
            y = mm_to_pt(float(overlay.get("y", 0))) * scale
            width = mm_to_pt(float(overlay.get("width", 0))) * scale
            height = mm_to_pt(float(overlay.get("height", 0))) * scale
            if width <= 0 or height <= 0:
                continue
            with Image.open(image_path) as picture:
                icon = picture.convert("RGBA").resize(
                    (max(1, round(width)), max(1, round(height))), Image.LANCZOS)
            base.paste(icon, (round(x), round(y)), icon)
        except Exception:
            continue
    return base.convert("RGB")
