"""批量给 PDF 每页叠加固定图片（透明 PNG 等）。

用于报告类 PDF 的批量叠图：给定一个 PDF 文件夹、输出目录和一组图片配置
（图片路径、左上角坐标 X/Y、固定宽高，单位均为毫米；每张图可选放置范围：
留空=每页都放，填页码=只放该页；每张图可选层级：below=文字下层（默认，章不遮字）、
above=文字上层），另存到输出目录，不修改源文件。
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


def _overlay_scope(item: dict, index: int, default_scope=("all", None)) -> tuple[str, int | None]:
    """单张图的范围：有 page（空=每页，数字=只放该页）按单图设置；都没有时沿用全局默认。"""
    if "scope" in item:
        raw_mode = item.get("scope")
    elif "page" in item:
        raw_page = item.get("page")
        raw_mode = "single" if str(raw_page if raw_page is not None else "").strip() else "all"
    else:
        return default_scope
    try:
        return normalize_page_scope(raw_mode, item.get("page"))
    except ValueError as exc:
        raise ValueError(f"第 {index} 张图片：{exc}") from exc


def normalize_overlay_configs(items, page_scope=("all", None)) -> list[dict]:
    """校验并规范化图片叠加配置；坐标/尺寸单位 mm，每项带 scope（all/single）与 page。"""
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
        scope_mode, scope_page = _overlay_scope(item, index, page_scope)
        try:
            layer = normalize_overlay_layer(item.get("layer"))
        except ValueError as exc:
            raise ValueError(f"第 {index} 张图片：{exc}") from exc
        try:
            with Image.open(image_path) as picture:
                picture.verify()
        except Exception as exc:
            raise ValueError(f"第 {index} 张图片无法读取：{image_path.name}（{exc}）") from exc
        normalized.append({"image": str(image_path), **numbers,
                           "scope": scope_mode, "page": scope_page, "layer": layer})
    if not normalized:
        raise ValueError("请至少添加一张要叠加的图片")
    return normalized


def normalize_overlay_layer(value) -> str:
    """叠图层级：below=文字下层（默认，章不遮字），above=文字上层。"""
    text = str(value or "below").strip().lower()
    if text in ("below", "back", "under", "bottom"):
        return "below"
    if text in ("above", "front", "over", "top"):
        return "above"
    raise ValueError(f"叠图层级不是有效值：{value}")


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


def _stamp_pdf_normalized(source: Path, destination: Path,
                          overlays: list[dict]) -> tuple[int, int]:
    """按每张图各自的 scope/page 叠图；返回（PDF 总页数，有叠图的页数）。"""
    import pymupdf

    document = pymupdf.open(source)
    try:
        if document.needs_pass:
            raise ValueError("PDF 已加密，无法处理")
        page_count = document.page_count
        if page_count < 1:
            raise ValueError("PDF 没有页面")
        # 任意一张图指定了超出本 PDF 页数的页码，整份失败（与旧版全局「只放第 N 页」语义一致）
        for overlay in overlays:
            if overlay["scope"] == "single" and not (1 <= overlay["page"] <= page_count):
                raise ValueError(f"PDF 共 {page_count} 页，不存在第 {overlay['page']} 页")
        stamped = 0
        for number, page in enumerate(document, 1):
            placed = False
            for overlay in overlays:
                if not overlay_applies_to_page(overlay, number):
                    continue
                rect = pymupdf.Rect(*overlay_rect_pt(overlay))
                # layer=below → 图片插到页面内容下层（原 PDF 的文字、表格线盖在章上面）；
                # above → 维持旧行为，图片盖在文字上。
                on_top = overlay.get("layer", "below") != "below"
                page.insert_image(rect, filename=overlay["image"], overlay=on_top, keep_proportion=False)
                placed = True
            if placed:
                stamped += 1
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
    return page_count, stamped


def overlay_applies_to_page(overlay: dict, page_number: int) -> bool:
    """某张图在这一页是否要叠：scope=all 或 page 为空 → 每页都放；否则仅指定页。"""
    mode = str(overlay.get("scope") or "").strip().lower()
    raw_page = overlay.get("page")
    if mode == "all":
        return True
    if mode != "single":
        raw_page = "" if raw_page is None else str(raw_page).strip()
        if not raw_page:
            return True
    try:
        return int(raw_page) == int(page_number)
    except (TypeError, ValueError):
        return False


def stamp_pdf(source, destination, overlays, page_mode="all", page_number=None) -> int:
    """把 overlays 按各自的放置页叠加到单个 PDF，返回 PDF 总页数。

    page_mode / page_number 是旧版全局范围：仅当配置项本身没写 scope/page 时作为默认值。
    """
    source_path, destination_path = Path(source), Path(destination)
    if source_path.resolve() == destination_path.resolve():
        raise ValueError("输出文件不能覆盖源 PDF")
    scope = normalize_page_scope(page_mode, page_number)
    configs = normalize_overlay_configs(overlays, scope)
    page_count, _stamped = _stamp_pdf_normalized(source_path, destination_path, configs)
    return page_count


def _summary_page_scope(configs: list[dict]) -> tuple[str, int | None]:
    """汇总页范围提示：全部每页=all，全部同指定页=single，混合=mixed。"""
    if all(item["scope"] == "all" for item in configs):
        return "all", None
    scopes = {(item["scope"], item["page"]) for item in configs}
    if len(scopes) == 1:
        mode, page = next(iter(scopes))
        return mode, page
    return "mixed", None


def stamp_directory(pdf_dir, output_dir, overlays, page_mode="all", page_number=None,
                    progress=None, cancel_event=None, target_stem_for=None,
                    only_pdfs=None) -> dict:
    """批量为 PDF 叠图（每张图按各自放置页），输出到 output_dir。

    默认输出文件名与源 PDF 相同；传入 target_stem_for 时按其返回值命名（不含扩展名），
    并按该目标文件名排序处理；only_pdfs 可限定本次只处理指定 PDF 子集（用于按险种分组导出）。
    """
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
    if only_pdfs is not None:
        pdfs = [Path(item) for item in only_pdfs]
    if not pdfs:
        raise ValueError("所选 PDF 文件夹里没有 PDF 文件")
    if destination == source_dir:
        if source.is_file():
            raise ValueError("输出目录不能与 PDF 所在目录相同，请选择新目录")
        raise ValueError("输出目录不能与 PDF 源目录相同，请选择新目录")
    scope = normalize_page_scope(page_mode, page_number)
    configs = normalize_overlay_configs(overlays, scope)
    destination.mkdir(parents=True, exist_ok=True)
    if target_stem_for is not None:
        ordered_targets = [(pdf, destination / f"{target_stem_for(pdf)}.pdf") for pdf in pdfs]
        ordered_targets.sort(key=lambda pair: pair[1].name)
        pdfs = [pair[0] for pair in ordered_targets]
        targets_by_path = {str(pair[0]): pair[1] for pair in ordered_targets}
    else:
        targets_by_path = {str(pdf): destination / pdf.name for pdf in pdfs}
    results = []
    for index, pdf in enumerate(pdfs, 1):
        if cancel_event is not None and cancel_event.is_set():
            break
        if progress is not None:
            progress(f"正在盖章加图 {index}/{len(pdfs)}：{pdf.name}")
        target = targets_by_path[str(pdf)]
        try:
            pages, stamped = _stamp_pdf_normalized(pdf, target, configs)
            results.append({"file": pdf.name, "status": "成功", "pages": pages,
                            "stamped_pages": stamped, "output": str(target), "error": ""})
        except Exception as exc:
            results.append({"file": pdf.name, "status": "失败", "pages": 0, "stamped_pages": 0,
                            "output": "", "error": str(exc)})
    successes = [item for item in results if item["status"] == "成功"]
    summary_mode, summary_page = _summary_page_scope(configs)
    return {
        "total": len(pdfs),
        "success": len(successes),
        "failed": len(results) - len(successes),
        "pages": sum(item["pages"] for item in successes),
        "stamped_pages": sum(item["stamped_pages"] for item in successes),
        "page_mode": summary_mode,
        "page_number": summary_page,
        "cancelled": len(pdfs) - len(results),
        "results": results,
        "output_dir": str(destination),
    }


def render_preview(pdf_path, overlays, max_width=300, max_height=430, page_number=1):
    """渲染指定页并按层级叠图，供界面预览（单位换算与导出相同）。

    layer=below 的图片先铺在白底上，再把带透明通道的页面内容（文字/表格线）盖上去；
    导出时同样把 below 图片插在页面内容下层，预览与成品层级一致。
    """
    from PIL import Image, ImageDraw
    import pymupdf

    # 空白示意页默认用横版 A4：四套险种的公章/二维码坐标按横版表设计（如公章 X≈222mm），
    # 若用竖版 A4（宽 210mm）公章会落在页面外看不见。
    page_width_pt, page_height_pt = A4_PT[1], A4_PT[0]
    page_layer = None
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
                pixmap = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=True)
                page_layer = Image.frombytes("RGBA", (pixmap.width, pixmap.height), pixmap.samples)
            finally:
                document.close()
    if page_layer is not None:
        size = page_layer.size
    else:
        zoom = min(max_width / page_width_pt, max_height / page_height_pt)
        size = (max(1, round(page_width_pt * zoom)), max(1, round(page_height_pt * zoom)))
    canvas = Image.new("RGBA", size, "white")
    if page_layer is None:
        draw = ImageDraw.Draw(canvas)
        draw.rectangle((0, 0, size[0] - 1, size[1] - 1), outline="#CBD5E1")
        # 画浅灰示意表格线，模拟明细表版心，方便对照公章/二维码位置
        margin_x, margin_y = int(size[0] * 0.03), int(size[1] * 0.06)
        x0, x1 = margin_x, size[0] - margin_x
        y0, y1 = margin_y, size[1] - int(size[1] * 0.08)
        for row_i in range(13):
            yy = y0 + (y1 - y0) * row_i // 12
            draw.line((x0, yy, x1, yy), fill="#E2E8F0", width=1)
        for col_f in (0.0, 0.05, 0.16, 0.30, 0.42, 0.52, 0.62, 0.72, 0.82, 0.92, 1.0):
            xx = int(x0 + (x1 - x0) * col_f)
            draw.line((xx, y0, xx, y1), fill="#E2E8F0", width=1)
    scale = canvas.width / page_width_pt
    below, above = [], []
    for overlay in overlays or []:
        if not overlay_applies_to_page(overlay, page_number):
            continue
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
            position = (round(x), round(y))
            if str(overlay.get("layer") or "below").strip().lower() == "above":
                above.append((icon, position))
            else:
                below.append((icon, position))
        except Exception:
            continue
    for icon, position in below:
        canvas.paste(icon, position, icon)
    if page_layer is not None:
        canvas = Image.alpha_composite(canvas, page_layer)
    for icon, position in above:
        canvas.paste(icon, position, icon)
    return canvas.convert("RGB")
