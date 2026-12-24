from __future__ import annotations

import os
import re
from pathlib import Path
import shutil
import tempfile

# 官方社保明细 PDF 的表格线为 0.5pt 黑色实线；WPS 导出边框有两种形式：
# ① hair 边框 → `0 w` 设备最细描边（墨宽约 0.02pt，几乎看不见）；
# ② thin 边框 → 约 0.96pt 厚的黑色填充矩形（`x y w h re f*`），Chrome 等查看器里
#    明显比原版粗一圈。
# 两种都在导出后统一改写成 0.5pt：描边改线宽操作符，填充矩形按中心线收缩厚度。
HAIRLINE_PDF_WIDTH_PT = 0.5
_ZERO_WIDTH_RE = re.compile(rb"(?<![\d.])0(?:\.0+)?([ \t\r\n]+)w(?![A-Za-z])")
_FILL_RECT_RE = re.compile(
    rb"(?<![\d.])(-?\d+(?:\.\d+)?)([ \t]+)(-?\d+(?:\.\d+)?)([ \t]+)"
    rb"(-?\d+(?:\.\d+)?)([ \t]+)(-?\d+(?:\.\d+)?)([ \t]+)re([ \t\r\n]*)(f\*?)(?![A-Za-z])")


def _number(value: float) -> bytes:
    text = f"{value:.4f}".rstrip("0").rstrip(".")
    return (text if text not in ("", "-0") else "0").encode("ascii")


def _shrink_fill_rect(match, width: float) -> bytes:
    """把细长填充矩形（WPS 导出的 thin 边框线）厚度改成 width，中心线不动。"""
    x, y, w, h = (float(match.group(i)) for i in (1, 3, 5, 7))
    if w <= 2.0 and w > width and h > w * 1.5:      # 竖线：厚度在宽
        return (b"".join((_number(x + (w - width) / 2), b" ", _number(y), b" ",
                          _number(width), b" ", _number(h), match.group(8), b"re",
                          match.group(9), match.group(10))))
    if h <= 2.0 and h > width and w > h * 1.5:      # 横线：厚度在高
        return (b"".join((_number(x), b" ", _number(y + (h - width) / 2), b" ",
                          _number(w), b" ", _number(width), match.group(8), b"re",
                          match.group(9), match.group(10))))
    return match.group(0)


def normalize_hairline_strokes(pdf_path, width: float = HAIRLINE_PDF_WIDTH_PT) -> bool:
    """把 PDF 表格线统一改成官方 0.5pt 细线。

    处理 WPS 导出的两种边框：0 线宽描边（`0 w`）与 0.96pt 厚的填充矩形（`re f*`），
    只动线宽/线厚，不碰路径位置、文字与其它填充；两次调用幂等。
    返回是否发生了改写；PDF 无法打开或没有需要修正的内容时保持原文件不变。
    """
    try:
        import pymupdf
    except ImportError:
        return False
    pdf_path = Path(pdf_path)
    try:
        document = pymupdf.open(pdf_path)
    except Exception:
        return False
    number = f"{width:g}".encode("ascii")
    try:
        changed = False
        for page in document:
            for xref in page.get_contents():
                data = document.xref_stream(xref)
                updated, count = _ZERO_WIDTH_RE.subn(
                    lambda match: number + match.group(1) + b"w", data)
                updated, rect_count = _FILL_RECT_RE.subn(
                    lambda match: _shrink_fill_rect(match, width), updated)
                if (count or rect_count) and updated != data:
                    document.update_stream(xref, updated)
                    changed = True
        if not changed:
            return False
        temporary = pdf_path.with_name(pdf_path.name + ".__line_tmp__.pdf")
        try:
            document.save(temporary, garbage=3, deflate=True)
        except Exception:
            temporary.unlink(missing_ok=True)
            return False
        document.close()
        os.replace(temporary, pdf_path)
        return True
    finally:
        if not document.is_closed:
            document.close()


def trim_pdf_pages(pdf_path, width_pt=None, height_pt=None) -> bool:
    """把 PDF 各页居中裁剪到指定纸张尺寸（pt），用于对齐官方原件的非 A4 纸张。

    只缩小不放大：目标宽/高小于当前页时才改页面边界（MediaBox）；
    水平居中裁剪（左右留白相等），垂直保留顶部、裁掉底部多余空白。
    只改页面边界，不动文字与图形内容；PDF 无法打开或无需处理时返回 False。
    """
    try:
        import pymupdf
    except ImportError:
        return False
    pdf_path = Path(pdf_path)
    try:
        document = pymupdf.open(pdf_path)
    except Exception:
        return False
    try:
        changed = False
        for page in document:
            if page.rotation:
                continue
            rect = page.rect
            target_w, target_h = rect.width, rect.height
            if width_pt and float(width_pt) < rect.width - 0.01:
                target_w = float(width_pt)
            if height_pt and float(height_pt) < rect.height - 0.01:
                target_h = float(height_pt)
            if abs(target_w - rect.width) < 0.01 and abs(target_h - rect.height) < 0.01:
                continue
            left = (rect.width - target_w) / 2.0
            page.set_mediabox(pymupdf.Rect(left, 0.0, left + target_w, target_h))
            changed = True
        if not changed:
            return False
        temporary = pdf_path.with_name(pdf_path.name + ".__trim_tmp__.pdf")
        try:
            document.save(temporary, garbage=3, deflate=True)
        except Exception:
            temporary.unlink(missing_ok=True)
            return False
        document.close()
        os.replace(temporary, pdf_path)
        return True
    finally:
        if not document.is_closed:
            document.close()


def convert_excel_to_pdf(xlsx_path: Path, pdf_path: Path):
    """Export a local XLSX copy through WPS Spreadsheets COM automation."""
    # 模板用了官方原版字体 Adobe 宋体 Std L（STSong-Light）；先确保随包内置的字体
    # 已装进当前用户，WPS 新起的进程才能按原版字体排版导出。
    from .fonts import ensure_bundled_font
    ensure_bundled_font()
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError("PDF 转换需要 pywin32，以及本机预装并注册 WPS 表格") from exc

    xlsx_path, pdf_path = Path(xlsx_path), Path(pdf_path)
    if not xlsx_path.is_file():
        raise FileNotFoundError(f"待转换的 XLSX 不存在：{xlsx_path}")
    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="excel_entry_pdf_", dir=pdf_path.parent) as temporary:
        working_copy = Path(temporary) / xlsx_path.name
        temporary_pdf = Path(temporary) / "result.pdf"
        shutil.copy2(xlsx_path, working_copy)

        initialized = False
        application = document = None
        try:
            pythoncom.CoInitialize()
            initialized = True
            # 优先 WPS 表格（既有路径）；本机未装 WPS 时回退到已注册的 Microsoft Excel。
            dispatch_errors = []
            for prog_id in ("ket.Application", "Excel.Application"):
                try:
                    application = win32com.client.DispatchEx(prog_id)
                    break
                except Exception as exc:
                    dispatch_errors.append(exc)
            if application is None:
                raise RuntimeError("PDF 转换需要本机预装并注册 WPS 表格或 Microsoft Excel") from dispatch_errors[-1]
            application.Visible = False
            application.DisplayAlerts = False
            application.AskToUpdateLinks = False
            document = application.Workbooks.Open(str(working_copy), UpdateLinks=0, ReadOnly=True, AddToMru=False)
            document.ExportAsFixedFormat(0, str(temporary_pdf))
            if not temporary_pdf.is_file() or temporary_pdf.stat().st_size == 0:
                raise RuntimeError("Excel/WPS 未生成有效 PDF")

            index = 1
            while True:
                candidate = pdf_path if index == 1 else pdf_path.with_name(f"{pdf_path.stem}_{index}{pdf_path.suffix}")
                try:
                    with candidate.open("xb") as destination, temporary_pdf.open("rb") as source:
                        shutil.copyfileobj(source, destination)
                    return candidate
                except FileExistsError:
                    index += 1
                except Exception:
                    candidate.unlink(missing_ok=True)
                    raise
        finally:
            if document is not None:
                try:
                    document.Close(SaveChanges=False)
                except Exception:
                    pass
            if application is not None:
                try:
                    application.Quit()
                except Exception:
                    pass
            if initialized:
                pythoncom.CoUninitialize()
