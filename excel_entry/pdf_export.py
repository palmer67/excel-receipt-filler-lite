from __future__ import annotations

import os
import re
from pathlib import Path
import shutil
import subprocess
import tempfile
import threading
import time

# 当前仍持有 COM 会话的 PdfConverter 实例（供取消超时时中断底层卡死调用）
ACTIVE_CONVERTERS: list["PdfConverter"] = []


def abort_active_converters() -> int:
    """中断所有仍在运行的 PDF 转换会话（仅清理本程序新拉起的后台进程），返回处理数量。"""
    converters = list(ACTIVE_CONVERTERS)
    for converter in converters:
        try:
            converter.abort()
        except Exception:
            pass
    return len(converters)


def _office_pids() -> set[int]:
    """当前系统中 WPS 表格(et.exe) / Excel(EXCEL.EXE) 的 PID 集合，用于识别本次新拉起的进程。"""
    if os.name != "nt":
        return set()
    import ctypes
    from ctypes import wintypes
    kernel32 = ctypes.windll.kernel32

    class PROCESSENTRY32W(ctypes.Structure):
        _fields_ = [
            ("dwSize", wintypes.DWORD), ("cntUsage", wintypes.DWORD),
            ("th32ProcessID", wintypes.DWORD), ("th32DefaultHeapID", ctypes.c_size_t),
            ("th32ModuleID", wintypes.DWORD), ("cntThreads", wintypes.DWORD),
            ("th32ParentProcessID", wintypes.DWORD), ("pcPriClassBase", ctypes.c_long),
            ("dwFlags", wintypes.DWORD), ("szExeFile", wintypes.WCHAR * 260),
        ]

    snapshot = kernel32.CreateToolhelp32Snapshot(0x00000002, 0)
    invalid_handle = ctypes.c_void_p(-1).value
    if not snapshot or snapshot == invalid_handle:
        return set()
    pids: set[int] = set()
    try:
        entry = PROCESSENTRY32W()
        entry.dwSize = ctypes.sizeof(PROCESSENTRY32W)
        ok = kernel32.Process32FirstW(snapshot, ctypes.byref(entry))
        while ok:
            if entry.szExeFile.lower() in ("et.exe", "excel.exe"):
                pids.add(int(entry.th32ProcessID))
            ok = kernel32.Process32NextW(snapshot, ctypes.byref(entry))
    finally:
        kernel32.CloseHandle(snapshot)
    return pids


def _kill_pids(pids) -> None:
    for pid in pids:
        try:
            subprocess.run(["taskkill", "/F", "/T", "/PID", str(int(pid))],
                           capture_output=True, timeout=10)
        except Exception:
            pass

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


def finalize_pdf_layout(pdf_path, width_pt=None, height_pt=None) -> bool:
    """一次打开与保存同时完成表格线 0.5pt 归一与页面尺寸裁剪（有改动才写盘）。

    与先调 normalize_hairline_strokes 再调 trim_pdf_pages 效果一致，但避免对同一
    PDF 连续做两轮完整垃圾回收/压缩重写（省一次读写与压缩开销）。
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
    number = f"{HAIRLINE_PDF_WIDTH_PT:g}".encode("ascii")
    temporary = pdf_path.with_name(pdf_path.name + ".__finalize_tmp__.pdf")
    try:
        line_changed = False
        for page in document:
            for xref in page.get_contents():
                data = document.xref_stream(xref)
                updated, count = _ZERO_WIDTH_RE.subn(
                    lambda match: number + match.group(1) + b"w", data)
                updated, rect_count = _FILL_RECT_RE.subn(
                    lambda match: _shrink_fill_rect(match, HAIRLINE_PDF_WIDTH_PT), updated)
                if (count or rect_count) and updated != data:
                    document.update_stream(xref, updated)
                    line_changed = True

        box_changed = False
        if width_pt or height_pt:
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
                box_changed = True

        if not (line_changed or box_changed):
            return False
        document.save(str(temporary), garbage=3, deflate=True)
        document.close()
        os.replace(temporary, pdf_path)
        return True
    except Exception:
        temporary.unlink(missing_ok=True)
        return False
    finally:
        if not document.is_closed:
            document.close()


class PdfConverter:
    """可复用的 WPS 表格（或 Microsoft Excel）COM 会话：启动一次，逐份转 PDF。

    批量导出几十份明细表时，每份都 DispatchEx / Quit 既慢（约 3 秒/份）又容易卡在
    Quit（实测连续转 14 份后第 15 份卡住 15 分钟）；复用同一个实例逐份
    Open → ExportAsFixedFormat → Close，约 0.3 秒/份，收尾统一 Quit。
    """

    def __init__(self):
        self._application = None
        self._pythoncom = None
        self._initialized = False
        self._own_pids: set[int] = set()
        self._aborted = False

    def open(self):
        # 模板用官方原版字体 Adobe 宋体 Std L（STSong-Light）；先确保随包内置的字体
        # 已装进当前用户，WPS 新起的进程才能按原版字体排版导出。
        from .fonts import ensure_bundled_font
        ensure_bundled_font()
        try:
            import pythoncom
            import win32com.client
        except ImportError as exc:
            raise RuntimeError("PDF 转换需要 pywin32，以及本机预装并注册 WPS 表格") from exc
        self._pythoncom = pythoncom
        pythoncom.CoInitialize()
        self._initialized = True
        before_pids = _office_pids()
        dispatch_errors = []
        application = None
        # 优先 WPS 表格（既有路径）；本机未装 WPS 时回退到已注册的 Microsoft Excel。
        for prog_id in ("ket.Application", "Excel.Application"):
            try:
                application = win32com.client.DispatchEx(prog_id)
                break
            except Exception as exc:
                dispatch_errors.append(exc)
        if application is None:
            self.close()
            raise RuntimeError("PDF 转换需要本机预装并注册 WPS 表格或 Microsoft Excel") from dispatch_errors[-1]
        self._own_pids = _office_pids() - before_pids
        self._aborted = False
        self._application = application
        application.Visible = False
        application.DisplayAlerts = False
        application.AskToUpdateLinks = False
        if self not in ACTIVE_CONVERTERS:
            ACTIVE_CONVERTERS.append(self)
        return self

    def export(self, xlsx_path: Path, pdf_path: Path):
        if self._aborted:
            raise RuntimeError("PDF 转换任务已取消")
        if self._application is None:
            self.open()
        xlsx_path, pdf_path = Path(xlsx_path), Path(pdf_path)
        if not xlsx_path.is_file():
            raise FileNotFoundError(f"待转换的 XLSX 不存在：{xlsx_path}")
        pdf_path.parent.mkdir(parents=True, exist_ok=True)
        # 临时工作目录放在系统临时目录，绝不放进输出目录：避免用户打开输出文件夹时
        # 资源管理器预览/缩略图/杀毒扫描锁定中间文件而卡住 WPS 底层 COM 调用。
        temporary = Path(tempfile.mkdtemp(prefix="excel_entry_pdf_"))
        try:
            working_copy = temporary / xlsx_path.name
            temporary_pdf = temporary / "result.pdf"
            shutil.copy2(xlsx_path, working_copy)
            document = None
            try:
                document = self._application.Workbooks.Open(
                    str(working_copy), UpdateLinks=0, ReadOnly=True, AddToMru=False)
                document.ExportAsFixedFormat(0, str(temporary_pdf))
                if not temporary_pdf.is_file() or temporary_pdf.stat().st_size == 0:
                    raise RuntimeError("Excel/WPS 未生成有效 PDF")
                index = 1
                while True:
                    candidate = pdf_path if index == 1 else pdf_path.with_name(
                        f"{pdf_path.stem}_{index}{pdf_path.suffix}")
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
        finally:
            # WPS 可能短暂占用临时文件；清理失败不影响已生成的 PDF
            shutil.rmtree(temporary, ignore_errors=True)

    def abort(self):
        """取消超时兜底：强杀本次新拉起的 WPS/Excel 后台进程以打断卡死的 COM 调用。

        若复用的是原本就在运行的驻留 WPS 进程（_own_pids 为空），不误杀该进程，只断开本地引用，
        交由界面层的取消超时看门狗恢复可操作状态。
        """
        self._aborted = True
        if self in ACTIVE_CONVERTERS:
            ACTIVE_CONVERTERS.remove(self)
        _kill_pids(self._own_pids)
        self._application = None

    def _quit_with_timeout(self, application, timeout: float = 4.0):
        """在独立守护线程里调 Quit，并驱动消息泵等待；超时则强杀本次新拉起的进程。

        绝不直接在工作线程裸调 Quit()：WPS 的 Quit 一旦卡住会永久阻塞整个批量任务，
        且导致随后写核对表与恢复界面状态全部无法执行。
        """
        def _do_quit():
            coinit = self._pythoncom
            try:
                if coinit is not None:
                    coinit.CoInitialize()
            except Exception:
                pass
            try:
                application.Quit()
            except Exception:
                pass
            finally:
                try:
                    if coinit is not None:
                        coinit.CoUninitialize()
                except Exception:
                    pass

        thread = threading.Thread(target=_do_quit, daemon=True)
        thread.start()
        deadline = time.monotonic() + timeout
        pythoncom = self._pythoncom
        while thread.is_alive() and time.monotonic() < deadline:
            thread.join(0.05)
            if pythoncom is not None:
                try:
                    pythoncom.PumpWaitingMessages()
                except Exception:
                    pass
        if thread.is_alive():
            _kill_pids(self._own_pids)
            thread.join(1.0)

    def close(self):
        application, self._application = self._application, None
        if self in ACTIVE_CONVERTERS:
            ACTIVE_CONVERTERS.remove(self)
        try:
            if application is not None:
                # 统一带超时地 Quit：正常时毫秒级退出；若复用的驻留 WPS 因外部引用/隐藏弹窗
                # 拒绝退出，最多等待 4 秒即放行主流程（只清理本次新拉起的进程，不强杀驻留实例）。
                self._quit_with_timeout(application)
        except Exception:
            pass
        finally:
            self._own_pids = set()
            if self._initialized and self._pythoncom is not None:
                try:
                    self._pythoncom.CoUninitialize()
                except Exception:
                    pass
                self._initialized = False

    def __enter__(self):
        return self.open()

    def __exit__(self, *exc):
        self.close()
        return False


def convert_excel_to_pdf(xlsx_path: Path, pdf_path: Path):
    """Export a local XLSX copy through WPS Spreadsheets COM automation."""
    with PdfConverter() as converter:
        return converter.export(xlsx_path, pdf_path)
