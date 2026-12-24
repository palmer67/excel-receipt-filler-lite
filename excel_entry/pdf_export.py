from __future__ import annotations

from pathlib import Path
import shutil
import tempfile


def convert_excel_to_pdf(xlsx_path: Path, pdf_path: Path):
    """Export a local XLSX copy through WPS Spreadsheets COM automation."""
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
