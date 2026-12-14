"""Local high-fidelity DOCX -> PDF -> PNG preview engine (Windows-first).

Conversion priority:
1. Microsoft Word COM (Windows, 100% native Chinese font & pagination fidelity)
2. WPS Office COM (Windows fallback)
3. LibreOffice headless (cross-platform fallback)
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
from pathlib import Path
from typing import List, Optional, Tuple


def _convert_via_word_com(docx_path: Path, pdf_path: Path) -> Tuple[bool, str]:
    if sys.platform != "win32":
        return False, "Non-Windows platform"
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except ImportError:
        return False, "pywin32 未安装"

    pythoncom.CoInitialize()
    app = None
    doc = None
    try:
        for prog_id in ("Word.Application", "kwps.Application", "wps.Application"):
            try:
                app = win32com.client.DispatchEx(prog_id)
                break
            except Exception:
                app = None
        if app is None:
            return False, "未检测到本机 Microsoft Word 或 WPS Office"

        app.Visible = False
        if hasattr(app, "DisplayAlerts"):
            app.DisplayAlerts = 0
        doc = app.Documents.Open(str(docx_path.resolve()), ReadOnly=True)
        # wdFormatPDF = 17
        doc.SaveAs(str(pdf_path.resolve()), FileFormat=17)
        return pdf_path.is_file(), f"使用本机 Office COM ({prog_id}) 渲染成功"
    except Exception as exc:
        return False, f"Office COM 转换失败: {exc}"
    finally:
        try:
            if doc is not None:
                doc.Close(False)
        except Exception:
            pass
        try:
            if app is not None:
                app.Quit()
        except Exception:
            pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def _convert_via_libreoffice(docx_path: Path, pdf_path: Path) -> Tuple[bool, str]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice and sys.platform == "win32":
        for cand in (
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ):
            if Path(cand).is_file():
                soffice = cand
                break
    if not soffice:
        return False, "未检测到 LibreOffice"

    out_dir = pdf_path.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    cmd = [
        soffice,
        "--headless",
        "--convert-to",
        "pdf",
        "--outdir",
        str(out_dir),
        str(docx_path.resolve()),
    ]
    try:
        subprocess.run(cmd, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=120)
        generated = out_dir / f"{docx_path.stem}.pdf"
        if generated.is_file() and generated.resolve() != pdf_path.resolve():
            shutil.move(str(generated), str(pdf_path))
        return pdf_path.is_file(), "使用 LibreOffice 渲染成功"
    except Exception as exc:
        return False, f"LibreOffice 转换失败: {exc}"


def convert_docx_to_pdf(docx_path: str | Path, pdf_path: str | Path) -> Tuple[bool, str]:
    """Convert a .docx to .pdf using the best available local renderer."""
    src = Path(docx_path).resolve()
    dst = Path(pdf_path).resolve()
    dst.parent.mkdir(parents=True, exist_ok=True)

    if sys.platform == "win32":
        ok, msg = _convert_via_word_com(src, dst)
        if ok:
            return True, msg
        ok_lo, msg_lo = _convert_via_libreoffice(src, dst)
        if ok_lo:
            return True, msg_lo
        return False, f"{msg}；{msg_lo}"

    return _convert_via_libreoffice(src, dst)


def render_pdf_pages(
    pdf_path: str | Path,
    out_dir: str | Path,
    dpi: int = 130,
    max_pages: int = 40,
) -> Tuple[List[Path], int, Optional[str]]:
    """Render PDF pages to PNG files via PyMuPDF (fitz).

    Returns `(png_paths, total_pages, error_message)`.
    """
    try:
        import fitz  # type: ignore
    except ImportError:
        return [], 0, "未安装 PyMuPDF (fitz)，无法直接渲染页面图片（可点击按钮用 Word 打开预览）"

    src = Path(pdf_path)
    dst_dir = Path(out_dir)
    dst_dir.mkdir(parents=True, exist_ok=True)
    if not src.is_file():
        return [], 0, f"PDF 不存在: {src}"

    images: List[Path] = []
    doc = fitz.open(str(src))
    try:
        total = len(doc)
        count = min(total, max_pages)
        zoom = dpi / 72.0
        mat = fitz.Matrix(zoom, zoom)
        for idx in range(count):
            page = doc[idx]
            pix = page.get_pixmap(matrix=mat, alpha=False)
            img_path = dst_dir / f"page_{idx + 1:03d}.png"
            pix.save(str(img_path))
            images.append(img_path)
        return images, total, None
    finally:
        doc.close()


def open_in_system_app(path: str | Path) -> bool:
    """Open a file or directory using the OS default application."""
    p = Path(path).resolve()
    try:
        if sys.platform == "win32":
            os.startfile(str(p))  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(p)])
        else:
            subprocess.Popen(["xdg-open", str(p)])
        return True
    except Exception:
        return False
