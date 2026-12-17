"""Silently refresh TOC page numbers through a local Word / WPS installation (Windows only).

Word stores no page layout in the .docx, so TOC page numbers can only be computed by a
layout engine. Instead of setting `w:updateFields` (which makes Word show a prompt on
every open), we open the generated file invisibly via COM, update each TOC, and save.
"""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Tuple


def refresh_toc_page_numbers(docx_path: str | Path) -> Tuple[bool, str]:
    """Update all tables of contents in `docx_path` in place. Returns (ok, message)."""
    if sys.platform != "win32":
        return False, "非 Windows 环境，无法调用 Word 刷新目录页码"
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except ImportError:
        return False, "未安装 pywin32，无法调用 Word 刷新目录页码"

    path = str(Path(docx_path).resolve())
    pythoncom.CoInitialize()
    errors = []
    try:
        for prog_id in ("Word.Application", "kwps.Application", "wps.Application"):
            try:
                app = win32com.client.DispatchEx(prog_id)
            except Exception:
                continue
            doc = None
            try:
                try:
                    app.Visible = False
                except Exception:
                    pass
                try:
                    app.DisplayAlerts = 0  # wdAlertsNone
                except Exception:
                    pass
                doc = app.Documents.Open(path, ReadOnly=False, AddToRecentFiles=False)
                contents = doc.TablesOfContents
                count = int(contents.Count)
                if not count:
                    errors.append(f"{prog_id}: 未识别到可更新的目录域")
                    continue
                for i in range(1, count + 1):
                    toc = contents.Item(i)
                    toc.RightAlignPageNumbers = True
                    toc.TabLeader = 1  # wdTabLeaderDots
                    toc.Update()
                doc.Repaginate()
                for i in range(1, count + 1):
                    contents.Item(i).UpdatePageNumbers()
                doc.Save()
                return True, f"已在后台调用 {prog_id} 刷新 {count} 个目录的页码"
            except Exception as exc:
                errors.append(f"{prog_id}: {exc}")
            finally:
                try:
                    if doc is not None:
                        doc.Close(False)
                except Exception:
                    pass
                try:
                    app.Quit()
                except Exception:
                    pass
        if errors:
            return False, "刷新目录页码失败：" + "；".join(errors)
        return False, "未检测到本机 Microsoft Word 或 WPS Office"
    finally:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass
