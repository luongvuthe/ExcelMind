"""Mở file bằng Microsoft Excel (pywin32) để tính lại công thức và lưu giá trị cache.

openpyxl chỉ ghi công thức, không ghi kết quả; file chưa qua Excel sẽ thiếu giá trị ở ô
công thức. Không có Excel thì build.py ghi dòng tổng dạng số và gắn nhãn formula_no_cache.
"""

from __future__ import annotations

import contextlib
from pathlib import Path


def _dispatch():
    import pythoncom  # noqa: F401  (khởi tạo COM cho luồng hiện tại)
    import win32com.client

    return win32com.client.DispatchEx("Excel.Application")


def excel_available() -> bool:
    try:
        app = _dispatch()
    except Exception:  # noqa: BLE001 - không có pywin32 hoặc không có Excel
        return False
    with contextlib.suppress(Exception):
        app.Quit()
    return True


XL_EXCEL8 = 56  # định dạng .xls (Excel 97-2003)


def _open_app():
    app = _dispatch()
    app.Visible = False
    app.DisplayAlerts = False
    app.AskToUpdateLinks = False
    return app


def recalc_with_excel(paths: list[Path]) -> None:
    app = _open_app()
    try:
        for p in paths:
            wb = app.Workbooks.Open(
                str(Path(p).resolve()), UpdateLinks=0, ReadOnly=False
            )
            try:
                app.CalculateFull()
                wb.Save()
            finally:
                wb.Close(SaveChanges=False)
    finally:
        app.Quit()


def save_as_xls(pairs: list[tuple[Path, Path]]) -> None:
    """Mở file .xlsx, tính lại công thức, lưu thành .xls (FileFormat=56) rồi xóa .xlsx."""
    app = _open_app()
    try:
        for src, dst in pairs:
            dst = Path(dst).resolve()
            if dst.exists():
                dst.unlink()
            wb = app.Workbooks.Open(
                str(Path(src).resolve()), UpdateLinks=0, ReadOnly=True
            )
            try:
                app.CalculateFull()
                wb.SaveAs(str(dst), FileFormat=XL_EXCEL8)
            finally:
                wb.Close(SaveChanges=False)
            Path(src).unlink()
    finally:
        app.Quit()
