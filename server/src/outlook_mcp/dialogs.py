"""Native Windows file dialog (no extra dependencies), used by the "Choose Excel file" button."""

from __future__ import annotations

import sys
from pathlib import Path


class DialogUnavailable(RuntimeError):
    pass


def choose_xlsx(initial: Path | None, title: str) -> Path | None:
    """Show the standard Windows Save-As style dialog for an .xlsx file.

    Lets the user pick an existing workbook or type a new name. Returns None if cancelled.
    Must run on an STA thread (our COM thread is one).
    """
    if sys.platform != "win32":
        raise DialogUnavailable("The file dialog is only available on Windows. Give the path instead.")
    import ctypes
    from ctypes import wintypes

    class OPENFILENAMEW(ctypes.Structure):
        _fields_ = [
            ("lStructSize", wintypes.DWORD), ("hwndOwner", wintypes.HWND), ("hInstance", wintypes.HINSTANCE),
            ("lpstrFilter", wintypes.LPCWSTR), ("lpstrCustomFilter", wintypes.LPWSTR),
            ("nMaxCustFilter", wintypes.DWORD), ("nFilterIndex", wintypes.DWORD),
            ("lpstrFile", wintypes.LPWSTR), ("nMaxFile", wintypes.DWORD),
            ("lpstrFileTitle", wintypes.LPWSTR), ("nMaxFileTitle", wintypes.DWORD),
            ("lpstrInitialDir", wintypes.LPCWSTR), ("lpstrTitle", wintypes.LPCWSTR),
            ("Flags", wintypes.DWORD), ("nFileOffset", wintypes.WORD), ("nFileExtension", wintypes.WORD),
            ("lpstrDefExt", wintypes.LPCWSTR), ("lCustData", wintypes.LPARAM), ("lpfnHook", ctypes.c_void_p),
            ("lpTemplateName", wintypes.LPCWSTR), ("pvReserved", ctypes.c_void_p),
            ("dwReserved", wintypes.DWORD), ("FlagsEx", wintypes.DWORD),
        ]

    OFN_OVERWRITEPROMPT_OFF = 0
    OFN_NOCHANGEDIR, OFN_PATHMUSTEXIST, OFN_EXPLORER, OFN_ENABLESIZING = 0x8, 0x800, 0x80000, 0x800000

    buf = ctypes.create_unicode_buffer(1024)
    if initial is not None:
        buf.value = initial.name
    ofn = OPENFILENAMEW()
    ofn.lStructSize = ctypes.sizeof(OPENFILENAMEW)
    ofn.hwndOwner = ctypes.windll.user32.GetForegroundWindow()  # appear on top of Claude
    ofn.lpstrFilter = "Excel workbook (*.xlsx)\0*.xlsx\0\0"
    ofn.lpstrFile = ctypes.cast(buf, wintypes.LPWSTR)
    ofn.nMaxFile = len(buf)
    ofn.lpstrInitialDir = str(initial.parent) if initial is not None and initial.parent.is_dir() else None
    ofn.lpstrTitle = title
    ofn.lpstrDefExt = "xlsx"
    ofn.Flags = OFN_NOCHANGEDIR | OFN_PATHMUSTEXIST | OFN_EXPLORER | OFN_ENABLESIZING | OFN_OVERWRITEPROMPT_OFF

    if not ctypes.windll.comdlg32.GetSaveFileNameW(ctypes.byref(ofn)):
        err = ctypes.windll.comdlg32.CommDlgExtendedError()
        if err:
            raise DialogUnavailable(f"The file dialog failed (code {err}). Give the path instead.")
        return None  # cancelled
    return Path(buf.value)
