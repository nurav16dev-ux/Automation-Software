"""Where the bots save their reports, worked out on whichever PC runs them.

Order:
1. RUPEEBIZ_REPORTS_DIR in .env (or the environment), if you want a fixed folder.
2. The signed-in Windows user's real Desktop, asked from Windows itself, so a
   Desktop moved into OneDrive (C:\\Users\\<name>\\OneDrive\\Desktop) is found too.
3. <home>\\Desktop, or <home> if that does not exist.
No user name or PC-specific path is written in the code.
"""
import os
import sys
from pathlib import Path


def _windows_desktop():
    if sys.platform != "win32":
        return None
    try:
        import ctypes
        from ctypes import wintypes

        class GUID(ctypes.Structure):
            _fields_ = [("Data1", wintypes.DWORD), ("Data2", wintypes.WORD),
                        ("Data3", wintypes.WORD), ("Data4", ctypes.c_ubyte * 8)]

        # FOLDERID_Desktop {B4BFCC3A-DB2C-424C-B029-7FE99A87C641}
        folder_id = GUID(0xB4BFCC3A, 0xDB2C, 0x424C,
                         (ctypes.c_ubyte * 8)(0xB0, 0x29, 0x7F, 0xE9, 0x9A, 0x87, 0xC6, 0x41))
        path_ptr = ctypes.c_wchar_p()
        result = ctypes.windll.shell32.SHGetKnownFolderPath(ctypes.byref(folder_id), 0, None,
                                                           ctypes.byref(path_ptr))
        try:
            if result == 0 and path_ptr.value:
                return Path(path_ptr.value)
        finally:
            ctypes.windll.ole32.CoTaskMemFree(path_ptr)
    except Exception:
        return None
    return None


def reports_root():
    """The folder that holds every <Provider>_Reports folder."""
    configured = os.getenv("RUPEEBIZ_REPORTS_DIR", "").strip().strip('"')
    if configured:
        return Path(os.path.expandvars(os.path.expanduser(configured)))
    desktop = _windows_desktop()
    if desktop and desktop.is_dir():
        return desktop
    desktop = Path.home() / "Desktop"
    return desktop if desktop.is_dir() else Path.home()


REPORTS_ROOT = reports_root()


# ---------------------------------------------------------
# File names
# ---------------------------------------------------------
import re as _re


def safe_file_name(text, fallback="ID"):
    """Make an ID name safe for a Windows file or folder name."""
    cleaned = _re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", str(text or "")).strip(" ._")
    return cleaned or fallback


def date_label(day_from, day_to=None):
    """06-12-2026, or 06-12-2026 to 07-12-2026 for a range (the dates you asked for)."""
    first = day_from.strftime("%d-%m-%Y")
    if day_to is None or day_to.strftime("%d-%m-%Y") == first:
        return first
    return f"{first} to {day_to.strftime('%d-%m-%Y')}"


def centralized_name(report, day_from, day_to=None, suffix=".xlsx"):
    """Purchase 06-12-2026.xlsx - the combined workbook (no "Centralized" in the name)."""
    return f"{report} {date_label(day_from, day_to)}{suffix}"


def id_file_name(id_name, report, day_from, day_to=None, suffix=""):
    """<ID name> Purchase 06-12-2026.xls - one ID's own downloaded file."""
    return f"{safe_file_name(id_name)} {report} {date_label(day_from, day_to)}{suffix}"


def id_folder_name(accounts, account_name):
    """Folder for one ID: its ID name (username), not Account_01."""
    for account in accounts or []:
        if account.get("name") == account_name and account.get("username"):
            return safe_file_name(account["username"])
    return safe_file_name(account_name)
