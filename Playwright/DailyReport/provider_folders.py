"""Date-wise folders on the Z: drive for downloaded provider files and the API workbook.

    Z:\\1. Reports\\<year>\\<MM>.<Month>\\mrobo\\<d>-<m>-<year>\\     MROBO Statistics / Export / Purchase
    Z:\\1. Reports\\<year>\\<MM>.<Month>\\REALROBO\\<d>-<m>-<year>\\  RealROBO Statistics / Export / Purchase
    Z:\\1. Reports\\<year>\\<MM>.<Month>\\API\\                      API <dd-mm-yyyy>.xlsx

Example for 7 December 2026:  Z:\\1. Reports\\2026\\12.December\\mrobo\\7-12-2026\\

Only the centralized workbooks (Statistics, Export, Purchase) go to the provider
folders: per-ID downloads stay temporary and are never kept.
Folders are always picked from the report's selected business date, never today.
If Z: is missing or not writable the run stops with a clear error: nothing is
saved anywhere else instead.

RUPEEBIZ_Z_REPORTS_ROOT (environment / .env) can point the root elsewhere, for
example for a test; by default it is Z:\\1. Reports.
"""
import os
import shutil
import uuid
from pathlib import Path

# For now this PC saves on its own Desktop: <Desktop>\1. Reports\<year>\<MM.Month>\...
# To go back to the Z: drive, set DEFAULT_ROOT = r"Z:\1. Reports" (or RUPEEBIZ_Z_REPORTS_ROOT).
try:
    from report_paths import REPORTS_ROOT as _DESKTOP
except Exception:  # pragma: no cover
    _DESKTOP = Path.home() / "Desktop"
DEFAULT_ROOT = str(Path(_DESKTOP) / "1. Reports")
PROVIDER_FOLDERS = {"mrobo": "mrobo", "realrobo": "REALROBO"}
MONTHS = ("January", "February", "March", "April", "May", "June", "July",
          "August", "September", "October", "November", "December")


class ProviderFolderError(RuntimeError):
    """Z: drive missing or not writable. Also shown as its own pop-up in the hub."""

    def __init__(self, message):
        super().__init__(message)
        try:
            from provider_progress import report_alert
            report_alert("Z: drive · files not saved", message)
        except Exception:
            pass


def files_root():
    configured = os.getenv("RUPEEBIZ_Z_REPORTS_ROOT", "").strip().strip('"')
    return Path(configured or DEFAULT_ROOT)


def _drive_of(root):
    """("Z:", Path("Z:\\")) for Z:\\1. Reports; the share for a UNC path."""
    drive = root.drive
    if drive:
        return drive, Path(drive + "\\") if drive.endswith(":") else Path(drive)
    return str(root.anchor or root), Path(root.anchor or ".")


def _write_test(folder, drive):
    try:
        folder.mkdir(parents=True, exist_ok=True)
        probe = folder / f".rupeebiz-write-test-{uuid.uuid4().hex}.tmp"
        probe.write_bytes(b"ok")
        probe.unlink()
    except OSError as error:
        raise ProviderFolderError(
            f"Cannot write to {folder} on the {drive} drive ({error.strerror or error}). "
            f"Give the Windows user that runs the hub write access and run again. "
            f"Nothing was saved elsewhere.") from error
    return folder


def check_files_root():
    """Stop with a clear message if the Z: drive is missing or read-only."""
    root = files_root()
    drive, drive_path = _drive_of(root)
    if not drive_path.exists():
        raise ProviderFolderError(
            f"The {drive} drive is not available on this PC, so the reports cannot be saved "
            f"to {root}. Connect the {drive} drive (map it for the Windows user that runs the "
            f"hub) and run again. Nothing was saved elsewhere.")
    return _write_test(root, drive)


def month_folder(day):
    """Z:\\1. Reports\\2026\\12.December for any day in December 2026 (not created)."""
    return files_root() / str(day.year) / f"{day.month:02d}.{MONTHS[day.month - 1]}"


def _make(folder):
    check_files_root()
    try:
        folder.mkdir(parents=True, exist_ok=True)
    except OSError as error:
        raise ProviderFolderError(f"Could not create {folder}: {error.strerror or error}. "
                                  f"Nothing was saved elsewhere.") from error
    return folder


def provider_date_path(provider, day):
    """Z:\\1. Reports\\2026\\12.December\\mrobo\\7-12-2026 for provider "mrobo" and 7 Dec 2026
    (not created)."""
    name = PROVIDER_FOLDERS[provider.lower()]
    return month_folder(day) / name / f"{day.day}-{day.month}-{day.year}"


def provider_date_folder(provider, day):
    """provider_date_path, created if missing (stops with a clear error if Z: is unusable)."""
    return _make(provider_date_path(provider, day))


def api_folder(day):
    """Z:\\1. Reports\\2026\\12.December\\API for the API workbook of any December 2026 day.
    Created if missing."""
    return _make(month_folder(day) / "API")


def free_name(path):
    """path, or path_2, path_3 ... if a file with that name is already there."""
    path = Path(path)
    if not path.exists():
        return path
    number = 2
    while True:
        candidate = path.with_name(f"{path.stem}_{number}{path.suffix}")
        if not candidate.exists():
            return candidate
        number += 1


def keep_copy(source, provider, day, file_name):
    """Copy a downloaded file into its provider/date folder under a descriptive name.
    A re-run for the same ID and date replaces the earlier copy; if that file is open
    (locked), the new one is saved next to it as <name>_2."""
    destination = provider_date_folder(provider, day) / file_name
    try:
        shutil.copy2(str(source), str(destination))
    except PermissionError:
        destination = free_name(destination)
        shutil.copy2(str(source), str(destination))
    print("Saved to Z:", destination)
    return destination
