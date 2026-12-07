import csv
import os
import re
import sys
import tempfile
from pathlib import Path


PROGRESS_FIELDS = ("account", "status", "rows", "filename", "error", "details")


# .env username prefix for each bot folder (Account_NN -> <PREFIX>_NN_USERNAME).
ACCOUNT_ENV_PREFIXES = {"mrobo": "MROBOTICS", "realrobo": "ACCOUNT"}


def account_label(result):
    """Show the account's username instead of the slot name (Account_01).
    Falls back to the slot name when no username is known."""
    for field in ("username", "id_name"):
        value = str(result.get(field) or "").strip()
        if value:
            return value
    name = str(result.get("account") or "")
    match = re.fullmatch(r"Account_(\d+)", name)
    if match:
        prefix = os.environ.get("RUPEEBIZ_ACCOUNT_ENV_PREFIX") or ACCOUNT_ENV_PREFIXES.get(
            Path(sys.argv[0] or "").resolve().parent.name.lower(), "")
        if prefix:
            username = (os.environ.get(f"{prefix}_{match.group(1)}_USERNAME") or "").strip()
            if username:
                return username
    return name


def save_provider_progress(results):
    progress_path = os.environ.get("RUPEEBIZ_PROGRESS_FILE")
    if not progress_path:
        return

    path = Path(progress_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    records = []
    for result in results:
        file_path = result.get("file_path") or ""
        filename = (
            result.get("filename")
            or result.get("downloaded_file")
            or (Path(file_path).name if file_path else "")
        )
        if "operators_completed" in result:
            details = "Completed: " + (result.get("operators_completed") or "None")
        elif "operators_attempted" in result or "operators_clicked" in result:
            attempted = result.get("operators_attempted") or "None"
            clicked = result.get("operators_clicked") or "None"
            details = f"Attempted: {attempted}; Clicked: {clicked}"
        else:
            details = result.get("details", "")
        records.append({
            "account": account_label(result),
            "status": result.get("status", ""),
            "rows": result.get("rows", ""),
            "filename": filename,
            "error": result.get("error", ""),
            "details": details,
        })

    temporary_path = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w",
            newline="",
            encoding="utf-8-sig",
            dir=path.parent,
            prefix=path.name + ".",
            suffix=".tmp",
            delete=False,
        ) as progress_file:
            temporary_path = Path(progress_file.name)
            writer = csv.DictWriter(progress_file, fieldnames=PROGRESS_FIELDS)
            writer.writeheader()
            writer.writerows(records)
        os.replace(temporary_path, path)
    finally:
        if temporary_path and temporary_path.exists():
            temporary_path.unlink()
