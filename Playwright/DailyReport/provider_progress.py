import csv
import os
import tempfile
from pathlib import Path


PROGRESS_FIELDS = ("account", "status", "rows", "filename", "error", "details")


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
            "account": result.get("account", ""),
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
