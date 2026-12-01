import json
import os
import shutil
import subprocess
from pathlib import Path
from threading import Lock

from openpyxl.utils.datetime import to_excel

from purchase_tracker import BANK_HEADERS, amount, provider_records, statement_date, worksheets


BASE = Path(__file__).resolve().parent
MONTH_LOCK = Lock()
REFERENCES = {
    "2026-10": Path.home() / "OneDrive/Desktop/reference/31_October_Updated_Automised_Purchase_Tracker.xlsb",
    "2026-11": Path.home() / "Downloads/29_November_Updated_Automised_Purchase_Trackerxlsx.xlsx",
}
BANK_FIELDS = {
    "ICICI": ("no.", "transaction id", "value date", "txn posted date", "chequeno.", "description",
              "cr/dr", "transaction amount(inr)", "available balance(inr)"),
    "HDFC": ("date", "description", "reference no", "value date", "withdrawal amt.", "deposit amt.", "closing balance"),
    "IDFC": ("transaction date", "value date", "particulars", "cheque no.", "debit", "credit", "balance"),
}


def _date_value(value):
    parsed = statement_date(value)
    return to_excel(parsed) if parsed is not None else None


def _bank_rows(source, file, day):
    icici = source.startswith("ICICI")
    columns = BANK_FIELDS["ICICI" if icici else source]
    output = []
    keys = set()
    sheets = worksheets(file, max_col=10)
    try:
        for rows in sheets:
            for number, row in rows:
                if number > 50:
                    break
                labels = {str(cell or "").strip().casefold(): index for index, cell in enumerate(row)}
                if "decription" in labels:
                    labels.setdefault("description", labels["decription"])
                if not all(field in labels for field in BANK_HEADERS[source]):
                    continue
                indexes = [labels.get(field) for field in columns]
                date_index = indexes[2 if icici else 0]
                for n, record in rows:
                    values = tuple(record) + (None,) * max(0, 10 - len(record))
                    if statement_date(values[date_index]) != day:
                        continue
                    data = [values[index] if index is not None else None for index in indexes]
                    dates = (2, 3) if icici else (0, 3) if source == "HDFC" else (0, 1)
                    numbers = (7, 8) if icici else (4, 5, 6)
                    party = str(values[9 if icici else 7] or "").strip()
                    for col in dates:
                        data[col] = _date_value(data[col])
                    for col in numbers:
                        data[col] = float(amount(data[col])) if data[col] not in (None, "", "-") else None
                    if icici:
                        direction = str(data[6] or "").strip().casefold()
                        if direction in {"dr", "debit", "d"}:
                            data[6] = "DR"
                        elif direction in {"cr", "credit", "c"}:
                            data[6] = "CR"
                        else:
                            raise ValueError(f"{source} row {n} has an invalid debit/credit indicator.")
                        if data[6] == "DR" and data[1]:
                            keys.add((str(data[1]).strip(), data[7]))
                    output.append([*data, party or None])
                return output, keys
        raise ValueError(f"{source} is missing its statement headers.")
    finally:
        sheets.close()


def monthly_tracker(day, mrobo, realrobo, banks, folder):
    month = day.isoformat()[:7]
    store = Path(os.environ.get("LOCALAPPDATA", BASE)) / "RupeeBizHub" / "PurchaseTracker"
    reference = next(
        (p for p in (BASE / "private-references" / f"Purchase Tracker {month}.xlsx",
                     BASE / "private-references" / f"Purchase Tracker {month}.xlsb",
                     REFERENCES.get(month)) if p and p.is_file()),
        None,
    )
    if reference is None:
        raise ValueError(f"No local Purchase Tracker reference is configured for {month}.")
    inputs = {}
    for source, records, col in zip(("Mrobo", "RealRobo"), provider_records(mrobo, realrobo), (6, 0)):
        inputs[source] = []
        for record in records:
            if statement_date(record[col]) != day:
                continue
            values = [value or None for value in record]
            values[col] = to_excel(day)
            for i in range(7, len(values)):
                if values[i] is not None:
                    values[i] = float(amount(values[i]))
            inputs[source].append(values)
        if not inputs[source]:
            raise ValueError(f"{source} has no provider records dated {day}.")
    icici_keys = []
    for source, upload in banks.items():
        inputs[source], keys = _bank_rows(source, upload, day)
        if source.startswith("ICICI"):
            icici_keys.append(keys)
    if len(icici_keys) == 2 and icici_keys[0] & icici_keys[1]:
        raise ValueError("The ICICI exports share debit references for this date. Resolve the overlapping records before updating the Tracker.")

    payload = folder / "inputs.json"
    payload.write_text(json.dumps(inputs, default=str, allow_nan=False), encoding="utf-8")
    output = folder / f"Purchase Tracker {month} - updated {day}{reference.suffix}"
    saved = store / f"{month}{reference.suffix}"
    with MONTH_LOCK:
        store.mkdir(parents=True, exist_ok=True)
        process = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
             "-File", str(BASE / "generate_purchase_month.ps1"),
             "-TemplatePath", str(saved if saved.is_file() else reference),
             "-InputPath", str(payload), "-OutputPath", str(output), "-BusinessDay", str(int(to_excel(day)))],
            capture_output=True, text=True, timeout=720, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        if process.returncode != 0 or not output.is_file():
            reasons = [line.removeprefix("TRACKER:").strip() for line in process.stdout.splitlines()
                       if line.startswith("TRACKER:")]
            raise ValueError(reasons[-1] if reasons else "Excel could not update the monthly Purchase Tracker.")
        pending = store / f"{month}.pending{reference.suffix}"
        try:
            shutil.copyfile(output, pending)
            os.replace(pending, saved)
        finally:
            pending.unlink(missing_ok=True)
    return output
