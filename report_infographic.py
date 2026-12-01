from math import isfinite

from purchase_tracker import worksheets


def number(value):
    return value if type(value) in (int, float) and isfinite(value) else None


def chart(title, rows, unit, limit=8):
    points = sorted(rows, key=lambda item: abs(item["value"]), reverse=True)[:limit]
    return {"title": title, "unit": unit, "points": points}


def infographic(file):
    sheets = worksheets(file, max_col=247)
    try:
        rows = next(sheets)
        _, first = next(rows)
        _, second = next(rows)
        if str(first[0]).strip().casefold() == "purchase tracker input review":
            points = [
                {"label": str(row[0]), "value": row[1], "detail": str(row[2] or "")}
                for i, row in rows if 3 <= i <= 8 and len(row) >= 3 and number(row[1]) is not None
            ]
            return {
                "title": "Daily source coverage",
                "note": f"Business date {first[1]}. Provider counts are detail rows. Bank counts are debit rows.",
                "charts": [chart("Rows by source", points, "rows")],
            }
        total = next((i for i, x in enumerate(first) if str(x).strip().casefold() == "total"), None)
        total_headers = {str(value).strip().casefold() for value in second[total:total + 7]} if total is not None else set()
        if {"payment", "received", "cl diff"} <= total_headers:
            fields = {"payment": "Monthly payments", "received": "Monthly receipts", "cl diff": "Closing differences"}
            indexes = {name: i for i, value in enumerate(second[total:total + 7], total)
                       if (name := str(value).strip().casefold()) in fields}
            groups = {name: [] for name in indexes}
            for _, row in rows:
                if len(row) < 4 or str(row[3]).strip().casefold() not in {"active", "inactive"} or not row[2]:
                    continue
                for name, i in indexes.items():
                    value = number(row[i]) if i < len(row) else None
                    if value:
                        groups[name].append({"label": str(row[2]), "value": value})
            return {
                "title": "Monthly Purchase Tracker",
                "note": "Top account rows by amount. Values come from the workbook’s saved Total block.",
                "charts": [chart(fields[name], points, "INR") for name, points in groups.items() if points],
            }
        fields = {"todays sale": "Today’s sales", "today amount paid": "Today’s payments",
                  "receivable": "Receivables"}
        for i, row in rows:
            if i > 12:
                break
            headers = [str(value).strip().casefold() for value in row]
            if "particular" not in headers or "todays sale" not in headers:
                continue
            label = headers.index("particular")
            indexes = {name: headers.index(name) for name in fields if name in headers}
            groups = {name: [] for name in indexes}
            for _, record in rows:
                if len(record) <= label or not record[label] or str(record[label]).strip().casefold() in {"total", "grand total", "particular"}:
                    continue
                for name, index in indexes.items():
                    value = number(record[index]) if index < len(record) else None
                    if value:
                        groups[name].append({"label": str(record[label]), "value": value})
            return {
                "title": "Daily Stock Report",
                "note": "Top account rows by amount from the saved Main Report.",
                "charts": [chart(fields[name], points, "INR") for name, points in groups.items() if points],
            }
        return None
    except StopIteration:
        return None
    finally:
        sheets.close()
