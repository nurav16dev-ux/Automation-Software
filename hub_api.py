from datetime import date
from pathlib import Path
import shutil
from tempfile import mkdtemp
import os
import sys

BASE = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE / "hub_deps"))

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, JSONResponse, Response
from starlette.middleware.trustedhost import TrustedHostMiddleware
from starlette.background import BackgroundTask

from hdfc_dashboard import BANK_TODAY_MAX_BYTES, MAX_BYTES, generate_main_report
from stock_upload_formats import EXCEL_EXTENSIONS, stock_workbook_bytes
from purchase_tracker import UPLOAD_EXTENSIONS, daily_input_review, provider_inputs
from purchase_month import monthly_tracker
from report_infographic import infographic

app = FastAPI(title="RupeeBiz Central Data Hub", docs_url=None, redoc_url=None)
app.add_middleware(TrustedHostMiddleware, allowed_hosts=["127.0.0.1", "localhost"])
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
BANK_LIMIT = 75 * 1024 * 1024
PURCHASE_REVIEW = "/api/reports/purchase-tracker/daily-review"
PURCHASE_MONTH = "/api/reports/purchase-tracker/monthly"
REPORT_INFOGRAPHIC = "/api/reports/infographic"
INFOGRAPHIC_LIMIT = 256 * 1024 * 1024
DEFAULT_FRONTEND = BASE if (BASE / "index.html").is_file() else BASE / "RupeeBiz Hub Frontend"
FRONTEND = Path(os.environ.get("RUPEEBIZ_FRONTEND", DEFAULT_FRONTEND))


@app.middleware("http")
async def local_upload_guard(request: Request, call_next):
    if request.method == "POST":
        if request.headers.get("origin") != f"{request.url.scheme}://{request.headers.get('host')}":
            return JSONResponse({"detail": "Open the Hub from the local server before uploading."}, status_code=403)
        size = request.headers.get("content-length", "")
        is_review = request.url.path in {PURCHASE_REVIEW, PURCHASE_MONTH}
        limit = 2 * MAX_BYTES + 4 * BANK_LIMIT if is_review else 3 * MAX_BYTES
        if request.url.path == REPORT_INFOGRAPHIC:
            limit = INFOGRAPHIC_LIMIT
        if request.url.path == "/api/reports/daily-stock":
            limit = 2 * MAX_BYTES + 2 * BANK_TODAY_MAX_BYTES
        if not size.isdigit() or int(size) > limit + 64 * 1024:
            detail = "Choose provider files up to 25 MB and bank files up to 75 MB each." if is_review else "Choose files no larger than 25 MB each."
            if request.url.path == REPORT_INFOGRAPHIC:
                detail = "This workbook exceeds the 256 MB infographic preview limit."
            if request.url.path == "/api/reports/daily-stock":
                detail = "Choose provider files up to 25 MB and bank and previous-day workbooks up to 75 MB each."
            return JSONResponse({"detail": detail}, status_code=413)
    return await call_next(request)


@app.post("/api/reports/daily-stock")
def daily_stock(
    business_date: date = Form(...),
    mrobo: UploadFile = File(...),
    realrobo: UploadFile = File(...),
    payments: UploadFile = File(...),
    previous_report: UploadFile | None = File(None),
):
    uploads = {}
    for key, file in (("mrobo", mrobo), ("realrobo", realrobo), ("payments", payments),
                      ("previous_report", previous_report)):
        if file is None:
            continue
        if Path(file.filename or "").suffix.lower() not in EXCEL_EXTENSIONS:
            raise HTTPException(400, "Choose an Excel workbook or template: .xls, .xlsx, .xlsm, .xlsb, .xlt, .xltx, or .xltm.")
        limit = BANK_TODAY_MAX_BYTES if key in {"payments", "previous_report"} else MAX_BYTES
        content = file.file.read(limit + 1)
        if not content or len(content) > limit:
            raise HTTPException(400, f"The {key} workbook must be nonempty and at most {limit // (1024 * 1024)} MB.")
        uploads[key] = content
    try:
        uploads = {key: stock_workbook_bytes(content, key) for key, content in uploads.items()}
        workbook, headers = generate_main_report(business_date, uploads, raw_bank_only=True)
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from None
    except Exception:
        raise HTTPException(500, "Could not generate the Main Report. Check that the three workbooks are readable.") from None
    return Response(workbook, media_type=XLSX, headers={**headers, "Cache-Control": "no-store"})


@app.post("/api/reports/purchase-tracker/provider-inputs")
def purchase_provider_inputs(mrobo: UploadFile = File(...), realrobo: UploadFile = File(...)):
    uploads = []
    for file, label in ((mrobo, "MROBO"), (realrobo, "RealROBO")):
        if Path(file.filename or "").suffix.lower() not in UPLOAD_EXTENSIONS:
            raise HTTPException(400, f"Choose a {label} Excel workbook or CSV export.")
        content = file.file.read(MAX_BYTES + 1)
        if not content or len(content) > MAX_BYTES:
            raise HTTPException(400, f"The {label} file must be nonempty and no larger than 25 MB.")
        uploads.append(content)
    try:
        workbook = provider_inputs(*uploads)
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from None
    except Exception:
        raise HTTPException(400, "Could not read both Statistics reports as Excel or CSV.") from None
    return Response(workbook, media_type=XLSX, headers={"Cache-Control": "no-store"})


@app.post(PURCHASE_REVIEW)
@app.post(PURCHASE_MONTH)
def purchase_daily_review(
    request: Request,
    business_date: date = Form(...),
    mrobo: UploadFile = File(...),
    realrobo: UploadFile = File(...),
    icici: UploadFile = File(...),
    icici_second: UploadFile = File(...),
    hdfc: UploadFile = File(...),
    idfc: UploadFile = File(...),
):
    banks = {"ICICI": icici, "ICICI (2)": icici_second, "HDFC": hdfc, "IDFC": idfc}
    for label, file, limit in (
        ("MROBO", mrobo, MAX_BYTES),
        ("RealROBO", realrobo, MAX_BYTES),
        *((label, file, BANK_LIMIT) for label, file in banks.items()),
    ):
        if Path(file.filename or "").suffix.lower() not in UPLOAD_EXTENSIONS:
            raise HTTPException(400, f"Choose a {label} Excel workbook or CSV export.")
        file.file.seek(0, os.SEEK_END)
        size = file.file.tell()
        file.file.seek(0)
        if not 0 < size <= limit:
            raise HTTPException(400, f"{label} must be nonempty and no larger than {limit // (1024 * 1024)} MB.")
    try:
        if request.url.path == PURCHASE_MONTH:
            folder = Path(mkdtemp(prefix="rupeebiz-purchase-"))
            try:
                output = monthly_tracker(
                    business_date, mrobo.file.read(), realrobo.file.read(),
                    {label: file.file for label, file in banks.items()}, folder,
                )
            except Exception:
                shutil.rmtree(folder, ignore_errors=True)
                raise
            media = "application/vnd.ms-excel.sheet.binary.macroEnabled.12" if output.suffix == ".xlsb" else XLSX
            return FileResponse(output, filename=output.name, media_type=media, headers={"Cache-Control": "no-store"},
                                background=BackgroundTask(shutil.rmtree, folder, ignore_errors=True))
        workbook = daily_input_review(
            business_date, mrobo.file.read(), realrobo.file.read(),
            {label: file.file for label, file in banks.items()},
        )
    except ValueError as exc:
        raise HTTPException(400, str(exc)) from None
    except Exception:
        detail = ("Unable to create the monthly workbook. Check that Excel can open the local Tracker template."
                  if request.url.path == PURCHASE_MONTH else
                  "Could not read the worksheets. Check that each upload is a readable Excel or CSV file.")
        raise HTTPException(400, detail) from None
    return Response(workbook, media_type=XLSX, headers={"Cache-Control": "no-store"})


@app.post(REPORT_INFOGRAPHIC)
def generated_report_infographic(workbook: UploadFile = File(...)):
    if Path(workbook.filename or "").suffix.lower() not in {".xls", ".xlsx", ".xlsm", ".xlsb"}:
        raise HTTPException(400, "Choose a readable Excel workbook.")
    try:
        result = infographic(workbook.file)
    except Exception:
        raise HTTPException(400, "The Hub could not read this workbook for an infographic.") from None
    return JSONResponse(result, headers={"Cache-Control": "no-store"})


@app.get("/")
def index():
    return FileResponse(FRONTEND / "index.html", headers={"Cache-Control": "no-store"})


@app.get("/{asset}")
def frontend_asset(asset: str):
    if asset not in {"index.html", "script.js", "style.css", "rupeebiz-mark.png"}:
        raise HTTPException(404)
    return FileResponse(FRONTEND / asset, headers={"Cache-Control": "no-store"})


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="127.0.0.1", port=8770, access_log=False)
