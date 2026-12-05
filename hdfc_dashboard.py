from datetime import date, time as datetime_time, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from subprocess import run, TimeoutExpired
from tempfile import TemporaryDirectory
from threading import Lock
from urllib.parse import parse_qs, urlsplit
from zipfile import BadZipFile, ZipFile
from io import BytesIO
from xml.etree import ElementTree
import json

from hdfc_demo import COLUMNS, export, prepare
from payment_overlay import NoPaymentDetails, bank_today_payload, payment_overlay

BASE = Path(__file__).resolve().parent
REFERENCE = Path(r'C:\Users\ASUS\OneDrive\Desktop\reference\Daily stock report New  16-11-2026_ 6 PM.xlsm')
REFERENCE_25 = REFERENCE.with_name('Daily stock report New 25-11-2026_12 AM.xlsm')
REFERENCE_30 = Path.home() / 'OneDrive/Desktop/oct/Daily stock report New 30-11-2026_final pm.xlsm'
MAX_BYTES = 25 * 1024 * 1024
BANK_TODAY_MAX_BYTES = 75 * 1024 * 1024
EXCEL_JOB = Lock()

def reference_for_day(day):
    configured = BASE / 'private-references' / f'{day.isoformat()}.xlsm'
    if configured.is_file():
        return configured
    if day >= date(2026, 11, 30) and REFERENCE_30.is_file():
        return REFERENCE_30
    if day == date(2026, 11, 25) and REFERENCE_25.is_file():
        return REFERENCE_25
    return REFERENCE


def generate_main_report(day, uploads, *, raw_bank_only=False, cutoff_time=None):
    if raw_bank_only and day == date(2026, 12, 1) and 'previous_report' not in uploads and REFERENCE_30.is_file():
        uploads = {**uploads, 'previous_report': REFERENCE_30.read_bytes()}
    bf_updates = None
    if raw_bank_only or 'previous_report' in uploads:
        from bf_balance import bf_balances
        # The 10 AM report carries forward the prior calendar day's closing
        # report. Later cutoffs carry forward the previous report for this
        # same business date (for example, 4 PM into 6 PM).
        previous_report_date = (
            day - timedelta(days=1)
            if cutoff_time in (None, datetime_time(10, 0))
            else day
        )
        bf_updates = bf_balances(
            day, uploads, include_tracker=not raw_bank_only,
            previous_report_date=previous_report_date,
        )
    reference = reference_for_day(day)
    if raw_bank_only and reference == REFERENCE and day != date(2026, 11, 16) and REFERENCE_25.is_file():
        reference = REFERENCE_25
    if not EXCEL_JOB.acquire(blocking=False):
        raise ValueError('Excel is already generating a Main Report. Try again when it finishes.')
    try:
        with TemporaryDirectory(prefix='rupeebiz-main-') as folder:
            # Prefer the uploaded previous-cutoff workbook as the template.
            # This keeps the report tied to the user's actual 4 PM/previous
            # report and avoids depending on an old machine-specific path.
            if 'previous_report' in uploads:
                reference_bytes = uploads['previous_report']
                extension = '.xlsx'
                try:
                    with ZipFile(BytesIO(reference_bytes)) as archive:
                        content_types = archive.read('[Content_Types].xml')
                    if b'macroEnabled' in content_types:
                        extension = '.xlsm'
                except (BadZipFile, KeyError):
                    raise ValueError('The previous report is not a readable Excel workbook.') from None
                reference = Path(folder) / ('previous_report' + extension)
                reference.write_bytes(reference_bytes)
            if not reference.is_file():
                raise ValueError(
                    'The Daily Stock Report reference workbook is unavailable. '
                    'Upload the last completed report for this cutoff.'
                )
            paths = {}
            for slot, data in uploads.items():
                if slot == 'previous_report':
                    continue
                if slot == 'payments' and data.startswith(bytes.fromhex('D0 CF 11 E0 A1 B1 1A E1')):
                    path = Path(folder) / 'statement.xls'
                    path.write_bytes(data)
                    paths[slot] = path
                    continue
                if not data.startswith(b'PK\x03\x04'):
                    raise ValueError('Use .xlsx for provider inputs and .xls or .xlsx for bank inputs.')
                try:
                    with ZipFile(BytesIO(data)) as archive:
                        parts = {name.lower() for name in archive.namelist()}
                except BadZipFile:
                    raise ValueError('One of the uploaded workbooks is damaged.') from None
                if slot != 'payments' and any('vbaproject' in name or name.startswith(('xl/querytables/', 'xl/macrosheets/'))
                       or name == 'xl/connections.xml' for name in parts):
                    raise ValueError('Use provider workbooks without macros or live data connections.')
                path = Path(folder) / (slot + '.xlsx')
                path.write_bytes(data)
                paths[slot] = path
            output = Path(folder) / 'Main Report.xlsx'
            payment_args = []
            provisional = False
            updated_parties = 0
            bank_review_rows = None
            if 'payments' in paths:
                payment_path = paths['payments']
                updates = None
                bank_today = bank_today_payload(payment_path, day) if payment_path.suffix == '.xlsx' else None
                if bank_today is not None:
                    payload = Path(folder) / 'bank_today.json'
                    payload.write_text(json.dumps(bank_today, default=str, allow_nan=False), encoding='utf-8')
                    payment_args = ['-BankTodayData', str(payload)]
                if bank_today is None and payment_path.suffix == '.xlsx' and not raw_bank_only:
                    try:
                        updates, provisional = payment_overlay(payment_path, day)
                    except NoPaymentDetails:
                        pass
                if bank_today is None and updates is None:
                    payments, review, _, _ = prepare(payment_path, reference, day)
                    updates = [{'Party': name, 'HDFC': str(amount)}
                               for name, _, amount, _, _, count in payments if count]
                    if not updates:
                        raise ValueError('No HDFC statement rows matched a vendor in the Daily Stock reference for this date.')
                    provisional = True
                    bank_review_rows = len(review)
                if updates is not None:
                    updated_parties = len(updates)
                    payment_data = Path(folder) / 'payments.json'
                    payment_data.write_text(json.dumps(updates), encoding='utf-8')
                    payment_args = ['-PaymentOverlay', str(payment_data)]
                    if raw_bank_only:
                        payment_args.append('-AllowPartialBankPreview')
            if bf_updates is not None:
                payload = Path(folder) / 'bf_balances.json'
                payload.write_text(json.dumps(bf_updates), encoding='utf-8')
                payment_args += ['-BfBalances', str(payload)]
            try:
                result = run([
                    'powershell.exe', '-NoProfile', '-NonInteractive', '-File',
                    str(BASE / 'generate_main_report.ps1'), '-Reference', str(reference),
                    '-Mrobo', str(paths['mrobo']), '-RealRobo', str(paths['realrobo']),
                    '-Output', str(output), '-BusinessDate', day.isoformat(),
                    *(['-LeaveManualFieldsBlank'] if raw_bank_only else []), *payment_args,
                ], capture_output=True, text=True, errors='replace', timeout=420)
            except TimeoutExpired:
                raise ValueError('Excel did not finish generating the Main Report. Close other Excel workbooks and retry.') from None
            if result.returncode or not output.is_file():
                validation = next((line.removeprefix('REPORT_INPUT: ')
                                   for line in result.stdout.splitlines()
                                   if line.startswith('REPORT_INPUT: ')), None)
                if validation:
                    raise ValueError(validation)
                detail = (result.stderr or result.stdout or '').strip()
                detail = detail[-3000:] if detail else 'No details were returned by Excel.'
                raise ValueError(f'Excel could not generate the Main Report. {detail}')
            provider_only = 'MAIN_REPORT_PROVIDER_ONLY' in result.stdout.splitlines()
            partial = 'MAIN_REPORT_PARTIAL_BANK' in result.stdout.splitlines()
            with ZipFile(output) as archive:
                manifest = ElementTree.fromstring(archive.read('xl/workbook.xml'))
                sheets = manifest.findall('{*}sheets/{*}sheet')
                if [sheet.get('name') for sheet in sheets] != ['Main Report']:
                    raise ValueError('Excel did not produce a standalone Main Report.')
            content = output.read_bytes()
    finally:
        EXCEL_JOB.release()
    suffix = (' - partial bank preview' if partial else ' - provider only' if provider_only
              else ' - bank preview' if provisional else '')
    return content, {
        'Content-Disposition': f'attachment; filename="Main Report {day}{suffix}.xlsx"',
        'X-Report-Scope': ('partial-bank-preview' if partial else 'provider-only' if provider_only
                           else 'bank-preview' if provisional else 'full'),
        'X-Updated-Parties': str(updated_parties),
        **({'X-Bank-Review-Rows': str(bank_review_rows)} if bank_review_rows is not None else {}),
    }


class Dashboard(BaseHTTPRequestHandler):
    def log_message(self, *_):
        pass

    def reply(self, status, content, kind, headers=None):
        self.send_response(status)
        self.send_header('Content-Type', kind)
        self.send_header('Content-Length', str(len(content)))
        self.send_header('Cache-Control', 'no-store')
        self.send_header('X-Content-Type-Options', 'nosniff')
        for key, value in (headers or {}).items():
            self.send_header(key, value)
        self.end_headers()
        self.wfile.write(content)

    def do_GET(self):
        if self.path == '/':
            self.reply(200, (BASE / 'hdfc_dashboard.html').read_bytes(), 'text/html; charset=utf-8')
        else:
            self.send_error(404)

    def do_POST(self):
        url = urlsplit(self.path)
        if url.path not in ('/generate', '/providers'):
            self.send_error(404)
            return
        host = self.headers.get('Host')
        port = self.server.server_port
        if host not in (f'127.0.0.1:{port}', f'localhost:{port}') or self.headers.get('Origin') != f'http://{host}':
            self.send_error(403)
            return
        try:
            fields = parse_qs(url.query)
            day = date.fromisoformat(fields['date'][0])
            length = int(self.headers.get('Content-Length', '0'))
            if url.path == '/providers':
                self.generate_providers(fields, day, length)
                return
            suffix = fields['format'][0]
            if suffix not in ('.xls', '.xlsx') or not 0 < length <= MAX_BYTES:
                raise ValueError('Choose an Excel statement under 25 MB.')
            raw = self.rfile.read(length)
            if len(raw) != length:
                raise ValueError('The upload was incomplete.')
            reference = reference_for_day(day)
            if not reference.is_file():
                raise ValueError('The Daily Stock Report reference workbook is unavailable.')
            with TemporaryDirectory(prefix='rupeebiz-hdfc-') as folder:
                statement = Path(folder) / ('statement' + suffix)
                statement.write_bytes(raw)
                records, review, statuses, differences = prepare(
                    statement, reference, day, BASE / 'hdfc_demo.sqlite3')
                output = Path(folder) / 'Payment Details.xlsx'
                export(output, records, review, range(len(COLUMNS)), day)
                result = output.read_bytes()
            self.reply(200, result, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', {
                'Content-Disposition': f'attachment; filename="Payment Details {day}.xlsx"',
                'X-Matched': str(statuses['Matched']), 'X-Review': str(len(review)),
                'X-Differences': str(differences),
            })
        except Exception as exc:
            fallback = ('Could not read the provider files. Check that both Today files are Excel workbooks.'
                        if url.path == '/providers' else
                        'Could not read the statement or reference workbook. Check that both files are available and closed in Excel.')
            message = str(exc) if type(exc) is ValueError else fallback
            self.reply(400, json.dumps({'error': message}).encode(), 'application/json')

    def generate_providers(self, fields, day, length):
        slots = ('mrobo', 'realrobo')
        bank_size = int(fields.get('payments', ['0'])[0])
        if bank_size:
            slots += ('payments',)
        sizes = [int(fields.get(slot, ['0'])[0]) for slot in slots]
        if sum(sizes) != length or not all(0 < size <= MAX_BYTES for size in sizes):
            raise ValueError('Choose two provider workbooks and, if needed, one Payment Details workbook. Each file must be no larger than 25 MB.')
        uploads = {slot: self.rfile.read(size) for slot, size in zip(slots, sizes)}
        if any(len(uploads[slot]) != size for slot, size in zip(slots, sizes)):
            raise ValueError('One of the provider uploads was incomplete.')
        content, headers = generate_main_report(day, uploads)
        self.reply(200, content, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', headers)


if __name__ == '__main__':
    with ThreadingHTTPServer(('127.0.0.1', 8765), Dashboard) as server:
        print('RupeeBiz dashboard: http://127.0.0.1:8765', flush=True)
        server.serve_forever()
