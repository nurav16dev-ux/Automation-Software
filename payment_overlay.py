from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
import re

from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries
from itertools import chain

from hdfc_demo import parse_rows

BANKS = {'icicipayment': 'ICICI', 'hdfcpayment': 'HDFC', 'idfc': 'IDFC', 'idfcpayment': 'IDFC'}


class NoPaymentDetails(ValueError):
    pass


BANK_TODAY_RANGES = ('I18:GE19', 'HD18:NZ19', 'GG22:GK214', 'GM20:GP214')


def bank_today_payload(path, day):
    """Read the saved Bank_today lookup tables without opening the upload in Excel."""
    book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        named = 'Bank_today' in book.sheetnames
        sheet = book['Bank_today'] if named else book.worksheets[0]
        rows = sheet.iter_rows(min_row=21, max_row=5000, max_col=8, values_only=True)
        labels = list(next(rows, ()))
        if len(labels) != 8 or header(labels[7]) != 'repeatvendor':
            if named:
                raise ValueError('Bank_today must have its original headers and lookup tables. Export the complete sheet.')
            return None
        labels[0] = 'Date'
        dates = {item[1] for item in parse_rows(chain([labels], rows), None)}
        if dates != {day}:
            raise ValueError('Bank_today must contain statement records for the selected business date only.')
        source = list(sheet.iter_rows(min_row=18, max_row=214, max_col=390))
        blocks = {}
        for area in BANK_TODAY_RANGES:
            left, top, right, bottom = range_boundaries(area)
            values = []
            for row in source[top - 18:bottom - 17]:
                record = []
                for cell in row[left - 1:right]:
                    value = cell.value
                    if cell.data_type == 'e':
                        if value != '#N/A':
                            raise ValueError(f'Bank_today contains a saved Excel error other than #N/A in {area}.')
                        value = {'error': 'NA'}
                    record.append(value)
                values.append(record)
            if not any(type(value) in (int, float) for row in values for value in row):
                raise ValueError(f'Bank_today is missing calculated values in {area}. Recalculate and save the complete sheet in Excel.')
            blocks[area] = values
        return blocks
    finally:
        book.close()


def header(value):
    return re.sub(r'[^a-z0-9]', '', str(value).casefold())


def business_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    try:
        return date.fromisoformat(str(value).strip())
    except ValueError:
        return None


def payment_overlay(path: Path, day: date):
    book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        if 'Payment Details' not in book.sheetnames:
            raise NoPaymentDetails('The bank workbook must contain a Payment Details sheet.')
        metadata = {}
        if 'About' in book.sheetnames:
            metadata = {header(row[0]): row[1] for row in book['About'].iter_rows(
                max_row=30, max_col=2, values_only=True) if row[0] is not None and row[1] is not None}
        if 'businessdate' in metadata and business_date(metadata['businessdate']) != day:
            raise ValueError('Bank Payment Details belongs to a different business date.')
        provisional = str(metadata.get('scope', '')).casefold() == 'hdfc demo'
        rows = enumerate(book['Payment Details'].values, 1)
        for line, row in rows:
            columns = [header(value) for value in row]
            bank_columns = [(i, BANKS[name]) for i, name in enumerate(columns) if name in BANKS]
            if 'partyname' in columns and bank_columns:
                break
            if line >= 30:
                raise ValueError('Payment Details must include Party Name and at least one bank payment column.')
        else:
            raise ValueError('Payment Details must include Party Name and at least one bank payment column.')
        if len({bank for _, bank in bank_columns}) != len(bank_columns):
            raise ValueError('The Payment Details file contains repeated bank columns.')
        party_column = columns.index('partyname')
        count_column = columns.index('hdfctransactions') if 'hdfctransactions' in columns else None
        date_column = columns.index('businessdate') if 'businessdate' in columns else None
        seen = set()
        result = []
        for line, row in rows:
            party = str(row[party_column] or '').strip()
            if not party or party.casefold() in ('total', 'grand total'):
                continue
            if provisional and count_column is not None and not row[count_column]:
                continue
            if date_column is not None and business_date(row[date_column]) != day:
                raise ValueError(f'Payment Details row {line} has a missing or different business date.')
            values = {}
            for i, bank in bank_columns:
                value = row[i]
                if value is None or isinstance(value,str) and not value.strip():
                    continue
                try:
                    amount = Decimal(str(value).replace(',', '').strip())
                    if not amount.is_finite():
                        raise InvalidOperation
                except InvalidOperation:
                    raise ValueError(f'Payment Details row {line} contains a nonnumeric {bank} amount.') from None
                values[bank] = str(amount)
            if not values:
                continue
            key = party.casefold()
            if key in seen:
                raise ValueError(f'Payment Details repeats a party on row {line}. Consolidate it before generating the report.')
            seen.add(key)
            result.append({'Party': party, **values})
        if not result:
            raise ValueError('No bank payment amounts were found to apply to the Main Report.')
        return result, provisional
    finally:
        book.close()
