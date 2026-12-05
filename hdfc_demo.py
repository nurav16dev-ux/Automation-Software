from collections import Counter, defaultdict
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from hashlib import sha256
import json
import re
import sqlite3
import sys

sys.path.insert(0, str(Path(__file__).resolve().parent / 'demo_deps'))
import xlrd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

COLUMNS = ('Party Name', 'ICICI Payment', 'HDFC Payment', 'IDFC',
           'Total Payment Today', 'HDFC Transactions')


def read_statement(path):
    if Path(path).suffix.lower() == '.xls':
        book = xlrd.open_workbook(str(path))
        sheet = book.sheet_by_index(0)
        rows = (sheet.row_values(i) for i in range(sheet.nrows))
        epoch = book.datemode
    else:
        book = load_workbook(path, read_only=True, data_only=True)
        rows = book.worksheets[0].values
        epoch = None
    try:
        yield from parse_rows(rows, epoch)
    finally:
        if epoch is None:
            book.close()


def parse_rows(rows, epoch):
    columns = None
    date_names = ('date', 'valuedt', 'valuedate', 'transactiondate')
    names = ('narration', 'chqrefno', 'withdrawalamt', 'depositamt', 'closingbalance')
    for number, row in enumerate(rows, 1):
        if columns is None:
            headers = [re.sub(r'[^a-z]', '', str(v).lower()) for v in row]
            date_header = next((name for name in date_names if name in headers), None)
            if date_header and all(name in headers for name in names):
                columns = [headers.index(date_header)] + [headers.index(name) for name in names]
            continue
        day, narration, ref, debit, credit, balance = (row[i] if i < len(row) else None for i in columns)
        if isinstance(day, datetime):
            day = day.date()
        elif isinstance(day, (float, int)) and 1 <= day <= 100000:
            day = xlrd.xldate_as_datetime(day, epoch or 0).date()
        elif not isinstance(day, date):
            for fmt in ('%d/%m/%y', '%d/%m/%Y', '%d-%m-%Y'):
                try:
                    day = datetime.strptime(str(day).strip(), fmt).date()
                    break
                except ValueError:
                    continue
        if isinstance(day, date) and narration is not None and str(narration).strip():
            yield number, day, str(narration), str(ref or '').strip(), debit, credit, balance
    if columns is None:
        raise ValueError('The expected HDFC transaction headers were not found.')


def reference_rules(path):
    with_book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        bank = with_book['Bank_today']
        rows = list(bank.iter_rows(min_row=19,max_row=21,min_col=10,max_col=187,values_only=True))
        rules = [(str(label).strip(), str(pattern).strip().casefold())
                 for label, pattern in zip(rows[0], rows[2])
                 if isinstance(label, str) and label.strip()
                 and isinstance(pattern, str) and pattern.strip()]
        payment = with_book['Payment Details']
        parties = {}
        for key, name, *rest in payment.iter_rows(min_row=4,min_col=5,max_col=9,values_only=True):
            if isinstance(key, str) and key.strip() and isinstance(name, str) and name.strip():
                parties.setdefault(key.strip().casefold(), (name.strip(), rest[-1]))
        if not rules or not parties:
            raise ValueError('The reference workbook did not yield payment mappings.')
        return rules, parties
    finally:
        with_book.close()


def money(value):
    if value is None or not str(value).strip() or str(value).strip() == '-':
        return Decimal(0)
    return Decimal(str(value).replace(',', '').strip())


def narration_words(value):
    return " ".join(re.findall(r"[^\W_]+", value.casefold()))


def narration_matcher(rules, parties):
    aliases = defaultdict(set)
    for key, (name, _) in parties.items():
        for alias in (key, name):
            normalized = narration_words(alias)
            if normalized:
                aliases[normalized].add(key)

    keywords = []
    for label, pattern in rules:
        normalized = narration_words(pattern)
        exact_key = label.strip().casefold()
        candidates = {exact_key} if exact_key in parties else aliases.get(narration_words(label), set())
        if normalized:
            keywords.append((f" {normalized} ", candidates))

    def match(text):
        normalized = f" {narration_words(text)} "
        explicit = [candidates for pattern, candidates in keywords if pattern in normalized]
        matches = {key for candidates in explicit for key in candidates}
        if len(matches) == 1 and all(explicit):
            return matches.pop(), None
        if len(matches) > 1 or (matches and explicit):
            return None, "Multiple vendor matches"
        # A complete party name or mapped vendor label is useful when the
        # sheet has no separate narration rule for that vendor.
        exact = {
            key
            for alias, candidates in aliases.items()
            if len(alias.split()) >= 3 and f" {alias} " in normalized
            for key in candidates
        }
        if len(exact) == 1 and not explicit:
            return exact.pop(), None
        if len(exact) > 1:
            return None, "Multiple vendor matches"
        return None, "Vendor missing from Payment Details" if explicit else "No vendor mapping"

    return match


def prepare(statement, reference, business_day, database=None):
    rules, parties = reference_rules(reference)
    match_narration = narration_matcher(rules, parties)
    totals = defaultdict(Decimal)
    counts = Counter()
    seen = set()
    statuses = Counter()
    review = []
    dates = set()
    journal = {}
    for row, day, text, ref, debit, credit, balance in read_statement(statement):
        dates.add(day)
        if day != business_day:
            statuses['Other date'] += 1
            continue
        try:
            debit, credit = money(debit), money(credit)
        except ArithmeticError:
            statuses['Invalid amount'] += 1
            review.append((row, 'Invalid amount'))
            continue
        identity = (day, ref, text, debit, credit, balance)
        if ref and identity in seen:
            statuses['Duplicate'] += 1
            review.append((row, 'Identical referenced transaction'))
            continue
        seen.add(identity)
        # Rows without bank references can legitimately have identical values.
        key_parts = identity if ref else (Path(statement).name, row, *identity)
        fingerprint = sha256(json.dumps(key_parts, default=str).encode()).hexdigest()
        key, reason = match_narration(text)
        if key is None:
            statuses[reason] += 1
            review.append((row, reason))
            journal[fingerprint] = (day.isoformat(), ref, str(debit), str(credit), None, reason)
            continue
        journal[fingerprint] = (day.isoformat(), ref, str(debit), str(credit), key, 'Matched')
        totals[key] += debit - credit
        counts[key] += 1
        statuses['Matched'] += 1
    if business_day not in dates:
        raise ValueError('No statement transactions use the selected business date.')
    if database is not None:
        save_transactions(database, journal)
    records = [(name, None, totals[key], None, totals[key], counts[key])
               for key, (name, _) in parties.items()]
    differences = sum(money(saved) != totals[key] for key, (_, saved) in parties.items()
                      if isinstance(saved, (int,float)))
    return records, review, statuses, differences


def save_transactions(path, journal):
    connection = sqlite3.connect(path)
    try:
        with connection:
            connection.execute("""CREATE TABLE IF NOT EXISTS hdfc_transactions (
                fingerprint TEXT PRIMARY KEY, business_date TEXT NOT NULL,
                bank_reference TEXT NOT NULL, withdrawal TEXT NOT NULL, deposit TEXT NOT NULL,
                party_key TEXT, match_status TEXT NOT NULL
            )""")
            connection.executemany(
                """INSERT INTO hdfc_transactions VALUES (?, ?, ?, ?, ?, ?, ?)
                   ON CONFLICT(fingerprint) DO UPDATE SET
                     party_key=excluded.party_key, match_status=excluded.match_status""",
                ((key, *entry) for key, entry in journal.items()))
    finally:
        connection.close()


def export(path, records, review, selected, business_day=None):
    book = Workbook()
    sheet = book.active
    sheet.title = 'Payment Details'
    sheet.append([COLUMNS[i] for i in selected])
    for row in records:
        sheet.append([row[i] for i in selected])
        for cell in sheet[sheet.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = 's'
    issues = book.create_sheet('Review')
    issues.append(['Statement row', 'Reason'])
    for entry in review:
        issues.append(entry)
    notes = book.create_sheet('About')
    notes.append(['HDFC-only demonstration. Total Payment Today includes imported HDFC amounts.'])
    notes.append(['Amounts reflect the selected date and supplied statement rows.'])
    notes.append(['Narration matching only. Repeat Vendor overrides require review.'])
    if business_day is not None:
        notes.append(['Business Date', business_day.isoformat()])
        notes.append(['Scope', 'HDFC demo'])
    for page in (sheet, issues):
        page.freeze_panes = 'A2'
        page.auto_filter.ref = page.dimensions
        for cell in page[1]:
            cell.font = Font(color='FFFFFF', bold=True)
            cell.fill = PatternFill('solid', fgColor='173C4A')
            page.column_dimensions[cell.column_letter].width = max(22, len(cell.value)+4)
    for column, original in enumerate(selected, 1):
        if original in (1, 2, 3, 4):
            for cells in sheet.iter_cols(min_col=column,max_col=column,min_row=2):
                for cell in cells:
                    cell.number_format = '#,##0.00;[Red](#,##0.00)'
    sheet.column_dimensions['A'].width = max(39, sheet.column_dimensions['A'].width)
    notes.column_dimensions['A'].width = 85
    book.save(path)


class Demo:
    def __init__(self, root):
        self.root = root
        root.title('RupeeBiz | HDFC Payment Details')
        root.geometry('820x540')
        body = ttk.Frame(root, padding=24)
        body.pack(fill='both', expand=True)
        ttk.Label(body,text='HDFC Payment Details',font=('Segoe UI',22,'bold')).pack(anchor='w')
        ttk.Label(body,text='Choose the statement and the Daily Stock Report reference workbook.').pack(anchor='w',pady=(3,14))
        self.statement, self.reference = tk.StringVar(), tk.StringVar()
        self.day = tk.StringVar(value='2026-11-16')
        for label, variable, types in (
            ('HDFC statement',self.statement,[('Excel statement','*.xls *.xlsx')]),
            ('Stock report reference',self.reference,[('Excel workbook','*.xlsm *.xlsx')])):
            row=ttk.Frame(body)
            row.pack(fill='x',pady=4)
            ttk.Label(row,text=label,width=22).pack(side='left')
            ttk.Entry(row,textvariable=variable).pack(side='left',fill='x',expand=True)
            ttk.Button(row,text='Browse',command=lambda v=variable,t=types:self.pick(v,t)).pack(side='left',padx=(8,0))
        row=ttk.Frame(body)
        row.pack(fill='x',pady=8)
        ttk.Label(row,text='Business date',width=22).pack(side='left')
        ttk.Entry(row,textvariable=self.day,width=16).pack(side='left')
        ttk.Button(row,text='Process statement',command=self.process).pack(side='left',padx=8)
        self.status=tk.StringVar(value='Select the files to begin.')
        ttk.Label(body,textvariable=self.status,wraplength=750).pack(anchor='w',pady=10)
        self.tree=ttk.Treeview(body,columns=('party','amount','count'),show='headings',height=7)
        for k,t in [('party','Party'),('amount','HDFC payment'),('count','Matched transactions')]:
            self.tree.heading(k,text=t)
        self.tree.pack(fill='both',expand=True)
        row=ttk.Frame(body)
        row.pack(fill='x',pady=(12,0))
        self.default=ttk.Button(row,text='Download default Excel',state='disabled',command=lambda:self.save(list(range(len(COLUMNS)))))
        self.default.pack(side='left')
        self.custom=ttk.Button(row,text='Choose columns and download',state='disabled',command=self.choose)
        self.custom.pack(side='left',padx=10)

    def pick(self, variable, types):
        path=filedialog.askopenfilename(filetypes=types)
        if path: variable.set(path)

    def process(self):
        self.default.config(state='disabled')
        self.custom.config(state='disabled')
        self.tree.delete(*self.tree.get_children())
        try:
            business_day = date.fromisoformat(self.day.get())
            if not self.statement.get() or not self.reference.get():
                raise ValueError('Choose the statement and reference workbook first.')
            self.records,self.review,statuses,differences=prepare(
                self.statement.get(),self.reference.get(),business_day,
                Path(__file__).resolve().with_name('hdfc_demo.sqlite3'))
            self.business_day = business_day
        except Exception as exc:
            messagebox.showerror('Unable to process',str(exc))
            return
        for row in self.records:
            if row[5]: self.tree.insert('', 'end',values=(row[0],f'{row[2]:,.2f}',row[5]))
        self.status.set(f"Saved locally · {statuses['Matched']} matched transactions · {len(self.review)} rows for review · "
                        f"{differences} differences from saved HDFC figures. HDFC only.")
        self.default.config(state='normal')
        self.custom.config(state='normal')

    def choose(self):
        win=tk.Toplevel(self.root)
        win.title('Custom Excel columns')
        ttk.Label(win,text='Select columns. Move a column up or down to change its order.').pack(padx=12,pady=8)
        box=tk.Listbox(win,selectmode='multiple',width=44,exportselection=False)
        box.pack(padx=12)
        for name in COLUMNS: box.insert('end',name)
        box.selection_set(0,'end')
        def move(step):
            selection=box.curselection()
            if len(selection)!=1:return
            i=selection[0]
            j=i+step
            if 0<=j<box.size():
                val=box.get(i)
                box.delete(i)
                box.insert(j,val)
                box.selection_set(j)
        ttk.Button(win,text='Move up',command=lambda:move(-1)).pack()
        ttk.Button(win,text='Move down',command=lambda:move(1)).pack()
        ttk.Button(win,text='Save Excel',command=lambda:self.save(
            [COLUMNS.index(box.get(i)) for i in box.curselection()])).pack(pady=8)

    def save(self, selected):
        if not selected:
            messagebox.showinfo('Choose columns','Select at least one column.')
            return
        path=filedialog.asksaveasfilename(defaultextension='.xlsx',filetypes=[('Excel workbook','*.xlsx')])
        if path:
            try:
                export(path,self.records,self.review,selected,self.business_day)
            except OSError as exc:
                messagebox.showerror('Unable to save',str(exc))


if __name__=='__main__':
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root=tk.Tk()
    Demo(root)
    root.mainloop()
