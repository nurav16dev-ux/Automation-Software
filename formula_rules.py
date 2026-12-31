"""Main Report formula rules kept in PostgreSQL.

A rule says which formula a Main Report cell must hold. Rules are keyed by the
party name in column G (not by row number), so they still apply when parties
are added, removed or re-ordered. ``{r}`` in a rule means "this row".

* ``seed_rules(workbook_bytes)`` reads a known-good report and stores one rule
  per formula cell of the rule columns, plus the total rows. Formulas that look
  up another row's party (for example ``$G181`` on row 155) are stored as the
  column's normal same-row rule.
* ``planned_formulas(rules, previous_bytes)`` turns the rules into the exact
  cell formulas for the uploaded previous report, which PowerShell writes before
  Excel recalculates.

Typed columns (Requirement, Billing amount, limits, remarks...) have no rules
and are never touched.
"""

from collections import Counter, defaultdict
from io import BytesIO
import re

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

from report_database import connect_db

SHEET = "Main Report"
FIRST_ROW, LAST_ROW, MAX_COL = 1, 398, 44
PARTY_COLUMN = 7  # G
HEADER_ROWS = (2, 3)
MIN_RULE_CELLS = 40  # a column with fewer formula rows is treated as typed

DDL = (
    "CREATE TABLE IF NOT EXISTS app.report_formula_rules ("
    " id BIGSERIAL PRIMARY KEY,"
    " sheet_name TEXT NOT NULL,"
    " party_key TEXT NOT NULL,"
    " party_name TEXT NOT NULL,"
    " column_letter TEXT NOT NULL,"
    " template TEXT NOT NULL,"
    " seeded_from TEXT,"
    " original_formula TEXT,"
    " is_active BOOLEAN NOT NULL DEFAULT TRUE,"
    " updated_at TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,"
    " updated_by TEXT NOT NULL DEFAULT 'seed',"
    " UNIQUE (sheet_name, party_key, column_letter))",
    "CREATE TABLE IF NOT EXISTS app.report_formula_rule_history ("
    " id BIGSERIAL PRIMARY KEY,"
    " rule_id BIGINT NOT NULL REFERENCES app.report_formula_rules(id) ON DELETE CASCADE,"
    " old_template TEXT, new_template TEXT NOT NULL,"
    " changed_at TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP,"
    " changed_by TEXT NOT NULL, note TEXT)",
    "CREATE TABLE IF NOT EXISTS app.report_formula_fixes ("
    " id BIGSERIAL PRIMARY KEY,"
    " report_run_id BIGINT NOT NULL REFERENCES app.report_runs(id) ON DELETE CASCADE,"
    " cell_ref TEXT NOT NULL, party_name TEXT,"
    " old_formula TEXT, new_formula TEXT NOT NULL, action TEXT)",
)

MANUAL_AMOUNT = re.compile(r"(\s*[+-]\s*[\d.,]+)+\s*")
RELATIVE_REF = re.compile(r"(?<![A-Za-z$0-9])(\$?)([A-Z]{1,3})(\d+)(?![0-9(])")


def ensure_tables(conn):
    for statement in DDL:
        conn.execute(statement)


def to_template(formula, row):
    """Replace references to ``row`` (non-absolute row part) with {r}."""
    return RELATIVE_REF.sub(
        lambda m: f"{m.group(1)}{m.group(2)}{{r}}" if int(m.group(3)) == row else m.group(0), formula)


def skeleton(template):
    """The template with every non-absolute row number blanked."""
    return RELATIVE_REF.sub(lambda m: f"{m.group(1)}{m.group(2)}#", template.replace("{r}", "0"))


def has_reference(formula):
    return bool(re.search(r"[A-Z]{1,3}\$?\d", formula.replace("'", "")))


def party_keys(names):
    """Map row -> key; repeated names (Total, TOTAL) get #2, #3..."""
    seen = Counter()
    keys = {}
    for row, name in names:
        base = str(name).strip().casefold()
        seen[base] += 1
        keys[row] = base if seen[base] == 1 else f"{base}#{seen[base]}"
    for row in HEADER_ROWS:
        keys.setdefault(row, f"@row{row}")
    return keys


def _grid(content, data_only):
    book = load_workbook(BytesIO(content), read_only=True, data_only=data_only, keep_links=False)
    try:
        return {r: row for r, row in enumerate(book[SHEET].iter_rows(
            min_row=FIRST_ROW, max_row=LAST_ROW, max_col=MAX_COL, values_only=True), start=FIRST_ROW)}
    finally:
        book.close()


def _names(grid):
    return [(r, row[PARTY_COLUMN - 1]) for r, row in grid.items()
            if r > 4 and isinstance(row[PARTY_COLUMN - 1], str) and row[PARTY_COLUMN - 1].strip()]


def build_rules(content):
    """Rules from a known-good workbook: list of dicts."""
    grid = _grid(content, data_only=False)
    names = _names(grid)
    keys = party_keys(names)
    total_rows = {r for r, n in names if str(n).strip().casefold() in {"total", "grand total"}}
    party_rows = [r for r, _ in names if r not in total_rows]
    per_column = defaultdict(dict)
    for row in party_rows:
        for index, value in enumerate(grid[row], start=1):
            if isinstance(value, str) and value.startswith("=") and (has_reference(value) or "#REF!" in value):
                per_column[index][row] = value
    rules = []
    for column, cells in per_column.items():
        if len(cells) < MIN_RULE_CELLS:
            continue
        letter = get_column_letter(column)
        templates = {row: to_template(f, row) for row, f in cells.items()}
        main = Counter(templates.values()).most_common(1)[0][0]
        for row, template in templates.items():
            original = None
            if template != main and ("#REF!" in template or skeleton(template) == skeleton(main) or (
                    template.startswith(main) and MANUAL_AMOUNT.fullmatch(template[len(main):]))):
                # Wrong-row copy, or the normal formula plus an amount typed by hand
                # (that amount is kept by the generator, never written back by the rule).
                original, template = cells[row], main
            else:
                trailing = re.search(r"(\s*[+-]\s*[\d.,]+)+\s*$", template)
                if trailing and trailing.start() > 1 and "{r}" in template[:trailing.start()]:
                    original, template = cells[row], template[:trailing.start()]
            rules.append({"party_key": keys[row], "party_name": str(grid[row][PARTY_COLUMN - 1]).strip(),
                          "column": letter, "template": template, "original": original})
    rule_columns = {get_column_letter(c) for c, cells in per_column.items() if len(cells) >= MIN_RULE_CELLS}
    for row in sorted(total_rows | set(HEADER_ROWS)):
        for index, value in enumerate(grid[row], start=1):
            letter = get_column_letter(index)
            if isinstance(value, str) and value.startswith("=") and (letter in rule_columns or row in total_rows):
                name = grid[row][PARTY_COLUMN - 1]
                rules.append({"party_key": keys[row], "party_name": str(name or keys[row]).strip(),
                              "column": letter, "template": value, "original": None})
    return rules


def seed_rules(content, label, replace=False):
    rules = build_rules(content)
    with connect_db() as conn:
        ensure_tables(conn)
        if replace:
            conn.execute("DELETE FROM app.report_formula_rules WHERE sheet_name = %s", (SHEET,))
        conn.cursor().executemany(
            "INSERT INTO app.report_formula_rules "
            "(sheet_name, party_key, party_name, column_letter, template, seeded_from, original_formula) "
            "VALUES (%s, %s, %s, %s, %s, %s, %s) ON CONFLICT (sheet_name, party_key, column_letter) DO NOTHING",
            [(SHEET, r["party_key"], r["party_name"], r["column"], r["template"], label, r["original"]) for r in rules],
        )
    return rules


def load_rules():
    with connect_db() as conn:
        ensure_tables(conn)
        rows = conn.execute(
            "SELECT party_key, column_letter, template, updated_by FROM app.report_formula_rules "
            "WHERE sheet_name = %s AND is_active", (SHEET,)).fetchall()
    # A rule a person edited on the Formula Rules page is applied exactly as written:
    # an amount typed after the formula in the report is not kept for it.
    return [{"party_key": k, "column": c, "template": t, "strict": not str(u or "").startswith(("seed", "Claude"))}
            for k, c, t, u in rows]


def planned_formulas(rules, previous_content):
    """[{cell, formula, party}] for the previous report's current row layout."""
    grid = _grid(previous_content, data_only=True)
    keys = party_keys(_names(grid))
    row_of = {key: row for row, key in keys.items()}
    names = {row: str(grid[row][PARTY_COLUMN - 1] or "").strip() for row in keys}
    plan, missing = [], set()
    for rule in rules:
        row = row_of.get(rule["party_key"])
        if row is None:
            missing.add(rule["party_key"])
            continue
        plan.append({"cell": f"{rule['column']}{row}", "formula": rule["template"].replace("{r}", str(row)),
                     "party": names.get(row) or rule["party_key"], "strict": bool(rule.get("strict"))})
    ruled = {r["party_key"] for r in rules}
    unruled = sorted(names[row] for row, key in keys.items()
                     if key not in ruled and not key.startswith("@") and row > 4)
    return plan, sorted(missing), unruled


# Requirement (L) and Billing amount (AG) are typed by the team in the morning and carried
# to every later cutoff, so nothing is blanked. Add column letters here to blank them.
BLANK_COLUMNS = ()


def blank_cells(previous_content, columns=BLANK_COLUMNS):
    """Requirement (L) and Billing amount (AG) of every party row, to be left blank.

    Total rows keep their formulas.
    """
    grid = _grid(previous_content, data_only=False)
    cells = []
    for row, name in _names(grid):
        if str(name).strip().casefold() in {"total", "grand total", "api vendor"}:
            continue
        for column in columns:
            value = grid[row][column_index_from_string(column) - 1]
            if value not in (None, ""):
                cells.append({"cell": f"{column}{row}", "party": str(name).strip(), "old": str(value)})
    return cells


# =SUM(T155:T203) or =SUBTOTAL(9,T5:T151), optionally with an amount typed after it (+500).
TOTAL_RANGE = re.compile(
    r"=\s*(SUM\(|SUBTOTAL\(\s*\d+\s*,)\s*\$?([A-Z]{1,3})\$?\d+\s*:\s*\$?([A-Z]{1,3})\$?\d+\s*\)"
    r"((?:\s*[+-]\s*[\d.,]+)*)\s*", re.I)
TOTAL_NAMES = {"total", "grand total"}
INPUT_COLUMNS = ("L", "W", "AB")  # typed amounts, besides every column that has a total


def total_blocks(grid):
    """[(first row, last row, total row)] of the party block and the API block.

    A block runs down to the row just above its total row, so a party added at the
    very end is always included.
    """
    blocks, first = [], 5
    for row, name in _names(grid):
        text = name.strip().casefold()
        if text == "api vendor":
            first = row + 1
        elif text in TOTAL_NAMES:
            if row > first:
                blocks.append((first, row - 1, row))
            first = row + 1
    return blocks


def text_number(value):
    """1,00,000 / tab + 77040 / (500) typed as text -> the number; None for anything else."""
    if not isinstance(value, str):
        return None
    text = re.sub(r"[\s\u00a0\u200b-\u200f\ufeff,']", "", value)
    negative = re.fullmatch(r"\((.+)\)", text)
    text = negative.group(1) if negative else text
    if not re.fullmatch(r"[+-]?(\d+\.?\d*|\.\d+)", text):
        return None
    number = -float(text) if negative else float(text)
    return int(number) if number.is_integer() else number


def planned_totals(previous_content, plan):
    """Make every total cover its whole block, and text amounts real numbers.

    Returns (plan without the total cells handled here, totals, numbers, totals_left).
    The stored rules hold fixed row numbers, so the range always comes from the sheet.
    """
    grid = _grid(previous_content, data_only=False)
    ruled = {item["cell"]: item for item in plan}
    totals, numbers, left, handled = [], [], [], set()
    blocks = total_blocks(grid)
    targets = [(total, first, last, True) for first, last, total in blocks]
    if blocks:  # the figures above the table (O2, Q2) add up the party block
        targets += [(row, blocks[0][0], blocks[0][1], False) for row in HEADER_ROWS]
    total_columns, shown = {}, None
    for row, first, last, same_column in targets:
        for index, current in enumerate(grid[row], start=1):
            letter = get_column_letter(index)
            cell = f"{letter}{row}"
            rule = ruled.get(cell)
            if current not in (None, "") and not str(current).startswith("="):
                # The morning macro pastes T205 as a plain number. Put the formula back only when
                # that number is the block's sum; any other typed value is kept by the rules step.
                if not (rule and same_column and isinstance(current, (int, float))):
                    continue
                shown = shown or _grid(previous_content, data_only=True)
                block = [shown[r][index - 1] for r in range(first, last + 1)]
                if abs(sum(v for v in block if isinstance(v, (int, float))) - current) > 0.01:
                    continue
            base = rule["formula"] if rule else current
            if not base:
                continue
            match = TOTAL_RANGE.fullmatch(str(base))
            if not match or match.group(2).upper() != match.group(3).upper() or (
                    same_column and match.group(2).upper() != letter):
                if same_column:
                    left.append({"cell": cell, "formula": str(base)})
                continue
            typed = TOTAL_RANGE.fullmatch(str(current or ""))
            amount = typed.group(4) if typed and not (rule and rule.get("strict")) else match.group(4)
            column = match.group(2).upper()
            formula = f"={match.group(1).upper()}{column}{first}:{column}{last}){amount}"
            handled.add(cell)
            if same_column:
                total_columns.setdefault((first, last), set()).add(letter)
            if formula != current:
                totals.append({"cell": cell, "party": str(grid[row][PARTY_COLUMN - 1] or f"Row {row}").strip(),
                               "old": str(current or ""), "formula": formula})
    for first, last, _ in blocks:
        for letter in sorted(total_columns.get((first, last), set()) | set(INPUT_COLUMNS)):
            index = column_index_from_string(letter) - 1
            for row in range(first, last + 1):
                number = text_number(grid[row][index])
                if number is not None:
                    numbers.append({"cell": f"{letter}{row}", "party": str(grid[row][PARTY_COLUMN - 1] or "").strip(),
                                    "old": grid[row][index], "value": number})
    return [item for item in plan if item["cell"] not in handled], totals, numbers, left


def save_fixes(report_run_id, fixes):
    if not fixes:
        return 0
    with connect_db() as conn:
        ensure_tables(conn)
        conn.cursor().executemany(
            "INSERT INTO app.report_formula_fixes (report_run_id, cell_ref, party_name, old_formula, new_formula, action) "
            "VALUES (%s, %s, %s, %s, %s, %s)",
            [(report_run_id, f["cell"], f.get("party"), f.get("old"), f["formula"], f.get("action")) for f in fixes],
        )
    return len(fixes)
