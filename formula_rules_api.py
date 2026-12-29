"""Formula Rules page: view, check and edit the Main Report formula rules.

Every call needs the page password (the Provider Credentials password), sent in
the X-Formula-Rules-Password header. Each edit is kept in
app.report_formula_rule_history with who changed it and when.
"""

import re

from fastapi import APIRouter, Header, HTTPException, Request
from fastapi.responses import JSONResponse
from openpyxl.formula.tokenizer import Tokenizer
from pydantic import BaseModel

from formula_rules import SHEET, ensure_tables
from report_database import connect_db

NO_STORE = {"Cache-Control": "no-store"}


class Unlock(BaseModel):
    password: str = ""


class RuleCheck(BaseModel):
    template: str
    rule_id: int | None = None


class RuleEdit(BaseModel):
    template: str
    is_active: bool = True
    note: str = ""


def check_template(template: str) -> list[str]:
    """Problems that would stop Excel accepting the formula (empty list = fine)."""
    text = (template or "").strip()
    problems = []
    if not text.startswith("="):
        problems.append("A formula must start with =.")
    if len(text) > 8000:
        problems.append("The formula is longer than Excel allows.")
    depth, in_text, in_sheet = 0, False, False
    for char in text:
        if char == '"' and not in_sheet:
            in_text = not in_text
        elif char == "'" and not in_text:
            in_sheet = not in_sheet
        elif not in_text and not in_sheet:
            depth += char == "("
            depth -= char == ")"
            if depth < 0:
                break
    if in_text:
        problems.append('A text value is missing its closing ".')
    if depth != 0:
        problems.append("The brackets ( ) don't match.")
    if not problems:
        try:
            Tokenizer(text.replace("{r}", "1"))
        except Exception as exc:  # openpyxl's TokenizerError and friends
            problems.append(f"Excel can't read this formula: {exc}")
    if re.search(r"\{(?!r\})[^}]*\}", text):
        problems.append("Only {r} (this party's row) can be used inside { }.")
    return problems


def _latest_row(conn, party_key: str):
    """Row of the party in the latest saved Main Report, if any."""
    found = conn.execute(
        "SELECT row_number FROM app.report_cells c "
        "WHERE c.report_run_id = (SELECT max(report_run_id) FROM app.report_cells) "
        "AND c.sheet_name = %s AND c.column_letter = 'G' AND lower(trim(c.content)) = %s LIMIT 1",
        (SHEET, party_key.split("#")[0]),
    ).fetchone()
    return found[0] if found else None


def build_router(require_access, user_name) -> APIRouter:
    """``require_access(password)`` raises 401 when wrong; ``user_name(request)`` names who is signed in."""
    router = APIRouter(prefix="/api/formula-rules")

    @router.post("/unlock")
    def unlock(payload: Unlock):
        require_access(payload.password)
        return {"ok": True}

    @router.get("")
    def list_rules(password: str | None = Header(default=None, alias="X-Formula-Rules-Password")):
        require_access(password)
        with connect_db() as conn:
            ensure_tables(conn)
            rows = conn.execute(
                "SELECT r.id, r.party_key, r.party_name, r.column_letter, r.template, r.original_formula, "
                "r.seeded_from, r.is_active, r.updated_at, r.updated_by, "
                "(SELECT count(*) FROM app.report_formula_rule_history h WHERE h.rule_id = r.id) "
                "FROM app.report_formula_rules r WHERE r.sheet_name = %s ORDER BY r.id",
                (SHEET,),
            ).fetchall()
            last = conn.execute(
                "SELECT f.report_run_id, f.cell_ref, f.party_name, f.old_formula, f.new_formula, f.action "
                "FROM app.report_formula_fixes f "
                "WHERE f.report_run_id = (SELECT max(report_run_id) FROM app.report_formula_fixes) ORDER BY f.id"
            ).fetchall()
        rules = [
            {"id": r[0], "party_key": r[1], "party": r[2], "column": r[3], "template": r[4],
             "original": r[5], "seeded_from": r[6], "active": r[7],
             "updated_at": r[8].isoformat() if r[8] else None, "updated_by": r[9], "changes": r[10]}
            for r in rows
        ]
        fixes = [
            {"run": f[0], "cell": f[1], "party": f[2], "old": f[3], "formula": f[4], "action": f[5]}
            for f in last
        ]
        return JSONResponse({"rules": rules, "last_run_fixes": fixes}, headers=NO_STORE)

    @router.post("/check")
    def check(payload: RuleCheck, password: str | None = Header(default=None, alias="X-Formula-Rules-Password")):
        require_access(password)
        problems = check_template(payload.template)
        example = None
        if payload.rule_id is not None and not problems:
            with connect_db() as conn:
                found = conn.execute(
                    "SELECT party_key, column_letter FROM app.report_formula_rules WHERE id = %s",
                    (payload.rule_id,)).fetchone()
                row = _latest_row(conn, found[0]) if found else None
            if row:
                example = {"cell": f"{found[1]}{row}", "formula": payload.template.strip().replace("{r}", str(row))}
        return {"ok": not problems, "problems": problems, "example": example,
                "warning": None if "{r}" in payload.template else
                "This formula has no {r}, so it does not follow the party's own row."}

    @router.put("/{rule_id}")
    def edit(rule_id: int, payload: RuleEdit, request: Request,
             password: str | None = Header(default=None, alias="X-Formula-Rules-Password")):
        require_access(password)
        template = payload.template.strip()
        problems = check_template(template)
        if problems:
            raise HTTPException(400, " ".join(problems))
        who = user_name(request)
        with connect_db() as conn:
            ensure_tables(conn)
            current = conn.execute(
                "SELECT template, is_active FROM app.report_formula_rules WHERE id = %s FOR UPDATE",
                (rule_id,)).fetchone()
            if not current:
                raise HTTPException(404, "Rule not found.")
            if current[0] == template and current[1] == payload.is_active:
                return {"ok": True, "changed": False}
            note = payload.note.strip()
            if current[1] != payload.is_active:
                note = (("Switched on. " if payload.is_active else "Switched off. ") + note).strip()
            conn.execute(
                "UPDATE app.report_formula_rules SET template = %s, is_active = %s, "
                "updated_at = CURRENT_TIMESTAMP, updated_by = %s WHERE id = %s",
                (template, payload.is_active, who, rule_id))
            conn.execute(
                "INSERT INTO app.report_formula_rule_history (rule_id, old_template, new_template, changed_by, note) "
                "VALUES (%s, %s, %s, %s, %s)", (rule_id, current[0], template, who, note or None))
        return {"ok": True, "changed": True}

    @router.get("/{rule_id}/history")
    def history(rule_id: int, password: str | None = Header(default=None, alias="X-Formula-Rules-Password")):
        require_access(password)
        with connect_db() as conn:
            ensure_tables(conn)
            rows = conn.execute(
                "SELECT old_template, new_template, changed_at, changed_by, note "
                "FROM app.report_formula_rule_history WHERE rule_id = %s ORDER BY id DESC", (rule_id,)).fetchall()
        return JSONResponse([
            {"old": r[0], "new": r[1], "at": r[2].isoformat(), "by": r[3], "note": r[4]} for r in rows
        ], headers=NO_STORE)

    return router
