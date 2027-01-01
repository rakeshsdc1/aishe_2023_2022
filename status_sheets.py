"""
status_sheets.py - reads TC / discontinued status from extra sheets of the response workbook (read only).

How it works: the administrator copies the 'Student List' rows of a programme report into a sheet (tab 2 onwards)
of the Google response workbook. Each such sheet needs these column headings (extra columns are ignored):
    Candidate Code | Status | From session | Remarks | Category override | EWS override
A student is left out of every session FROM the 'From session' onward; earlier sessions still count the student.
Rows with Status 'Active' (or blank) change nothing.

CampusLedger - IQAC Student Data Dashboard, Sanatana Dharma College, Alappuzha.
Developed by Dr. Rakesh Chandran S. B, IQAC Coordinator and Associate Professor of Physics. An IQAC SD College initiative.
"""
from __future__ import annotations

import re

import pandas as pd

from form_data import _clean_code
from ledger_core import _norm_status

HEADERS = {
    "code": ["candidatecode", "code", "apaarid", "candidatecodeapaarid"],
    "name": ["name", "studentname"],
    "status": ["status"],
    "from": ["fromsession", "notincollegefrom", "academicyear", "academicsession", "fromacademicyear", "session"],
    "remarks": ["remarks", "remark"],
    "cat": ["categoryoverride"],
    "ews": ["ewsoverride"],
}


def _key(h) -> str:
    return re.sub(r"[^a-z0-9]", "", str(h).lower())


def _find_header(rows):
    """Index of the header row (within the first 12 rows) and the column map, or (None, None)."""
    for i, row in enumerate(rows[:12]):
        keys = [_key(c) for c in row]
        cmap = {}
        for f, names in HEADERS.items():
            for j, k in enumerate(keys):
                if k in names and f not in cmap:
                    cmap[f] = j
        if "code" in cmap and "status" in cmap:
            return i, cmap
    return None, None


def parse_session(v) -> int | None:
    m = re.search(r"(\d{4})", str(v or ""))
    return int(m.group(1)) if m else None


def _label(start: int) -> str:
    return f"{start}-{str(start + 1)[-2:]}"


def read_status_tables(tables: dict, blank_means_all: bool = False) -> dict:
    """tables: {sheet name: list of rows (lists of strings)}.
    blank_means_all: a TC / discontinued row with an empty From session is taken as 'left in every session'
    (otherwise the row is ignored and reported).
    Returns {"status_map", "corr_map", "table" (DataFrame), "warnings" (list), "sheets" (DataFrame)}."""
    recs, corr, warns, used, missing = [], [], [], [], []
    for tab, rows in tables.items():
        h, cmap = _find_header(rows)
        if h is None:
            used.append({"Sheet": tab, "Read": "no - headings 'Candidate Code' and 'Status' not found", "Rows": 0})
            continue
        n_rows = 0
        if "from" not in cmap:
            warns.append(f"Sheet '{tab}': no 'From session' column, so TC / discontinued rows cannot be used.")

        def cell(r, f):
            j = cmap.get(f)
            return str(r[j]).strip() if j is not None and j < len(r) else ""

        for ln, r in enumerate(rows[h + 1:], start=h + 2):
            code = _clean_code(cell(r, "code"))
            if not code:
                continue
            n_rows += 1
            status = _norm_status(cell(r, "status"))
            frm = cell(r, "from")
            rem = cell(r, "remarks")
            if status != "Active":
                start = parse_session(frm)
                if start is None and blank_means_all and not frm:
                    missing.append({"Name": cell(r, "name") or code, "Candidate Code": code, "Status": status,
                                    "Sheet": tab})
                    recs.append({"sheet": tab, "code": code, "name": cell(r, "name"), "status": status,
                                 "from_start": 0, "from_session": "all sessions", "remarks": rem})
                elif start is None:
                    missing.append({"Name": cell(r, "name") or code, "Candidate Code": code, "Status": status,
                                    "Sheet": tab})
                    warns.append(f"Sheet '{tab}' row {ln} ({cell(r, 'name') or code}): status {status} but 'From "
                                 f"session' is empty or not like 2025-26 - row ignored.")
                else:
                    recs.append({"sheet": tab, "code": code, "name": cell(r, "name"), "status": status,
                                 "from_start": start, "from_session": _label(start), "remarks": rem})
            cat, ews = cell(r, "cat"), cell(r, "ews")
            cat_n = {"general": "General", "sc": "SC", "st": "ST", "obc": "OBC"}.get(cat.lower(), "") if cat else ""
            ews_n = {"yes": "Yes", "no": "No"}.get(ews.lower(), "") if ews else ""
            if cat and not cat_n:
                warns.append(f"Sheet '{tab}' row {ln}: Category override '{cat}' is not General / SC / ST / OBC - ignored.")
            if ews and not ews_n:
                warns.append(f"Sheet '{tab}' row {ln}: EWS override '{ews}' is not Yes / No - ignored.")
            if cat_n or ews_n:
                corr.append({"sheet": tab, "code": code, "category": cat_n, "ews": ews_n, "remarks": rem})
        used.append({"Sheet": tab, "Read": "yes", "Rows": n_rows})
    # one record per student: the latest 'From session' wins; tell the admin about conflicts
    status_map = {}
    for r in sorted(recs, key=lambda x: x["from_start"]):
        old = status_map.get(r["code"])
        if old and (old["status"], old["from_start"]) != (r["status"], r["from_start"]):
            warns.append(f"{r['name'] or r['code']} appears with different status / session "
                         f"({old['status']} from {old['from_session']} in '{old['sheet']}'; {r['status']} from "
                         f"{r['from_session']} in '{r['sheet']}') - the later session is used.")
        status_map[r["code"]] = {"status": r["status"], "from_start": r["from_start"],
                                 "from_session": r["from_session"], "remarks": r["remarks"], "sheet": r["sheet"],
                                 "name": r["name"]}
    corr_map = {}
    for r in corr:
        corr_map[r["code"]] = {"category": r["category"], "ews": r["ews"], "remarks": r["remarks"]}
    table = pd.DataFrame([{"Candidate Code": c, "Name": v["name"], "Status": v["status"],
                           "From session": v["from_session"], "Remarks": v["remarks"], "Sheet": v["sheet"]}
                          for c, v in status_map.items()],
                         columns=["Candidate Code", "Name", "Status", "From session", "Remarks", "Sheet"])
    return {"status_map": status_map, "corr_map": corr_map, "table": table, "warnings": warns, "missing_session": pd.DataFrame(missing, columns=["Name", "Candidate Code", "Status", "Sheet"]),
            "sheets": pd.DataFrame(used, columns=["Sheet", "Read", "Rows"])}


def tables_from_excel(name: str, data: bytes) -> dict:
    """Every sheet of an uploaded Excel / CSV file as {sheet label: rows}."""
    import io
    if name.lower().endswith(".csv"):
        df = pd.read_csv(io.BytesIO(data), dtype=str, header=None, keep_default_na=False)
        return {name: df.values.tolist()}
    book = pd.read_excel(io.BytesIO(data), sheet_name=None, dtype=str, header=None)
    return {f"{name} / {sh}": df.fillna("").values.tolist() for sh, df in book.items()}


def check_codes(res: dict, known_codes: set) -> list:
    """Warnings for codes that are not in the response sheet."""
    out = []
    for c, v in res["status_map"].items():
        if c not in known_codes:
            out.append(f"Candidate code {c} ({v['name'] or 'no name'}, sheet '{v['sheet']}') is not in the response "
                       f"sheet - status ignored.")
    for c in res["corr_map"]:
        if c not in known_codes:
            out.append(f"Candidate code {c} (category correction) is not in the response sheet - ignored.")
    return out
