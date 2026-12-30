"""
ledger_core.py - classification and enrolment / category reports (core of CampusLedger).

CampusLedger - IQAC Student Data Dashboard, Sanatana Dharma College, Alappuzha.
Developed by Dr. Rakesh Chandran S. B, IQAC Coordinator and Associate Professor of Physics, Sanatana Dharma College, Alappuzha. - an IQAC SD College initiative.

Also reads University student-list PDFs (desktop tool). The dashboard uses build_outputs() with rows
taken from the Google Form response sheet.

Flow
    read_pdf()        one PDF  -> meta + raw student rows
    default_meta()    guess Level / Programme / Year of study for each PDF
    build_outputs()   classify students, write one Excel workbook per discipline,
                      one consolidated workbook, and pack everything into a ZIP
"""
from __future__ import annotations

import bisect
import copy
import datetime as _dt
import hashlib
import io
import json
import re
from numbers import Integral
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd
try:
    import pdfplumber
except ImportError:  # the cloud dashboard does not read PDFs
    pdfplumber = None
import xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell, xl_col_to_name

HERE = Path(__file__).resolve().parent

# --------------------------------------------------------------------------
# Configuration (edit config.json next to this file to change any of it)
# --------------------------------------------------------------------------
CREDIT_LINE = ("CampusLedger - IQAC Student Data Dashboard, Sanatana Dharma College, Alappuzha. Developed by "
               "Dr. Rakesh Chandran S. B, IQAC Coordinator and Associate Professor of Physics, Sanatana Dharma "
               "College, Alappuzha. - an IQAC SD College initiative.")
DEFAULT_CONFIG = {
    "survey_year_start": 2025,
    "survey_label": "2025-26",
    "college_name": "Sanatana Dharma College, Alappuzha",
    "credit_line": CREDIT_LINE,
    # ---- the Google Form's own lists (used for the drop-downs, so they show every option, not only submitted ones)
    "programme_options": ["B.A. Honours (4 years)", "B.Sc. Honours (4 years)", "B.Com. Honours (4 years)",
                          "B.A. (3 years)", "B.Sc. (3 years)", "B.Com. (3 years)", "PG"],
    "discipline_options": ["Botany", "Chemistry", "Commerce", "Communicative English", "Economics", "English", "Hindi",
                           "History", "Malayalam", "Mathematics", "Microbiology", "Physics", "Zoology"],
    "admission_year_options": [2022, 2023, 2024, 2025, 2026, 2027, 2028],
    # four-year Honours degrees started with the 2024 admission; earlier batches are three-year degrees.
    # A student whose programme does not fit the admission year is moved to the right one and listed in the dashboard.
    "fyugp_start_year": 2024,
    # disciplines each UG programme offers; a student whose discipline is not in the list is flagged (PG is not checked)
    "stream_disciplines": {
        "B.A.": ["Communicative English", "Economics", "English", "Hindi", "History", "Malayalam"],
        "B.Sc.": ["Botany", "Chemistry", "Mathematics", "Microbiology", "Physics", "Zoology"],
        "B.Com.": ["Commerce"],
    },
    # Treat every uploaded UG/PG list as this year of study (e.g. 4). Use null/None to work it out from the batch.
    "fixed_year_of_study": None,
    # first word of the University "Discipline" field -> level
    "level_prefixes": {"FYUGP": "UG", "UG": "UG", "PG": "PG", "PHD": "PhD", "PH.D": "PhD", "PH.D.": "PhD"},
    # Level -> {discipline name (any case) -> programme as shown in the official return}
    "programme_map": {
        "UG": {
            "Botany": "B.Sc. (Bachelor of Science)",
            "Chemistry": "B.Sc. (Bachelor of Science)",
            "Physics": "B.Sc. (Bachelor of Science)",
            "Zoology": "B.Sc. (Bachelor of Science)",
            "Mathematics": "B.Sc. (Bachelor of Science)",
            "Microbiology": "B.Sc. (Bachelor of Science)",
            "Statistics": "B.Sc. (Bachelor of Science)",
            "Computer Science": "B.Sc. (Bachelor of Science)",
            "Commerce": "B.Com. (Bachelor of Commerce)",
            "Economics": "B.A. (Bachelor of Arts)",
            "English": "B.A. (Bachelor of Arts)",
            "Communicative English": "B.A. (Bachelor of Arts)",
            "Hindi": "B.A. (Bachelor of Arts)",
            "History": "B.A. (Bachelor of Arts)",
            "Malayalam": "B.A. (Bachelor of Arts)",
            "Sanskrit": "B.A. (Bachelor of Arts)",
            "Political Science": "B.A. (Bachelor of Arts)",
        },
        "PG": {
            "Botany": "M.Sc. (Master of Science)",
            "Chemistry": "M.Sc. (Master of Science)",
            "Physics": "M.Sc. (Master of Science)",
            "Zoology": "M.Sc. (Master of Science)",
            "Mathematics": "M.Sc. (Master of Science)",
            "Commerce": "M.Com. (Master of Commerce)",
            "Economics": "M.A. (Master of Arts)",
            "English": "M.A. (Master of Arts)",
            "Malayalam": "M.A. (Master of Arts)",
            "Hindi": "M.A. (Master of Arts)",
            "Microbiology": "M.Sc. (Master of Science)",
            "History": "M.A. (Master of Arts)",
            "Communicative English": "M.A. (Master of Arts)",
        },
        "PhD": {"*": "Ph.D. (Doctor of Philosophy)"},
    },
    # Applied in order to the "Community" column of the list (case-insensitive regex).
    "community_rules": [
        {"pattern": r"\bews\b", "category": "General", "ews": True},
        {"pattern": r"scheduled\s*castes?|^\s*sc\s*$", "category": "SC"},
        {"pattern": r"scheduled\s*tribes?|^\s*st\s*$", "category": "ST"},
        {"pattern": r"\bsebc\b", "category": "OBC"},
        {"pattern": r"\bobc\b", "category": "OBC"},
        {"pattern": r"other\s*backward", "category": "OBC"},
        {"pattern": r"\boec\b|other\s*eligible", "category": "OBC"},   # OEC is counted with OBC
        {"pattern": r"\bgeneral\b", "category": "General"},
    ],
    # General + fee concession = Yes  ->  counted as EWS (a proxy: confirm against EWS certificates)
    "ews_from_fee_concession": True,
    # Religion text -> minority group
    "muslim_patterns": [r"islam", r"muslim"],
    "other_minority": {
        "Christians": [r"christian"],
        "Sikhs": [r"sikh"],
        "Buddhists": [r"buddh"],
        "Jains": [r"jain"],
        "Zoroastrians (Parsis)": [r"zoroast", r"parsi"],
    },
}

BLOCKS = [("General", "General"), ("EWS", "EWS"), ("SC", "SC"), ("ST", "ST"), ("OBC", "OBC"), ("TOTAL", "TOTAL")]
BLOCK_TITLES = {
    "General": "General Category (incl. EWS)",
    "EWS": "EWS (out of General)",
    "SC": "Scheduled Caste (SC)",
    "ST": "Scheduled Tribe (ST)",
    "OBC": "OBC / SEBC / OEC",
    "TOTAL": "TOTAL",
}
GENDERS = [("M", "Male"), ("F", "Female"), ("T", "Trans")]
ROWS = [
    ("total", "Total students"),
    ("pwbd", "PwBD (out of Total)"),
    ("muslim", "Muslim Minority (out of Total)"),
    ("other", "Other Minority (out of Total)"),
    ("fee", "Fee concession (out of Total)"),
]
ROW_CRIT = {
    "total": {},
    "muslim": {"Minority": "Muslim"},
    "other": {"Minority": "Other"},
    "fee": {"Fee Concession": "Yes"},
    "pwbd": None,  # not in the University list
}
BLOCK_CRIT = {
    "General": {"Category": "General"},
    "EWS": {"EWS": "Yes"},
    "SC": {"Category": "SC"},
    "ST": {"Category": "ST"},
    "OBC": {"Category": "OBC"},
}
CORE_BLOCKS = ["General", "SC", "ST", "OBC"]  # TOTAL = sum of these (EWS is inside General)
OTHER_COMMUNITIES = ["Christians", "Sikhs", "Buddhists", "Jains", "Zoroastrians (Parsis)"]

STUDENT_COLS = [  # columns of the 'Students' sheet inside the grid workbooks (counts are COUNTIFS on these)
    "Sl.No", "Name", "Candidate Code", "Gender", "Caste", "Religion", "Community", "Fee Concession", "Status",
    "Level", "Programme", "Discipline", "Year of study", "Batch",
    "Category", "EWS", "Minority", "Minority Community", "Check", "Remarks", "OBC Type",
]
# Full student-details file (one per discipline) - the file teachers edit and the tool can read back
ROLL_COLS = [
    "Sl.No", "Name", "Candidate Code", "Date of Birth", "Gender", "Caste", "Religion", "Community",
    "Fee Concession", "Status", "From session", "Remarks", "Category override", "EWS override",
    "Category (used)", "EWS (used)", "OBC Type", "Minority", "Minority Community", "Check", "Counted in session",
    "Address", "Mobile", "Email",
]
ROLL_PRIVATE = {"Date of Birth", "Address", "Mobile", "Email"}   # left out of the teacher version
ROLL_AUTO = {"Category (used)", "EWS (used)", "OBC Type", "Minority", "Minority Community", "Check", "Counted in session"}
ROLL_EDITABLE = {"Status", "From session", "Remarks", "Category override", "EWS override"}
STATUS_CHOICES = ["Active", "TC", "Discontinued", "Other"]
ROLL_FORMAT = "CampusLedger student list v1"
# internal (lower-case) row keys <-> friendly column names
_ROW_KEYS = ["sl", "name", "code", "dob", "gender", "caste", "religion", "community", "fee",
             "address", "mobile", "email", "status", "remarks", "cat_override", "ews_override"]
_FRIENDLY = {"sl": "Sl.No", "name": "Name", "code": "Candidate Code", "dob": "Date of Birth", "gender": "Gender",
             "caste": "Caste", "religion": "Religion", "community": "Community", "fee": "Fee Concession",
             "address": "Address", "mobile": "Mobile", "email": "Email", "status": "Status",
             "remarks": "Remarks", "cat_override": "Category override", "ews_override": "EWS override"}


def load_config(path: str | Path | None = None) -> dict:
    cfg = copy.deepcopy(DEFAULT_CONFIG)
    p = Path(path) if path else HERE / "config.json"
    if p.exists():
        with open(p, encoding="utf-8") as f:
            user = json.load(f)
        for k, v in user.items():
            if isinstance(v, dict) and isinstance(cfg.get(k), dict):
                cfg[k].update(v)
            else:
                cfg[k] = v
    return cfg


# --------------------------------------------------------------------------
# 1. Reading the University "Student List" PDF
# --------------------------------------------------------------------------
_PDF_COLS = ["sl", "name", "code", "dob", "gender", "caste", "religion", "community", "fee",
             "address", "mobile", "email"]


def _cluster(vals, tol=1.5):
    out = []
    for v in sorted(vals):
        if out and v - out[-1][-1] <= tol:
            out[-1].append(v)
        else:
            out.append([v])
    return [sum(g) / len(g) for g in out]


def _clean(s: str) -> str:
    s = re.sub(r"\s+", " ", s or "").strip()
    return re.sub(r"-\s+", "-", s)


def _header_value(words, label_start: str, multi: bool = False) -> str:
    """Value (text right of x=190) on the line whose left part starts with `label_start`.
    With multi=True, following lines that start in the value column (wrapped text) are added."""
    lines: dict[int, list] = {}
    for w in words:
        lines.setdefault(round(w["top"] / 3), []).append(w)
    keys = sorted(lines)
    for pos, key in enumerate(keys):
        ln = sorted(lines[key], key=lambda w: w["x0"])
        left = " ".join(w["text"] for w in ln if w["x0"] < 190)
        if not left.lower().startswith(label_start.lower()):
            continue
        vals = [w["text"] for w in ln if w["x0"] >= 190]
        if multi:
            for k2 in keys[pos + 1:]:
                nxt = sorted(lines[k2], key=lambda w: w["x0"])
                if nxt[0]["x0"] >= 190 and nxt[0]["x0"] < 200:
                    vals += [w["text"] for w in nxt]
                else:
                    break
        return _clean(" ".join(vals).lstrip(": ").strip())
    return ""


def read_pdf(name: str, data: bytes) -> dict:
    """Parse one student-list PDF. Returns {'name', 'meta', 'rows' (DataFrame)}."""
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        n_pages = len(pdf.pages)
        H = pdf.pages[0].height
        chars, bounds = [], None
        meta = {}
        for pi, pg in enumerate(pdf.pages):
            xs = _cluster([e["x0"] for e in pg.vertical_edges if abs(e["bottom"] - e["top"]) > 15])[-13:]
            if len(xs) != 13:
                raise ValueError(
                    f"{name}: could not find the 12 table columns on page {pi + 1}. "
                    "This tool expects the University 'Student List' layout.")
            if bounds is None:
                bounds = xs
            hl = [e["top"] for e in pg.horizontal_edges if e["width"] > 300]
            off = min(hl) if hl else (29 - pi * (H - 58))  # table position on this page
            ytop = 0.0
            if pi == 0:
                words = pg.extract_words()
                conc = [w for w in words if w["text"] == "Concession"]
                slno = [w for w in words if w["text"].startswith("Sl.No")]
                if not conc or not slno:
                    raise ValueError(f"{name}: table header not found - is this a Student List PDF?")
                ytop = conc[0]["bottom"] - 0.5
                top_words = [w for w in words if w["top"] < slno[0]["top"] - 4]
                disc_raw = _header_value(top_words, "Discipline", multi=True)
                meta = {
                    "college": _header_value(top_words, "College"),
                    "batch_text": _header_value(top_words, "Year of admission"),
                    "semester": _header_value(top_words, "Semester"),
                    "discipline_raw": disc_raw,
                }
                # check the header cells sit where we expect (read letter by letter: in some PDFs the
                # words "Religion" and "Community" run together into one word)
                hdr: dict[int, list] = {}
                for c in pg.chars:
                    if slno[0]["top"] - 2 <= c["top"] <= conc[0]["bottom"]:
                        k = min(bisect.bisect_right(xs, (c["x0"] + c["x1"]) / 2) - 1, 11)
                        hdr.setdefault(k, []).append((round(c["top"]), c["x0"], c["text"]))
                hdr_txt = {k: "".join(t for _, _, t in sorted(v)).lower().replace(" ", "") for k, v in hdr.items()}
                for idx, key in [(4, "gender"), (5, "caste"), (6, "religion"), (7, "community"), (8, "concession")]:
                    if key not in hdr_txt.get(idx, ""):
                        raise ValueError(f"{name}: column '{key}' not where expected - unsupported layout.")
            for c in pg.chars:
                if c["top"] < ytop:
                    continue
                xm = (c["x0"] + c["x1"]) / 2
                if xm < xs[0] or xm > xs[-1]:
                    continue
                col = min(bisect.bisect_right(xs, xm) - 1, 11)
                chars.append(((c["top"] + c["bottom"]) / 2 - off, col, c["x0"], c["x1"], c["text"]))

    # one anchor per student: the serial number, vertically centred in its row
    c0 = sorted(c for c in chars if c[1] == 0)
    lines: list[list] = []
    for c in c0:
        if lines and abs(c[0] - lines[-1][0][0]) < 3:
            lines[-1].append(c)
        else:
            lines.append([c])
    anchors = []
    for ln in lines:
        t = "".join(x[4] for x in sorted(ln, key=lambda z: z[2])).strip()
        if t.isdigit():
            anchors.append((sum(x[0] for x in ln) / len(ln), int(t)))
    anchors.sort()
    ay = [a[0] for a in anchors]
    cells: dict = {}
    for gy, col, x0, x1, t in chars:
        i = bisect.bisect_left(ay, gy)
        cand = [j for j in (i - 1, i) if 0 <= j < len(ay)]
        if not cand:
            continue
        j = min(cand, key=lambda j: abs(ay[j] - gy))
        cells.setdefault((j, col), []).append((gy, x0, x1, t))

    rows = []
    for j, (_, sl) in enumerate(anchors):
        r = {"sl": sl}
        for ci, cn in enumerate(_PDF_COLS[1:], 1):
            items = sorted(cells.get((j, ci), []))
            ls: list[list] = []
            for it in items:
                if ls and abs(it[0] - ls[-1][0][0]) < 2.5:
                    ls[-1].append(it)
                else:
                    ls.append([it])
            txt = []
            for ln in ls:
                ln = sorted(ln, key=lambda z: z[1])
                s, px = "", None
                for it in ln:
                    if px is not None and it[1] - px > 1.0 and not s.endswith(" "):
                        s += " "
                    s += it[3]
                    px = it[2]
                txt.append(s)
            r[cn] = _clean(" ".join(txt))
        rows.append(r)

    df = pd.DataFrame(rows, columns=_PDF_COLS)
    # the code column holds "<12-digit code>" ; dob and gender live in their own columns
    df["code"] = df["code"].str.extract(r"(\d{12})", expand=False).fillna(df["code"])
    df["status"], df["remarks"], df["cat_override"], df["ews_override"] = "Active", "", "", ""
    meta.update({"pages": n_pages, "rows_found": len(df), "kind": "PDF"})
    return {"name": name, "key": hashlib.sha1(data).hexdigest()[:10], "meta": meta, "rows": df}


def _norm_status(v) -> str:
    s = str(v or "").strip()
    low = s.lower().replace(".", "").replace(" ", "")
    if low in ("", "active", "yes", "continuing", "studying"):
        return "Active"
    if low in ("tc", "transfer", "transfercertificate", "tcissued"):
        return "TC"
    if low in ("discontinued", "discontinue", "dropout", "droppedout", "left", "dc"):
        return "Discontinued"
    return s if s.lower().startswith("other") else f"Other: {s}"


def read_roll(name: str, data: bytes) -> dict:
    """Read back an Excel 'student details' file made by this tool (possibly edited by a teacher)."""
    try:
        sheets = pd.read_excel(io.BytesIO(data), sheet_name=None, dtype=str, keep_default_na=False)
    except Exception as e:
        raise ValueError(f"{name}: cannot open this Excel file ({e})")
    if "Student List" not in sheets or "Info" not in sheets:
        raise ValueError(f"{name}: not a student-details file made by this tool "
                         "(sheets 'Info' and 'Student List' are missing).")
    info = {}
    for _, r in sheets["Info"].iterrows():
        k = str(r.iloc[0]).strip()
        if k:
            info[k] = str(r.iloc[1]).strip() if len(r) > 1 else ""
    if info.get("Format") != ROLL_FORMAT:
        raise ValueError(f"{name}: unknown file format '{info.get('Format', '')}'.")
    sl = sheets["Student List"]
    need = ["Name", "Candidate Code", "Gender", "Community", "Religion", "Fee Concession", "Status"]
    miss = [c for c in need if c not in sl.columns]
    if miss:
        raise ValueError(f"{name}: columns missing in 'Student List': {', '.join(miss)}")
    sl = sl[sl["Name"].astype(str).str.strip() != ""].copy()
    rows = pd.DataFrame(index=sl.index)
    rev = {v: k for k, v in _FRIENDLY.items()}
    for friendly, key in rev.items():
        rows[key] = sl[friendly].astype(str).str.strip() if friendly in sl.columns else ""
    rows["sl"] = pd.to_numeric(rows["sl"], errors="coerce").fillna(0).astype(int)
    rows["status"] = rows["status"].map(_norm_status)
    rows = rows.reset_index(drop=True)
    batch = re.search(r"(\d{4})", info.get("Batch", ""))
    meta = {"kind": "Excel", "rows_found": len(rows), "semester": info.get("Semester in list", ""),
            "level": info.get("Level", ""), "programme": info.get("Programme", ""),
            "discipline": info.get("Discipline", ""), "year": info.get("Year of study", ""),
            "batch": int(batch.group(1)) if batch else None, "source": info.get("Source file", ""),
            "college": info.get("College", ""), "discipline_raw": ""}
    return {"name": name, "key": hashlib.sha1(data).hexdigest()[:10], "meta": meta, "rows": rows}


def rows_for_editor(rows: pd.DataFrame, cfg: dict) -> pd.DataFrame:
    """Rows in friendly column names plus read-only 'Category used / EWS used / Check' for the on-screen editor."""
    d = rows.rename(columns=_FRIENDLY)[[_FRIENDLY[k] for k in _ROW_KEYS]].copy()
    d["Status"] = d["Status"].map(_norm_status)
    cl = classify_frame(d, cfg)
    out = d[["Sl.No", "Name", "Candidate Code", "Gender", "Caste", "Religion", "Community", "Fee Concession",
             "Status", "Remarks", "Category override", "EWS override"]].copy()
    out["Category used"] = cl["Category"].values
    out["EWS used"] = cl["EWS"].values
    out["Check"] = ["; ".join(f) for f in cl["_flags"]]
    return out


def rows_from_editor(edited: pd.DataFrame, original: pd.DataFrame) -> pd.DataFrame:
    """Copy the teacher's edits (same rows, same order) back into the internal row format."""
    new = original.copy()
    for friendly in ["Gender", "Religion", "Community", "Fee Concession", "Status", "Remarks",
                     "Category override", "EWS override"]:
        key = {v: k for k, v in _FRIENDLY.items()}[friendly]
        new[key] = edited[friendly].fillna("").astype(str).values
    new["status"] = new["status"].map(_norm_status)
    return new


# --------------------------------------------------------------------------
# 2. Meta (level / programme / year of study) for each PDF
# --------------------------------------------------------------------------
def _split_discipline(raw: str, cfg: dict) -> tuple[str, str, str]:
    """'FYUGP Botany (1010)' -> (level, 'Botany', '1010')."""
    code = ""
    m = re.search(r"\((\d+)\)\s*$", raw)
    if m:
        code = m.group(1)
        raw = raw[: m.start()].strip()
    level, parts = "", raw.split()
    if parts and parts[0].upper() in cfg["level_prefixes"]:
        level = cfg["level_prefixes"][parts[0].upper()]
        raw = " ".join(parts[1:])
    return level, raw.strip(), code


def _lookup_programme(level: str, discipline: str, cfg: dict) -> str:
    table = cfg["programme_map"].get(level, {})
    d = re.sub(r"\s+", " ", discipline).strip().lower()
    base = re.split(r"\s+-\s*|\s*-\s+|\(", d)[0].strip()  # 'Commerce -Finance Stream' -> 'commerce'
    for k, v in table.items():
        if k.lower() in (d, base):
            return v
    for k, v in table.items():  # e.g. 'Commerce (Finance)' / 'Commerce Finance Stream'
        if k != "*" and (d.startswith(k.lower() + " ") or base.startswith(k.lower() + " ")):
            return v
    return table.get("*", "")


def default_meta(parsed: list[dict], cfg: dict) -> pd.DataFrame:
    recs = []
    for p in parsed:
        m = p["meta"]
        if m.get("kind") == "Excel":  # a student-details file made earlier by this tool
            level = m.get("level") or "UG"
            disc = m.get("discipline", "")
            prog = m.get("programme") or _lookup_programme(level, disc, cfg)
            batch = m.get("batch")
            year = str(m.get("year", "")).strip()
            if level != "PhD":  # the sidebar choice always wins over the year saved inside the file
                if cfg.get("fixed_year_of_study"):
                    year = str(int(cfg["fixed_year_of_study"]))
                elif batch:
                    year = str(cfg["survey_year_start"] - int(batch) + 1)
            src = "Excel"
        else:
            level, disc, _code = _split_discipline(m.get("discipline_raw", ""), cfg)
            batch = re.search(r"(\d{4})", m.get("batch_text", ""))
            batch = int(batch.group(1)) if batch else None
            level = level or "UG"
            prog = _lookup_programme(level, disc, cfg)
            if level == "PhD":
                year = "All"
            elif cfg.get("fixed_year_of_study"):
                year = str(int(cfg["fixed_year_of_study"]))
            elif batch:
                year = str(cfg["survey_year_start"] - batch + 1)
            else:
                year = ""
            src = "PDF"
        recs.append({
            "File": p["name"],
            "Source": src,
            "Level": level,
            "Programme": prog,
            "Discipline": disc,
            "Batch": batch,
            "Year of study": year,
            "Semester in list": m.get("semester", ""),
            "Students": len(p["rows"]),
        })
    return pd.DataFrame(recs)


# --------------------------------------------------------------------------
# 3. Classification of each student
# --------------------------------------------------------------------------
def _gender(v: str) -> str:
    s = (v or "").strip().upper()
    if s in ("M", "MALE"):
        return "M"
    if s in ("F", "FEMALE"):
        return "F"
    if s in ("T", "TG", "TRANSGENDER", "O", "OTHER", "OTHERS"):
        return "T"
    return ""


def _fee(v: str) -> str:
    s = (v or "").strip().lower()
    if s in ("yes", "y", "true", "1"):
        return "Yes"
    if s in ("no", "n", "false", "0", "", "none", "nan"):
        return "No"
    return "?"


_CAT_OVERRIDE = {"GENERAL": "General", "SC": "SC", "ST": "ST", "OBC": "OBC"}


def _classify_row(r, cfg: dict) -> dict:
    flags = []
    gender, fee = _gender(r["Gender"]), _fee(r["Fee Concession"])
    comm = (r["Community"] or "").strip()
    category, rule_ews = "UNMAPPED", False
    for rule in list(cfg.get("extra_community_rules", [])) + list(cfg["community_rules"]):
        if re.search(rule["pattern"], comm, flags=re.I):
            category, rule_ews = rule["category"], bool(rule.get("ews"))
            break
    ov = _CAT_OVERRIDE.get(str(r.get("Category override", "")).strip().upper())
    if ov:
        category = ov
    elif category == "UNMAPPED":
        flags.append(f"Community not recognised: '{comm}' - set 'Category override'")
    ews = "No"
    if category == "General" and (rule_ews or (cfg.get("ews_from_fee_concession") and fee == "Yes")):
        ews = "Yes"
    if rule_ews:   # the student chose EWS as the community: check it against fee concession and category
        if ov and ov != "General":
            flags.append(f"EWS selected as community but category overridden to {ov} - EWS not counted")
        elif fee != "Yes":
            flags.append("EWS selected as community but no fee concession - check the EWS certificate")
    eo = str(r.get("EWS override", "")).strip().lower()
    if eo in ("yes", "y"):
        if category == "General":
            ews = "Yes"
        else:
            flags.append("EWS override ignored - EWS applies only to General")
    elif eo in ("no", "n"):
        ews = "No"
    if gender == "":
        flags.append("Gender not recognised")
    if fee == "?":
        flags.append("Fee concession value not recognised (treated as No)")
    rel = (r["Religion"] or "").lower()
    minority, mcomm = "", ""
    if any(re.search(p, rel) for p in cfg["muslim_patterns"]):
        minority, mcomm = "Muslim", "Muslims"
    else:
        for name, pats in cfg["other_minority"].items():
            if any(re.search(p, rel) for p in pats):
                minority, mcomm = "Other", name
                break
    if not rel:
        flags.append("Religion missing")
    if category == "SC" and mcomm in ("Muslims", "Christians"):
        flags.append(f"SC with religion {r['Religion']} - verify the certificate")
    return {"Category": category, "EWS": ews, "Minority": minority,
            "Minority Community": mcomm, "_flags": flags}


def _obc_type(community) -> str:
    """OBC is split for the reports: SEBC (community 'SEBC-...'), OEC (other eligible communities) and other OBC."""
    c = str(community)
    if re.search(r"\bsebc\b", c, flags=re.I):
        return "SEBC"
    if re.search(r"\boec\b|other\s*eligible", c, flags=re.I):
        return "OEC"
    return "OBC"


def classify_frame(d: pd.DataFrame, cfg: dict) -> pd.DataFrame:
    """d uses the friendly column names. Returns Category, EWS, Minority, Minority Community, _flags."""
    recs = [_classify_row(r, cfg) for _, r in d.iterrows()]
    return pd.DataFrame(recs, index=d.index, columns=["Category", "EWS", "Minority", "Minority Community", "_flags"])


EXTRA_COLS = ["Date of Birth", "Address", "Mobile", "Email", "Category override", "EWS override", "Source File"]


def build_students(parsed: list[dict], meta: pd.DataFrame, cfg: dict) -> pd.DataFrame:
    frames = []
    by_name = {p["name"]: p for p in parsed}
    order = meta.copy()
    if "Source" not in order:
        order["Source"] = "PDF"
    # a corrected Excel file wins over the original PDF of the same list
    order = order.assign(_o=(order["Source"] != "Excel").astype(int)).sort_values("_o", kind="stable")
    for _, m in order.iterrows():
        rows_ = by_name[m["File"]]["rows"]
        flag_ = rows_["flag"].astype(str).values if "flag" in rows_.columns else [""] * len(rows_)
        d = rows_.rename(columns=_FRIENDLY)
        d = d[[_FRIENDLY[k] for k in _ROW_KEYS]].copy()
        d["_flag"] = flag_
        d["Gender"] = d["Gender"].map(_gender)
        d["Fee Concession"] = d["Fee Concession"].map(_fee)
        d["Status"] = d["Status"].map(_norm_status)
        d["Level"] = m["Level"]
        d["Programme"] = m["Programme"]
        d["Discipline"] = m["Discipline"]
        ys = str(m["Year of study"]).strip()
        d["Year of study"] = int(ys) if ys.isdigit() else (ys or "?")
        d["Batch"] = m["Batch"]
        d["Source File"] = m["File"]
        frames.append(d)
    if not frames:
        return pd.DataFrame(columns=STUDENT_COLS + EXTRA_COLS)
    df = pd.concat(frames, ignore_index=True)
    # same student listed twice for the same discipline / batch (e.g. two semester lists): keep one
    dup_same = df.duplicated(["Level", "Discipline", "Batch", "Candidate Code"], keep="first")
    df = df[~dup_same].reset_index(drop=True)
    cl = classify_frame(df, cfg)
    for c in ["Category", "EWS", "Minority", "Minority Community"]:
        df[c] = cl[c].values
    # SEBC (community starts with 'SEBC') versus other OBC; both are OBC
    df["OBC Type"] = [_obc_type(cm) if cat == "OBC" else "" for cm, cat in zip(df["Community"], df["Category"])]
    active = df["Status"] == "Active"
    n_active = df[active].groupby("Candidate Code").size()
    multi = active & df["Candidate Code"].map(n_active).fillna(0).gt(1) & df["Candidate Code"].ne("")
    checks = []
    for i in range(len(df)):
        if not active.iloc[i]:  # TC / discontinued students are left out, so nothing to check
            checks.append("")
            continue
        r = df.iloc[i]
        f = list(cl["_flags"].iloc[i])
        if str(r_flag := df["_flag"].iloc[i]).strip():
            f.append(str(r_flag).strip())
        if multi.iloc[i]:
            f.append("Candidate appears in more than one discipline list - count once")
        if not r["Programme"]:
            f.append("Programme not set")
        y = r["Year of study"]
        top_year = {"UG": 4, "PG": 2}.get(r["Level"])
        if top_year and not (isinstance(y, Integral) and 1 <= y <= top_year):
            f.append(f"Year of study {y} outside 1-{top_year} - check the batch / academic session")
        if r["Level"] == "PG" and not (isinstance(y, Integral) and 1 <= y <= 2):
            f.append(f"Year of study {y} outside 1-2")
        checks.append("; ".join(f))
    df["Check"] = checks
    return df[STUDENT_COLS + EXTRA_COLS]


# --------------------------------------------------------------------------
# 4. Counting helpers (each count is written to Excel as a live COUNTIFS formula
#    AND with its computed value, so the numbers show even before recalculation)
# --------------------------------------------------------------------------
@dataclass
class Spec:
    level: str
    programme: str
    discipline: str
    year: object  # int or "All"
    batch: object
    title: str  # e.g. "Year 2 (Batch 2024)"
    extra: dict = field(default_factory=dict)  # e.g. {"Batch": 2025} for Ph.D. Grid A

    def crit(self) -> dict:
        c = {"Level": self.level, "Programme": self.programme, "Discipline": self.discipline,
             "Year of study": self.year, "Status": "Active"}
        c.update(self.extra)
        return c


def make_specs(students: pd.DataFrame, cfg: dict) -> list[Spec]:
    specs = []
    if students.empty:
        return specs
    keys = students.groupby(["Level", "Programme", "Discipline", "Year of study"], sort=False)["Batch"].agg(
        lambda s: sorted(set(s)))
    order = {"UG": 0, "PG": 1, "PhD": 2}
    items = sorted(keys.items(), key=lambda kv: (order.get(kv[0][0], 9), kv[0][2].lower(), str(kv[0][3])))
    for (level, prog, disc, year), batches in items:
        b = ", ".join(str(x) for x in batches)
        if level == "PhD":
            specs.append(Spec(level, prog, disc, year, b, "Ph.D. Grid B: all scholars of all years (includes Grid A)"))
            specs.append(Spec(level, prog, disc, year, b,
                              f"Ph.D. Grid A: scholars newly admitted in {cfg['survey_label']}",
                              {"Batch": cfg["survey_year_start"]}))
        else:
            specs.append(Spec(level, prog, disc, year, b, f"Year {year} (Batch {b})"))
    return specs


class Counter:
    """Builds COUNTIFS formulas against the 'Students' sheet and the matching values."""

    def __init__(self, df: pd.DataFrame):
        self.df = df
        self.n = len(df)
        self.col = {c: xl_col_to_name(i) for i, c in enumerate(STUDENT_COLS)}
        self._arr, self._cache, self._res = {}, {}, {}

    def _m(self, k, v, ne=False):
        key = (k, v, ne)
        m = self._cache.get(key)
        if m is None:
            a = self._arr[k]
            m = (a != v) if ne else (a == v)
            self._cache[key] = m
        return m

    def __call__(self, crit: dict):
        key = tuple(sorted((k, repr(v)) for k, v in crit.items()))
        hit = self._res.get(key)
        if hit is not None:
            return hit
        mask = None
        parts = []
        for k, v in crit.items():
            if k not in self._arr:
                self._arr[k] = self.df[k].to_numpy(dtype=object)
            if isinstance(v, tuple) and v[0] == "ne":  # "not equal to"
                m = self._m(k, v[1], True)
                lit = f'"<>{str(v[1]).replace(chr(34), chr(34) * 2)}"'
            else:
                m = self._m(k, v)
                lit = f'"{str(v).replace(chr(34), chr(34) * 2)}"' if isinstance(v, str) else str(v)
            mask = m if mask is None else (mask & m)
            c = self.col[k]
            parts.append(f"Students!${c}$2:${c}${self.n + 1},{lit}")
        cnt = int(mask.sum()) if mask is not None else self.n
        out = ("=COUNTIFS(" + ",".join(parts) + ")", cnt)
        self._res[key] = out
        return out


def _row_block_crit(spec: Spec, blk: str, rowkey: str, g: str):
    rc = ROW_CRIT[rowkey]
    if rc is None:
        return None
    c = spec.crit()
    c.update(BLOCK_CRIT[blk])
    c.update(rc)
    c["Gender"] = g
    return c


def grid_values(students: pd.DataFrame, specs: list[Spec]) -> pd.DataFrame:
    """Plain DataFrame of the consolidated grid (for the on-screen preview)."""
    cnt = Counter(students)
    recs = []
    for s in specs:
        for rk, rl in ROWS:
            rec = {"Level": s.level, "Programme": s.programme, "Discipline": s.discipline,
                   "Year": s.title, "Row": rl}
            for blk, _ in BLOCKS:
                for g, gl in GENDERS:
                    name = f"{blk} {gl}"
                    if ROW_CRIT[rk] is None:
                        rec[name] = None
                    elif blk == "TOTAL":
                        rec[name] = sum(cnt(_row_block_crit(s, b, rk, g))[1] for b in CORE_BLOCKS)
                    else:
                        rec[name] = cnt(_row_block_crit(s, blk, rk, g))[1]
            recs.append(rec)
    out = pd.DataFrame(recs)
    num = [c for c in out.columns if c not in ("Level", "Programme", "Discipline", "Year", "Row")]
    out[num] = out[num].astype("Int64")
    return out


# --------------------------------------------------------------------------
# 5. Excel writing
# --------------------------------------------------------------------------
HEAD_FILL, SUB_FILL, NOTE_FILL, NA_FILL = "#D9E2F3", "#EDEDED", "#FFF4D6", "#F2F2F2"


def _formats(wb):
    base = {"font_name": "Arial", "font_size": 10, "border": 1, "valign": "vcenter"}

    def f(**kw):
        d = dict(base)
        d.update(kw)
        return wb.add_format(d)

    return {
        "title": wb.add_format({"font_name": "Arial", "font_size": 12, "bold": True, "font_color": "#1F3864"}),
        "sub": wb.add_format({"font_name": "Arial", "font_size": 9, "italic": True, "font_color": "#595959"}),
        "head": f(bold=True, bg_color=HEAD_FILL, align="center", text_wrap=True),
        "headl": f(bold=True, bg_color=HEAD_FILL, align="left", text_wrap=True),
        "subhead": f(bold=True, bg_color=SUB_FILL, align="center", font_size=9),
        "label": f(bold=True, bg_color=SUB_FILL),
        "num": f(align="center"),
        "numb": f(align="center", bold=True, bg_color="#F7F9FD"),
        "na": f(align="center", bg_color=NA_FILL, font_color="#808080"),
        "txt": f(),
        "wrap": f(text_wrap=True, valign="top"),
        "ok": f(align="center", bold=True, font_color="#2E7D32"),
        "plain": wb.add_format({"font_name": "Arial", "font_size": 10}),
        "note": wb.add_format({"font_name": "Arial", "font_size": 9, "bg_color": NOTE_FILL, "text_wrap": True,
                               "valign": "top", "border": 1}),
        "warn": wb.add_format({"font_name": "Arial", "font_size": 10, "bold": True, "font_color": "#B71C1C"}),
    }


def _landscape(ws, rows_to_repeat=None):
    ws.set_landscape()
    ws.set_paper(9)  # A4
    ws.fit_to_pages(1, 0)
    ws.set_margins(left=0.4, right=0.4, top=0.5, bottom=0.5)
    if rows_to_repeat is not None:
        ws.repeat_rows(*rows_to_repeat)


def _students_sheet(wb, fm, students: pd.DataFrame):
    students = students[STUDENT_COLS]
    ws = wb.add_worksheet("Students")
    for c, h in enumerate(STUDENT_COLS):
        ws.write(0, c, h, fm["head"])
    for r, row in enumerate(students.itertuples(index=False), start=1):
        for c, v in enumerate(row):
            if v is None or (isinstance(v, float) and pd.isna(v)):
                ws.write_blank(r, c, None, fm["txt"])
            else:
                ws.write(r, c, v, fm["txt"])
    widths = [6, 28, 15, 8, 22, 10, 24, 10, 12, 7, 28, 22, 8, 7, 10, 6, 9, 20, 50, 24, 9]
    for c, w in enumerate(widths):
        ws.set_column(c, c, w)
    ws.freeze_panes(1, 2)
    ws.autofilter(0, 0, max(len(students), 1), len(STUDENT_COLS) - 1)
    _landscape(ws, (0, 0))
    return ws


def _block_headers(ws, fm, r0, c0, first_blocks=BLOCKS):
    """Two header rows: block names merged over Male/Female/Trans."""
    c = c0
    for blk, _ in first_blocks:
        ws.merge_range(r0, c, r0, c + 2, BLOCK_TITLES[blk], fm["head"])
        for k, (_, gl) in enumerate(GENDERS):
            ws.write(r0 + 1, c + k, gl, fm["subhead"])
        c += 3


def _write_grid_block(ws, fm, cnt: Counter, spec: Spec, r0: int, positions: dict) -> int:
    ws.merge_range(r0, 0, r0, 18, f"{spec.level}  |  {spec.programme or '(programme not set)'}  |  "
                                 f"{spec.discipline}  |  {spec.title}", fm["title"])
    ws.merge_range(r0 + 1, 0, r0 + 2, 0, "", fm["head"])
    _block_headers(ws, fm, r0 + 1, 1)
    r = r0 + 3
    cell_of = {}
    for rk, rl in ROWS:
        ws.write(r, 0, rl, fm["label"])
        for bi, (blk, _) in enumerate(BLOCKS):
            for gi, (g, _) in enumerate(GENDERS):
                col = 1 + bi * 3 + gi
                if ROW_CRIT[rk] is None:
                    ws.write_blank(r, col, None, fm["na"])
                    continue
                if blk == "TOTAL":
                    refs = [xl_rowcol_to_cell(r, 1 + CORE_BLOCKS_IDX[b] * 3 + gi) for b in CORE_BLOCKS]
                    val = sum(cnt(_row_block_crit(spec, b, rk, g))[1] for b in CORE_BLOCKS)
                    ws.write_formula(r, col, "=" + "+".join(refs), fm["numb"], val)
                else:
                    f, v = cnt(_row_block_crit(spec, blk, rk, g))
                    ws.write_formula(r, col, f, fm["num"], v)
        cell_of[rk] = r
        r += 1
    base = spec.crit()
    f_all, v_all = cnt(dict(base))
    f_un, v_un = cnt({**base, "Category": "UNMAPPED"})
    f_om, v_om = cnt({k: v for k, v in base.items() if k != "Status"} | {"Status": ("ne", "Active")})
    ws.merge_range(r, 0, r, 6, "Active students counted in this block (all categories):", fm["plain"])
    ws.write_formula(r, 7, f_all, fm["numb"], v_all)
    ws.merge_range(r, 8, r, 10, "Not classified:", fm["plain"])
    ws.write_formula(r, 11, f_un, fm["warn"] if v_un else fm["numb"], v_un)
    ws.merge_range(r, 12, r, 16, "Left out (TC / discontinued):", fm["plain"])
    ws.write_formula(r, 17, f_om, fm["numb"], v_om)
    ws.merge_range(r + 1, 0, r + 1, 18,
                   "PwBD is not in the University list - fill it from your disability records. "
                   "Total = General + SC + ST + OBC (EWS is inside General). "
                   "EWS = General students with fee concession (proxy - confirm with EWS certificates).",
                   fm["note"])
    ws.set_row(r + 1, 28)
    positions[(spec.level, spec.discipline, spec.year, spec.title)] = {"other": cell_of["other"], "r": r0}
    return r + 3


CORE_BLOCKS_IDX = {b: [x[0] for x in BLOCKS].index(b) for b in CORE_BLOCKS}


def _write_breakup_block(ws, fm, cnt: Counter, spec: Spec, r0: int, grid_ref: dict | None) -> int:
    ws.merge_range(r0, 0, r0, 18, f"Other Minority breakup  |  {spec.level}  |  {spec.programme or '(programme not set)'}  "
                                  f"|  {spec.discipline}  |  {spec.title}", fm["title"])
    ws.merge_range(r0 + 1, 0, r0 + 2, 0, "Community (Other Minority)", fm["head"])
    _block_headers(ws, fm, r0 + 1, 1)
    r = r0 + 3
    first = r
    for comm in OTHER_COMMUNITIES:
        ws.write(r, 0, comm, fm["label"])
        for bi, (blk, _) in enumerate(BLOCKS):
            for gi, (g, _) in enumerate(GENDERS):
                col = 1 + bi * 3 + gi
                if blk == "TOTAL":
                    refs = [xl_rowcol_to_cell(r, 1 + CORE_BLOCKS_IDX[b] * 3 + gi) for b in CORE_BLOCKS]
                    val = sum(cnt({**spec.crit(), **BLOCK_CRIT[b], "Minority Community": comm, "Gender": g})[1]
                              for b in CORE_BLOCKS)
                    ws.write_formula(r, col, "=" + "+".join(refs), fm["numb"], val)
                else:
                    f, v = cnt({**spec.crit(), **BLOCK_CRIT[blk], "Minority Community": comm, "Gender": g})
                    ws.write_formula(r, col, f, fm["num"], v)
        r += 1
    ws.write(r, 0, "Total (must equal Other Minority row)", fm["label"])
    for col in range(1, 19):
        top, bot = xl_rowcol_to_cell(first, col), xl_rowcol_to_cell(r - 1, col)
        blk = BLOCKS[(col - 1) // 3][0]
        g = GENDERS[(col - 1) % 3][0]
        if blk == "TOTAL":
            val = sum(cnt({**spec.crit(), **BLOCK_CRIT[b], "Minority": "Other", "Gender": g})[1] for b in CORE_BLOCKS)
        else:
            val = cnt({**spec.crit(), **BLOCK_CRIT[blk], "Minority": "Other", "Gender": g})[1]
        ws.write_formula(r, col, f"=SUM({top}:{bot})", fm["numb"], val)
    tot_row = r
    r += 2
    # simple version = Part C of the department template (no gender split)
    ws.merge_range(r, 0, r, 5, "Part C view (all genders together)", fm["title"])
    r += 1
    heads = ["Community (Other Minority)", "General (incl. EWS)", "SC", "ST", "OBC", "Total"]
    for c, h in enumerate(heads):
        ws.write(r, c, h, fm["headl"] if c == 0 else fm["head"])
    r += 1
    first_s = r
    for comm in OTHER_COMMUNITIES:
        ws.write(r, 0, comm, fm["label"])
        for ci, b in enumerate(CORE_BLOCKS, start=1):
            f, v = cnt({**spec.crit(), **BLOCK_CRIT[b], "Minority Community": comm})
            ws.write_formula(r, ci, f, fm["num"], v)
        v = sum(cnt({**spec.crit(), **BLOCK_CRIT[b], "Minority Community": comm})[1] for b in CORE_BLOCKS)
        ws.write_formula(r, 5, f"=SUM({xl_rowcol_to_cell(r, 1)}:{xl_rowcol_to_cell(r, 4)})", fm["numb"], v)
        r += 1
    ws.write(r, 0, "Total", fm["label"])
    col_tot = [sum(cnt({**spec.crit(), **BLOCK_CRIT[b], "Minority Community": c})[1] for c in OTHER_COMMUNITIES)
               for b in CORE_BLOCKS]
    for ci in range(1, 6):
        val = col_tot[ci - 1] if ci < 5 else sum(col_tot)
        ws.write_formula(r, ci, f"=SUM({xl_rowcol_to_cell(first_s, ci)}:{xl_rowcol_to_cell(r - 1, ci)})",
                         fm["numb"], val)
    r += 1
    if grid_ref is not None:
        other_row = grid_ref["other"]
        tot_first = 1 + 5 * 3  # first TOTAL column in the grid sheet
        rng = f"'Enrolment Grid'!{xl_rowcol_to_cell(other_row, tot_first)}:{xl_rowcol_to_cell(other_row, tot_first + 2)}"
        expect = sum(cnt({**spec.crit(), **BLOCK_CRIT[b], "Minority": "Other"})[1] for b in CORE_BLOCKS)
        ws.merge_range(r, 0, r, 3, "Check against Other Minority row of the grid:", fm["plain"])
        ws.write_formula(r, 4, f'=IF({xl_rowcol_to_cell(r - 1, 5)}=SUM({rng}),"OK","MISMATCH")', fm["ok"], "OK")
        r += 1
    return r + 2


def _rules_sheet(wb, fm, cfg):
    ws = wb.add_worksheet("Rules used")
    ws.set_column(0, 0, 120)
    lines = [
        "How the counts were made",
        "1. Gender comes from the list (M / F / T).",
        "2. Category comes from the 'Community' column of the list, not from caste or religion:",
        "     'General' -> General;  'Scheduled Castes' -> SC;  'Scheduled Tribes' -> ST;",
        "     anything starting 'SEBC-...', 'OEC' (other eligible communities), OBC or Other Backward -> OBC.",
        "     A community that matches none of these is left as UNMAPPED and flagged in the Students sheet.",
        "3. EWS = General students whose Fee Concession is 'Yes'. This is a proxy. official returns count EWS by EWS certificate:"
        " verify the 'EWS = Yes' students in the Students sheet before you submit.",
        "4. Muslim Minority = religion Islam/Muslim. Other Minority = Christian, Sikh, Buddhist, Jain, Zoroastrian (Parsi)."
        " Both are counted inside the student's own category block and again in the minority row.",
        "5. Total = General + SC + ST + OBC (EWS is part of General, so it is not added again).",
        "6. Fee concession row = students with Fee Concession 'Yes' in each block.",
        "7. PwBD is not available in the list; those cells are left blank on purpose.",
        "8. Every number in the grid is a live COUNTIFS formula on the 'Students' sheet. If you correct a student's"
        " Category / EWS / Minority there, the grid updates.",
        "9. Personal details not needed for counting (date of birth, address, phone, e-mail) are not copied into these files.",
    ]
    lines += ["", cfg.get("credit_line", "")]
    for i, t in enumerate(lines):
        ws.write(i, 0, t, fm["title"] if i == 0 else fm["plain"])


def _checks_sheet(wb, fm, checks: pd.DataFrame):
    ws = wb.add_worksheet("Checks")
    for c, h in enumerate(checks.columns):
        ws.write(0, c, h, fm["head"])
    for r, row in enumerate(checks.itertuples(index=False), start=1):
        for c, v in enumerate(row):
            ws.write(r, c, "" if v is None else v, fm["txt"])
    for c, w in enumerate([34, 8, 22, 8, 10, 10, 10, 10, 12, 36, 40]):
        ws.set_column(c, c, w)
    ws.freeze_panes(1, 0)


# --------------------------------------------------------------------------
# E-Grantz / other scholarships / pass details sheets (category summary + student list)
# --------------------------------------------------------------------------
_BASE_LIST = ["Name", "Candidate Code", "Gender", "Programme", "Discipline", "Year of study", "Batch", "Category", "EWS",
              "OBC Type", "Community", "Minority", "Fee Concession"]
_FEE_GROUPS_X = [("All students", [], lambda d: pd.Series(True, index=d.index)),
                 ("With fee concession", [("Fee Concession", '"Yes"')], lambda d: d["Fee Concession"] == "Yes"),
                 ("Without fee concession", [("Fee Concession", '"<>Yes"')], lambda d: d["Fee Concession"] != "Yes")]


def category_frame(df: pd.DataFrame, groups=None) -> pd.DataFrame:
    """The category table (rows = CAT_ITEMS, columns = group x Male/Female/Trans/Total) worked out in pandas."""
    groups = groups or _FEE_GROUPS_X
    rows = []
    for label, crit in CAT_ITEMS:
        rec = {"Category": label.strip()}
        for gt, _, gm in groups:
            gmask = gm(df) if len(df) else pd.Series(dtype=bool)
            tot = 0
            for gc, gn in GENDERS:
                m = gmask & (df["Gender"] == gc) if len(df) else gmask
                for k, v in crit.items():
                    m = m & (df[k] == v) if len(df) else m
                rec[(gt, gn)] = int(m.sum()) if len(df) else 0
                tot += rec[(gt, gn)]
            rec[(gt, "Total")] = tot
        rows.append(rec)
    t = pd.DataFrame(rows).set_index("Category")
    t.columns = pd.MultiIndex.from_tuples(t.columns)
    return t


def _category_block(ws, fm, r0: int, L: dict, first: int, last: int, df: pd.DataFrame, groups) -> int:
    """Category table at row r0 with live COUNTIFS on the list below (columns L, Excel rows first..last)."""
    last = max(last, first)

    def rng(col):
        return f"${L[col]}${first}:${L[col]}${last}"

    ws.merge_range(r0, 0, r0 + 1, 0, "Category", fm["head"])
    for k, (gt, _, _) in enumerate(groups):
        ws.merge_range(r0, 1 + k * 4, r0, 4 + k * 4, gt, fm["head"])
        for gi, h in enumerate(["Male", "Female", "Trans", "Total"]):
            ws.write(r0 + 1, 1 + k * 4 + gi, h, fm["subhead"])
    r = r0 + 2
    for label, crit in CAT_ITEMS:
        ws.write(r, 0, label, fm["label"])
        for k, (gt, gcrit, gmask) in enumerate(groups):
            gm = gmask(df) if len(df) else None
            tot = 0
            for gi, (gc, _) in enumerate(GENDERS):
                m = (gm & (df["Gender"] == gc)) if len(df) else None
                parts = [f'{rng("Gender")},"{gc}"']
                for kk, vv in crit.items():
                    parts.append(f'{rng(kk)},"{vv}"')
                    if len(df):
                        m = m & (df[kk] == vv)
                for cn, lit in gcrit:
                    parts.append(f"{rng(cn)},{lit}")
                v = int(m.sum()) if len(df) else 0
                tot += v
                ws.write_formula(r, 1 + k * 4 + gi, "=COUNTIFS(" + ",".join(parts) + ")", fm["num"], v)
            refs = [xl_rowcol_to_cell(r, 1 + k * 4 + gi) for gi in range(3)]
            ws.write_formula(r, 4 + k * 4, f"=SUM({refs[0]}:{refs[2]})", fm["numb"], tot)
        r += 1
    return r


def _recipient_sheet(wb, fm, name: str, title: str, note: str, df: pd.DataFrame, extra_cols: list, groups,
                     amount_col: str | None = None, by_name: str | None = None, cfg: dict | None = None):
    ws = wb.add_worksheet(name)
    cols = _BASE_LIST + extra_cols
    L = {c: xl_col_to_name(i + 1) for i, c in enumerate(cols)}          # column 0 is Sl
    df = df.sort_values(["Level", "Programme", "Discipline", "Year of study", "Name"],
                        key=lambda x: x.astype(str)).reset_index(drop=True)
    n = len(df)
    ws.write(0, 0, f"{title}: {n} students  |  academic session {cfg['survey_label']}", fm["title"])
    ws.write(1, 0, note, fm["sub"])
    r = 3
    # rows needed between the category table and the list
    after = 2 + len(CAT_ITEMS) + 1
    names = []
    if by_name:
        names = sorted({str(x) for x in df[by_name] if str(x).strip()})
    extra_rows = (1 if amount_col else 0) + ((len(names) + 3) if names else 0)
    head_row = r + after + extra_rows + 1
    first, last = head_row + 2, head_row + 1 + n            # Excel rows of the list
    rr = _category_block(ws, fm, r, L, first, last, df, groups)
    rr += 1
    if amount_col:
        c = L[amount_col]
        tot = float(pd.to_numeric(df[amount_col], errors="coerce").fillna(0).sum())
        ws.write(rr, 0, f"Total amount (Rs, annual)", fm["label"])
        ws.write_formula(rr, 1, f"=SUM(${c}${first}:${c}${max(last, first)})", fm["numb"], tot)
        rr += 1
    if names:
        rr += 1
        for ci_, h in enumerate([by_name, "Students", "Total amount (Rs)"]):
            ws.write(rr, ci_, h, fm["head"])
        rr += 1
        nm, am = L[by_name], L[amount_col or "Scholarship amount"]
        for nmv in names:
            sub = df[df[by_name].astype(str) == nmv]
            lit = nmv.replace('"', '""')
            ws.write_string(rr, 0, nmv, fm["txt"])
            ws.write_formula(rr, 1, f'=COUNTIF(${nm}${first}:${nm}${max(last, first)},"{lit}")', fm["num"], len(sub))
            ws.write_formula(rr, 2, f'=SUMIF(${nm}${first}:${nm}${max(last, first)},"{lit}",'
                                    f'${am}${first}:${am}${max(last, first)})', fm["num"],
                             float(pd.to_numeric(sub["Scholarship amount"], errors="coerce").fillna(0).sum()))
            rr += 1
    ws.write(head_row, 0, "Sl", fm["head"])
    for c, h in enumerate(cols, start=1):
        ws.write(head_row, c, h, fm["head"])
    for i, row in enumerate(df.itertuples(index=False), start=1):
        ws.write_number(head_row + i, 0, i, fm["txt"])
        for c, h in enumerate(cols, start=1):
            v = df.iloc[i - 1][h]
            if v is None or (isinstance(v, float) and pd.isna(v)):
                v = ""
            if isinstance(v, (int, float)) and not isinstance(v, bool) and h in ("E-Grantz amount", "Scholarship amount"):
                ws.write_number(head_row + i, c, float(v), fm["num"])
            elif isinstance(v, Integral) and not isinstance(v, bool):
                ws.write_number(head_row + i, c, int(v), fm["txt"])
            else:
                ws.write_string(head_row + i, c, str(v), fm["txt"])
    ws.set_column(0, 0, 34)
    for c, h in enumerate(cols, start=1):
        ws.set_column(c, c, 26 if h in ("Name", "Discipline", "Community", "Scholarship name") else 14)
    ws.autofilter(head_row, 0, head_row + max(n, 1), len(cols))
    _landscape(ws)
    return ws


def add_recipient_sheets(wb, fm, students: pd.DataFrame, cfg: dict):
    """E-Grantz, Other Scholarships and Pass Details sheets, when the form answers were passed in (extras)."""
    if "E-Grantz" not in students.columns:
        return
    act = students[students["Status"] == "Active"].copy()
    for c in ("E-Grantz amount", "Scholarship amount"):
        act[c] = pd.to_numeric(act[c], errors="coerce").fillna(0.0)
    for c in ("E-Grantz", "Other scholarship", "Completed duration", "Passed all exams", "Within minimum period",
              "Passed within minimum period", "Scholarship name", "Pass check"):
        act[c] = act[c].fillna("").astype(str)
    act["Answered completion"] = act["Answered completion"].fillna(False).astype(bool)
    _recipient_sheet(
        wb, fm, "E-Grantz", "E-Grantz recipients",
        "Students who said they receive E-Grantz in the form, with the amount received annually. Category table as in the "
        "Category Overview: with / without fee concession.",
        act[act["E-Grantz"] == "Yes"], ["E-Grantz amount"], _FEE_GROUPS_X, amount_col="E-Grantz amount", cfg=cfg)
    _recipient_sheet(
        wb, fm, "Other Scholarships", "Students receiving other scholarships",
        "Scholarships other than E-Grantz, with the name given in the approval letter and the annual amount.",
        act[act["Other scholarship"] == "Yes"], ["Scholarship name", "Scholarship amount"], _FEE_GROUPS_X,
        amount_col="Scholarship amount", by_name="Scholarship name", cfg=cfg)
    pass_groups = [("Answered (total)", [], lambda d: pd.Series(True, index=d.index)),
                   ("Passed all examinations", [("Passed all exams", '"Yes"')], lambda d: d["Passed all exams"] == "Yes"),
                   ("Passed within minimum period", [("Passed within minimum period", '"Yes"')],
                    lambda d: d["Passed within minimum period"] == "Yes")]
    _recipient_sheet(
        wb, fm, "Pass Details", "Course completion and pass details",
        "Students who answered the course-completion questions. 'Passed within minimum period' = passed all "
        "examinations AND completed within the minimum period (Honours 4 years, Degree 3 years, PG 2 years).",
        act[act["Answered completion"]],
        ["Completed duration", "Passed all exams", "Within minimum period", "Passed within minimum period",
         "Pass check"], pass_groups, cfg=cfg)



def write_discipline_workbook(students: pd.DataFrame, specs: list[Spec], checks: pd.DataFrame, cfg: dict) -> bytes:
    buf = io.BytesIO()
    wb = xlsxwriter.Workbook(buf, {"in_memory": True})
    fm = _formats(wb)
    cnt = Counter(students)
    ws = wb.add_worksheet("Enrolment Grid")
    ws.set_column(0, 0, 32)
    ws.set_column(1, 18, 8.5)
    _landscape(ws)
    ws.write(0, 0, f"Student enrolment grid {cfg['survey_label']} (Regular mode)  |  {cfg['college_name']}", fm["title"])
    pos: dict = {}
    r = 2
    for s in specs:
        r = _write_grid_block(ws, fm, cnt, s, r, pos)
    ws2 = wb.add_worksheet("Minority Breakup")
    ws2.set_column(0, 0, 34)
    ws2.set_column(1, 18, 8.5)
    _landscape(ws2)
    r = 0
    for s in specs:
        r = _write_breakup_block(ws2, fm, cnt, s, r, pos[(s.level, s.discipline, s.year, s.title)])
    add_category_sheets(wb, fm, cnt, students, specs, cfg)
    add_recipient_sheets(wb, fm, students, cfg)
    _scst_sheet(wb, fm, sc_st_without_fee(students))
    _students_sheet(wb, fm, students)
    _checks_sheet(wb, fm, checks)
    _rules_sheet(wb, fm, cfg)
    wb.close()
    return buf.getvalue()


def sc_st_without_fee(students: pd.DataFrame) -> pd.DataFrame:
    """Active SC / ST students whose Fee Concession is not 'Yes' (for the principal to look at)."""
    m = (students["Status"] == "Active") & students["Category"].isin(["SC", "ST"]) & (students["Fee Concession"] != "Yes")
    cols = ["Name", "Candidate Code", "Level", "Programme", "Discipline", "Batch", "Gender", "Community",
            "Category", "Fee Concession"]
    return students.loc[m, cols].reset_index(drop=True)


CAT_ITEMS = [
    ("Total students", {}),
    ("General (incl. EWS)", {"Category": "General"}),
    ("   of which EWS", {"EWS": "Yes"}),
    ("SC", {"Category": "SC"}),
    ("ST", {"Category": "ST"}),
    ("SEBC", {"OBC Type": "SEBC"}),
    ("OEC", {"OBC Type": "OEC"}),
    ("OBC (other than SEBC and OEC)", {"OBC Type": "OBC"}),
    ("Total OBC (SEBC + OEC + OBC)", {"Category": "OBC"}),
    ("Not classified", {"Category": "UNMAPPED"}),
    ("Muslim minority (out of total)", {"Minority": "Muslim"}),
    ("Other minority (out of total)", {"Minority": "Other"}),
]
FEE_GROUPS = [("All students", None), ("With fee concession", "Yes"), ("Without fee concession", ("ne", "Yes"))]
CAT_LISTS = [("General", {"Category": "General"}), ("EWS", {"EWS": "Yes"}), ("SC", {"Category": "SC"}),
             ("ST", {"Category": "ST"}), ("SEBC", {"OBC Type": "SEBC"}), ("OEC", {"OBC Type": "OEC"}), ("OBC other", {"OBC Type": "OBC"}),
             ("Not classified", {"Category": "UNMAPPED"})]
SELECTORS = [("Level", "Level (UG / PG / PhD)"), ("Programme", "Programme"), ("Discipline", "Discipline"),
             ("Batch", "Admission batch (academic session)"), ("Year of study", "Year of study")]


def _fee_cols(ws, fm, r, c0, cnt, base: dict, cat: dict, sel_refs: dict | None):
    """Writes 3 groups x (Male, Female, Trans, Total) for one category row. Returns nothing."""
    cells = {}
    for gi_grp, (_, fee) in enumerate(FEE_GROUPS):
        for gi, (g, _) in enumerate(GENDERS):
            col = c0 + gi_grp * 4 + gi
            crit = {"Status": "Active", **base, **cat, "Gender": g}
            if fee is not None and gi_grp == 1:
                crit["Fee Concession"] = fee
            if gi_grp == 2:  # without = all - with
                a, w = cells[(0, gi)], cells[(1, gi)]
                ws.write_formula(r, col, f"={xl_rowcol_to_cell(r, a[0])}-{xl_rowcol_to_cell(r, w[0])}", fm["num"],
                                 a[1] - w[1])
                cells[(2, gi)] = (col, a[1] - w[1])
                continue
            f, v = cnt(crit)
            if sel_refs:  # replace the fixed values of the selector fields by the criteria cells
                parts = []
                for k, vv in crit.items():
                    cl = cnt.col[k]
                    lit = sel_refs[k] if k in sel_refs else (
                        f'"{vv}"' if isinstance(vv, str) else str(vv))
                    parts.append(f"Students!${cl}$2:${cl}${cnt.n + 1},{lit}")
                for k, ref in sel_refs.items():
                    if k not in crit:
                        cl = cnt.col[k]
                        parts.append(f"Students!${cl}$2:${cl}${cnt.n + 1},{ref}")
                f = "=COUNTIFS(" + ",".join(parts) + ")"
            ws.write_formula(r, col, f, fm["num"], v)
            cells[(gi_grp, gi)] = (col, v)
    for gi_grp in range(3):
        refs = [xl_rowcol_to_cell(r, c0 + gi_grp * 4 + gi) for gi in range(3)]
        ws.write_formula(r, c0 + gi_grp * 4 + 3, "=SUM(" + refs[0] + ":" + refs[2] + ")", fm["numb"],
                         sum(cells[(gi_grp, gi)][1] for gi in range(3)))


def _group_headers(ws, fm, r, c0):
    for k, (t, _) in enumerate(FEE_GROUPS):
        ws.merge_range(r, c0 + k * 4, r, c0 + k * 4 + 3, t, fm["head"])
        for gi, h in enumerate(["Male", "Female", "Trans", "Total"]):
            ws.write(r + 1, c0 + k * 4 + gi, h, fm["subhead"])


def _overview_sheet(wb, ws, fm, cnt: Counter, students: pd.DataFrame, cfg: dict):
    """Pick Level / Programme / Discipline / Admission batch / Year of study from the drop-downs: the table recalculates."""
    act = students[students["Status"] == "Active"]
    lists = wb.add_worksheet("Lists")
    lists.hide()
    ws.write(0, 0, f"Category overview with fee concession - active students  |  Academic session {cfg['survey_label']}", fm["title"])
    ws.write(1, 0, "Choose from the yellow drop-downs (All = no filter). The table below recalculates. "
                   "TC / discontinued students are left out. Total OBC = SEBC + OEC + other OBC. "
                   "EWS is a part of General.", fm["sub"])
    sel_fmt = wb.add_format({"font_name": "Arial", "font_size": 10, "bold": True, "bg_color": "#FFF2CC", "border": 1})
    sel_refs = {}
    for i, (key, label) in enumerate(SELECTORS):
        vals = sorted({x for x in act[key] if x not in ("", None)}, key=lambda x: (isinstance(x, str), str(x)))
        lists.write(0, i, "All")
        for j, v in enumerate(vals, start=1):
            lists.write(j, i, v)
        r = 3 + i
        ws.write(r, 0, label, fm["label"])
        ws.write(r, 1, "All", sel_fmt)
        ws.merge_range(r, 1, r, 2, "All", sel_fmt)
        col = xl_col_to_name(i)
        ws.data_validation(r, 1, r, 1, {"validate": "list", "source": f"=Lists!${col}$1:${col}${len(vals) + 1}"})
        # criteria cell (hidden column M): "<>" = anything
        ws.write_formula(r, 12, f'=IF(B{r + 1}="All","<>",B{r + 1})', fm["txt"], "<>")
        sel_refs[key] = f"$M${r + 1}"
    ws.set_column(12, 12, None, None, {"hidden": True})
    y0 = cfg["survey_year_start"]
    note = f"Academic session: {cfg['survey_label']}"
    if not cfg.get("fixed_year_of_study"):
        note += f"  |  admission batch {y0} = Year 1, {y0 - 1} = Year 2, {y0 - 2} = Year 3, {y0 - 3} = Year 4"
    ws.write(8, 0, note, fm["sub"])
    _group_headers(ws, fm, 10, 1)
    ws.merge_range(10, 0, 11, 0, "Category", fm["head"])
    r = 12
    for label, crit in CAT_ITEMS:
        ws.write(r, 0, label, fm["label"])
        _fee_cols(ws, fm, r, 1, cnt, {}, crit, sel_refs)
        r += 1
    ws.write(r + 1, 0, cfg.get("credit_line", ""), fm["sub"])
    ws.set_column(0, 0, 36)
    ws.set_column(1, 12, 9)
    ws.freeze_panes(12, 1)
    _landscape(ws, (0, 0))


def _category_report_sheet(wb, fm, cnt: Counter, specs: list):
    ws = wb.add_worksheet("Category Report")
    lead = ["Level", "Programme", "Discipline", "Year", "Batch", "Category"]
    for c, h in enumerate(lead):
        ws.merge_range(0, c, 1, c, h, fm["head"])
    _group_headers(ws, fm, 0, 6)
    r = 2
    for s in specs:
        if s.level == "PhD" and s.extra:  # Grid A is a subset of Grid B; report all scholars once
            continue
        base = {k: v for k, v in s.crit().items() if k != "Status"}
        for label, crit in CAT_ITEMS:
            for c, v in enumerate([s.level, s.programme, s.discipline, "All" if s.level == "PhD" else s.year,
                                   s.batch, label.strip()]):
                ws.write(r, c, v, fm["label"] if c == 5 else fm["txt"])
            _fee_cols(ws, fm, r, 6, cnt, base, crit, None)
            r += 1
    ws.set_column(0, 0, 7)
    ws.set_column(1, 1, 26)
    ws.set_column(2, 2, 22)
    ws.set_column(3, 4, 8)
    ws.set_column(5, 5, 28)
    ws.set_column(6, 17, 8.5)
    ws.freeze_panes(2, 6)
    ws.autofilter(1, 0, max(r - 1, 2), 17)
    _landscape(ws, (0, 0))


LIST_COLS = ["Name", "Candidate Code", "Gender", "Level", "Programme", "Discipline", "Year of study", "Batch",
             "Community", "Religion", "Fee Concession", "Check"]


def _category_list_sheets(wb, fm, students: pd.DataFrame):
    act = students[students["Status"] == "Active"]
    widths = [6, 28, 15, 8, 7, 26, 22, 8, 7, 26, 10, 12, 30]
    for name, crit in CAT_LISTS:
        m = pd.Series(True, index=act.index)
        for k, v in crit.items():
            m &= act[k] == v
        sub = act[m].sort_values(["Level", "Discipline", "Year of study", "Name"], key=lambda x: x.astype(str))
        if sub.empty:
            continue
        ws = wb.add_worksheet(f"List {name}")
        yes = int((sub["Fee Concession"] == "Yes").sum())
        ws.write(0, 0, f"{name}: {len(sub)} students  |  fee concession Yes: {yes}, not Yes: {len(sub) - yes}", fm["title"])
        for c, h in enumerate(["Sl"] + LIST_COLS):
            ws.write(2, c, h, fm["head"])
        for r, row in enumerate(sub[LIST_COLS].itertuples(index=False), start=3):
            ws.write(r, 0, r - 2, fm["txt"])
            for c, v in enumerate(row, start=1):
                ws.write(r, c, "" if v is None or (isinstance(v, float) and pd.isna(v)) else v, fm["txt"])
        for c, w in enumerate(widths):
            ws.set_column(c, c, w)
        ws.freeze_panes(3, 2)
        ws.autofilter(2, 0, 2 + len(sub), len(LIST_COLS))
        _landscape(ws, (2, 0))


def add_category_sheets(wb, fm, cnt, students, specs, cfg, ov=None):
    if ov is None:
        ov = wb.add_worksheet("Category Overview")
    _overview_sheet(wb, ov, fm, cnt, students, cfg)
    _category_report_sheet(wb, fm, cnt, specs)
    _category_list_sheets(wb, fm, students)


def _scst_sheet(wb, fm, df: pd.DataFrame):
    ws = wb.add_worksheet("SC-ST without fee concession")
    ws.write(0, 0, "Active SC / ST students whose Fee Concession is not 'Yes' - please verify against fee records "
                   "(informational: they are still counted in the grid)", fm["warn"])
    if df.empty:
        ws.write(2, 0, "None - every SC / ST student has a fee concession.", fm["ok"])
        ws.set_column(0, 0, 60)
        return
    for c, h in enumerate(df.columns):
        ws.write(2, c, h, fm["head"])
    for r, row in enumerate(df.itertuples(index=False), start=3):
        for c, v in enumerate(row):
            ws.write(r, c, "" if v is None or (isinstance(v, float) and pd.isna(v)) else v, fm["txt"])
    for c, w in enumerate([28, 15, 7, 26, 22, 8, 8, 24, 9, 12]):
        ws.set_column(c, c, w)
    ws.freeze_panes(3, 1)



def write_consolidated_workbook(students: pd.DataFrame, specs: list[Spec], checks: pd.DataFrame, cfg: dict) -> bytes:
    buf = io.BytesIO()
    wb = xlsxwriter.Workbook(buf, {"in_memory": True})
    fm = _formats(wb)
    cnt = Counter(students)
    ov = wb.add_worksheet("Category Overview")  # first sheet; filled below
    lead = ["Level", "Programme", "Discipline", "Year", "Batch", "Row"]
    names = [f"{BLOCK_TITLES[b].split(' (')[0]} {gl}" for b, _ in BLOCKS for _, gl in GENDERS]

    # --- flat grid
    ws = wb.add_worksheet("Enrolment (All)")
    for c, h in enumerate(lead + names):
        ws.write(0, c, h, fm["head"])
    r = 1
    tot_rows = {}
    for si, s in enumerate(specs):
        for rk, rl in ROWS:
            if rk == "total":
                tot_rows[si] = r
            for c, v in enumerate([s.level, s.programme, s.discipline, s.title, s.batch, rl]):
                ws.write(r, c, v, fm["label"] if c == 5 else fm["txt"])
            for bi, (blk, _) in enumerate(BLOCKS):
                for gi, (g, _) in enumerate(GENDERS):
                    col = 6 + bi * 3 + gi
                    if ROW_CRIT[rk] is None:
                        ws.write_blank(r, col, None, fm["na"])
                    elif blk == "TOTAL":
                        refs = [xl_rowcol_to_cell(r, 6 + CORE_BLOCKS_IDX[b] * 3 + gi) for b in CORE_BLOCKS]
                        val = sum(cnt(_row_block_crit(s, b, rk, g))[1] for b in CORE_BLOCKS)
                        ws.write_formula(r, col, "=" + "+".join(refs), fm["numb"], val)
                    else:
                        f, v = cnt(_row_block_crit(s, blk, rk, g))
                        ws.write_formula(r, col, f, fm["num"], v)
            r += 1
    ws.set_column(0, 0, 7)
    ws.set_column(1, 1, 26)
    ws.set_column(2, 2, 22)
    ws.set_column(3, 3, 34)
    ws.set_column(4, 4, 8)
    ws.set_column(5, 5, 28)
    ws.set_column(6, 23, 9)
    ws.set_row(0, 42)
    ws.freeze_panes(1, 6)
    ws.autofilter(0, 0, max(r - 1, 1), 23)
    _landscape(ws, (0, 0))

    # --- flat minority breakup
    ws = wb.add_worksheet("Minority Breakup (All)")
    for c, h in enumerate(["Level", "Programme", "Discipline", "Year", "Batch", "Other Minority Type"] + names):
        ws.write(0, c, h, fm["head"])
    r = 1
    for s in specs:
        for comm in OTHER_COMMUNITIES:
            for c, v in enumerate([s.level, s.programme, s.discipline, s.title, s.batch, comm]):
                ws.write(r, c, v, fm["label"] if c == 5 else fm["txt"])
            for bi, (blk, _) in enumerate(BLOCKS):
                for gi, (g, _) in enumerate(GENDERS):
                    col = 6 + bi * 3 + gi
                    if blk == "TOTAL":
                        refs = [xl_rowcol_to_cell(r, 6 + CORE_BLOCKS_IDX[b] * 3 + gi) for b in CORE_BLOCKS]
                        val = sum(cnt({**s.crit(), **BLOCK_CRIT[b], "Minority Community": comm, "Gender": g})[1]
                                  for b in CORE_BLOCKS)
                        ws.write_formula(r, col, "=" + "+".join(refs), fm["numb"], val)
                    else:
                        f, v = cnt({**s.crit(), **BLOCK_CRIT[blk], "Minority Community": comm, "Gender": g})
                        ws.write_formula(r, col, f, fm["num"], v)
            r += 1
    ws.set_column(0, 0, 7)
    ws.set_column(1, 1, 26)
    ws.set_column(2, 2, 22)
    ws.set_column(3, 3, 34)
    ws.set_column(4, 4, 8)
    ws.set_column(5, 5, 24)
    ws.set_column(6, 23, 9)
    ws.set_row(0, 42)
    ws.freeze_panes(1, 6)
    ws.autofilter(0, 0, max(r - 1, 1), 23)
    _landscape(ws, (0, 0))

    # --- summary
    ws = wb.add_worksheet("Summary")
    sh = ["Level", "Programme", "Discipline", "Year", "Batch", "Active students", "Male", "Female", "Trans",
          "General (incl. EWS)", "of which EWS", "SC", "ST", "OBC", "Not classified", "Muslim", "Other minority",
          "Fee concession", "Left out (TC / discontinued)", "Active rows with flags"]
    for c, h in enumerate(sh):
        ws.write(0, c, h, fm["head"])
    r = 1
    totals = {c: [] for c in range(5, 20)}
    for s in specs:
        for c, v in enumerate([s.level, s.programme, s.discipline, s.title, s.batch]):
            ws.write(r, c, v, fm["txt"])
        b = s.crit()
        items = [
            {}, {"Gender": "M"}, {"Gender": "F"}, {"Gender": "T"},
            {"Category": "General"}, {"EWS": "Yes"}, {"Category": "SC"}, {"Category": "ST"}, {"Category": "OBC"},
            {"Category": "UNMAPPED"}, {"Minority": "Muslim"}, {"Minority": "Other"}, {"Fee Concession": "Yes"},
        ]
        for k, extra in enumerate(items):
            f, v = cnt({**b, **extra})
            ws.write_formula(r, 5 + k, f, fm["num"], v)
            totals[5 + k].append(v)
        cc = cnt.col["Check"]
        sub = students
        m = pd.Series(True, index=sub.index)
        for kk, vv in b.items():
            m &= sub[kk] == vv
        v = int(((sub["Check"] != "") & m).sum())
        parts = [f"Students!${cnt.col[kk]}$2:${cnt.col[kk]}${cnt.n + 1},"
                 + (f'"{vv}"' if isinstance(vv, str) else str(vv)) for kk, vv in b.items()]
        parts.append(f'Students!${cc}$2:${cc}${cnt.n + 1},"<>"')
        ws.write_formula(r, 19, "=COUNTIFS(" + ",".join(parts) + ")", fm["num"], v)
        totals[19].append(v)
        f, v = cnt({**{k: x for k, x in b.items() if k != "Status"}, "Status": ("ne", "Active")})
        ws.write_formula(r, 18, f, fm["num"], v)
        totals[18].append(v)
        r += 1
    ws.write(r, 4, "All", fm["label"])
    for c in range(5, 20):
        ws.write_formula(r, c, f"=SUM({xl_rowcol_to_cell(1, c)}:{xl_rowcol_to_cell(r - 1, c)})", fm["numb"],
                         int(sum(totals[c])))
    ws.set_column(0, 0, 7)
    ws.set_column(1, 1, 26)
    ws.set_column(2, 2, 22)
    ws.set_column(3, 3, 34)
    ws.set_column(4, 19, 11)
    ws.set_row(0, 42)
    ws.freeze_panes(1, 3)
    _landscape(ws, (0, 0))

    _tally_sheet(wb, fm, cnt, students, specs, tot_rows)
    add_category_sheets(wb, fm, cnt, students, specs, cfg, ov)
    add_recipient_sheets(wb, fm, students, cfg)
    _scst_sheet(wb, fm, sc_st_without_fee(students))
    _students_sheet(wb, fm, students)
    _checks_sheet(wb, fm, checks)
    _rules_sheet(wb, fm, cfg)
    wb.close()
    return buf.getvalue()


def safe_name(s: str) -> str:
    s = re.sub(r"[^\w .\-]", "", str(s), flags=re.UNICODE)
    return re.sub(r"\s+", " ", s).strip() or "file"


def prog_tag(programme: str) -> str:
    """Short programme tag for file names: 'B.Sc. Honours (4 years)' -> 'BSc-Honours'; 'B.A. (3 years)' -> 'BA-Degree'."""
    p = str(programme)
    base = re.sub(r"\(.*?\)", "", p).replace(".", "").strip()
    hon = "Honours" in base or re.search(r"4\s*years", p) is not None
    base = base.replace("Honours", "").strip().replace(" ", "")
    ug = base[:1].upper() == "B" and len(base) <= 5
    return safe_name(base or "Prog").replace(" ", "") + ("-Honours" if hon else "-Degree" if ug else "")


def disc_plain(discipline: str) -> str:
    return str(discipline).split(" - ")[0]


def roll_filename(level, discipline, year, batch, session: str = "", programme: str = "") -> str:
    y = f"Year{year}" if str(year).isdigit() else "AllYears"
    ses = f"_{safe_name(session)}" if session else ""
    pr = f"_{prog_tag(programme)}" if programme else ""
    return f"{safe_name(level)}{pr}_{safe_name(disc_plain(discipline))}_{y}_Batch{batch}{ses}_students.xlsx"


def build_tally(students: pd.DataFrame, specs: list[Spec]) -> pd.DataFrame:
    """Student-details file vs enrolment grid, one row per list. Values only (the Excel Tally sheet uses formulas)."""
    cnt = Counter(students)
    recs = []
    for i, sp in enumerate(specs):
        if sp.extra:  # Ph.D. Grid A is a subset of Grid B
            continue
        base = {"Level": sp.level, "Discipline": sp.discipline, "Year of study": sp.year}
        grp = students[(students["Level"] == sp.level) & (students["Discipline"] == sp.discipline) &
                       (students["Year of study"] == sp.year)]
        files = [roll_filename(sp.level, sp.discipline, sp.year, b) for b in sorted(set(grp["Batch"]), key=str)]
        rows = cnt(base)[1]
        omitted = cnt({**base, "Status": ("ne", "Active")})[1]
        active = cnt({**base, "Status": "Active"})[1]
        counted = sum(cnt(_row_block_crit(sp, b, "total", g))[1] for b in CORE_BLOCKS for g, _ in GENDERS)
        recs.append({
            "Level": sp.level, "Programme": sp.programme, "Discipline": sp.discipline, "Year": sp.title,
            "Student-details file": "; ".join(files), "Rows in details file": rows,
            "Left out (TC / discontinued)": omitted, "Active students": active,
            "Counted in enrolment grid": counted, "Active but not in grid": active - counted,
            "Result": "OK" if active == counted else "CHECK - see Students sheet (Check column)",
            "_spec": i,
        })
    return pd.DataFrame(recs)


def _tally_sheet(wb, fm, cnt: Counter, students: pd.DataFrame, specs: list[Spec], tot_rows: dict):
    tal = build_tally(students, specs)
    ws = wb.add_worksheet("Tally")
    heads = [c for c in tal.columns if c != "_spec"]
    for c, h in enumerate(heads):
        ws.write(0, c, h, fm["head"])
    r = 1
    first = 1
    for _, t in tal.iterrows():
        sp = specs[int(t["_spec"])]
        base = {"Level": sp.level, "Discipline": sp.discipline, "Year of study": sp.year}
        for c, h in enumerate(["Level", "Programme", "Discipline", "Year", "Student-details file"]):
            ws.write(r, c, t[h], fm["txt"])
        f, v = cnt(base)
        ws.write_formula(r, 5, f, fm["num"], v)
        f, v = cnt({**base, "Status": ("ne", "Active")})
        ws.write_formula(r, 6, f, fm["num"], v)
        f, v = cnt({**base, "Status": "Active"})
        ws.write_formula(r, 7, f, fm["num"], v)
        tr = tot_rows[int(t["_spec"])]
        refs = "+".join(f"'Enrolment (All)'!{xl_rowcol_to_cell(tr, 21 + k)}" for k in range(3))
        ws.write_formula(r, 8, "=" + refs, fm["numb"], int(t["Counted in enrolment grid"]))
        ws.write_formula(r, 9, f"={xl_rowcol_to_cell(r, 7)}-{xl_rowcol_to_cell(r, 8)}", fm["num"],
                         int(t["Active but not in grid"]))
        ws.write_formula(r, 10, f'=IF({xl_rowcol_to_cell(r, 9)}=0,"OK","CHECK - see Students sheet (Check column)")',
                         fm["ok"] if t["Result"] == "OK" else fm["warn"], t["Result"])
        r += 1
    ws.write(r, 4, "All lists", fm["label"])
    for c in range(5, 10):
        col = {5: "Rows in details file", 6: "Left out (TC / discontinued)", 7: "Active students",
               8: "Counted in enrolment grid", 9: "Active but not in grid"}[c]
        ws.write_formula(r, c, f"=SUM({xl_rowcol_to_cell(first, c)}:{xl_rowcol_to_cell(r - 1, c)})", fm["numb"],
                         int(tal[col].sum()) if len(tal) else 0)
    ok = bool((tal["Result"] == "OK").all()) if len(tal) else True
    ws.write_formula(r, 10, f'=IF({xl_rowcol_to_cell(r, 9)}=0,"ALL TALLY","CHECK")', fm["ok"] if ok else fm["warn"],
                     "ALL TALLY" if ok else "CHECK")
    ws.merge_range(r + 2, 0, r + 2, 10,
                   "Each student-details file lists every student of that list (Rows). Students marked TC / Discontinued are "
                   "left out of the count. The rest (Active) must equal 'Total students' in the enrolment grid. "
                   "A difference means some active students are not classified (community not recognised or gender missing): "
                   "fix them in the details file (Category override) and run again.", fm["note"])
    ws.set_row(r + 2, 44)
    for c, w in enumerate([7, 26, 20, 30, 44, 12, 14, 12, 14, 14, 36]):
        ws.set_column(c, c, w)
    ws.set_row(0, 42)
    ws.freeze_panes(1, 3)
    _landscape(ws, (0, 0))


def _col_letters(cols):
    return {c: xl_col_to_name(i) for i, c in enumerate(cols)}


def _roll_summary(ws, fm, g: pd.DataFrame, cfg: dict, cols: list, counted: pd.Series):
    """Category view for one discipline list: counts are COUNTIFS on the 'Student List' sheet, so Status edits update them."""
    n = len(g)
    last = n + 1
    first = g.iloc[0]
    L = _col_letters(cols)
    ws.write(0, 0, f"Summary - {first['Discipline']} ({first['Level']}), Year {first['Year of study']}, "
                   f"Batch {first['Batch']}  |  Academic session {cfg['survey_label']}", fm["title"])
    ws.write(1, 0, "Students counted in this academic session only (TC / Discontinued from this session or earlier "
                   "are left out). General includes EWS. Total OBC = SEBC + OEC + other OBC. "
                   "Grey category columns are worked out by the software.", fm["sub"])

    def rng(name):
        c = L[name]
        return f"'Student List'!${c}$2:${c}${last}"

    cat = g["Category"]
    items = [
        ("Total students", [], pd.Series(True, index=g.index)),
        ("General (incl. EWS)", [("Category (used)", '"General"')], cat == "General"),
        ("   of which EWS", [("EWS (used)", '"Yes"')], g["EWS"] == "Yes"),
        ("SC", [("Category (used)", '"SC"')], cat == "SC"),
        ("ST", [("Category (used)", '"ST"')], cat == "ST"),
        ("SEBC", [("OBC Type", '"SEBC"')], g["OBC Type"] == "SEBC"),
        ("OEC", [("OBC Type", '"OEC"')], g["OBC Type"] == "OEC"),
        ("OBC (other than SEBC and OEC)", [("OBC Type", '"OBC"')], g["OBC Type"] == "OBC"),
        ("Total OBC (SEBC + OEC + OBC)", [("Category (used)", '"OBC"')], cat == "OBC"),
        ("Not classified", [("Category (used)", '"UNMAPPED"')], cat == "UNMAPPED"),
        ("Muslim minority (out of total)", [("Minority", '"Muslim"')], g["Minority"] == "Muslim"),
        ("Other minority (out of total)", [("Minority", '"Other"')], g["Minority"] == "Other"),
    ]
    act = counted
    _group_headers(ws, fm, 3, 1)
    ws.merge_range(3, 0, 4, 0, "Category", fm["head"])
    r = 5
    for label, crit, mask in items:
        ws.write(r, 0, label, fm["label"])
        cells = {}
        for k, (_, fee) in enumerate(FEE_GROUPS):
            for gi, (gen, _) in enumerate(GENDERS):
                col = 1 + k * 4 + gi
                m = act & mask & (g["Gender"] == gen)
                if k == 2:
                    a_, w = cells[(0, gi)], cells[(1, gi)]
                    ws.write_formula(r, col, f"={xl_rowcol_to_cell(r, a_[0])}-{xl_rowcol_to_cell(r, w[0])}", fm["num"],
                                     a_[1] - w[1])
                    cells[(2, gi)] = (col, a_[1] - w[1])
                    continue
                parts = [f'{rng("Counted in session")},"Yes"', f'{rng("Gender")},"{gen}"'] + \
                        [f"{rng(c)},{lit}" for c, lit in crit]
                if k == 1:
                    parts.append(f'{rng("Fee Concession")},"Yes"')
                    m = m & (g["Fee Concession"] == "Yes")
                v = int(m.sum())
                ws.write_formula(r, col, "=COUNTIFS(" + ",".join(parts) + ")", fm["num"], v)
                cells[(k, gi)] = (col, v)
        for k in range(3):
            refs = [xl_rowcol_to_cell(r, 1 + k * 4 + gi) for gi in range(3)]
            ws.write_formula(r, 1 + k * 4 + 3, f"=SUM({refs[0]}:{refs[2]})", fm["numb"],
                             sum(cells[(k, gi)][1] for gi in range(3)))
        r += 1
    ws.write(r + 1, 0, "Students listed / left out", fm["label"])
    ws.write_formula(r + 1, 1, f"=COUNTA({rng('Name')})", fm["numb"], n)
    ws.write_formula(r + 1, 2, f'={xl_rowcol_to_cell(r + 1, 1)}-COUNTIF({rng("Counted in session")},"Yes")', fm["numb"],
                     int((~act).sum()))
    ws.set_column(0, 0, 36)
    ws.set_column(1, 12, 9)
    _landscape(ws, (0, 0))


def session_labels_around(start: int) -> list:
    return [f"{y}-{str(y + 1)[-2:]}" for y in range(start + 3, start - 6, -1)]


def write_roll_workbook(group: pd.DataFrame, cfg: dict, raw_status: dict | None = None, details: bool = True) -> bytes:
    """One discipline / batch: Summary, Info and the Student List (Status + From session are the editable columns).
    raw_status: {candidate code: {"status", "from_session", "remarks"}} as recorded in the status sheets, so a
    student who leaves in a later session shows TC / that session here yet is still counted in this one."""
    raw_status = raw_status or {}
    cols = [c for c in ROLL_COLS if details or c not in ROLL_PRIVATE]
    L = _col_letters(cols)
    ci = {h: i for i, h in enumerate(cols)}
    g = group.sort_values("Sl.No", kind="stable").reset_index(drop=True)
    first = g.iloc[0]
    label = cfg["survey_label"]
    # status as recorded, from-session, and whether the student is counted in this session
    rec_status, rec_from, rec_remarks = [], [], []
    for code, st_now, rem in zip(g["Candidate Code"], g["Status"], g["Remarks"]):
        rec = raw_status.get(str(code).strip().upper())
        if rec and rec["status"] != "Active":
            rec_status.append(rec["status"])
            rec_from.append(rec["from_session"])
            rec_remarks.append(rec.get("remarks", "") or rem)
        else:
            rec_status.append(st_now)
            rec_from.append("")
            rec_remarks.append(rem)
    g = g.assign(**{"_status": rec_status, "_from": rec_from, "_remarks": rec_remarks})
    counted = g["Status"].eq("Active")
    buf = io.BytesIO()
    wb = xlsxwriter.Workbook(buf, {"in_memory": True})
    fm = _formats(wb)
    edit_head = wb.add_format({"font_name": "Arial", "font_size": 10, "bold": True, "bg_color": "#FFE699",
                               "border": 1, "align": "center", "valign": "vcenter", "text_wrap": True})
    auto_head = wb.add_format({"font_name": "Arial", "font_size": 10, "bold": True, "bg_color": "#D9D9D9",
                               "border": 1, "align": "center", "valign": "vcenter", "text_wrap": True})
    edit_cell = wb.add_format({"font_name": "Arial", "font_size": 10, "border": 1, "bg_color": "#FFF9E5"})
    auto_cell = wb.add_format({"font_name": "Arial", "font_size": 10, "border": 1, "bg_color": "#F2F2F2",
                               "font_color": "#404040"})
    text_cell = wb.add_format({"font_name": "Arial", "font_size": 10, "border": 1, "num_format": "@"})

    summ = wb.add_worksheet("Summary")  # first sheet; filled below
    info = wb.add_worksheet("Info")
    n = len(g)
    last = n + 1
    rows_info = [
        ("Format", ROLL_FORMAT), ("College", cfg["college_name"]), ("Academic session", label),
        ("Level", first["Level"]), ("Programme", first["Programme"]), ("Discipline", first["Discipline"]),
        ("Year of study", str(first["Year of study"])), ("Batch (admission year)", str(first["Batch"])),
        ("Source", ", ".join(sorted(set(g["Source File"])))),
        ("Generated on", _dt.datetime.now().strftime("%d-%m-%Y %H:%M")),
        ("Contains personal details", "Yes - keep inside the college" if details else "No (teacher version)"),
    ]
    info.write(0, 0, "Student list - " + f"{first['Discipline']} ({first['Level']}), Year {first['Year of study']}, "
                                         f"Batch {first['Batch']}, session {label}", fm["title"])
    for i, (k, v) in enumerate(rows_info, start=2):
        info.write(i, 0, k, fm["label"])
        info.write_string(i, 1, str(v), fm["txt"])
    r0 = len(rows_info) + 3
    cnt_rng = f"'Student List'!${L['Counted in session']}$2:${L['Counted in session']}${last}"
    info.write(r0, 0, "Students listed", fm["label"])
    info.write_formula(r0, 1, f"=COUNTA('Student List'!$B$2:$B${last})", fm["numb"], n)
    act = int(counted.sum())
    info.write(r0 + 1, 0, f"Counted in session {label}", fm["label"])
    info.write_formula(r0 + 1, 1, f'=COUNTIF({cnt_rng},"Yes")', fm["numb"], act)
    info.write(r0 + 2, 0, "Left out (TC / Discontinued / Other)", fm["label"])
    info.write_formula(r0 + 2, 1, f"={xl_rowcol_to_cell(r0, 1)}-{xl_rowcol_to_cell(r0 + 1, 1)}", fm["numb"], n - act)
    info.merge_range(r0 + 4, 0, r0 + 11, 1,
                     "How to record a TC / discontinued student\n"
                     "1. Open the 'Student List' sheet. In the yellow Status column choose TC or Discontinued "
                     "(default is Active).\n"
                     "2. In the next yellow column, From session, choose the first academic session in which the "
                     "student is NOT in college (e.g. studied in 2024-25, TC in the next session: choose 2025-26). "
                     "Earlier sessions still count the student.\n"
                     "3. Remarks is optional (TC number, date). Use Category override / EWS override only when the "
                     "certificate differs from the form.\n"
                     "4. The college administrator copies these rows into a sheet (tab 2 onwards) of the response "
                     "workbook. Keep the column headings and the Candidate Code unchanged.\n"
                     "Grey columns are worked out by the software.", fm["note"])
    info.set_column(0, 0, 36)
    info.set_column(1, 1, 60)
    _landscape(info)

    _roll_summary(summ, fm, g, cfg, cols, counted)

    ws = wb.add_worksheet("Student List")
    src = {"Category (used)": "Category", "EWS (used)": "EWS", "OBC Type": "OBC Type", "Status": "_status", "From session": "_from",
           "Remarks": "_remarks"}
    text_cols = {"Candidate Code", "Date of Birth", "Mobile", "Caste", "From session"}
    start_y = int(cfg["survey_year_start"])
    for c, h in enumerate(cols):
        ws.write(0, c, h, edit_head if h in ROLL_EDITABLE else auto_head if h in ROLL_AUTO else fm["head"])
    for ri, (_, row) in enumerate(g.iterrows(), start=1):
        for c, h in enumerate(cols):
            if h == "Counted in session":
                f = (f'=IF(OR({L["Status"]}{ri + 1}="Active",{L["Status"]}{ri + 1}=""),"Yes",'
                     f'IF(AND({L["From session"]}{ri + 1}<>"",{L["From session"]}{ri + 1}>"{label}"),"Yes","No"))')
                ws.write_formula(ri, c, f, auto_cell, "Yes" if counted.iloc[ri - 1] else "No")
                continue
            v = row[src.get(h, h)]
            if v is None or (isinstance(v, float) and pd.isna(v)):
                v = ""
            fmt = edit_cell if h in ROLL_EDITABLE else auto_cell if h in ROLL_AUTO else \
                text_cell if h in text_cols else fm["txt"]
            if h == "Sl.No":
                ws.write_number(ri, c, int(v), fmt)
            else:
                ws.write_string(ri, c, str(v), fmt)
    widths = {"Sl.No": 6, "Name": 28, "Candidate Code": 15, "Date of Birth": 12, "Gender": 8, "Caste": 22,
              "Religion": 10, "Community": 26, "Fee Concession": 10, "Status": 14, "From session": 12, "Remarks": 24,
              "Category override": 12, "EWS override": 10, "Category (used)": 12, "EWS (used)": 9, "Minority": 9,
              "Minority Community": 18, "Check": 44, "Counted in session": 11, "Address": 40, "Mobile": 13, "Email": 26}
    for c, h in enumerate(cols):
        ws.set_column(c, c, widths.get(h, 12))
    ws.set_row(0, 32)
    ws.freeze_panes(1, 3)
    ws.autofilter(0, 0, max(n, 1), len(cols) - 1)
    ws.data_validation(1, ci["Status"], max(n, 1), ci["Status"],
                       {"validate": "list", "source": STATUS_CHOICES, "error_title": "Status",
                        "error_message": "Choose Active, TC, Discontinued or Other."})
    ws.data_validation(1, ci["From session"], max(n, 1), ci["From session"],
                       {"validate": "list", "source": session_labels_around(start_y), "ignore_blank": True,
                        "error_title": "From session", "error_message": "Choose an academic session such as 2025-26."})
    ws.data_validation(1, ci["Category override"], max(n, 1), ci["Category override"],
                       {"validate": "list", "source": ["General", "SC", "ST", "OBC"], "ignore_blank": True})
    ws.data_validation(1, ci["EWS override"], max(n, 1), ci["EWS override"],
                       {"validate": "list", "source": ["Yes", "No"], "ignore_blank": True})
    _landscape(ws, (0, 0))
    wb.close()
    return buf.getvalue()


# --------------------------------------------------------------------------
# 6. Checks table and the top-level builder
# --------------------------------------------------------------------------
CHECK_COLS = ["File", "Source", "Level", "Discipline", "Batch", "Year of study", "Rows read", "Highest Sl.No",
              "Missing Sl.No", "Left out (TC / discontinued)", "Active rows with flags", "Programme", "Note"]


def build_checks(parsed: list[dict], meta: pd.DataFrame, students: pd.DataFrame, cfg: dict) -> pd.DataFrame:
    by_name = {p["name"]: p for p in parsed}
    recs = []
    has_excel = {(m["Level"], m["Discipline"], m["Batch"]) for _, m in meta.iterrows() if m.get("Source") == "Excel"}
    for _, m in meta.iterrows():
        p = by_name[m["File"]]
        sl = sorted(p["rows"]["sl"].tolist())
        top = max(sl) if sl else 0
        missing = sorted(set(range(1, top + 1)) - set(sl))
        sub = students[(students["Level"] == m["Level"]) & (students["Discipline"] == m["Discipline"]) &
                       (students["Batch"] == m["Batch"])]
        notes = []
        if m.get("Source") == "PDF" and (m["Level"], m["Discipline"], m["Batch"]) in has_excel:
            notes.append("A corrected Excel file for this list was also uploaded - the Excel file is used, this PDF is ignored")
        if m.get("Source") != "Excel":
            if missing:
                notes.append("Serial numbers missing - rows may not have been read")
            if len(sl) != top:
                notes.append("Row count differs from highest serial number")
        ys = str(m["Year of study"]).strip()
        if m.get("Source") != "Excel" and m["Batch"] and m["Level"] != "PhD" and not cfg.get("fixed_year_of_study"):
            auto = str(cfg["survey_year_start"] - int(m["Batch"]) + 1)
            if ys != auto:
                notes.append(f"Year of study set to {ys}; Batch {int(m['Batch'])} would normally be Year {auto} "
                             f"in {cfg['survey_label']}")
        recs.append({
            "File": m["File"], "Source": m.get("Source", "PDF"), "Level": m["Level"], "Discipline": m["Discipline"],
            "Batch": m["Batch"], "Year of study": m["Year of study"], "Rows read": len(sl), "Highest Sl.No": top,
            "Missing Sl.No": ", ".join(map(str, missing)),
            "Left out (TC / discontinued)": int((p["rows"]["status"].map(_norm_status) != "Active").sum()),
            "Active rows with flags": int((sub["Check"] != "").sum()),
            "Programme": m["Programme"], "Note": "; ".join(notes) or "OK",
        })
    return pd.DataFrame(recs, columns=CHECK_COLS)


@dataclass
class Result:
    zip_bytes: bytes
    files: list
    students: pd.DataFrame
    checks: pd.DataFrame
    grid: pd.DataFrame
    tally: pd.DataFrame
    consolidated_bytes: bytes
    scst_no_fee: pd.DataFrame = None


def build_outputs(parsed: list[dict], meta: pd.DataFrame, cfg: dict, include_details: bool = True,
                  raw_status: dict | None = None, extras: pd.DataFrame | None = None) -> Result:
    """Everything in one ZIP: consolidated workbook, one grid workbook per discipline and one student list per
    discipline / year. include_details=False gives teachers the lists without date of birth, address, mobile, e-mail.
    Every file name carries the academic session."""
    ses = safe_name(cfg["survey_label"])
    students = build_students(parsed, meta, cfg)
    checks = build_checks(parsed, meta, students, cfg)
    specs = make_specs(students, cfg)
    if extras is not None and not extras.empty:   # E-Grantz / scholarship / completion answers for the extra sheets
        students = students.merge(extras.drop_duplicates("Candidate Code"), on="Candidate Code", how="left")
    zbuf = io.BytesIO()
    files = []
    cons = write_consolidated_workbook(students, specs, checks, cfg)
    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as z:
        cname = f"Consolidated_Enrolment_{ses}.xlsx"
        z.writestr(cname, cons)
        files.append(cname)
        done = set()
        for s in specs:
            key = (s.level, s.discipline)
            if key in done:
                continue
            done.add(key)
            sub = students[(students["Level"] == s.level) & (students["Discipline"] == s.discipline)].reset_index(drop=True)
            sspecs = [x for x in specs if (x.level, x.discipline) == key]
            ch = checks[(checks["Level"] == s.level) & (checks["Discipline"] == s.discipline)]
            data = write_discipline_workbook(sub, sspecs, ch, cfg)
            fname = (f"{safe_name(s.level)}_{prog_tag(s.programme)}_{safe_name(disc_plain(s.discipline))}_{ses}.xlsx")
            z.writestr(f"By_discipline/{fname}", data)
            files.append(f"By_discipline/{fname}")
        for (lv, pr, di, yr, ba), grp in students.groupby(["Level", "Programme", "Discipline", "Year of study", "Batch"],
                                                          sort=False):
            fname = "Student_lists/" + roll_filename(lv, di, yr, ba, cfg["survey_label"], pr)
            z.writestr(fname, write_roll_workbook(grp, cfg, raw_status, include_details))
            files.append(fname)
    return Result(zbuf.getvalue(), files, students, checks, grid_values(students, specs),
                  build_tally(students, specs).drop(columns=["_spec"], errors="ignore"), cons,
                  sc_st_without_fee(students))


def make_roll_for_list(p: dict, meta_row: dict, cfg: dict) -> tuple[str, bytes]:
    """Student-details Excel file for one uploaded list (used by the 'Download this list' button)."""
    m = pd.DataFrame([meta_row])
    if "Source" not in m:
        m["Source"] = "PDF"
    stu = build_students([p], m, cfg)
    if stu.empty:
        raise ValueError("this list has no students")
    r0 = stu.iloc[0]
    return (roll_filename(r0["Level"], r0["Discipline"], r0["Year of study"], r0["Batch"], cfg["survey_label"],
                          r0["Programme"]),
            write_roll_workbook(stu, cfg))
