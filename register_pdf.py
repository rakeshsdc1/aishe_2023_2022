"""
register_pdf.py - reads the University 'Register of Candidates' PDF (one course, one admission year), writes a
gender-entry Excel sheet for each course, and reads the completed sheets back for the reports.

The register has no gender column. Step 1 makes one Excel file per course with a Gender drop-down (Male / Female /
Other), plus the same Status / From session / Category override / EWS override columns as the other CampusLedger
student lists. Step 2 reads the completed files.

CampusLedger - IQAC Student Data Dashboard, Sanatana Dharma College, Alappuzha.
Developed by Dr. Rakesh Chandran S. B, IQAC Coordinator and Associate Professor of Physics. An IQAC SD College initiative.
"""
from __future__ import annotations

import io
import re
import zipfile

import pandas as pd
import xlsxwriter

import form_data as fd
import ledger_core as a

REG_FIELDS = ["sl", "code", "name", "studid", "dob", "religion", "caste", "community", "fee"]
LIST_COLS = ["Sl.No", "Course (register)", "Programme", "Discipline", "Admission Year", "Candidate Code", "Name",
             "Student ID", "Date of Birth", "Gender", "Religion", "Caste", "Community", "Fee Concession", "Status",
             "From session", "Remarks", "Category override", "EWS override"]
EDITABLE = {"Gender", "Status", "From session", "Remarks", "Category override", "EWS override"}
GENDER_CHOICES = ["Male", "Female", "Other"]
SHEET = "Student List"


def _clean(v) -> str:
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


# ----------------------------------------------------------------------------- course -> programme / discipline
_COURSE = re.compile(r"^\s*(B\.?\s*A|B\.?\s*Sc|B\.?\s*Com|M\.?\s*A|M\.?\s*Sc|M\.?\s*Com)\b\.?\s*(.*)$", re.I)


def course_info(course_text: str, adm_year, cfg: dict) -> dict:
    """'BA History' + 2023 -> UG, B.A. (3 years), History.  From 2024 the UG programme is the four-year Honours."""
    m = _COURSE.match(course_text or "")
    out = {"stream": "", "Level": "", "Programme": _clean(course_text), "Discipline": "", "problem": ""}
    if not m:
        out["problem"] = f"Course '{course_text}' is not recognised (expected something like 'BA History')."
        return out
    stream = re.sub(r"[\s.]", "", m.group(1)).upper()
    rest = _clean(re.sub(r"\(.*?\)", " ", m.group(2)))
    hon = bool(re.search(r"hon", m.group(2), re.I))
    pretty = {"BA": "B.A.", "BSC": "B.Sc.", "BCOM": "B.Com.", "MA": "M.A.", "MSC": "M.Sc.", "MCOM": "M.Com."}[stream]
    disc = "Commerce" if stream in ("BCOM", "MCOM") else fd.canon_discipline(rest, cfg)
    out.update(stream=pretty, Discipline=disc)
    if stream.startswith("M"):
        out.update(Level="PG", Programme="PG")
    else:
        start = cfg.get("fyugp_start_year")
        four = hon or (start and adm_year and int(adm_year) >= int(start))
        out.update(Level="UG", Programme=f"{pretty} Honours (4 years)" if four else f"{pretty} (3 years)")
    return out


# ----------------------------------------------------------------------------- PDF
def parse_register_pdf(data: bytes, filename: str, cfg: dict) -> dict:
    """Returns {file, course, course_code, adm_year, programme, discipline, level, students(DataFrame), problems}."""
    import pdfplumber
    problems, rows, head_text = [], [], ""
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        for pg in pdf.pages:
            head_text += (pg.extract_text() or "") + "\n"
            for tb in pg.extract_tables():
                for r in tb:
                    cells = [_clean(c) for c in r]
                    if len(cells) >= 9 and re.fullmatch(r"\d+\.?", cells[0]) and re.fullmatch(r"\d{8,}", cells[1]):
                        rows.append(cells[:9])
    if not head_text.strip():
        problems.append("This PDF has no text: it is a picture (screenshot or scan) of the register page. The app cannot "
                        "read it reliably. Open the register on the University site and save it again with Print > "
                        "Save as PDF (Chrome), then upload that file.")
    m_year = re.search(r"Register of Candidates\s*\((\d{4})\)", head_text)
    m_course = re.search(r"Course\s*:\s*(.+?)\s*\(\s*(\d+)\s*\)", head_text)
    m_col = re.search(r"College\s*:\s*(.+?)\s*\(\s*\d+\s*\)", head_text)
    course = _clean(m_course.group(1)) if m_course else ""
    ccode = m_course.group(2) if m_course else ""
    df = pd.DataFrame(rows, columns=REG_FIELDS)
    adm = int(m_year.group(1)) if m_year else None
    if adm is None and len(df):
        adm = 2000 + int(df["code"].iloc[0][3:5])          # code = course(3) + year(2) + college(3) + serial(3)
        problems.append(f"Admission year not found in the heading; taken from the candidate code: {adm}.")
    if head_text.strip() and not len(df):
        problems.append("No student rows were found. Is this the 'Register of Candidates' page saved as PDF?")
    if head_text.strip() and not course:
        problems.append("Course name not found in the heading.")
    if len(df):
        df["fee"] = df["fee"].map(lambda v: "Yes" if v.lower().startswith("y") else "No" if v.lower().startswith("n") else v)
        seq = df["sl"].str.rstrip(".").astype(int).tolist()
        gaps = sorted(set(range(1, max(seq) + 1)) - set(seq))
        if gaps:
            problems.append(f"Serial numbers missing in the PDF: {gaps[:10]} - some pages or rows may not have been saved.")
        dup = df[df["code"].duplicated(keep=False)]["code"].unique().tolist()
        if dup:
            problems.append(f"Repeated candidate codes: {dup[:5]}")
        bad = df[~df["dob"].str.fullmatch(r"\d{2}/\d{2}/\d{4}")]
        if len(bad):
            problems.append(f"{len(bad)} date(s) of birth not in dd/mm/yyyy form.")
    info = course_info(course, adm, cfg)
    if info["problem"] and course:
        problems.append(info["problem"])
    return {"file": filename, "course": course, "course_code": ccode, "adm_year": adm, "programme": info["Programme"],
            "discipline": info["Discipline"], "level": info["Level"], "stream": info["stream"],
            "college": _clean(m_col.group(1)) if m_col else "", "students": df, "problems": problems}


# ----------------------------------------------------------------------------- register already converted to Excel
_XL_KEYS = {"admnyear": "adm", "admissionyear": "adm", "yearofadmission": "adm", "slno": "sl", "sl": "sl", "no": "sl",
            "candidatecode": "code", "code": "code", "name": "name", "studid": "studid", "studentid": "studid",
            "studentidno": "studid", "dob": "dob", "dateofbirth": "dob", "religion": "religion", "caste": "caste",
            "community": "community", "comunity": "community", "concession": "fee", "feeconcession": "fee"}


def _fmt_dob(v) -> str:
    if hasattr(v, "strftime"):
        return v.strftime("%d/%m/%Y")
    s_ = _clean(v)
    m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})(?: 00:00:00)?", s_)
    return f"{m.group(3)}/{m.group(2)}/{m.group(1)}" if m else s_


def parse_register_excel(data: bytes, filename: str, cfg: dict) -> list[dict]:
    """A register converted to Excel: one sheet per course (sheet name = course, e.g. 'MSc Botany'), columns
    Admn Year, Sl No, Candidate Code, Name, Stud ID, DOB, Religion, Caste, Community, Concession.
    Returns one register dict for each sheet and admission year."""
    out = []
    book = pd.read_excel(io.BytesIO(data), sheet_name=None, dtype=object)
    for sheet, df in book.items():
        problems = []
        cmap = {}
        for c in df.columns:
            k = _XL_KEYS.get(re.sub(r"[^a-z0-9]", "", str(c).lower()))
            if k and k not in cmap:
                cmap[k] = c
        need = ["code", "name", "community", "fee"]
        miss = [k for k in need if k not in cmap]
        if miss:
            out.append({"file": f"{filename} / {sheet}", "course": str(sheet), "course_code": "", "adm_year": None,
                        "programme": "", "discipline": "", "level": "", "stream": "", "college": "",
                        "students": pd.DataFrame(columns=REG_FIELDS),
                        "problems": [f"Sheet '{sheet}' skipped: columns not found: {', '.join(miss)}."]})
            continue
        d = pd.DataFrame({f: (df[cmap[f]] if f in cmap else "") for f in REG_FIELDS + ["adm"]})
        d = d[d["code"].map(_clean).ne("") | d["name"].map(_clean).ne("")].copy()
        for f in REG_FIELDS + ["adm"]:
            d[f] = d[f].map(_fmt_dob) if f == "dob" else d[f].map(_clean)
        d["sl"] = d["sl"].str.replace(r"\.0$", "", regex=True)
        d["code"] = d["code"].str.replace(r"\.0$", "", regex=True)
        d["fee"] = d["fee"].map(lambda v: "Yes" if v.lower().startswith("y") else "No" if v.lower().startswith("n") else v)
        d["_year"] = pd.to_numeric(d["adm"].str.extract(r"(\d{4})")[0], errors="coerce")
        miss_y = d["_year"].isna()
        if miss_y.any():                                   # fall back to the year inside the candidate code
            d.loc[miss_y, "_year"] = 2000 + pd.to_numeric(d.loc[miss_y, "code"].str[3:5], errors="coerce")
        if d["_year"].isna().any():
            problems.append(f"{int(d['_year'].isna().sum())} row(s) without an admission year were left out.")
            d = d[d["_year"].notna()]
        for yr, g in d.groupby("_year"):
            g = g[REG_FIELDS].reset_index(drop=True)
            info = course_info(str(sheet), int(yr), cfg)
            pr = list(problems)
            if info["problem"]:
                pr.append(info["problem"])
            bad_code = g[g["code"].str[3:5] != str(int(yr))[2:]]
            if len(bad_code):
                pr.append(f"{len(bad_code)} candidate code(s) do not match admission year {int(yr)} "
                          f"(first: {bad_code['code'].iloc[0]}).")
            if g["code"].duplicated().any():
                pr.append(f"Repeated candidate codes: {g[g['code'].duplicated()]['code'].tolist()[:5]}")
            if (g["code"] == "").any():
                pr.append("Some rows have no candidate code.")
            bad = g[~g["dob"].str.fullmatch(r"\d{2}/\d{2}/\d{4}")]
            if len(bad):
                pr.append(f"{len(bad)} date(s) of birth not in dd/mm/yyyy form.")
            out.append({"file": f"{filename} / {sheet}", "course": str(sheet), "course_code": g["code"].iloc[0][:3],
                        "adm_year": int(yr), "programme": info["Programme"], "discipline": info["Discipline"],
                        "level": info["Level"], "stream": info["stream"], "college": "", "students": g,
                        "problems": pr})
    return out


# ----------------------------------------------------------------------------- gender sheet (Excel)
def group_regs(regs: list[dict]) -> dict:
    """One gender sheet per discipline: every admission year of the same course goes into the same file."""
    groups = {}
    for r in regs:
        if len(r["students"]):
            groups.setdefault((r["level"] or "UG", r["stream"] or r["course"], r["discipline"] or r["course"]), []).append(r)
    return {k: sorted(v, key=lambda x: x["adm_year"] or 0) for k, v in groups.items()}


def sheet_filename(group: list[dict]) -> str:
    r = group[0]
    ptag = re.sub(r"[^A-Za-z]", "", r["stream"]) if r["level"] == "PG" else a.prog_tag(r["programme"]).split("-")[0]
    years = sorted({int(x["adm_year"]) for x in group})
    yrs = "-".join(str(y) for y in years)
    return f"Gender_sheet_{a.safe_name(r['level'] or 'UG')}_{ptag}_{a.safe_name(r['discipline'] or r['course'])}_Adm{yrs}.xlsx"


def gender_sheet_bytes(group, cfg: dict) -> bytes:
    group = [group] if isinstance(group, dict) else group
    reg = group[0]
    df = pd.concat([g["students"].assign(reg_i=i) for i, g in enumerate(group)], ignore_index=True)
    buf = io.BytesIO()
    wb = xlsxwriter.Workbook(buf, {"in_memory": True})
    base = {"font_name": "Arial", "font_size": 10, "border": 1}
    f_edit_h = wb.add_format({**base, "bold": True, "bg_color": "#FFE699", "align": "center", "valign": "vcenter", "text_wrap": True})
    f_auto_h = wb.add_format({**base, "bold": True, "bg_color": "#D9D9D9", "align": "center", "valign": "vcenter", "text_wrap": True})
    f_edit = wb.add_format({**base, "bg_color": "#FFF9E5"})
    f_text = wb.add_format({**base, "num_format": "@"})
    f_auto = wb.add_format({**base, "bg_color": "#F2F2F2", "font_color": "#404040", "num_format": "@"})
    f_red = wb.add_format({"bg_color": "#F8CBAD"})
    info = wb.add_worksheet("Info")
    ws = wb.add_worksheet(SHEET)
    lines = [
        ("CampusLedger - gender sheet", None),
        ("College", cfg["college_name"]), ("Register file(s)", "; ".join(g["file"] for g in group)),
        ("Course (register)", reg["course"]),
        ("Programme", "; ".join(dict.fromkeys(g["programme"] for g in group))), ("Discipline", reg["discipline"]),
        ("Admission year(s)", ", ".join(str(g["adm_year"]) for g in group)), ("Students", str(len(df))),
        ("", None),
        ("What to do", None),
        ("1", "In the yellow Gender column choose Male, Female or Other for every student (cells left empty turn red)."),
        ("2", "TC / discontinued: choose the Status AND the From session (if From session is empty the student is "
              "treated as TC in ALL sessions and the row turns red as a reminder). From session = the first academic session in "
              "which the student is NOT in college (studied in 2024-25, TC in the next session = 2025-26)."),
        ("3", "Category override / EWS override only when the certificate differs from the register."),
        ("4", "Do not change the grey columns or the column headings. Save the file and upload it in Step 2."),
        ("", None), (cfg["credit_line"], None),
    ]
    b = wb.add_format({"font_name": "Arial", "bold": True, "font_size": 12})
    n_ = wb.add_format({"font_name": "Arial", "font_size": 10, "text_wrap": True, "valign": "top"})
    for i, (k, v) in enumerate(lines):
        if v is None:
            info.write(i, 0, k, b if i == 0 or k == "What to do" else n_)
        else:
            info.write(i, 0, k, n_)
            info.write(i, 1, v, n_)
    info.set_column(0, 0, 22)
    info.set_column(1, 1, 100)
    for c, h in enumerate(LIST_COLS):
        ws.write(0, c, h, f_edit_h if h in EDITABLE else f_auto_h)
    for i, r in enumerate(df.itertuples(index=False), start=1):
        gr = group[int(r.reg_i)]
        vals = {"Sl.No": int(re.sub(r"\D", "", str(r.sl)) or 0), "Course (register)": gr["course"],
                "Programme": gr["programme"], "Discipline": gr["discipline"], "Admission Year": str(gr["adm_year"]),
                "Candidate Code": r.code,
                "Name": r.name, "Student ID": r.studid, "Date of Birth": r.dob, "Gender": "", "Religion": r.religion,
                "Caste": r.caste, "Community": r.community, "Fee Concession": r.fee, "Status": "Active",
                "From session": "", "Remarks": "", "Category override": "", "EWS override": ""}
        for c, h in enumerate(LIST_COLS):
            v = vals[h]
            fmt = f_edit if h in EDITABLE else f_text if h in ("Candidate Code", "Student ID", "Date of Birth") else f_auto
            if h == "Sl.No":
                ws.write_number(i, c, v, f_auto)
            else:
                ws.write_string(i, c, str(v), fmt)
    n = max(len(df), 1)
    ci = {h: i for i, h in enumerate(LIST_COLS)}
    ws.data_validation(1, ci["Gender"], n, ci["Gender"], {"validate": "list", "source": GENDER_CHOICES,
                       "error_title": "Gender", "error_message": "Choose Male, Female or Other."})
    ws.data_validation(1, ci["Status"], n, ci["Status"], {"validate": "list", "source": a.STATUS_CHOICES})
    ws.data_validation(1, ci["From session"], n, ci["From session"],
                       {"validate": "list", "source": a.session_labels_around(fd.current_session_start()),
                        "ignore_blank": True})
    ws.data_validation(1, ci["Category override"], n, ci["Category override"],
                       {"validate": "list", "source": ["General", "SC", "ST", "OBC"], "ignore_blank": True})
    ws.data_validation(1, ci["EWS override"], n, ci["EWS override"],
                       {"validate": "list", "source": ["Yes", "No"], "ignore_blank": True})
    sc_, fc_ = (xlsxwriter.utility.xl_col_to_name(ci["Status"]), xlsxwriter.utility.xl_col_to_name(ci["From session"]))
    ws.conditional_format(1, ci["Status"], n, ci["From session"], {   # TC / discontinued without a From session
        "type": "formula", "criteria": f'=AND(${sc_}2<>"Active",${sc_}2<>"",${fc_}2="")', "format": f_red})
    g = xlsxwriter.utility.xl_col_to_name(ci["Gender"])
    ws.conditional_format(1, ci["Gender"], n, ci["Gender"], {"type": "blanks", "format": f_red})
    widths = {"Sl.No": 6, "Course (register)": 16, "Programme": 22, "Discipline": 16, "Admission Year": 10,
              "Candidate Code": 14, "Name": 30, "Student ID": 18, "Date of Birth": 12, "Gender": 10, "Religion": 10,
              "Caste": 22, "Community": 22, "Fee Concession": 10, "Status": 13, "From session": 12, "Remarks": 22,
              "Category override": 12, "EWS override": 10}
    for c, h in enumerate(LIST_COLS):
        ws.set_column(c, c, widths[h])
    ws.set_row(0, 32)
    ws.freeze_panes(1, 7)
    ws.autofilter(0, 0, n, len(LIST_COLS) - 1)
    wb.close()
    return buf.getvalue()


def gender_sheets_zip(regs: list[dict], cfg: dict) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for g in group_regs(regs).values():
            z.writestr(sheet_filename(g), gender_sheet_bytes(g, cfg))
    return buf.getvalue()


# ----------------------------------------------------------------------------- read the completed sheets
def read_student_lists(files: list[tuple[str, bytes]]):
    """files = [(name, bytes)]. Returns (raw form-style DataFrame for fd.normalise, status tables, problems)."""
    frames, tables, problems = [], {}, []
    for name, data in files:
        try:
            df = pd.read_excel(io.BytesIO(data), sheet_name=SHEET, dtype=str).fillna("")
        except Exception:
            problems.append(f"{name}: no sheet named '{SHEET}' - is this a gender sheet made by Step 1?")
            continue
        need = ["Name", "Candidate Code", "Gender", "Programme", "Discipline", "Admission Year"]
        miss = [c for c in need if c not in df.columns]
        if miss:
            problems.append(f"{name}: columns missing: {', '.join(miss)}. Do not change the headings.")
            continue
        df = df[df["Candidate Code"].astype(str).str.strip().ne("") | df["Name"].astype(str).str.strip().ne("")]
        frames.append(df.assign(_file=name))
        tables[name] = [list(df.columns)] + df.astype(str).values.tolist()
    if not frames:
        return pd.DataFrame(), tables, problems
    d = pd.concat(frames, ignore_index=True)
    raw = pd.DataFrame({
        "Timestamp": "2000-01-01 00:00:00", "Name": d["Name"], "Programme": d["Programme"], "Discipline": d["Discipline"],
        "Admission Year": d["Admission Year"], "Candidate Code/APAAR ID": d["Candidate Code"],
        "Date of Birth": d.get("Date of Birth", ""), "Gender": d["Gender"], "Caste": d.get("Caste", ""),
        "Religion": d.get("Religion", ""), "Community": d.get("Community", ""),
        "Fee Concession": d.get("Fee Concession", ""), "Address": "", "Mobile": "", "Email": "",
    })
    return raw, tables, problems
