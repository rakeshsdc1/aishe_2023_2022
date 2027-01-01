"""Run:  python tests/test_register.py   (no Streamlit needed). Uses the synthetic sample PDFs in sample_data."""
import sys, io, zipfile, glob, os
from pathlib import Path
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
import pandas as pd, openpyxl
import ledger_core as a, form_data as fd, register_pdf as rp, status_sheets as sh

cfg = a.load_config()
assert cfg["credit_line"].endswith("an IQAC SD College initiative.")
pdfs = sorted(glob.glob(str(ROOT / "sample_data" / "*.pdf")))
extra = os.environ.get("REGISTER_PDF")            # optionally a real register, never stored in the project
if extra:
    pdfs.append(extra)
regs = [rp.parse_register_pdf(open(p, "rb").read(), os.path.basename(p), cfg) for p in pdfs]
for r in regs:
    assert len(r["students"]) > 0 and r["adm_year"] and r["discipline"], r["problems"]
    print(r["file"], "|", r["course"], r["adm_year"], r["programme"], r["discipline"], len(r["students"]), r["problems"])
assert regs[0]["programme"] == "B.A. (3 years)" and regs[2]["programme"] == "B.Sc. Honours (4 years)"

# step 1: gender sheets
zb = rp.gender_sheets_zip(regs, cfg)
z = zipfile.ZipFile(io.BytesIO(zb))
groups = rp.group_regs(regs)
assert len(z.namelist()) == len(groups)
assert any("Adm2023-2025" in n for n in z.namelist()), z.namelist()     # Physics 2023 + 2025 share one sheet
print(z.namelist())
# fill gender like a teacher would: alternate Male / Female / Other, mark one TC from 2026-27 and one discontinued 2025-26
files = []
for n in z.namelist():
    wb = openpyxl.load_workbook(io.BytesIO(z.read(n)))
    ws = wb["Student List"]
    h = [c.value for c in ws[1]]
    gi, si, fi = h.index("Gender"), h.index("Status"), h.index("From session")
    assert ws.cell(2, gi + 1).value in (None, "")                      # empty until the teacher fills it
    for i, row in enumerate(range(2, ws.max_row + 1)):
        ws.cell(row, gi + 1).value = ["Male", "Female", "Female", "Other"][i % 4] if i % 4 != 3 else "Female"
    if "English" in n:
        ws.cell(5, si + 1).value, ws.cell(5, fi + 1).value = "TC", "2025-26"
        ws.cell(6, si + 1).value, ws.cell(6, fi + 1).value = "Discontinued", "2024-25"
    b = io.BytesIO(); wb.save(b); files.append((n, b.getvalue()))

# step 2: reports
raw, tables, problems = rp.read_student_lists(files)
assert not problems, problems
stu, notes = fd.normalise(raw, cfg)
assert len(stu) == sum(len(r["students"]) for r in regs), (len(stu), sum(len(r["students"]) for r in regs)) and set(stu.gender) <= {"M", "F", "O"}
sr = sh.read_status_tables(tables, blank_means_all=True)
assert len(sr["status_map"]) == 2 and not sr["warnings"], sr["warnings"]
for start in (2023, 2024, 2025, 2026):
    c = dict(cfg, survey_year_start=start, survey_label=fd.session_label(start), fixed_year_of_study=None)
    en, info = fd.enrolment_for_session(stu, start, sr["status_map"], sr["corr_map"])
    parsed, meta = fd.to_lists(en)
    res = a.build_outputs(parsed, meta, c, include_details=False, raw_status=sr["status_map"])
    act = res.students[res.students.Status == "Active"]
    tally_bad = res.tally[~res.tally["Result"].eq("OK")]
    print(fd.session_label(start), "students:", len(en), "active:", len(act), "| tally not OK:", len(tally_bad),
          "| not yet admitted:", info["not_yet_admitted"], "beyond:", info["beyond_duration"])
    names = zipfile.ZipFile(io.BytesIO(res.zip_bytes)).namelist()
    assert all(fd.session_label(start) in n for n in names), names
    if start == 2025:
        # 2023 batch is Year 3 in 2025-26: the TC from 2025-26 is out, the 2024-25 discontinued is out
        assert (res.students.Status == "Active").sum() == len(en) - 2
    if start == 2024:
        assert (res.students.Status == "Active").sum() == len(en) - 1      # only the 2024-25 discontinued is out
assert len(sr["status_map"]) == 2
print("ALL OK")

# a register converted to Excel (one sheet per course, Admn Year column) is read the same way
xl = os.environ.get("REGISTER_XLSX")
if xl:
    xr = rp.parse_register_excel(open(xl, "rb").read(), os.path.basename(xl), cfg)
    assert all(not r["problems"] for r in xr), [r["problems"] for r in xr]
    assert {r["level"] for r in xr} == {"PG"} and len(rp.group_regs(xr)) == len(set(r["discipline"] for r in xr))
    z2 = zipfile.ZipFile(io.BytesIO(rp.gender_sheets_zip(xr, cfg)))
    fl = []
    for n in z2.namelist():
        wb = openpyxl.load_workbook(io.BytesIO(z2.read(n))); ws = wb["Student List"]
        gi = [c.value for c in ws[1]].index("Gender")
        for row in range(2, ws.max_row + 1):
            ws.cell(row, gi + 1).value = "Female" if row % 3 else "Male"
        b = io.BytesIO(); wb.save(b); fl.append((n, b.getvalue()))
    raw2, tb2, pr2 = rp.read_student_lists(fl)
    stu2, _ = fd.normalise(raw2, cfg)
    assert len(stu2) == sum(len(r["students"]) for r in xr) and set(stu2.Level) == {"PG"} and set(stu2.duration) == {2}
    for start in (2023, 2024, 2025):
        c = dict(cfg, survey_year_start=start, survey_label=fd.session_label(start), fixed_year_of_study=None)
        en, info = fd.enrolment_for_session(stu2, start, {}, {})
        parsed, meta = fd.to_lists(en)
        res = a.build_outputs(parsed, meta, c, include_details=False)
        print("Excel register", fd.session_label(start), "students:", len(en), "| years:", sorted(en.year.unique().tolist()),
              "| beyond duration:", info["beyond_duration"], "| tally not OK:", int((~res.tally["Result"].eq("OK")).sum()),
              "| Programme:", sorted(set(res.students.Programme)))

# TC / discontinued with an empty From session = left in every session
wb = openpyxl.load_workbook(io.BytesIO(files[0][1])); ws = wb["Student List"]
h = [c.value for c in ws[1]]
ws.cell(3, h.index("Status") + 1).value = "TC"; ws.cell(3, h.index("From session") + 1).value = None
b = io.BytesIO(); wb.save(b)
raw3, tb3, _ = rp.read_student_lists([(files[0][0], b.getvalue())])
stu3, _ = fd.normalise(raw3, cfg)
sr3 = sh.read_status_tables(tb3, blank_means_all=True)
assert len(sr3["missing_session"]) == 1 and not sr3["warnings"] and sr3["status_map"][code3 if False else list(sr3["status_map"])[0]]
code3 = sr3["missing_session"]["Candidate Code"].iloc[0]
for start in (2022, 2024, 2026):
    en3, _i = fd.enrolment_for_session(stu3, start, sr3["status_map"], {})
    row = en3[en3.code == code3]
    assert row.empty or row.status.iloc[0] == "TC", (start, row.status.tolist())
strict = sh.read_status_tables(tb3)
assert len(strict["missing_session"]) == 1 and code3 not in strict["status_map"] and len(strict["warnings"]) == 1
print("blank From session = TC in all sessions: OK")
