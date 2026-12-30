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
assert len(z.namelist()) == len(regs), z.namelist()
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
    if "2023" in n and "English" in n:
        ws.cell(5, si + 1).value, ws.cell(5, fi + 1).value = "TC", "2025-26"
        ws.cell(6, si + 1).value, ws.cell(6, fi + 1).value = "Discontinued", "2024-25"
    b = io.BytesIO(); wb.save(b); files.append((n, b.getvalue()))

# step 2: reports
raw, tables, problems = rp.read_student_lists(files)
assert not problems, problems
stu, notes = fd.normalise(raw, cfg)
assert len(stu) == sum(len(r["students"]) for r in regs) and set(stu.gender) <= {"M", "F", "O"}
sr = sh.read_status_tables(tables)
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
