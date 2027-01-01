"""
CampusLedger Register - reads the University "Register of Candidates" PDFs
CampusLedger - IQAC Student Data Dashboard, Sanatana Dharma College, Alappuzha

Developed by Dr. Rakesh Chandran S. B, IQAC Coordinator and Associate Professor of Physics. An IQAC SD College initiative.

Step 1: PDFs of the register (no gender column) -> one Excel gender sheet per course (Gender drop-down, Status, From session).
Step 2: the completed Excel sheets -> the same reports as CampusLedger (grids, category / fee concession, lists, downloads).
Nothing is stored: files are processed in memory.
"""
from __future__ import annotations

import io
import time
from pathlib import Path

import pandas as pd
import streamlit as st

import ledger_core as a
import form_data as fd
import status_sheets as sh
import register_pdf as rp

HERE = Path(__file__).resolve().parent
APP_NAME = "CampusLedger Register"
cfg = a.load_config(HERE / "config.json")
CREDIT = cfg["credit_line"]

st.set_page_config(page_title=f"{APP_NAME} - IQAC Student Data Dashboard", page_icon="📊", layout="wide")


# ----------------------------------------------------------------------------- helpers
def secret(key, default=None):
    try:
        return st.secrets[key]
    except Exception:
        return default


def credit():
    st.caption(CREDIT)


# ----------------------------------------------------------------------------- sign-in
viewer_pw, admin_pw = secret("viewer_password"), secret("admin_password")
open_mode = not viewer_pw and not admin_pw
if "role" not in st.session_state:
    st.session_state["role"] = "admin" if open_mode else None

if st.session_state["role"] is None:
    st.title(f"📊 {APP_NAME}")
    st.subheader("IQAC Student Data Dashboard - Sanatana Dharma College, Alappuzha")
    pw = st.text_input("Password", type="password")
    if st.button("Sign in"):
        if admin_pw and pw == admin_pw:
            st.session_state["role"] = "admin"
            st.rerun()
        elif viewer_pw and pw == viewer_pw:
            st.session_state["role"] = "viewer"
            st.rerun()
        else:
            st.error("Wrong password.")
    credit()
    st.stop()

role = st.session_state["role"]
is_admin = role == "admin"


# ----------------------------------------------------------------------------- step selection
with st.sidebar:
    st.markdown(f"## 📊 {APP_NAME}")
    st.caption("IQAC Student Data Dashboard")
    st.caption(f"Signed in as **{role}**" + (" (no password set)" if open_mode else ""))
    step = st.radio("Step", ["1. Gender sheets (from PDF)", "2. Reports (from completed sheets)"])
    if not open_mode and st.button("Sign out"):
        st.session_state["role"] = None
        st.rerun()


@st.cache_data(show_spinner="Reading the register ...")
def read_register(data: bytes, name: str):
    if name.lower().endswith(".pdf"):
        return [rp.parse_register_pdf(data, name, cfg)]
    return rp.parse_register_excel(data, name, cfg)


if step.startswith("1"):
    st.title(f"📊 {APP_NAME}")
    st.subheader("Step 1 - gender sheets from the University register (PDF or Excel)")
    st.markdown("The register of candidates has no gender column. Upload the register as **PDF** (one PDF per course "
                "and admission year, saved as a text PDF) or as **Excel** (one sheet per course, sheet name like "
                "*MSc Botany*, columns Admn Year, Sl No, Candidate Code, Name, Stud ID, DOB, Religion, Caste, "
                "Community, Concession). The app makes one Excel *gender sheet* for each discipline, with all its "
                "admission years, a **Gender** drop-down (Male, Female, Other), Status / From session (TC, "
                "discontinued) and category overrides. Fill them in, then use **Step 2**.")
    pdfs = st.file_uploader("Register file(s): PDF or Excel", type=["pdf", "xlsx"], accept_multiple_files=True)
    if pdfs:
        regs, rows = [], []
        for f in pdfs:
            try:
                found = read_register(f.getvalue(), f.name)
            except Exception as e:
                rows.append({"File": f.name, "Course": "", "Admission year": "", "Programme": "", "Discipline": "",
                             "Students": 0, "Problems": f"Could not read the file: {e}"})
                continue
            for r in found:
                regs.append(r)
                rows.append({"File": r["file"], "Course": r["course"], "Admission year": r["adm_year"],
                             "Programme": r["programme"], "Discipline": r["discipline"], "Students": len(r["students"]),
                             "Problems": "; ".join(r["problems"]) or "none"})
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
        groups = rp.group_regs(regs)
        if groups:
            st.download_button("Download all gender sheets (ZIP)", rp.gender_sheets_zip(regs, cfg),
                               file_name=f"{APP_NAME.replace(' ', '')}_gender_sheets.zip", mime="application/zip")
            for k, g in groups.items():
                nst = sum(len(x["students"]) for x in g)
                st.download_button(f"{g[0]['course']} - admission {', '.join(str(x['adm_year']) for x in g)} "
                                   f"({nst} students)", rp.gender_sheet_bytes(g, cfg), file_name=rp.sheet_filename(g),
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   key="dl_" + "|".join(map(str, k)))
            with st.expander("Preview of the first course"):
                st.dataframe(groups[next(iter(groups))][0]["students"].rename(columns={
                    "sl": "#", "code": "Candidate Code", "name": "Name", "studid": "Student ID", "dob": "DOB",
                    "religion": "Religion", "caste": "Caste", "community": "Community", "fee": "Fee concession"}),
                    use_container_width=True, hide_index=True)
    st.info("The files are read in memory and not stored. Programme is taken from the course name and the admission "
            "year (admission 2024 or later = four-year Honours, earlier = three-year degree).")
    credit()
    st.stop()

# ----------------------------------------------------------------------------- step 2: the completed sheets
with st.sidebar:
    lists = st.file_uploader("Completed gender sheets (Excel, one or more)", type=["xlsx"], accept_multiple_files=True)
    st.caption("Keep the sheets from Step 1 as they are: only fill the yellow columns.")
if not lists:
    st.title(f"📊 {APP_NAME}")
    st.subheader("Step 2 - reports")
    st.info("Upload the completed gender sheets from Step 1 in the left panel. Upload every course you want in the "
            "report (all disciplines and batches together give the consolidated report).")
    credit()
    st.stop()


@st.cache_data(show_spinner="Reading the sheets ...")
def load_lists(files: tuple):
    raw, tables, problems = rp.read_student_lists(list(files))
    if raw.empty:
        return None, None, tables, problems
    stu_, notes_ = fd.normalise(raw, cfg)
    return stu_, notes_, tables, problems


stu, notes, tables, read_problems = load_lists(tuple((f.name, f.getvalue()) for f in lists))
for p_ in read_problems:
    st.error(p_)
if stu is None:
    credit()
    st.stop()
source = f"{len(lists)} uploaded sheet(s)"
st.session_state["loaded_at"] = time.strftime("%d %b %Y %H:%M")
st_res = sh.read_status_tables(tables, blank_means_all=True)
st_res["warnings"] += sh.check_codes(st_res, set(stu["code"]))
status_map, corr_map = st_res["status_map"], st_res["corr_map"]
_ms = st_res["missing_session"]
if len(_ms):
    st.warning(f"{len(_ms)} student(s) are marked TC / Discontinued with an empty **From session**, so they are treated "
               "as TC in **all** sessions (left out of every report). If a student was in college for some sessions, "
               "fill From session with the first session NOT attended (studied in 2024-25, TC in the next: 2025-26).")
    st.dataframe(_ms, use_container_width=True, hide_index=True)

# ----------------------------------------------------------------------------- filters
with st.sidebar:
    st.markdown("### Report for")
    sessions = fd.session_choices(stu, cfg)
    default_sess = fd.session_label(fd.current_session_start())
    session = st.selectbox("Academic session", sessions,
                           index=sessions.index(default_sess) if default_sess in sessions else 0)
    start = fd.session_start(session)
    opts = fd.filter_options(stu, cfg)
    prog_sel = st.multiselect("Programme (empty = all)", opts["programme"])
    disc_sel = st.multiselect("Discipline (empty = all)", opts["discipline"])
    adm_sel = st.multiselect("Admission year (empty = all)", opts["adm_year"])
    year_sel = st.multiselect("Year of study (empty = all)", [1, 2, 3, 4])
    st.caption(f"In {session}: admission {start} = Year 1, {start - 1} = Year 2, {start - 2} = Year 3, "
               f"{start - 3} = Year 4.")
    st.divider()
    st.caption(CREDIT)

cfg2 = dict(cfg, survey_year_start=start, survey_label=session, fixed_year_of_study=None)
enrol_all, info = fd.enrolment_for_session(stu, start, status_map, corr_map)
mask = pd.Series(True, index=enrol_all.index)
if prog_sel:
    mask &= enrol_all["form_programme"].isin(prog_sel)
if disc_sel:
    mask &= enrol_all["discipline"].isin(disc_sel)
if adm_sel:
    mask &= enrol_all["adm_year"].isin(adm_sel)
if year_sel:
    mask &= enrol_all["year"].isin(year_sel)
programme = "; ".join(prog_sel) if prog_sel else "All programmes"
discipline = "; ".join(disc_sel) if disc_sel else "All disciplines"
adm_txt = "; ".join(str(x) for x in adm_sel) if adm_sel else "all admission years"
year_txt = ("Year " + ", ".join(str(x) for x in year_sel)) if year_sel else "all years of study"
enrol = enrol_all[mask].reset_index(drop=True)

st.title(f"📊 {APP_NAME}")
st.markdown(f"**IQAC Student Data Dashboard - {cfg['college_name']}**")
_parts = [a.prog_tag(p) for p in prog_sel] + [a.safe_name(x).replace(" ", "") for x in disc_sel] + \
         [f"Adm{x}" for x in adm_sel] + [f"Year{x}" for x in year_sel]
file_suffix = ("_" + "_".join(_parts))[:70] if _parts else ""
sel_text = f"{programme}  |  {discipline}  |  admission {adm_txt}  |  {year_txt}"
st.caption(f"Academic session **{session}**  |  {sel_text}  |  data: {source}  |  read {st.session_state['loaded_at']}")
if open_mode:
    st.warning("No passwords are set, so anyone with the link can see student data. Set passwords before sharing.")
if st_res["warnings"]:
    st.warning(f"{len(st_res['warnings'])} problem(s) found in the Status columns. See the 'TC / status' tab.")
_nog = int((stu["gender"].eq("") | ~stu["gender"].isin(["M", "F", "O", "T"])).sum())
if _nog:
    st.error(f"{_nog} student(s) have no gender yet. Fill the Gender column in the sheets and upload them again; "
             "until then the grids will not tally.")

if enrol.empty:
    st.info("No students match this academic session and selection. "
            f"({info['not_yet_admitted']} students in the sheet are admitted after {session}; "
            f"{info['beyond_duration']} are beyond their programme duration.)")
    credit()
    st.stop()


@st.cache_data(show_spinner="Working out the grids ...")
def compute(enrol_sel: pd.DataFrame, start_: int):
    c = dict(cfg, survey_year_start=start_, survey_label=fd.session_label(start_), fixed_year_of_study=None)
    parsed, meta = fd.to_lists(enrol_sel)
    students = a.build_students(parsed, meta, c)
    checks = a.build_checks(parsed, meta, students, c)
    specs = a.make_specs(students, c)
    return students, checks, specs, a.grid_values(students, specs), a.build_tally(students, specs).drop(
        columns=["_spec"], errors="ignore")


@st.cache_data(show_spinner="Preparing the Excel files ...")
def make_package(enrol_sel: pd.DataFrame, start_: int, details: bool, raw_status: dict, extras):
    c = dict(cfg, survey_year_start=start_, survey_label=fd.session_label(start_), fixed_year_of_study=None)
    parsed, meta = fd.to_lists(enrol_sel)
    res = a.build_outputs(parsed, meta, c, include_details=details, raw_status=raw_status, extras=extras)
    return res.zip_bytes, res.consolidated_bytes


students, checks, specs, grid, tally = compute(enrol, start)
act = students[students["Status"] == "Active"]


def n(df, **crit):
    m = pd.Series(True, index=df.index)
    for k, v in crit.items():
        m &= df[k].eq(v)
    return int(m.sum())


tabs = st.tabs(["Dashboard", "Enrolment grids", "Category and fee concession", "Downloads", "TC / status",
                "Data checks"])

# ----------------------------------------------------------------------------- 1 dashboard
with tabs[0]:
    c = st.columns(6)
    c[0].metric("Students", len(act))
    c[1].metric("Male", n(act, Gender="M"))
    c[2].metric("Female", n(act, Gender="F"))
    c[3].metric("SC", n(act, Category="SC"))
    c[4].metric("ST", n(act, Category="ST"))
    c[5].metric("Fee concession", n(act, **{"Fee Concession": "Yes"}))
    c = st.columns(7)
    c[0].metric("General (incl. EWS)", n(act, Category="General"))
    c[1].metric("EWS (of General)", n(act, EWS="Yes"))
    c[2].metric("SEBC", n(act, **{"OBC Type": "SEBC"}))
    c[3].metric("OEC", n(act, **{"OBC Type": "OEC"}))
    c[4].metric("OBC (other)", n(act, **{"OBC Type": "OBC"}))
    c[5].metric("Total OBC", n(act, Category="OBC"))
    c[6].metric("Left (TC etc.) in this session", len(students) - len(act))
    left, right = st.columns(2)
    with left:
        st.markdown("**Students by programme and year of study**")
        t = act.groupby(["Programme", "Year of study"]).size().unstack(fill_value=0)
        t.columns = [f"Year {c_}" for c_ in t.columns]
        st.bar_chart(t)
    with right:
        st.markdown("**Category by gender**")
        cats = act.assign(Category=act["Category"].replace({"UNMAPPED": "Not classified"}))
        t2 = cats.groupby(["Category", "Gender"]).size().unstack(fill_value=0).rename(
            columns={"M": "Male", "F": "Female", "T": "Trans"})
        st.bar_chart(t2)
    st.markdown("**Students in each programme and discipline**")
    t3 = act.groupby(["Programme", "Discipline", "Year of study"]).size().unstack(fill_value=0)
    t3.columns = [f"Year {c_}" for c_ in t3.columns]
    t3["Total"] = t3.sum(axis=1)
    st.dataframe(t3, use_container_width=True)

    st.markdown("---")
    st.markdown("**Needs attention**")
    fixes, mism = notes["programme_fixes"], notes["mismatches"]
    nc = act[act["Category"] == "UNMAPPED"]
    ewsx = act[act["Check"].astype(str).str.contains("EWS", regex=False)]
    cA, cB, cC, cD = st.columns(4)
    cA.metric("Programme corrected by admission year", len(fixes))
    cB.metric("Programme / discipline do not match", len(mism))
    cC.metric("Not classified (category)", len(nc))
    cD.metric("EWS discrepancies", len(ewsx))
    if len(ewsx):
        with st.expander(f"{len(ewsx)} student(s) with an EWS discrepancy (EWS chosen without fee concession, or "
                         "EWS override on a student who is not General)", expanded=True):
            st.caption("EWS = students who chose EWS as the community, plus General students with fee concession Yes. "
                       "Check the EWS certificate for these students.")
            st.dataframe(ewsx[["Name", "Candidate Code", "Programme", "Discipline", "Year of study", "Community",
                               "Fee Concession", "Category", "EWS", "Check"]], use_container_width=True,
                         hide_index=True)
    if len(fixes):
        with st.expander(f"{len(fixes)} student(s) chose a programme that does not fit their admission year "
                         "(corrected automatically in all reports)"):
            st.caption("Four-year Honours programmes began with the 2024 admission; earlier batches are three-year "
                       "degrees. The reports use the corrected programme.")
            st.dataframe(fixes, use_container_width=True, hide_index=True)
    if len(mism):
        with st.expander(f"{len(mism)} student(s) whose programme and discipline do not match (please correct in the "
                         "uploaded sheet)", expanded=True):
            st.dataframe(mism, use_container_width=True, hide_index=True)
    if len(nc):
        with st.expander(f"{len(nc)} student(s) not classified: the community was not recognised", expanded=True):
            st.dataframe(nc[["Name", "Candidate Code", "Programme", "Discipline", "Year of study", "Caste", "Religion",
                             "Community", "Check"]], use_container_width=True, hide_index=True)
    if not (len(fixes) or len(mism) or len(nc) or len(ewsx)):
        st.success("Nothing needs attention.")

# ----------------------------------------------------------------------------- 2 grids
with tabs[1]:
    st.markdown("Category-wise enrolment grid. Total = General + SC + ST + OBC; EWS is a part of General. "
                "PwBD is not collected in the form, so that row stays blank.")
    g = grid.copy()
    opts = g[["Programme", "Discipline", "Year"]].drop_duplicates().apply(tuple, axis=1).tolist()
    labels = [f"{p}  |  {d}  |  {y}" for p, d, y in opts]
    pick = st.selectbox("Programme / discipline / year", ["All (consolidated)"] + labels)
    if pick != "All (consolidated)":
        p, d, y = opts[labels.index(pick)]
        g = g[(g["Programme"] == p) & (g["Discipline"] == d) & (g["Year"] == y)]
        st.dataframe(g.drop(columns=["Level", "Programme", "Discipline", "Year"]), use_container_width=True,
                     hide_index=True)
    else:
        st.dataframe(g, use_container_width=True, hide_index=True)
    st.markdown("**Tally: every active student is counted in the grid**")
    st.dataframe(tally.drop(columns=["Student-details file"], errors="ignore"), use_container_width=True,
                 hide_index=True)
    if (tally["Result"] == "OK").all():
        st.success("Tally OK: the grid counts every active student.")
    else:
        st.error("Some students are not in the grid. See Data checks.")

# ----------------------------------------------------------------------------- 3 category
with tabs[2]:
    st.markdown("Active students in the selection, with and without fee concession.")
    rows = []
    for label, crit in a.CAT_ITEMS:
        rec = {"Category": label.strip()}
        for grp, fee in a.FEE_GROUPS:
            for gcode, gname in a.GENDERS:
                m = act["Gender"].eq(gcode)
                for k, v in crit.items():
                    m &= act[k].eq(v)
                if fee == "Yes":
                    m &= act["Fee Concession"].eq("Yes")
                elif fee is not None:
                    m &= act["Fee Concession"].ne("Yes")
                rec[(grp, gname)] = int(m.sum())
            rec[(grp, "Total")] = sum(rec[(grp, gn)] for _, gn in a.GENDERS)
        rows.append(rec)
    tbl = pd.DataFrame(rows).set_index("Category")
    tbl.columns = pd.MultiIndex.from_tuples(tbl.columns)
    st.dataframe(tbl, use_container_width=True)
    st.markdown("**SC / ST students without fee concession** (please verify)")
    nf = a.sc_st_without_fee(students)
    if nf.empty:
        st.success("Every SC / ST student has a fee concession.")
    else:
        st.warning(f"{len(nf)} SC / ST student(s) without fee concession.")
        st.dataframe(nf, use_container_width=True, hide_index=True)

# ----------------------------------------------------------------------------- 5 downloads
with tabs[3]:
    st.markdown(f"Excel reports for **{session}** and the selection: {sel_text}.")
    st.markdown("- **Consolidated workbook:** category overview with fee concession (drop-downs), enrolment grids, "
                "minority breakup, summary, tally, category-wise student lists, SC/ST without fee concession.\n"
                "- **ZIP, programme-wise:** the consolidated workbook, one workbook for each discipline, and one "
                "*Student list* for each discipline and year (Summary sheet, Info sheet and Student List with the "
                "**Status** and **From session** columns).\n"
                "- Every file name carries the academic session.")
    details = False
    if is_admin:
        details = st.checkbox("Student lists also include date of birth, address, mobile and e-mail "
                              "(keep these files inside the college).", value=False)
    else:
        st.caption("Student lists for teachers leave out date of birth, address, mobile and e-mail.")
    if st.button("Prepare Excel files"):
        st.session_state["pkg"] = (make_package(enrol, start, details, status_map, None), session, sel_text)
    pkg = st.session_state.get("pkg")
    if pkg and pkg[1] == session and pkg[2] == sel_text:
        (zip_bytes, cons_bytes) = pkg[0]
        d1, d2 = st.columns(2)
        d1.download_button("Download consolidated workbook", cons_bytes,
                           file_name=f"{APP_NAME}_Consolidated_{session}{file_suffix}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        d2.download_button("Download ZIP (programme-wise + consolidated)", zip_bytes,
                           file_name=f"{APP_NAME}_Reports_{session}{file_suffix}.zip", mime="application/zip")
    elif pkg:
        st.info("The selection changed. Press Prepare Excel files again.")
    credit()

# ----------------------------------------------------------------------------- 6 status
with tabs[4]:
    st.markdown("**TC / discontinued students.** The app keeps nothing between visits: the status is read from the "
                "**Status** and **From session** columns of the sheets you upload.")
    st.markdown("1. In the gender sheet (Student List) choose TC or Discontinued in **Status**, and in **From "
                "session** the first session in which the student is *not* in college. Save the file.\n"
                "2. At the start of each academic year update these two columns in the same files and upload "
                "them again. Keep the files safe: they are the record.\n"
                "3. A student stays in every session *before* the From session and is left out from that session "
                "onward. Example: studied in 2024-25, TC in the next session: From session 2025-26.")
    left_now = int((enrol_all["status"] != "Active").sum())
    c = st.columns(3)
    c[0].metric("Students with a status recorded", len(status_map))
    c[1].metric(f"Left out in {session}", left_now)
    c[2].metric("Problems found", len(st_res["warnings"]))
    for w_ in st_res["warnings"]:
        st.warning(w_)
    if st_res["sheets"].empty:
        st.info("No status found. All students are treated as Active.")
    else:
        with st.expander("Sheets read"):
            st.dataframe(st_res["sheets"], use_container_width=True, hide_index=True)
    tbl = st_res["table"]
    if tbl.empty:
        st.caption("No TC / discontinued students recorded.")
    else:
        view = tbl if is_admin else tbl.drop(columns=["Candidate Code"])
        st.dataframe(view.sort_values(["From session", "Name"]), use_container_width=True, hide_index=True)
        if is_admin:
            st.download_button("Download this list (CSV)", tbl.to_csv(index=False).encode("utf-8"),
                               file_name=f"{APP_NAME}_status_list.csv", mime="text/csv")

# ----------------------------------------------------------------------------- 7 checks
with tabs[5]:
    st.markdown(f"Rows in the uploaded sheets: **{notes['responses']}**. Students after removing repeated rows: "
                f"**{len(stu)}**.")
    c = st.columns(4)
    c[0].metric("Repeated rows removed", notes["duplicate_responses"])
    c[1].metric("Without candidate code", notes["without_code"])
    c[2].metric(f"Admitted after {session}", info["not_yet_admitted"])
    c[3].metric("Beyond programme duration", info["beyond_duration"])
    st.caption("A student who appears in two uploaded sheets is counted once (the last one read).")
    flagged = students[(students["Status"] == "Active") & (students["Check"] != "")]
    if flagged.empty:
        st.success("No student needs a look: community, gender and religion were all recognised.")
    else:
        st.warning(f"{len(flagged)} student(s) need a look. For an unrecognised community, fill the Category override "
                   "column of the gender sheet and upload it again.")
        st.dataframe(flagged[["Name", "Candidate Code", "Programme", "Discipline", "Year of study", "Community",
                              "Check"]], use_container_width=True, hide_index=True)
    st.dataframe(checks.drop(columns=["Source", "Rows read", "Highest Sl.No", "Missing Sl.No"], errors="ignore"),
                 use_container_width=True, hide_index=True)
    credit()
