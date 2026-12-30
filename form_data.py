"""
form_data.py - Google Form responses -> student lists that ledger_core understands.

CampusLedger - IQAC Student Data Dashboard, Sanatana Dharma College, Alappuzha.
Developed by Dr. Rakesh Chandran S. B, IQAC Coordinator and Associate Professor of Physics, Sanatana Dharma College, Alappuzha. - an IQAC SD College initiative.
"""
from __future__ import annotations

import hashlib
import re
from datetime import date

import pandas as pd

# header (lower-case, letters and digits only) -> field. First match wins; tests are "all of these words".
FIELD_RULES = [
    ("timestamp", ["timestamp"]),
    ("name", ["name"]),                      # tested with startswith, see _find
    ("programme", ["programme"]),
    ("discipline", ["discipline"]),
    ("adm_year", ["admissionyear"]),
    ("code", ["candidatecode"]),
    ("dob", ["dateofbirth"]),
    ("gender", ["gender"]),
    ("caste", ["caste"]),
    ("religion", ["religion"]),
    ("community", ["community"]),
    ("fee", ["feeconcession"]),
    ("eg_yes", ["egrant", "whether"]),
    ("eg_amt", ["egrant", "amount"]),
    ("sch_yes", ["otherscholarship"]),
    ("sch_name", ["scholarshipnameas"]),
    ("sch_amt", ["scholarshipamount"]),
    ("address", ["address"]),
    ("mobile", ["mobile"]),
    ("email", ["email"]),
]
REQUIRED = ["name", "programme", "discipline", "adm_year", "gender", "community"]


def _norm(h) -> str:
    return re.sub(r"[^a-z0-9]", "", str(h).lower())


def map_columns(raw: pd.DataFrame) -> dict:
    """Returns {field: original column name}. Course-completion questions after Email become comp1..comp3."""
    cols = list(raw.columns)
    normed = {c: _norm(c) for c in cols}
    found, used = {}, set()
    for field, words in FIELD_RULES:
        for c in cols:
            if c in used:
                continue
            n = normed[c]
            if field == "name":
                ok = n == "name" or n.startswith("nameofthe") or n.startswith("studentname") or n == "fullname"
            elif field == "code":
                ok = all(w in n for w in words) or "apaar" in n
            elif field == "eg_yes":
                ok = "egrant" in n and "amount" not in n
            elif field == "sch_yes":
                ok = "otherscholarship" in n and "name" not in n and "amount" not in n
            else:
                ok = all(w in n for w in words)
            if ok:
                found[field] = c
                used.add(c)
                break
    if "email" in found:
        after = cols[cols.index(found["email"]) + 1:]
        for i, c in enumerate([c for c in after if c not in used and normed[c]][:3], start=1):
            found[f"comp{i}"] = c
    return found


def _clean_code(v) -> str:
    s = str(v if v is not None else "").strip()
    if s.lower() in ("nan", "none"):
        return ""
    s = re.sub(r"\.0$", "", s)
    return re.sub(r"\s+", "", s).upper()


def _yes(v) -> str:
    s = str(v if v is not None else "").strip().lower()
    return "Yes" if s in ("yes", "y", "true", "1") else ("No" if s in ("no", "n", "false", "0") else "")


def _num(v) -> float:
    s = re.sub(r"[^0-9.]", "", str(v if v is not None else ""))
    try:
        return float(s) if s else 0.0
    except ValueError:
        return 0.0


def programme_duration(programme: str, cfg: dict) -> int:
    m = re.search(r"(\d)\s*[- ]?\s*y(ea)?rs?", str(programme), flags=re.I)
    if m:
        return int(m.group(1))
    if str(programme).strip().upper().startswith("PG") or re.match(r"^\s*(m\.|master)", str(programme), flags=re.I):
        return int(cfg.get("pg_duration", 2))
    return int(cfg.get("ug_default_duration", 3))


def level_of(programme: str) -> str:
    p = str(programme).strip().upper()
    if p.startswith("PH") or "PH.D" in p:
        return "PhD"
    if p.startswith("PG") or p.startswith("M.") or p.startswith("MASTER"):
        return "PG"
    return "UG"


def normalise(raw: pd.DataFrame, cfg: dict) -> tuple[pd.DataFrame, dict]:
    """One row per student. Returns (students, notes). Latest response wins when a student answered twice."""
    cmap = map_columns(raw)
    missing = [f for f in REQUIRED if f not in cmap]
    if missing:
        raise ValueError("The response sheet has no column for: " + ", ".join(missing) +
                         ". Columns found: " + ", ".join(map(str, raw.columns)))
    d = pd.DataFrame(index=raw.index)
    for f in [x for x, _ in FIELD_RULES] + ["comp1", "comp2", "comp3"]:
        d[f] = raw[cmap[f]].astype(str).str.strip() if f in cmap else ""
    d = d.replace({"nan": "", "NaT": "", "None": ""})
    d["ts"] = pd.to_datetime(raw[cmap["timestamp"]], dayfirst=True, errors="coerce") if "timestamp" in cmap else pd.NaT
    d["code"] = raw[cmap["code"]].map(_clean_code) if "code" in cmap else ""
    d["adm_year"] = pd.to_numeric(d["adm_year"].str.extract(r"(\d{4})")[0], errors="coerce")
    d["gender"] = d["gender"].str.upper().str[:1].replace({"": ""})
    d["eg_yes"], d["sch_yes"] = d["eg_yes"].map(_yes), d["sch_yes"].map(_yes)
    d["eg_amt"], d["sch_amt"] = d["eg_amt"].map(_num), d["sch_amt"].map(_num)
    notes = {"responses": len(d), "columns": cmap}
    d = d[d["name"].ne("") & d["programme"].ne("")].copy()
    # one key per student: candidate code, else name + date of birth
    d["key"] = d["code"].where(d["code"].ne(""), (d["name"].str.upper() + "|" + d["dob"]).str.replace(r"\s+", "", regex=True))
    d["no_code"] = d["code"].eq("")
    d["code"] = d["code"].where(d["code"].ne(""), "NOCODE-" + d["key"].map(lambda k: hashlib.md5(k.encode()).hexdigest()[:8].upper()))
    d = d.sort_values("ts", kind="stable")
    dup = d.duplicated("key", keep="last")
    notes["duplicate_responses"] = int(dup.sum())
    notes["duplicate_names"] = d[dup]["name"].tolist()
    d = d[~dup].copy()
    d = _derive(d, cfg, notes)
    return d.reset_index(drop=True), notes


# ---------------------------------------------------------------- programme / discipline rules
def _stream_of(prog: str) -> str:
    n = _norm(prog)
    if n.startswith("pg") or "postgrad" in n or n.startswith("master"):
        return "PG"
    if "bcom" in n or n.startswith("bcm"):
        return "B.Com."
    if "bsc" in n:
        return "B.Sc."
    if n.startswith("ba") or "bachelorofarts" in n:
        return "B.A."
    return ""


def canon_programme(prog: str, cfg: dict) -> str:
    """The form's programme text in one standard spelling, e.g. 'B. Sc. Honours (4 years)' -> 'B.Sc. Honours (4 years)'."""
    st = _stream_of(prog)
    if st == "PG":
        return "PG"
    if not st:
        return str(prog).strip()
    n = _norm(prog)
    honours = "honour" in n or "honor" in n or re.search(r"4\s*y", str(prog), re.I) is not None
    return f"{st} Honours (4 years)" if honours else f"{st} (3 years)"


def canon_discipline(disc: str, cfg: dict) -> str:
    low = _norm(disc)
    for o in cfg.get("discipline_options", []):
        if _norm(o) == low:
            return o
    return str(disc).strip()


def _derive(d: pd.DataFrame, cfg: dict, notes: dict) -> pd.DataFrame:
    """Programme / level / duration, corrected for the admission year, plus programme-discipline checks."""
    d = d.copy()
    d["form_programme_raw"] = d["programme"]
    d["programme"] = d["programme"].map(lambda p: canon_programme(p, cfg))
    d["discipline"] = d["discipline"].map(lambda x: canon_discipline(x, cfg))
    d["flag"] = ""
    # 1. programme must fit the admission year (four-year Honours started with the 2024 admission)
    start = cfg.get("fyugp_start_year")
    fixes = []
    if start:
        for i, r in d.iterrows():
            st = _stream_of(r["programme"])
            if st in ("", "PG") or pd.isna(r["adm_year"]):
                continue
            hon = "Honours" in r["programme"]
            want = None
            if r["adm_year"] >= start and not hon:
                want, why = f"{st} Honours (4 years)", f"Admitted in {int(r['adm_year'])}: four-year Honours programme"
            elif r["adm_year"] < start and hon:
                want, why = f"{st} (3 years)", f"Admitted in {int(r['adm_year'])}: three-year degree programme"
            if want:
                fixes.append({"Name": r["name"], "Candidate Code": r["code"], "Admission year": int(r["adm_year"]),
                              "Discipline": r["discipline"], "Selected in form": r["programme"],
                              "Corrected to": want, "Reason": why})
                d.at[i, "programme"] = want
                d.at[i, "flag"] = f"Programme corrected from {r['programme']} to {want} (admission {int(r['adm_year'])})"
    notes["programme_fixes"] = pd.DataFrame(
        fixes, columns=["Name", "Candidate Code", "Admission year", "Discipline", "Selected in form", "Corrected to",
                        "Reason"])
    # 2. discipline must be offered by the programme
    ok = cfg.get("stream_disciplines", {})
    known = {_norm(x) for x in cfg.get("discipline_options", [])}
    mism = []
    for i, r in d.iterrows():
        st = _stream_of(r["programme"])
        reason = ""
        if st in ok and _norm(r["discipline"]) not in {_norm(x) for x in ok[st]}:
            reason = f"{st} programme does not offer {r['discipline']}"
        elif known and _norm(r["discipline"]) not in known:
            reason = f"Discipline '{r['discipline']}' is not in the college list"
        if reason:
            mism.append({"Name": r["name"], "Candidate Code": r["code"], "Admission year": r["adm_year"],
                         "Programme": r["programme"], "Discipline": r["discipline"], "Problem": reason})
            d.at[i, "flag"] = (d.at[i, "flag"] + "; " if d.at[i, "flag"] else "") + reason + " - correct the response"
    notes["mismatches"] = pd.DataFrame(
        mism, columns=["Name", "Candidate Code", "Admission year", "Programme", "Discipline", "Problem"])
    d["Level"] = d["programme"].map(level_of)
    d["duration"] = d["programme"].map(lambda p: programme_duration(p, cfg))
    d["form_programme"] = d["programme"]
    notes["without_code"] = int(d["no_code"].sum())
    # Programme label for reports: UG keeps the form's label; PG is named from the discipline (M.A., M.Sc., M.Com.)
    pg_map = cfg["programme_map"].get("PG", {})

    def prog_label(r):
        if r["Level"] == "PG":
            for k, v in pg_map.items():
                if k.lower() == r["discipline"].lower():
                    return v
            return f"PG - {r['discipline']}"
        return r["programme"]
    d["Programme"] = d.apply(prog_label, axis=1)
    # the same discipline under more than one programme: show the programme in the discipline name,
    # so that every report keeps the two programmes apart
    nprog = d.groupby(["Level", "discipline"])["Programme"].nunique()
    d["Discipline"] = [
        r.discipline if nprog[(r.Level, r.discipline)] == 1 else f"{r.discipline} - {r.Programme}"
        for r in d.itertuples()]
    # scholarship / completion answers used by the extra report sheets
    d["comp_done"] = d["comp1"].map(_yes)
    d["comp_pass"] = d["comp2"].map(_yes)
    d["comp_min"] = d["comp3"].map(_yes)
    return d


# ---------------------------------------------------------------- academic sessions
def session_start(label: str) -> int:
    return int(str(label)[:4])


def session_label(start: int) -> str:
    return f"{start}-{str(start + 1)[-2:]}"


def current_session_start(today: date | None = None) -> int:
    t = today or date.today()
    return t.year if t.month >= 6 else t.year - 1


def session_choices(stu: pd.DataFrame, cfg: dict | None = None) -> list[str]:
    years = [int(y) for y in (cfg or {}).get("admission_year_options", [])]
    if not stu.empty and not stu["adm_year"].dropna().empty:
        years += [int(stu["adm_year"].min()), int(stu["adm_year"].max())]
    if not years:
        return [session_label(current_session_start())]
    hi = max(current_session_start(), max(years)) if stu.empty else \
        max(current_session_start(), int(stu["adm_year"].dropna().max() if not stu["adm_year"].dropna().empty else 0)) + 1
    return [session_label(y) for y in range(hi, min(years) - 1, -1)]


def filter_options(stu: pd.DataFrame, cfg: dict) -> dict:
    """Drop-down lists: the form's full lists first, then anything extra found in the data."""
    def merge(master, found):
        extra = sorted({x for x in found if x and x not in master}, key=str)
        return list(master) + extra
    return {
        "programme": merge(cfg.get("programme_options", []), stu["form_programme"].unique()),
        "discipline": merge(cfg.get("discipline_options", []), stu["discipline"].unique()),
        "adm_year": merge([int(y) for y in cfg.get("admission_year_options", [])],
                          [int(y) for y in stu["adm_year"].dropna().unique()]),
    }


def extras_frame(enrol: pd.DataFrame) -> pd.DataFrame:
    """E-Grantz, scholarship and course-completion answers, keyed by candidate code (for the extra report sheets)."""
    e = enrol.drop_duplicates("code")
    answered = (e["comp_done"] != "") | (e["comp_pass"] != "") | (e["comp_min"] != "")
    passed_min = (e["comp_pass"] == "Yes") & (e["comp_min"] == "Yes")
    pm = pd.Series(["Yes" if p else ("No" if a else "") for p, a in zip(passed_min, answered)], index=e.index)
    chk = [("Completed within minimum period but not passed all exams" if (m == "Yes" and p != "Yes") else
            "Passed all exams but not marked as completing the duration" if (p == "Yes" and c == "No") else "")
           for c, p, m in zip(e["comp_done"], e["comp_pass"], e["comp_min"])]
    return pd.DataFrame({
        "Candidate Code": e["code"].values, "E-Grantz": e["eg_yes"].values, "E-Grantz amount": e["eg_amt"].values,
        "Other scholarship": e["sch_yes"].values, "Scholarship name": e["sch_name"].values,
        "Scholarship amount": e["sch_amt"].values, "Completed duration": e["comp_done"].values,
        "Passed all exams": e["comp_pass"].values, "Within minimum period": e["comp_min"].values,
        "Passed within minimum period": pm.values, "Answered completion": answered.values,
        "Pass check": chk,
    })


# ---------------------------------------------------------------- status log
def status_for_session(code: str, start: int, status_map: dict) -> tuple[str, str]:
    """('Active' | 'TC' | ..., remarks) for this session. A record means: not in college from session `from` onward."""
    rec = status_map.get(code)
    if rec and rec["status"] != "Active" and start >= rec["from_start"]:
        return rec["status"], rec.get("remarks", "")
    return "Active", rec.get("remarks", "") if rec else ""


def enrolment_for_session(stu: pd.DataFrame, start: int, status_map: dict, corr_map: dict) -> tuple[pd.DataFrame, dict]:
    """Students who belong to the session (year 1..programme duration) with their year of study and status."""
    d = stu.copy()
    d["year"] = start - d["adm_year"] + 1
    info = {
        "not_yet_admitted": int((d["year"] < 1).sum()),
        "beyond_duration": int((d["year"] > d["duration"]).sum()),
    }
    d = d[(d["year"] >= 1) & (d["year"] <= d["duration"])].copy()
    st = [status_for_session(c, start, status_map) for c in d["code"]]
    d["status"] = [s for s, _ in st]
    d["remarks"] = [r for _, r in st]
    d["cat_override"] = d["code"].map(lambda c: corr_map.get(c, {}).get("category", ""))
    d["ews_override"] = d["code"].map(lambda c: corr_map.get(c, {}).get("ews", ""))
    return d.reset_index(drop=True), info


def to_lists(enrol: pd.DataFrame) -> tuple[list[dict], pd.DataFrame]:
    """Group into lists (programme, discipline, admission year) in the shape ledger_core.build_outputs expects."""
    parsed, recs = [], []
    for (lv, prog, disc, adm), g in enrol.groupby(["Level", "Programme", "Discipline", "adm_year"], sort=True):
        g = g.sort_values("name")
        name = f"{lv} | {prog} | {disc} | {int(adm)}"
        rows = pd.DataFrame({
            "sl": range(1, len(g) + 1), "name": g["name"].values, "code": g["code"].values, "dob": g["dob"].values,
            "gender": g["gender"].values, "caste": g["caste"].values, "religion": g["religion"].values,
            "community": g["community"].values, "fee": g["fee"].values, "address": g["address"].values,
            "mobile": g["mobile"].values, "email": g["email"].values, "status": g["status"].values,
            "remarks": g["remarks"].values, "cat_override": g["cat_override"].values,
            "ews_override": g["ews_override"].values, "flag": g["flag"].values,
        })
        parsed.append({"name": name, "key": name, "meta": {"kind": "Form"}, "rows": rows})
        recs.append({"File": name, "Source": "Form", "Level": lv, "Programme": prog, "Discipline": disc,
                     "Batch": int(adm), "Year of study": str(int(g["year"].iloc[0])), "Semester in list": "",
                     "Students": len(g)})
    return parsed, pd.DataFrame(recs)
