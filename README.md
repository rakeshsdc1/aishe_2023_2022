# CampusLedger Register

Reads the University of Kerala **Register of Candidates** as text PDFs (one course, one admission year) or as an Excel file (one sheet per course, with an Admn Year column). The register has no gender column.

1. **Step 1** - upload the register. The app makes one Excel *gender sheet* per discipline (all admission years together) with a Gender drop-down (Male / Female / Other), Status and From session (TC / discontinued) and category overrides.
2. **Step 2** - upload the completed sheets. You get the same reports as CampusLedger: dashboard, category-wise enrolment grids, category and fee-concession tables, programme-wise and consolidated Excel files (every file name carries the academic session and programme).

Nothing is stored by the app: files are processed in memory. Keep the completed gender sheets safe; they are the record. Update Status / From session in them every year and upload them again.

CampusLedger - IQAC Student Data Dashboard, Sanatana Dharma College, Alappuzha. Developed by Dr. Rakesh Chandran S. B, IQAC Coordinator and Associate Professor of Physics, Sanatana Dharma College, Alappuzha. - an IQAC SD College initiative.

| File | Purpose |
|---|---|
| `app.py` | the Streamlit app |
| `register_pdf.py` | reads the register PDF, writes and reads the gender sheets |
| `form_data.py`, `ledger_core.py`, `status_sheets.py` | programme / session rules, classification and Excel reports (shared with CampusLedger) |
| `config.json` | college name, credit line, programme and discipline lists |
| `sample_data/` | three invented register PDFs for a trial |
| `tests/test_register.py` | `python tests/test_register.py` |

Deploy: new private GitHub repository, then Streamlit Community Cloud (main file `app.py`). Secrets: only `viewer_password` and `admin_password`.
