
# World Analogs — Streamlit App (Modern .xlsx version)

**Use this if you can upload a converted `.xlsx` workbook.** It relies on modern Pandas with `openpyxl` and does **not** support `.xls`.

## Deploy on Streamlit Community Cloud
- App file: `app.py` (upload your `.xlsx` in the UI)
- Requirements: modern stack (Pandas 2.x)

## Run locally
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Why this version?
- No brittle legacy dependencies
- Faster and more compatible with Streamlit Cloud
