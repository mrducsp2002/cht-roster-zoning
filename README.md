# CHT Roster Zoning Generator

Automated daily 15-minute zoning generator for CHT weekly rosters. Reads `paste report` and `Team` from an Excel workbook, schedules Huddles (`H`), staggered breaks (`40` & `10`), `AD`, `RM`, `R`, `GR`, `FR`, and home departments, and exports a formatted `.xlsx` workbook matching the store roster layout 1:1 with live Excel formulas and Conditional Formatting.

## Quick Start (Local)

### 1. Setup Environment
```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
```

### 2. Run Web App (Streamlit)
```bash
.venv/bin/streamlit run app.py
```
Opens `http://localhost:8501` in your browser. Upload a roster `.xlsx` workbook containing `paste report` and `Team`, optionally customize hourly targets (`R` / `FR` / `GR` / `RM` / `AD` / zoning end hour), preview each day, and download `<filename>_zoned.xlsx`.

### 3. Run Command Line (CLI)
```bash
.venv/bin/python main.py --input "/path/to/weekly_roster.xlsx"
```
Output is saved to `output/<input_name>_zoned.xlsx` (or pass `--output /path/to/out.xlsx`).

### 4. Run Automated Tests
```bash
.venv/bin/pytest -v
```

---

## Hosting Online (GitHub + Streamlit Community Cloud)

1. Push this folder to a **Private** GitHub repository:
   ```bash
   git add .
   git commit -m "Initial commit: CHT Roster Zoning Generator"
   git remote add origin https://github.com/<your-username>/<your-repo>.git
   git push -u origin main
   ```
2. Sign in to [Streamlit Community Cloud](https://share.streamlit.io) with your GitHub account.
3. Click **Create app**, select your repository, branch `main`, and main file path `app.py`, then click **Deploy**.
