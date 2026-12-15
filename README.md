# Course File Audit (Streamlit)

Departmental internal audit tool: the auditor enters name + email, **ticks** every document present in each course file,
**comments** on what is missing, and on submit a PDF report (summary + analysis + charts) and an Excel sheet are
**emailed to the auditor and the HOD**.

## Files
| File | Purpose |
|---|---|
| `app.py` | Web UI, validation, email sending |
| `report.py` | Scoring, analysis, PDF & Excel generation |
| `data/courses.json` | Classes, courses, faculty, 16 checklist points (generated from your Excel) |
| `build_courses.py` | Regenerates `courses.json` from next year's Excel: `python build_courses.py new.xlsx` |

## Run locally
```bash
pip install -r requirements.txt
cp .streamlit/secrets.toml.example .streamlit/secrets.toml   # then edit
streamlit run app.py
```

## Deploy (free) from GitHub
1. Push this folder to a GitHub repo (`secrets.toml` is git-ignored — never commit passwords).
2. Go to https://share.streamlit.io → **New app** → pick the repo, main file `app.py`.
3. **Advanced settings → Secrets**: paste the contents of `secrets.toml.example` with real values.
4. Gmail: enable 2-step verification, then create an **App Password** and use it as `SMTP_PASSWORD`.

> GitHub Pages cannot send email (static only), so Streamlit Community Cloud (or Render/Railway) is used.
> Streamlit Cloud storage is temporary: the emailed report is your permanent record.
