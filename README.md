# Engineers Shift Rota – Streamlit Dashboard

Shows who is on duty today (Morning / Evening / Night / General, plus Rest and On Leave),
the rota for any date range, a roster matrix and a workload chart.
Data comes from the **Rota** sheet of the shared Excel workbook.

## Files
- `app.py` – the app
- `requirements.txt` – dependencies
- `.streamlit/config.toml` – theme
- `data/Rota.xlsx` – SAMPLE rota used only if the live link cannot be read

## Run locally
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Deploy (GitHub + Streamlit Community Cloud)
1. Create a GitHub repo and push these files (`git add . && git commit -m "rota dashboard" && git push`).
2. Go to https://share.streamlit.io → **New app** → pick the repo, branch `main`, main file `app.py` → **Deploy**.
3. (Recommended) In the app's **Settings → Secrets** add your workbook link so it is not stored in the code:
   ```toml
   ROTA_URL = "https://your-sharepoint-share-link"
   ```

## Connecting the SharePoint file
The app downloads the file with `download=1` added to the share link, so the link must be
**"Anyone with the link can view"** (SharePoint: Share → Link settings → Anyone). Organisation or
student accounts often block this. If so, either:
- upload the .xlsx from the app sidebar each time, or
- replace `data/Rota.xlsx` in the repo (note: a public repo exposes the file), or
- use a different host with a direct-download link (e.g. a Google Drive/Sheets export link).

The data refreshes every 5 minutes, or press **Refresh data** in the sidebar.

## Sheet format expected
Sheet named `Rota`; header row has `Date` in column A and engineer names from column C
(optionally a `Coverage` column after them). One row per date, one code per engineer:
`M` Morning, `E` Evening, `N` Night, `G` General, `R` Rest, `L` On Leave.
New engineers added as header columns appear automatically. Timezone is Asia/Karachi (change `TZ` in `app.py`).
