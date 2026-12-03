# PhD Expert Validation System

A Streamlit-based web application for expert review of a research instrument, with item-level I-CVI, S-CVI/Ave, S-CVI/UA, Lawshe CVR, Aiken's V, modified kappa, dashboard, Excel export and PDF export.

## Run locally

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
```

Set an administrator password before running:

**Windows PowerShell**
```powershell
$env:ADMIN_PASSWORD="use-a-long-unique-password"
$env:DB_PATH="expert_validation.db"
streamlit run app.py
```

**macOS/Linux**
```bash
export ADMIN_PASSWORD="use-a-long-unique-password"
export DB_PATH="expert_validation.db"
streamlit run app.py
```

Open the local URL shown by Streamlit.

## Load your instrument

1. Open the Administrator tab.
2. Enter the administrator password.
3. Download the CSV template.
4. Replace sample rows with the approved instrument items.
5. Upload the CSV. Required columns: `item_id`, `construct`, `dimension`, `item_text`.
6. Share the public website URL with experts.

The sample CSV rows are illustrative placeholders, not a complete version of the research instrument.

## Deploy on Render

1. Create a GitHub repository and upload `app.py`, `requirements.txt`, and `render.yaml`.
2. In Render, choose **New > Blueprint** and connect the repository.
3. Render reads `render.yaml` and creates the web service and persistent disk.
4. Set a strong `ADMIN_PASSWORD` in the Render environment settings.
5. Open the deployed URL and upload the approved item CSV.

A persistent disk is configured for the SQLite database. Render persistent disks and service plans may incur charges; check current Render pricing before deployment. Do not deploy with the default local fallback administrator password.

## Method notes

- Relevance: 4-point scale; ratings 3 and 4 are counted as relevant for I-CVI.
- Essentiality: 3-point scale; only “Essential” is counted for CVR.
- Aiken's V: calculated from the 4-point relevance rating, not from the essentiality scale.
- Modified kappa: chance agreement uses the conventional binomial `Pc = C(N,A) × 0.5^N`.
- S-CVI/UA: proportion of rated items with unanimous relevant agreement.

The system reports coefficients; it intentionally does not apply a universal CVR cutoff or automatically make retain/revise/delete decisions. The researcher should pre-specify decision rules based on the number of experts and the selected methodological reference.

## Important limitations before formal use

This is an initial working prototype. Before collecting real expert responses:
- Have the statistical logic independently checked against hand-calculated examples.
- Add your institution's consent and privacy statement.
- Decide whether experts may submit once or revise/resubmit; this prototype currently allows repeat submissions.
- Consider whether anonymous responses or identifiable expert profiles are appropriate.
- Test backup and restore procedures.
- Confirm the hosting plan's persistent storage, privacy and cost implications.


## Preloaded example instrument

On first launch with an empty database, the app preloads seven example items (PS1–PS7) under AI Trust → Data Privacy & Security Trust. The same items are supplied in `sample_PS_items.csv`. These are demonstration items only. Review and approve wording, expert instructions, consent language and scoring protocol with your supervisor before formal data collection. The Administrator can upload a complete CSV to replace the active instrument.
