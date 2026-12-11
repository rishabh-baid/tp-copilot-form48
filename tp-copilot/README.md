# TP Copilot | ICAI AICA Level 2 capstone
AI-assisted Form 48 preparation and reconciliation prototype. Form 48 replaces Form 3CEB under section 172 of the Income-tax Act 2025 and rule 85 of Income-tax Rules 2026. Official reference: https://www.incometaxindia.gov.in/w/faqs-on-forms-as-per-income-tax-rules-2026-1

## Run locally
Python 3.11 or 3.12 recommended. Run `python -m pip install -r requirements.txt` then `python -m streamlit run app.py` or double-click Run_Windows.bat. Demo mode requires no key. For live Gemini, enter your own Google AI Studio key in the sidebar and consent to sending selected data; model is configurable. Never commit credentials. Use synthetic data only for demonstrations. Upload the sample study and books in Upload mode to demonstrate extraction; align IDs and review fields before export.

## Deploy
Upload the contents of this folder (not the enclosing folder) to a new GitHub repository. At https://share.streamlit.io/ create an app from that repository, branch main, entrypoint app.py. No server-side secret needed: evaluators can use demo mode or supply their own key. Public cloud hosting is not suitable for confidential client information in this prototype.

## Scope
Draft Form 48 PDF and Excel based on the prescribed numbered Parts A-F layout (https://indiacode.ecourtsindia.com/income-tax-forms/48-2026.pdf), including Part B aggregates, linked AE and transaction IDs, editable statutory details, limited Part E summary and unsigned certification fields. Separate reconciliation and review exports remain available. Note 6 classifications are suggestions; ALP and adjustment are reviewer inputs, not automatically inferred. Detailed Note 13/14 computation, deemed international, SDT and APA transaction details require professional completion. No statutory certification, JSON export, portal upload or benchmarking simulation. Internal AI response parsing is not a filing export. Text-based PDF only; transaction IDs must be aligned manually. AI outputs are unverified. All sample data fictional.

## Demo script (2 minutes)
1. Open demo; explain section 172/rule 85 and the manual compliance problem.
2. Show input registers and open the Form 48 draft & downloads tab. Download the form PDF and Excel and show the numbered parts.
3. Show INR 500,000 discrepancy and missing AE tax ID in Reconciliation.
4. Enter API key off-camera, consent, run Gemini review; explain deterministic vs generative checks.
5. Download supporting reconciliation Excel and review PDF separately. Explain professional review and scope limitations.
6. Optionally upload the supplied PDF and Excel in Upload mode and demonstrate live extraction.

## Test
`python test_engine.py` verifies the deterministic demo and export generation. Live API and deployed UI require user-side testing.

## Project description
TP Copilot transforms a transfer pricing study and transaction register into draft Form 48 working papers and an exception dashboard. Gemini extracts document evidence and assists professional review, while Python performs deterministic checks and reconciliation. Users confirm extracted values before exporting reviewable Excel and PDF outputs. The prototype supports ordinary international transactions only and does not certify or file tax forms.
