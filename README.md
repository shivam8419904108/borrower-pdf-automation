# Excel to Borrower PDF Automation

This Streamlit app reads every data row in an Excel workbook, fills a Word checklist, removes yellow highlighting, creates one PDF per borrower, and creates one combined PDF.

## Run locally
1. Install LibreOffice.
2. In this folder run: `pip install -r requirements.txt`
3. Run: `streamlit run app.py`

## Deploy on Streamlit Community Cloud
Upload this folder to GitHub. Create the app from `app.py`. The included `packages.txt` asks the server to install LibreOffice.

## Excel rules
- Row 1 contains headers.
- Each later row is one borrower.
- Keep a `Borrower Name` column for file naming.
- Labels can be adjusted on the screen if an Excel header and Word label differ.

## Output
- `All_Borrowers_Combined.pdf`
- ZIP containing individual PDFs, combined PDF, and processing log.
