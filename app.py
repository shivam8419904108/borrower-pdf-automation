import io, os, re, shutil, subprocess, tempfile, zipfile, time
from pathlib import Path
import streamlit as st
import pandas as pd
from docx import Document
from docx.enum.text import WD_COLOR_INDEX
from docx.oxml.ns import qn
from pypdf import PdfReader, PdfWriter

st.set_page_config(page_title="Excel to Borrower PDF", page_icon="📄", layout="wide")
st.title("Excel to Borrower PDF Automation")
st.caption("Upload one Excel file and one Word template. One PDF is created per row and all PDFs are also combined.")

DEFAULT_LABELS = {
    "Borrower Name": "Borrower Name:",
    "Borrower address:": "Borrower address:",
    "City": "City",
    "State": "State",
    "Pincode": "Pincode",
    "Occupation   ": "Occupation",
    "Loan Agreement": "Loan Agreement:",
    "End Use of the Loan:": "End Use of the Loan:",
    "Asset Details": "Asset Details",
    "Asset Type": "Asset  Type",
    "Financed Amount": "Financed  Amount",
    "Original Loan Tenure": "Original Loan Tenure",
    "Customer IRR%(all inclusive)": "Customer IRR%(all inclusive)",
    "ID no:": "ID no:",
    "Photograph": "Photograph:",
    "PAN": "PAN (Mandatory):",
    "Date of birth": "Date of birth",
}

def clean(v):
    if pd.isna(v): return ""
    if hasattr(v, "strftime") and not isinstance(v, str):
        try: return v.strftime("%d-%m-%Y")
        except Exception: pass
    if isinstance(v, float) and v.is_integer(): return str(int(v))
    return str(v).strip()

def safe_name(v):
    s = re.sub(r'[\\/:*?"<>|]+', '_', clean(v)).strip(' ._')
    return (s[:120] or "Borrower")

def iter_paragraphs(parent):
    for p in parent.paragraphs: yield p
    for table in parent.tables:
        for row in table.rows:
            for cell in row.cells:
                yield from iter_paragraphs(cell)

def remove_yellow(doc):
    for p in iter_paragraphs(doc):
        for run in p.runs:
            run.font.highlight_color = None
            rPr = run._element.get_or_add_rPr()
            for tag in (qn('w:highlight'), qn('w:shd')):
                for el in list(rPr.findall(tag)):
                    rPr.remove(el)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                tcPr = cell._tc.get_or_add_tcPr()
                for el in list(tcPr.findall(qn('w:shd'))): tcPr.remove(el)

def normalize_template_checkboxes(doc):
    """Convert the template's Symbol-font 0x7F glyphs to stable Unicode empty boxes."""
    for paragraph in iter_paragraphs(doc):
        for run in paragraph.runs:
            syms = run._element.findall('.//' + qn('w:sym'))
            if syms:
                for sym in syms:
                    run._element.remove(sym)
                run.text = '☐'
                run.font.name = 'DejaVu Sans'

def mark_yes_no(paragraph, label, value):
    full = ''.join(r.text for r in paragraph.runs)
    if label.lower() not in full.lower() or 'yes' not in full.lower() or 'no' not in full.lower():
        return False
    choice = clean(value).strip().lower()
    if not choice:
        return False
    yes_selected = choice in {'yes','y','true','1','selected','applicable'}
    no_selected = choice in {'no','n','false','0','not selected','not applicable','na','n/a'}
    if not (yes_selected or no_selected):
        return False
    previous = ''
    changed = False
    for run in paragraph.runs:
        if run.text in {'☐','☑','☒'}:
            if 'yes' in previous.lower():
                run.text = '☑' if yes_selected else '☐'; changed=True
            elif re.search(r'(?i)\bno\b', previous):
                run.text = '☑' if no_selected else '☐'; changed=True
            run.font.name = 'DejaVu Sans'
        elif run.text.strip():
            previous = run.text
    return changed

def mark_choice(paragraph, label, value, choices):
    full = ''.join(r.text for r in paragraph.runs)
    if label.lower() not in full.lower():
        return False
    selected = clean(value).strip().lower().replace('_',' ').replace('-',' ')
    if not selected:
        return False
    previous = ''
    changed = False
    for run in paragraph.runs:
        if run.text in {'☐','☑','☒'}:
            prev_norm = previous.lower().replace('-',' ')
            matched = next((c for c in choices if c.lower().replace('-',' ') in prev_norm), None)
            if matched:
                run.text = '☑' if selected == matched.lower().replace('-',' ') or (selected=='other' and matched.lower()=='others') else '☐'
                run.font.name = 'DejaVu Sans'; changed=True
        elif run.text.strip():
            previous = run.text
    return changed

def ensure_colon_after_label(paragraph, label):
    """Add a colon to a label only when the template does not already contain one."""
    full = ''.join(r.text for r in paragraph.runs)
    m = re.search(re.escape(label), full, flags=re.I)
    if not m:
        return
    tail = full[m.end():]
    if re.match(r'\s*:', tail):
        return
    for run in paragraph.runs:
        m2 = re.search(re.escape(label), run.text, flags=re.I)
        if m2:
            end=m2.end(); run.text=run.text[:end] + ':' + run.text[end:]
            return

def append_after_label(paragraph, label, value, used_key, key):
    if not value or key in used_key: return False
    full = ''.join(r.text for r in paragraph.runs)
    if label.lower() not in full.lower(): return False
    if key in {'City','State','Pincode','Asset Details','Asset Type','Financed Amount','Original Loan Tenure','Customer IRR%(all inclusive)','Date of birth'}:
        ensure_colon_after_label(paragraph, label)
        full = ''.join(r.text for r in paragraph.runs)
    # Prefer the run containing the full label to preserve layout and formatting.
    for run in paragraph.runs:
        pos = run.text.lower().find(label.lower())
        if pos >= 0:
            end = pos + len(label)
            # Keep punctuation attached to the label: City: VALUE, not City VALUE:.
            suffix = run.text[end:]
            cm = re.match(r'\s*:', suffix)
            if cm:
                end += cm.end()
            if value.lower() not in run.text.lower():
                run.text = run.text[:end] + " " + value + run.text[end:]
                run.font.highlight_color = None
            used_key.add(key); return True
    # If Word split the label across runs, append immediately to the paragraph.
    r = paragraph.add_run(" " + value)
    r.bold = False; r.underline = False; r.font.highlight_color = None
    used_key.add(key); return True

def fill_docx(template_path, row, out_path, mapping):
    doc = Document(template_path)
    remove_yellow(doc)
    normalize_template_checkboxes(doc)
    used = set()
    # Replace mail-merge style tokens first, including «Header», <<Header>>, {{Header}}.
    tokens = {}
    for col in row.index:
        val = clean(row[col])
        tokens.update({f"«{col}»": val, f"<<{col}>>": val, f"{{{{{col}}}}}": val})
    if 'SRNO' not in row.index:
        tokens['«SRNO»'] = clean(row.name + 1)
    for p in iter_paragraphs(doc):
        for run in p.runs:
            for token, val in tokens.items():
                if token in run.text:
                    run.text = run.text.replace(token, val)
                    run.font.highlight_color = None
    # Replace tokens that Word has split across several runs.
    for p in iter_paragraphs(doc):
        full = ''.join(r.text for r in p.runs)
        for token, val in tokens.items():
            if token in full and token != val:
                new_text = full.replace(token, val)
                if p.runs:
                    p.runs[0].text = new_text
                    for extra in p.runs[1:]: extra.text = ''
                break
    # Fill labels in document order while retaining the template's tables, spacing and emphasis.
    yes_no_columns = {'Loan Agreement','Photograph'}
    occupation_columns = {'Occupation', 'Occupation   '}
    skip_columns = {'Borrower'}  # headings/duplicate names must not be overwritten
    for p in iter_paragraphs(doc):
        for col, label in mapping.items():
            if col not in row.index or col in used or col in skip_columns:
                continue
            if col in occupation_columns and mark_choice(p, label, row[col], ['Salaried','Self-employed','Others']):
                used.add(col)
            elif col in yes_no_columns and mark_yes_no(p, label, row[col]):
                used.add(col)
            else:
                append_after_label(p, label, clean(row[col]), used, col)
    remove_yellow(doc)
    doc.save(out_path)

def convert_pdf(docx_path, out_dir):
    pdf = Path(out_dir) / (Path(docx_path).stem + '.pdf')
    office = shutil.which('libreoffice') or shutil.which('soffice')
    if not office:
        raise RuntimeError('LibreOffice is not installed. Confirm packages.txt is in the GitHub repository root and contains: libreoffice')
    errors = []
    for attempt in range(2):
        profile = Path(tempfile.mkdtemp(prefix='lo_profile_'))
        try:
            cmd = [office, '-env:UserInstallation=file://' + str(profile), '--headless',
                   '--convert-to', 'pdf:writer_pdf_Export', '--outdir', str(out_dir), str(docx_path)]
            cp = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                                text=True, timeout=180, env={**os.environ, 'HOME': str(profile)})
            if pdf.exists() and pdf.stat().st_size > 0:
                return pdf
            errors.append(f'Attempt {attempt+1}, exit {cp.returncode}: {cp.stderr or cp.stdout}')
            time.sleep(1)
        finally:
            shutil.rmtree(profile, ignore_errors=True)
    raise RuntimeError('LibreOffice could not create the PDF. ' + ' | '.join(errors))

def make_outputs(excel_bytes, template_bytes, sheet_name, borrower_col, custom_mapping):
    with tempfile.TemporaryDirectory() as td:
        td = Path(td); xlsx=td/'data.xlsx'; tpl=td/'template.docx'; out=td/'out'; out.mkdir()
        xlsx.write_bytes(excel_bytes); tpl.write_bytes(template_bytes)
        df = pd.read_excel(xlsx, sheet_name=sheet_name, dtype=object, engine='openpyxl')
        df = df.dropna(how='all').reset_index(drop=True)
        if df.empty: raise ValueError('The selected sheet has no data rows.')
        writer = PdfWriter(); zip_buffer = io.BytesIO(); log=[]
        with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as z:
            for i, row in df.iterrows():
                name=safe_name(row.get(borrower_col, f'Borrower_{i+1}'))
                base=f'{i+1:04d}_{name}'
                docx=out/f'{base}.docx'; fill_docx(tpl,row,docx,custom_mapping)
                pdf=convert_pdf(docx,out)
                for page in PdfReader(str(pdf)).pages: writer.add_page(page)
                z.write(pdf, arcname=pdf.name)
                log.append({'Row':i+2,'Borrower':name,'PDF':pdf.name,'Status':'Created'})
            merged=td/'All_Borrowers_Combined.pdf'
            with open(merged,'wb') as f: writer.write(f)
            z.write(merged, arcname=merged.name)
            log_df=pd.DataFrame(log); log_path=td/'Processing_Log.xlsx'; log_df.to_excel(log_path,index=False)
            z.write(log_path,arcname=log_path.name)
        return merged.read_bytes(), zip_buffer.getvalue(), pd.DataFrame(log)

c1,c2=st.columns(2)
with c1: excel=st.file_uploader('1. Upload Excel (.xlsx)',type=['xlsx'])
with c2: template=st.file_uploader('2. Upload Word template (.docx)',type=['docx'])
if excel and template:
    raw=excel.getvalue(); xl=pd.ExcelFile(io.BytesIO(raw),engine='openpyxl')
    sheet=st.selectbox('Excel sheet',xl.sheet_names)
    preview=pd.read_excel(io.BytesIO(raw),sheet_name=sheet,nrows=8,engine='openpyxl')
    st.dataframe(preview,use_container_width=True)
    cols=list(preview.columns)
    default_b=cols.index('Borrower Name') if 'Borrower Name' in cols else 0
    borrower_col=st.selectbox('Column used for PDF file name',cols,index=default_b)
    with st.expander('Column-to-Word label mapping (edit only if your template label is different)'):
        mapping={}
        for col in cols:
            suggested=DEFAULT_LABELS.get(str(col),str(col).strip())
            label=st.text_input(f'Excel: {col}',value=suggested,key=f'map_{col}')
            if label.strip(): mapping[col]=label.strip()
    remove_yellow_option=st.checkbox('Remove yellow highlighting from final PDFs',value=True,disabled=True)
    st.info('The app removes yellow highlights/shading from the Word output before PDF conversion.')
    if st.button('Generate all borrower PDFs',type='primary'):
        try:
            with st.spinner('Creating individual and combined PDFs...'):
                merged, bundle, log=make_outputs(raw,template.getvalue(),sheet,borrower_col,mapping)
            st.success(f'Completed {len(log)} borrower PDF(s).')
            st.dataframe(log,use_container_width=True)
            st.download_button('Download combined PDF',merged,'All_Borrowers_Combined.pdf','application/pdf',use_container_width=True)
            st.download_button('Download ZIP (individual PDFs + combined PDF + log)',bundle,'Borrower_PDF_Output.zip','application/zip',use_container_width=True)
        except Exception as e:
            st.error(f'Could not generate files: {e}')
            st.exception(e)
else:
    st.info('Upload both files to continue. Excel row 1 must contain column headers; each following row creates one borrower PDF.')
