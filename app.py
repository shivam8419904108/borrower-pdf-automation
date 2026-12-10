import io
import os
import re
import shutil
import subprocess
import tempfile
import time
import zipfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

import pandas as pd
import streamlit as st
from docx import Document
from docx.oxml.ns import qn
from pypdf import PdfReader, PdfWriter

st.set_page_config(page_title="Excel to Borrower PDFs", page_icon="📄", layout="wide")
st.title("Excel to Borrower PDF Automation")
st.caption("Creates one PDF per borrower, one combined PDF, and gives one ZIP download.")

DEFAULT_LABELS = {
    "Borrower Name": "Borrower Name:",
    "Borrower address:": "Borrower address:",
    "Borrower Address": "Borrower address:",
    "City": "City",
    "State": "State",
    "Pincode": "Pincode",
    "Occupation": "Occupation",
    "Occupation   ": "Occupation",
    "Loan Agreement": "Loan Agreement:",
    "End Use of the Loan:": "End Use of the Loan:",
    "End Use of the Loan": "End Use of the Loan:",
    "Asset Details": "Asset Details",
    "Asset Type": "Asset  Type",
    "Financed Amount": "Financed  Amount",
    "Original Loan Tenure": "Original Loan Tenure",
    "Customer IRR%(all inclusive)": "Customer IRR%(all inclusive)",
    "ID no:": "ID no:",
    "ID no": "ID no:",
    "Photograph": "Photograph:",
    "PAN": "PAN (Mandatory):",
    "Date of birth": "Date of birth",
}

COLON_FIELDS = {
    "City", "State", "Pincode", "Asset Details", "Asset Type",
    "Financed Amount", "Original Loan Tenure",
    "Customer IRR%(all inclusive)", "Date of birth",
}
YES_NO_COLUMNS = {"Loan Agreement", "Photograph"}
SKIP_COLUMNS = {"Borrower"}


def clean(value):
    if value is None or pd.isna(value):
        return ""
    if isinstance(value, pd.Timestamp):
        return value.strftime("%d-%m-%Y")
    if hasattr(value, "strftime") and not isinstance(value, str):
        try:
            return value.strftime("%d-%m-%Y")
        except Exception:
            pass
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def safe_name(value):
    name = re.sub(r'[\\/:*?"<>|]+', "_", clean(value)).strip(" ._")
    return name[:120] or "Borrower"


def iter_paragraphs(parent):
    for paragraph in parent.paragraphs:
        yield paragraph
    for table in parent.tables:
        for row in table.rows:
            for cell in row.cells:
                yield from iter_paragraphs(cell)


def paragraph_text(paragraph):
    return "".join(run.text for run in paragraph.runs)


def set_checkbox_font(run):
    run.font.name = "DejaVu Sans"
    rpr = run._element.get_or_add_rPr()
    fonts = rpr.get_or_add_rFonts()
    fonts.set(qn("w:ascii"), "DejaVu Sans")
    fonts.set(qn("w:hAnsi"), "DejaVu Sans")
    fonts.set(qn("w:eastAsia"), "DejaVu Sans")


def remove_yellow(document):
    for paragraph in iter_paragraphs(document):
        for run in paragraph.runs:
            run.font.highlight_color = None
            rpr = run._element.get_or_add_rPr()
            for tag in (qn("w:highlight"), qn("w:shd")):
                for element in list(rpr.findall(tag)):
                    rpr.remove(element)


def normalize_checkboxes(document):
    for paragraph in iter_paragraphs(document):
        for run in paragraph.runs:
            symbols = run._element.findall(".//" + qn("w:sym"))
            if symbols:
                for symbol in symbols:
                    parent = symbol.getparent()
                    if parent is not None:
                        parent.remove(symbol)
                run.text = "☐"
                set_checkbox_font(run)


def ensure_colon(paragraph, label):
    full = paragraph_text(paragraph)
    match = re.search(re.escape(label), full, flags=re.IGNORECASE)
    if not match or re.match(r"\s*:", full[match.end():]):
        return
    for run in paragraph.runs:
        match = re.search(re.escape(label), run.text, flags=re.IGNORECASE)
        if match:
            end = match.end()
            run.text = run.text[:end] + ":" + run.text[end:]
            return


def normalized_choice(value):
    return clean(value).lower().replace("_", " ").replace("-", " ").strip()


def mark_yes_no(paragraph, label, value):
    full = paragraph_text(paragraph)
    if label.lower() not in full.lower() or "yes" not in full.lower() or not re.search(r"\bno\b", full, re.I):
        return False
    choice = normalized_choice(value)
    if not choice:
        return False
    yes_selected = choice in {"yes", "y", "true", "1", "selected", "applicable"}
    no_selected = choice in {"no", "n", "false", "0", "not selected", "not applicable", "na", "n/a"}
    if not (yes_selected or no_selected):
        return False
    previous = ""
    changed = False
    for run in paragraph.runs:
        text = run.text.strip()
        if text in {"☐", "☑", "☒", "□", "■"}:
            if "yes" in previous.lower():
                run.text = "☑" if yes_selected else "☐"
                set_checkbox_font(run)
                changed = True
            elif re.search(r"\bno\b", previous, re.I):
                run.text = "☑" if no_selected else "☐"
                set_checkbox_font(run)
                changed = True
        elif text:
            previous = text
    return changed


def mark_occupation(paragraph, label, value):
    full = paragraph_text(paragraph)
    if label.lower() not in full.lower():
        return False
    choice = normalized_choice(value)
    if not choice:
        return False
    aliases = {"selfemployed": "self employed", "other": "others"}
    choice = aliases.get(choice, choice)
    previous = ""
    changed = False
    for run in paragraph.runs:
        text = run.text.strip()
        if text in {"☐", "☑", "☒", "□", "■"}:
            previous_normal = previous.lower().replace("-", " ")
            option = None
            if "self employed" in previous_normal:
                option = "self employed"
            elif "salaried" in previous_normal:
                option = "salaried"
            elif "others" in previous_normal:
                option = "others"
            if option:
                run.text = "☑" if choice == option else "☐"
                set_checkbox_font(run)
                changed = True
        elif text:
            previous = text
    return changed


def replace_tokens(document, row):
    tokens = {}
    for column in row.index:
        value = clean(row[column])
        tokens[f"«{column}»"] = value
        tokens[f"<<{column}>>"] = value
        tokens[f"{{{{{column}}}}}"] = value
    for paragraph in iter_paragraphs(document):
        for run in paragraph.runs:
            for token, value in tokens.items():
                if token in run.text:
                    run.text = run.text.replace(token, value)
                    run.font.highlight_color = None
        full = paragraph_text(paragraph)
        for token, value in tokens.items():
            if token in full:
                replaced = full.replace(token, value)
                if paragraph.runs:
                    paragraph.runs[0].text = replaced
                    for extra in paragraph.runs[1:]:
                        extra.text = ""
                break


def append_after_label(paragraph, label, value, column, used):
    if column in used:
        return False
    value = clean(value)
    if not value:
        return False
    full = paragraph_text(paragraph)
    if label.lower() not in full.lower():
        return False
    if column in COLON_FIELDS:
        ensure_colon(paragraph, label)
        full = paragraph_text(paragraph)
    if value.lower() in full.lower():
        used.add(column)
        return True
    for run in paragraph.runs:
        position = run.text.lower().find(label.lower())
        if position < 0:
            continue
        end = position + len(label)
        colon = re.match(r"\s*:", run.text[end:])
        if colon:
            end += colon.end()
        run.text = run.text[:end] + " " + value + run.text[end:]
        run.font.highlight_color = None
        used.add(column)
        return True
    new_run = paragraph.add_run(" " + value)
    new_run.bold = False
    new_run.underline = False
    new_run.font.highlight_color = None
    used.add(column)
    return True


def fill_document(template_path, row, output_path, mapping):
    document = Document(template_path)
    remove_yellow(document)
    normalize_checkboxes(document)
    replace_tokens(document, row)
    used = set()
    for paragraph in iter_paragraphs(document):
        for column, label in mapping.items():
            if column not in row.index or column in used or column in SKIP_COLUMNS:
                continue
            if column.strip() == "Occupation":
                if mark_occupation(paragraph, label, row[column]):
                    used.add(column)
                continue
            if column in YES_NO_COLUMNS:
                if mark_yes_no(paragraph, label, row[column]):
                    used.add(column)
                continue
            append_after_label(paragraph, label, row[column], column, used)
    remove_yellow(document)
    document.save(output_path)


def find_libreoffice():
    candidates = [
        shutil.which("libreoffice"), shutil.which("soffice"),
        "/usr/bin/libreoffice", "/usr/bin/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for candidate in candidates:
        if candidate and Path(candidate).exists():
            return str(candidate)
    raise RuntimeError("LibreOffice not found. Keep packages.txt in the GitHub root with: libreoffice")


def convert_pdf(docx_path, output_dir, libreoffice_command):
    expected_pdf = Path(output_dir) / (Path(docx_path).stem + ".pdf")
    profile = Path(tempfile.mkdtemp(prefix="lo_profile_"))
    try:
        command = [
            libreoffice_command,
            "-env:UserInstallation=file://" + str(profile),
            "--headless", "--convert-to", "pdf:writer_pdf_Export",
            "--outdir", str(output_dir), str(docx_path),
        ]
        environment = os.environ.copy()
        environment["HOME"] = str(profile)
        completed = subprocess.run(
            command, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
            text=True, timeout=240, env=environment,
        )
        if not expected_pdf.exists() or expected_pdf.stat().st_size == 0:
            raise RuntimeError(completed.stderr or completed.stdout or "PDF conversion failed")
        return expected_pdf
    finally:
        shutil.rmtree(profile, ignore_errors=True)


def process_one(index, row_dict, columns, template_path, work_dir, mapping, borrower_column, libreoffice_command):
    row = pd.Series(row_dict, index=columns)
    borrower = safe_name(row.get(borrower_column, f"Borrower_{index + 1}"))
    base_name = f"{index + 1:05d}_{borrower}"
    docx_path = Path(work_dir) / f"{base_name}.docx"
    fill_document(template_path, row, docx_path, mapping)
    pdf_path = convert_pdf(docx_path, work_dir, libreoffice_command)
    try:
        docx_path.unlink(missing_ok=True)
    except Exception:
        pass
    return index, borrower, pdf_path


def generate_zip(excel_bytes, template_bytes, sheet_name, mapping, borrower_column, start_row, end_row, workers, progress_callback):
    with tempfile.TemporaryDirectory() as temporary:
        temporary = Path(temporary)
        excel_path = temporary / "data.xlsx"
        template_path = temporary / "template.docx"
        output_dir = temporary / "pdfs"
        output_dir.mkdir()
        excel_path.write_bytes(excel_bytes)
        template_path.write_bytes(template_bytes)

        dataframe = pd.read_excel(excel_path, sheet_name=sheet_name, dtype=object, engine="openpyxl")
        dataframe = dataframe.dropna(how="all").reset_index(drop=True)
        if dataframe.empty:
            raise ValueError("The selected sheet has no data rows.")

        start_index = max(0, int(start_row) - 1)
        end_index = min(len(dataframe), int(end_row))
        selected = dataframe.iloc[start_index:end_index].copy().reset_index(drop=True)
        if selected.empty:
            raise ValueError("No rows selected.")

        libreoffice_command = find_libreoffice()
        columns = list(selected.columns)
        results = {}
        errors = []
        total = len(selected)
        max_workers = max(1, min(int(workers), 4, total))

        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            futures = {}
            for index, row in selected.iterrows():
                future = executor.submit(
                    process_one, index, row.to_dict(), columns, template_path,
                    output_dir, mapping, borrower_column, libreoffice_command,
                )
                futures[future] = index

            completed_count = 0
            for future in as_completed(futures):
                index = futures[future]
                try:
                    result_index, borrower, pdf_path = future.result()
                    results[result_index] = (borrower, pdf_path)
                except Exception as error:
                    errors.append(f"Excel data row {start_index + index + 1}: {error}")
                completed_count += 1
                progress_callback(completed_count, total)

        if errors:
            preview = " | ".join(errors[:5])
            raise RuntimeError(f"{len(errors)} row(s) failed. {preview}")

        writer = PdfWriter()
        zip_buffer = io.BytesIO()
        combined_path = temporary / "All_Borrowers_Combined.pdf"

        for index in sorted(results):
            _, pdf_path = results[index]
            reader = PdfReader(str(pdf_path))
            for page in reader.pages:
                writer.add_page(page)
        with open(combined_path, "wb") as combined_file:
            writer.write(combined_file)

        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as archive:
            for index in sorted(results):
                _, pdf_path = results[index]
                archive.write(pdf_path, arcname=f"Individual_PDFs/{pdf_path.name}")
            archive.write(combined_path, arcname="All_Borrowers_Combined.pdf")

        return zip_buffer.getvalue(), total


left, right = st.columns(2)
with left:
    excel_upload = st.file_uploader("1. Upload Excel (.xlsx)", type=["xlsx"])
with right:
    template_upload = st.file_uploader("2. Upload Word template (.docx)", type=["docx"])

if excel_upload and template_upload:
    excel_bytes = excel_upload.getvalue()
    template_bytes = template_upload.getvalue()
    try:
        workbook = pd.ExcelFile(io.BytesIO(excel_bytes), engine="openpyxl")
        sheet = st.selectbox("Excel sheet", workbook.sheet_names)
        preview = pd.read_excel(io.BytesIO(excel_bytes), sheet_name=sheet, dtype=object, engine="openpyxl")
        preview = preview.dropna(how="all").reset_index(drop=True)
        if preview.empty:
            st.error("The selected sheet has no data rows.")
            st.stop()
        st.success(f"Excel contains {len(preview):,} data rows.")
        st.dataframe(preview.head(10), use_container_width=True)

        columns = list(preview.columns)
        default_borrower = columns.index("Borrower Name") if "Borrower Name" in columns else 0
        borrower_column = st.selectbox("Column used for PDF file names", columns, index=default_borrower)

        with st.expander("Column-to-Word mapping", expanded=False):
            mapping = {}
            for column in columns:
                default_label = DEFAULT_LABELS.get(str(column), str(column).strip())
                label = st.text_input(f"Excel: {column}", value=default_label, key=f"map_{column}")
                if label.strip():
                    mapping[column] = label.strip()

        range_left, range_right, worker_col = st.columns(3)
        with range_left:
            start_row = st.number_input("Start data row", 1, len(preview), 1, 1)
        with range_right:
            end_row = st.number_input("End data row", 1, len(preview), min(len(preview), 100), 1)
        with worker_col:
            workers = st.selectbox("Parallel workers", [1, 2, 3, 4], index=2, help="Use 3 on Streamlit Cloud. Use 4 only if stable.")

        selected_count = max(0, int(end_row) - int(start_row) + 1)
        st.info(f"Will create {selected_count:,} individual PDF(s), one combined PDF, and one ZIP download.")
        progress = st.progress(0)
        status = st.empty()

        def update_progress(done, total):
            progress.progress(min(100, int(done * 100 / max(total, 1))))
            status.write(f"Creating PDFs: {done:,} / {total:,}")

        if st.button("Generate ZIP", type="primary", use_container_width=True):
            if int(start_row) > int(end_row):
                st.error("Start row cannot be greater than end row.")
            else:
                try:
                    status.write("Starting...")
                    zip_bytes, processed = generate_zip(
                        excel_bytes, template_bytes, sheet, mapping, borrower_column,
                        start_row, end_row, workers, update_progress,
                    )
                    progress.progress(100)
                    status.write("Completed")
                    st.success(f"Completed {processed:,} borrower PDF(s).")
                    st.download_button(
                        "Download ZIP", zip_bytes,
                        f"Borrower_PDFs_{int(start_row)}_to_{int(end_row)}.zip",
                        "application/zip", type="primary", use_container_width=True,
                    )
                except subprocess.TimeoutExpired:
                    st.error("A PDF conversion timed out. Use a smaller row range or reduce workers to 2.")
                except Exception as error:
                    st.error(f"Could not generate ZIP: {error}")
                    st.exception(error)
    except Exception as error:
        st.error(f"Could not read the Excel file: {error}")
else:
    st.info("Upload both the Excel file and Word template to continue.")
