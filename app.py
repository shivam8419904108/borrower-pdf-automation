import io
import os
import re
import shutil
import subprocess
import tempfile
import time
from pathlib import Path

import pandas as pd
import streamlit as st
from docx import Document
from docx.enum.text import WD_BREAK
from docx.oxml.ns import qn
from docxcompose.composer import Composer


# ============================================================
# STREAMLIT PAGE
# ============================================================

st.set_page_config(
    page_title="Excel to Combined Borrower PDF",
    page_icon="📄",
    layout="wide",
)

st.title("Excel to Combined Borrower PDF")
st.caption(
    "Upload one Excel file and one Word template. "
    "The application creates only one combined PDF."
)


# ============================================================
# DEFAULT EXCEL TO WORD MAPPING
# ============================================================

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


# These fields require a colon after the label.
COLON_FIELDS = {
    "City",
    "State",
    "Pincode",
    "Asset Details",
    "Asset Type",
    "Financed Amount",
    "Original Loan Tenure",
    "Customer IRR%(all inclusive)",
    "Date of birth",
}


# These Excel columns contain Yes/No values.
YES_NO_COLUMNS = {
    "Loan Agreement",
    "Photograph",
}


# These columns must not be added as normal text.
SKIP_COLUMNS = {
    "Borrower",
}


# ============================================================
# BASIC HELPERS
# ============================================================

def clean(value):
    """Safely convert an Excel value to display text."""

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


def iter_paragraphs(parent):
    """Return all paragraphs, including paragraphs inside tables."""

    for paragraph in parent.paragraphs:
        yield paragraph

    for table in parent.tables:
        for row in table.rows:
            for cell in row.cells:
                yield from iter_paragraphs(cell)


def paragraph_text(paragraph):
    return "".join(run.text for run in paragraph.runs)


# ============================================================
# FORMATTING HELPERS
# ============================================================

def remove_yellow_highlighting(document):
    """
    Remove yellow highlighting and yellow run shading.
    Table borders and general formatting remain unchanged.
    """

    for paragraph in iter_paragraphs(document):
        for run in paragraph.runs:
            run.font.highlight_color = None

            run_properties = run._element.get_or_add_rPr()

            highlights = list(
                run_properties.findall(qn("w:highlight"))
            )

            for highlight in highlights:
                run_properties.remove(highlight)

            shadings = list(
                run_properties.findall(qn("w:shd"))
            )

            for shading in shadings:
                fill = shading.get(qn("w:fill"))

                if fill and fill.upper() in {
                    "FFFF00",
                    "FFF2CC",
                    "FFEB9C",
                    "FFFF99",
                    "YELLOW",
                }:
                    run_properties.remove(shading)


def normalize_template_checkboxes(document):
    """
    Replace old Symbol-font checkbox objects with stable Unicode boxes.

    Empty checkbox: ☐
    Selected checkbox: ☑
    """

    for paragraph in iter_paragraphs(document):
        for run in paragraph.runs:
            symbol_elements = run._element.findall(
                ".//" + qn("w:sym")
            )

            if not symbol_elements:
                continue

            for symbol in symbol_elements:
                parent = symbol.getparent()

                if parent is not None:
                    parent.remove(symbol)

            run.text = "☐"
            run.font.name = "DejaVu Sans"

            run_properties = run._element.get_or_add_rPr()
            run_fonts = run_properties.get_or_add_rFonts()

            run_fonts.set(qn("w:ascii"), "DejaVu Sans")
            run_fonts.set(qn("w:hAnsi"), "DejaVu Sans")
            run_fonts.set(qn("w:eastAsia"), "DejaVu Sans")


def set_checkbox_font(run):
    run.font.name = "DejaVu Sans"

    run_properties = run._element.get_or_add_rPr()
    run_fonts = run_properties.get_or_add_rFonts()

    run_fonts.set(qn("w:ascii"), "DejaVu Sans")
    run_fonts.set(qn("w:hAnsi"), "DejaVu Sans")
    run_fonts.set(qn("w:eastAsia"), "DejaVu Sans")


def ensure_colon_after_label(paragraph, label):
    """
    Add a colon after a label when the original template
    does not already have a colon.
    """

    full_text = paragraph_text(paragraph)

    match = re.search(
        re.escape(label),
        full_text,
        flags=re.IGNORECASE,
    )

    if not match:
        return

    text_after_label = full_text[match.end():]

    if re.match(r"\s*:", text_after_label):
        return

    for run in paragraph.runs:
        run_match = re.search(
            re.escape(label),
            run.text,
            flags=re.IGNORECASE,
        )

        if run_match:
            end_position = run_match.end()

            run.text = (
                run.text[:end_position]
                + ":"
                + run.text[end_position:]
            )

            return


# ============================================================
# CHECKBOX SELECTION
# ============================================================

def normalized_choice(value):
    return (
        clean(value)
        .lower()
        .replace("_", " ")
        .replace("-", " ")
        .strip()
    )


def mark_yes_no(paragraph, label, value):
    """
    Select Yes or No without removing the other checkbox.

    Example:
    Yes ☑   NO ☐
    """

    full_text = paragraph_text(paragraph)

    if label.lower() not in full_text.lower():
        return False

    if "yes" not in full_text.lower():
        return False

    if not re.search(r"\bno\b", full_text, flags=re.IGNORECASE):
        return False

    choice = normalized_choice(value)

    # If Excel is blank, keep the original checkboxes unchanged.
    if not choice:
        return False

    yes_values = {
        "yes",
        "y",
        "true",
        "1",
        "selected",
        "applicable",
    }

    no_values = {
        "no",
        "n",
        "false",
        "0",
        "not selected",
        "not applicable",
        "na",
        "n/a",
    }

    yes_selected = choice in yes_values
    no_selected = choice in no_values

    if not yes_selected and not no_selected:
        return False

    previous_text = ""
    changed = False

    for run in paragraph.runs:
        current_text = run.text.strip()

        if current_text in {"☐", "☑", "☒", "□", "■"}:
            previous_lower = previous_text.lower()

            if "yes" in previous_lower:
                run.text = "☑" if yes_selected else "☐"
                set_checkbox_font(run)
                changed = True

            elif re.search(
                r"\bno\b",
                previous_text,
                flags=re.IGNORECASE,
            ):
                run.text = "☑" if no_selected else "☐"
                set_checkbox_font(run)
                changed = True

        elif current_text:
            previous_text = current_text

    return changed


def mark_occupation(paragraph, label, value):
    """
    Select one Occupation option.

    Supported Excel values:
    Salaried
    Self-employed
    Self employed
    Others
    Other
    """

    full_text = paragraph_text(paragraph)

    if label.lower() not in full_text.lower():
        return False

    choice = normalized_choice(value)

    # Blank Excel value means template stays unchanged.
    if not choice:
        return False

    aliases = {
        "salaried": "salaried",
        "self employed": "self employed",
        "selfemployed": "self employed",
        "others": "others",
        "other": "others",
    }

    selected_choice = aliases.get(choice, choice)

    previous_text = ""
    changed = False

    for run in paragraph.runs:
        current_text = run.text.strip()

        if current_text in {"☐", "☑", "☒", "□", "■"}:
            previous_normalized = (
                previous_text
                .lower()
                .replace("-", " ")
                .strip()
            )

            option = None

            if "self employed" in previous_normalized:
                option = "self employed"
            elif "salaried" in previous_normalized:
                option = "salaried"
            elif "others" in previous_normalized:
                option = "others"

            if option:
                run.text = (
                    "☑"
                    if selected_choice == option
                    else "☐"
                )

                set_checkbox_font(run)
                changed = True

        elif current_text:
            previous_text = current_text

    return changed


# ============================================================
# TEXT INSERTION
# ============================================================

def replace_tokens(document, row):
    """
    Replace token formats such as:

    «Borrower Name»
    <<Borrower Name>>
    {{Borrower Name}}
    """

    replacements = {}

    for column in row.index:
        value = clean(row[column])

        replacements[f"«{column}»"] = value
        replacements[f"<<{column}>>"] = value
        replacements[f"{{{{{column}}}}}"] = value

    for paragraph in iter_paragraphs(document):
        for run in paragraph.runs:
            for token, value in replacements.items():
                if token in run.text:
                    run.text = run.text.replace(token, value)
                    run.font.highlight_color = None

        # Handle tokens split across different Word runs.
        full_text = paragraph_text(paragraph)

        for token, value in replacements.items():
            if token not in full_text:
                continue

            replaced_text = full_text.replace(token, value)

            if paragraph.runs:
                paragraph.runs[0].text = replaced_text

                for extra_run in paragraph.runs[1:]:
                    extra_run.text = ""

            break


def append_value_after_label(
    paragraph,
    label,
    value,
    column_name,
    used_columns,
):
    """
    Put Excel data immediately after the correct template label.
    """

    if column_name in used_columns:
        return False

    value = clean(value)

    # Blank Excel data must leave the template unchanged.
    if not value:
        return False

    full_text = paragraph_text(paragraph)

    if label.lower() not in full_text.lower():
        return False

    if column_name in COLON_FIELDS:
        ensure_colon_after_label(paragraph, label)
        full_text = paragraph_text(paragraph)

    for run in paragraph.runs:
        label_position = run.text.lower().find(label.lower())

        if label_position < 0:
            continue

        insertion_position = label_position + len(label)

        remaining_text = run.text[insertion_position:]

        colon_match = re.match(r"\s*:", remaining_text)

        if colon_match:
            insertion_position += colon_match.end()

        # Avoid inserting the same value twice.
        if value.lower() in full_text.lower():
            used_columns.add(column_name)
            return True

        run.text = (
            run.text[:insertion_position]
            + " "
            + value
            + run.text[insertion_position:]
        )

        run.font.highlight_color = None
        used_columns.add(column_name)

        return True

    # Word can split a label across several runs.
    # Append value to the same paragraph without deleting formatting.
    new_run = paragraph.add_run(" " + value)
    new_run.bold = False
    new_run.underline = False
    new_run.font.highlight_color = None

    used_columns.add(column_name)

    return True


# ============================================================
# FILL ONE BORROWER WORD DOCUMENT
# ============================================================

def fill_borrower_document(
    template_path,
    row,
    output_path,
    mapping,
):
    document = Document(template_path)

    remove_yellow_highlighting(document)
    normalize_template_checkboxes(document)
    replace_tokens(document, row)

    used_columns = set()

    for paragraph in iter_paragraphs(document):
        for column_name, label in mapping.items():

            if column_name not in row.index:
                continue

            if column_name in used_columns:
                continue

            if column_name in SKIP_COLUMNS:
                continue

            value = row[column_name]

            # Occupation checkboxes
            if column_name.strip() == "Occupation":
                if mark_occupation(
                    paragraph,
                    label,
                    value,
                ):
                    used_columns.add(column_name)

                continue

            # Yes / No checkboxes
            if column_name in YES_NO_COLUMNS:
                if mark_yes_no(
                    paragraph,
                    label,
                    value,
                ):
                    used_columns.add(column_name)

                continue

            # Normal text fields
            append_value_after_label(
                paragraph=paragraph,
                label=label,
                value=value,
                column_name=column_name,
                used_columns=used_columns,
            )

    remove_yellow_highlighting(document)

    document.save(output_path)


# ============================================================
# COMBINE WORD DOCUMENTS
# ============================================================

def add_page_break(document_path):
    """
    Add a page break to the end of one borrower document.
    This keeps each borrower on a new page in the combined PDF.
    """

    document = Document(document_path)

    paragraph = document.add_paragraph()
    paragraph.add_run().add_break(WD_BREAK.PAGE)

    document.save(document_path)


def combine_word_documents(
    document_paths,
    output_path,
    progress_callback=None,
):
    if not document_paths:
        raise ValueError("No borrower documents were generated.")

    master_document = Document(document_paths[0])
    composer = Composer(master_document)

    total_documents = len(document_paths)

    for index, document_path in enumerate(
        document_paths[1:],
        start=2,
    ):
        composer.append(Document(document_path))

        if progress_callback:
            progress_callback(
                index,
                total_documents,
                "Combining documents",
            )

    composer.save(output_path)


# ============================================================
# ONE-TIME LIBREOFFICE PDF CONVERSION
# ============================================================

def locate_libreoffice():
    """
    Find LibreOffice on Streamlit Cloud, Linux or Windows.
    """

    possible_commands = [
        shutil.which("libreoffice"),
        shutil.which("soffice"),
        "/usr/bin/libreoffice",
        "/usr/bin/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]

    for command in possible_commands:
        if command and Path(command).exists():
            return str(command)

    return None


def convert_to_pdf_once(
    combined_docx_path,
    output_directory,
):
    office_command = locate_libreoffice()

    if not office_command:
        raise RuntimeError(
            "LibreOffice is not installed. "
            "Confirm that packages.txt is in the GitHub repository root "
            "and contains the word: libreoffice"
        )

    expected_pdf = (
        Path(output_directory)
        / f"{Path(combined_docx_path).stem}.pdf"
    )

    errors = []

    for attempt in range(1, 3):
        profile_directory = Path(
            tempfile.mkdtemp(prefix="lo_profile_")
        )

        try:
            command = [
                office_command,
                (
                    "-env:UserInstallation=file://"
                    + str(profile_directory)
                ),
                "--headless",
                "--convert-to",
                "pdf:writer_pdf_Export",
                "--outdir",
                str(output_directory),
                str(combined_docx_path),
            ]

            environment = os.environ.copy()
            environment["HOME"] = str(profile_directory)

            completed = subprocess.run(
                command,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                timeout=900,
                env=environment,
            )

            if (
                expected_pdf.exists()
                and expected_pdf.stat().st_size > 0
            ):
                return expected_pdf

            errors.append(
                f"Attempt {attempt}, exit code "
                f"{completed.returncode}: "
                f"{completed.stderr or completed.stdout}"
            )

            time.sleep(2)

        finally:
            shutil.rmtree(
                profile_directory,
                ignore_errors=True,
            )

    raise RuntimeError(
        "LibreOffice could not create the combined PDF. "
        + " | ".join(errors)
    )


# ============================================================
# PROCESS COMPLETE EXCEL
# ============================================================

def generate_combined_pdf(
    excel_bytes,
    template_bytes,
    sheet_name,
    mapping,
    start_row,
    end_row,
    progress_callback=None,
):
    with tempfile.TemporaryDirectory() as temporary_directory:
        temporary_directory = Path(temporary_directory)

        excel_path = temporary_directory / "data.xlsx"
        template_path = temporary_directory / "template.docx"

        borrower_directory = (
            temporary_directory / "borrower_documents"
        )

        borrower_directory.mkdir(
            parents=True,
            exist_ok=True,
        )

        excel_path.write_bytes(excel_bytes)
        template_path.write_bytes(template_bytes)

        dataframe = pd.read_excel(
            excel_path,
            sheet_name=sheet_name,
            dtype=object,
            engine="openpyxl",
        )

        dataframe = dataframe.dropna(
            how="all"
        ).reset_index(drop=True)

        if dataframe.empty:
            raise ValueError(
                "The selected Excel sheet has no data rows."
            )

        start_index = max(0, int(start_row) - 1)
        end_index = min(
            len(dataframe),
            int(end_row),
        )

        selected_dataframe = dataframe.iloc[
            start_index:end_index
        ].reset_index(drop=True)

        if selected_dataframe.empty:
            raise ValueError(
                "No Excel rows were selected."
            )

        borrower_documents = []
        total_rows = len(selected_dataframe)

        for index, row in selected_dataframe.iterrows():
            output_docx = borrower_directory / (
                f"borrower_{index + 1:05d}.docx"
            )

            fill_borrower_document(
                template_path=template_path,
                row=row,
                output_path=output_docx,
                mapping=mapping,
            )

            # Add page break except after the final borrower.
            if index < total_rows - 1:
                add_page_break(output_docx)

            borrower_documents.append(output_docx)

            if progress_callback:
                progress_callback(
                    index + 1,
                    total_rows,
                    "Preparing borrower records",
                )

        combined_docx = (
            temporary_directory
            / "All_Borrowers_Combined.docx"
        )

        combine_word_documents(
            document_paths=borrower_documents,
            output_path=combined_docx,
            progress_callback=progress_callback,
        )

        if progress_callback:
            progress_callback(
                total_rows,
                total_rows,
                "Converting combined Word document to PDF",
            )

        combined_pdf = convert_to_pdf_once(
            combined_docx_path=combined_docx,
            output_directory=temporary_directory,
        )

        return (
            combined_pdf.read_bytes(),
            total_rows,
        )


# ============================================================
# USER INTERFACE
# ============================================================

column1, column2 = st.columns(2)

with column1:
    excel_upload = st.file_uploader(
        "1. Upload Excel file",
        type=["xlsx"],
    )

with column2:
    template_upload = st.file_uploader(
        "2. Upload Word template",
        type=["docx"],
    )


if excel_upload and template_upload:
    excel_bytes = excel_upload.getvalue()
    template_bytes = template_upload.getvalue()

    try:
        workbook = pd.ExcelFile(
            io.BytesIO(excel_bytes),
            engine="openpyxl",
        )

        selected_sheet = st.selectbox(
            "Excel sheet",
            workbook.sheet_names,
        )

        preview_dataframe = pd.read_excel(
            io.BytesIO(excel_bytes),
            sheet_name=selected_sheet,
            dtype=object,
            engine="openpyxl",
        )

        preview_dataframe = preview_dataframe.dropna(
            how="all"
        ).reset_index(drop=True)

        total_excel_rows = len(preview_dataframe)

        st.success(
            f"Excel contains {total_excel_rows:,} data rows."
        )

        st.dataframe(
            preview_dataframe.head(10),
            use_container_width=True,
        )

        excel_columns = list(preview_dataframe.columns)

        with st.expander(
            "Column-to-Word mapping",
            expanded=False,
        ):
            st.caption(
                "Change a label only when the Word template "
                "uses a different label."
            )

            mapping = {}

            for column_name in excel_columns:
                suggested_label = DEFAULT_LABELS.get(
                    str(column_name),
                    str(column_name).strip(),
                )

                label = st.text_input(
                    f"Excel column: {column_name}",
                    value=suggested_label,
                    key=f"mapping_{column_name}",
                )

                if label.strip():
                    mapping[column_name] = label.strip()

        st.subheader("Rows to process")

        row_column1, row_column2 = st.columns(2)

        with row_column1:
            start_row = st.number_input(
                "Start data row",
                min_value=1,
                max_value=max(1, total_excel_rows),
                value=1,
                step=1,
            )

        with row_column2:
            end_row = st.number_input(
                "End data row",
                min_value=1,
                max_value=max(1, total_excel_rows),
                value=min(total_excel_rows, 100),
                step=1,
            )

        selected_count = max(
            0,
            int(end_row) - int(start_row) + 1,
        )

        st.info(
            f"{selected_count:,} borrower record(s) will be processed. "
            "For the first test, use 1 to 10 rows. "
            "After verification, increase the row range."
        )

        progress_bar = st.progress(0)
        status_text = st.empty()

        def update_progress(current, total, message):
            if total <= 0:
                percentage = 0
            else:
                percentage = min(
                    100,
                    int((current / total) * 100),
                )

            progress_bar.progress(percentage)

            status_text.write(
                f"{message}: {current:,} / {total:,}"
            )

        if st.button(
            "Generate combined PDF",
            type="primary",
            use_container_width=True,
        ):
            if int(start_row) > int(end_row):
                st.error(
                    "Start row cannot be greater than end row."
                )

            else:
                try:
                    progress_bar.progress(0)
                    status_text.write(
                        "Starting document generation..."
                    )

                    combined_pdf_bytes, processed_rows = (
                        generate_combined_pdf(
                            excel_bytes=excel_bytes,
                            template_bytes=template_bytes,
                            sheet_name=selected_sheet,
                            mapping=mapping,
                            start_row=start_row,
                            end_row=end_row,
                            progress_callback=update_progress,
                        )
                    )

                    progress_bar.progress(100)
                    status_text.write("Completed")

                    st.success(
                        f"Combined PDF created successfully for "
                        f"{processed_rows:,} borrower record(s)."
                    )

                    st.download_button(
                        label="Download combined PDF",
                        data=combined_pdf_bytes,
                        file_name=(
                            f"All_Borrowers_"
                            f"{int(start_row)}_to_"
                            f"{int(end_row)}.pdf"
                        ),
                        mime="application/pdf",
                        type="primary",
                        use_container_width=True,
                    )

                except subprocess.TimeoutExpired:
                    st.error(
                        "PDF conversion exceeded 15 minutes. "
                        "Please process a smaller row range."
                    )

                except Exception as error:
                    st.error(
                        f"Could not generate the combined PDF: {error}"
                    )

                    st.exception(error)

    except Exception as error:
        st.error(
            f"Could not read the Excel file: {error}"
        )

else:
    st.info(
        "Upload both the Excel file and Word template to continue."
    )
