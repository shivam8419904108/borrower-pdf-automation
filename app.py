import io
import os
import re
import shutil
import subprocess
import tempfile
import zipfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

import pandas as pd
import streamlit as st
from docx import Document
from docx.oxml.ns import qn


# ============================================================
# STREAMLIT SETTINGS
# ============================================================

st.set_page_config(
    page_title="Excel to Borrower PDFs",
    page_icon="📄",
    layout="wide",
)

st.title("Excel to Borrower PDF Automation")

st.caption(
    "Creates one separate PDF per borrower and provides "
    "all borrower PDFs inside one ZIP file."
)


# ============================================================
# DEFAULT EXCEL-TO-WORD MAPPING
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
    "Customer IRR%(all inclusive)": (
        "Customer IRR%(all inclusive)"
    ),
    "ID no:": "ID no:",
    "ID no": "ID no:",
    "Photograph": "Photograph:",
    "PAN": "PAN (Mandatory):",
    "Date of birth": "Date of birth",
}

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

YES_NO_COLUMNS = {
    "Loan Agreement",
    "Photograph",
}

SKIP_COLUMNS = {
    "Borrower",
}


# ============================================================
# BASIC FUNCTIONS
# ============================================================

def clean(value):
    """Convert Excel values safely into text."""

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


def safe_filename(value):
    """Remove invalid characters from PDF filenames."""

    name = clean(value)

    name = re.sub(
        r'[\\/:*?"<>|]+',
        "_",
        name,
    )

    name = name.strip(" ._")

    if not name:
        name = "Borrower"

    return name[:120]


def iter_paragraphs(parent):
    """Read paragraphs from the document and its tables."""

    for paragraph in parent.paragraphs:
        yield paragraph

    for table in parent.tables:
        for row in table.rows:
            for cell in row.cells:
                yield from iter_paragraphs(cell)


def paragraph_text(paragraph):
    return "".join(
        run.text for run in paragraph.runs
    )


# ============================================================
# WORD FORMATTING FUNCTIONS
# ============================================================

def set_checkbox_font(run):
    """Use a font that supports checkbox symbols."""

    run.font.name = "DejaVu Sans"

    properties = run._element.get_or_add_rPr()
    fonts = properties.get_or_add_rFonts()

    fonts.set(
        qn("w:ascii"),
        "DejaVu Sans",
    )

    fonts.set(
        qn("w:hAnsi"),
        "DejaVu Sans",
    )

    fonts.set(
        qn("w:eastAsia"),
        "DejaVu Sans",
    )


def remove_yellow(document):
    """
    Remove the yellow mapping colour while keeping the
    remaining Word formatting.
    """

    for paragraph in iter_paragraphs(document):
        for run in paragraph.runs:

            run.font.highlight_color = None

            properties = run._element.get_or_add_rPr()

            for tag in (
                qn("w:highlight"),
                qn("w:shd"),
            ):
                elements = list(
                    properties.findall(tag)
                )

                for element in elements:
                    properties.remove(element)


def normalize_checkboxes(document):
    """
    Convert the original Symbol-font checkbox objects to
    stable Unicode empty checkboxes.
    """

    for paragraph in iter_paragraphs(document):
        for run in paragraph.runs:

            symbols = run._element.findall(
                ".//" + qn("w:sym")
            )

            if not symbols:
                continue

            for symbol in symbols:
                parent = symbol.getparent()

                if parent is not None:
                    parent.remove(symbol)

            run.text = "☐"
            set_checkbox_font(run)


def ensure_colon(paragraph, label):
    """
    Add a colon after a field label only if a colon is not
    already present.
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
# CHECKBOX FUNCTIONS
# ============================================================

def normalize_choice(value):
    return (
        clean(value)
        .lower()
        .replace("_", " ")
        .replace("-", " ")
        .strip()
    )


def mark_yes_no(paragraph, label, value):
    """
    Select Yes or No while retaining both checkbox options.
    """

    full_text = paragraph_text(paragraph)

    if label.lower() not in full_text.lower():
        return False

    if "yes" not in full_text.lower():
        return False

    if not re.search(
        r"\bno\b",
        full_text,
        flags=re.IGNORECASE,
    ):
        return False

    choice = normalize_choice(value)

    # Blank Excel value keeps the template unchanged.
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

        if current_text in {
            "☐",
            "☑",
            "☒",
            "□",
            "■",
        }:

            if "yes" in previous_text.lower():

                run.text = (
                    "☑"
                    if yes_selected
                    else "☐"
                )

                set_checkbox_font(run)
                changed = True

            elif re.search(
                r"\bno\b",
                previous_text,
                flags=re.IGNORECASE,
            ):

                run.text = (
                    "☑"
                    if no_selected
                    else "☐"
                )

                set_checkbox_font(run)
                changed = True

        elif current_text:
            previous_text = current_text

    return changed


def mark_occupation(paragraph, label, value):
    """
    Select Salaried, Self-employed or Others.
    """

    full_text = paragraph_text(paragraph)

    if label.lower() not in full_text.lower():
        return False

    choice = normalize_choice(value)

    # Blank Excel value keeps all original checkboxes.
    if not choice:
        return False

    aliases = {
        "selfemployed": "self employed",
        "self employed": "self employed",
        "other": "others",
        "others": "others",
        "salaried": "salaried",
    }

    selected_choice = aliases.get(
        choice,
        choice,
    )

    previous_text = ""
    changed = False

    for run in paragraph.runs:

        current_text = run.text.strip()

        if current_text in {
            "☐",
            "☑",
            "☒",
            "□",
            "■",
        }:

            previous_normalized = (
                previous_text
                .lower()
                .replace("-", " ")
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
# TOKEN AND TEXT REPLACEMENT
# ============================================================

def replace_tokens(document, row):
    """
    Replace Word tokens such as:

    «Borrower Name»
    <<Borrower Name>>
    {{Borrower Name}}
    """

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

                    run.text = run.text.replace(
                        token,
                        value,
                    )

                    run.font.highlight_color = None

        # Handle a token split between multiple Word runs.
        full_text = paragraph_text(paragraph)

        for token, value in tokens.items():

            if token not in full_text:
                continue

            replacement = full_text.replace(
                token,
                value,
            )

            if paragraph.runs:

                paragraph.runs[0].text = replacement

                for extra_run in paragraph.runs[1:]:
                    extra_run.text = ""

            break


def append_after_label(
    paragraph,
    label,
    value,
    column,
    used_columns,
):
    """
    Put the Excel value after the corresponding Word label.
    """

    if column in used_columns:
        return False

    value = clean(value)

    # Blank Excel cell must not change the template.
    if not value:
        return False

    full_text = paragraph_text(paragraph)

    if label.lower() not in full_text.lower():
        return False

    if column in COLON_FIELDS:
        ensure_colon(
            paragraph,
            label,
        )

        full_text = paragraph_text(paragraph)

    # Prevent duplicate values.
    if value.lower() in full_text.lower():
        used_columns.add(column)
        return True

    for run in paragraph.runs:

        position = run.text.lower().find(
            label.lower()
        )

        if position < 0:
            continue

        insertion_position = (
            position + len(label)
        )

        remaining_text = run.text[
            insertion_position:
        ]

        colon_match = re.match(
            r"\s*:",
            remaining_text,
        )

        if colon_match:
            insertion_position += colon_match.end()

        run.text = (
            run.text[:insertion_position]
            + " "
            + value
            + run.text[insertion_position:]
        )

        run.font.highlight_color = None

        used_columns.add(column)

        return True

    # Fallback if Word split the label across runs.
    new_run = paragraph.add_run(
        " " + value
    )

    new_run.bold = False
    new_run.underline = False
    new_run.font.highlight_color = None

    used_columns.add(column)

    return True


# ============================================================
# CREATE ONE BORROWER WORD DOCUMENT
# ============================================================

def create_borrower_document(
    template_path,
    row,
    output_path,
    mapping,
):
    document = Document(template_path)

    remove_yellow(document)
    normalize_checkboxes(document)
    replace_tokens(document, row)

    used_columns = set()

    for paragraph in iter_paragraphs(document):

        for column, label in mapping.items():

            if column not in row.index:
                continue

            if column in used_columns:
                continue

            if column in SKIP_COLUMNS:
                continue

            value = row[column]

            # Occupation checkbox.
            if column.strip() == "Occupation":

                if mark_occupation(
                    paragraph,
                    label,
                    value,
                ):
                    used_columns.add(column)

                continue

            # Yes/No checkbox.
            if column in YES_NO_COLUMNS:

                if mark_yes_no(
                    paragraph,
                    label,
                    value,
                ):
                    used_columns.add(column)

                continue

            # Normal text field.
            append_after_label(
                paragraph=paragraph,
                label=label,
                value=value,
                column=column,
                used_columns=used_columns,
            )

    remove_yellow(document)

    document.save(output_path)


# ============================================================
# LIBREOFFICE CONVERSION
# ============================================================

def find_libreoffice():
    """
    Locate LibreOffice on Streamlit Cloud, Linux or Windows.
    """

    candidates = [
        shutil.which("libreoffice"),
        shutil.which("soffice"),
        "/usr/bin/libreoffice",
        "/usr/bin/soffice",
        (
            r"C:\Program Files\LibreOffice"
            r"\program\soffice.exe"
        ),
        (
            r"C:\Program Files (x86)\LibreOffice"
            r"\program\soffice.exe"
        ),
    ]

    for candidate in candidates:

        if candidate and Path(candidate).exists():
            return str(candidate)

    raise RuntimeError(
        "LibreOffice was not found. Make sure packages.txt "
        "is in the GitHub repository root and contains "
        "the word libreoffice."
    )


def convert_to_pdf(
    docx_path,
    output_directory,
    libreoffice_command,
):
    """
    Convert one borrower Word document into one PDF.

    Every conversion gets its own LibreOffice profile so
    parallel workers do not conflict with each other.
    """

    expected_pdf = (
        Path(output_directory)
        / f"{Path(docx_path).stem}.pdf"
    )

    profile_directory = Path(
        tempfile.mkdtemp(
            prefix="libreoffice_profile_"
        )
    )

    try:

        command = [
            libreoffice_command,
            (
                "-env:UserInstallation=file://"
                + str(profile_directory)
            ),
            "--headless",
            "--convert-to",
            "pdf:writer_pdf_Export",
            "--outdir",
            str(output_directory),
            str(docx_path),
        ]

        environment = os.environ.copy()
        environment["HOME"] = str(
            profile_directory
        )

        completed = subprocess.run(
            command,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            timeout=240,
            env=environment,
        )

        if (
            not expected_pdf.exists()
            or expected_pdf.stat().st_size == 0
        ):
            error_message = (
                completed.stderr
                or completed.stdout
                or "PDF conversion failed."
            )

            raise RuntimeError(error_message)

        return expected_pdf

    finally:

        shutil.rmtree(
            profile_directory,
            ignore_errors=True,
        )


# ============================================================
# PROCESS ONE BORROWER
# ============================================================

def process_one_borrower(
    index,
    original_row_number,
    row_data,
    columns,
    template_path,
    output_directory,
    mapping,
    borrower_column,
    libreoffice_command,
):
    row = pd.Series(
        row_data,
        index=columns,
    )

    borrower_name = safe_filename(
        row.get(
            borrower_column,
            f"Borrower_{original_row_number}",
        )
    )

    file_name = (
        f"{original_row_number:05d}_"
        f"{borrower_name}"
    )

    docx_path = (
        Path(output_directory)
        / f"{file_name}.docx"
    )

    create_borrower_document(
        template_path=template_path,
        row=row,
        output_path=docx_path,
        mapping=mapping,
    )

    pdf_path = convert_to_pdf(
        docx_path=docx_path,
        output_directory=output_directory,
        libreoffice_command=libreoffice_command,
    )

    # Word file is temporary and is not included in ZIP.
    try:
        docx_path.unlink(missing_ok=True)
    except Exception:
        pass

    return (
        index,
        borrower_name,
        pdf_path,
    )


# ============================================================
# CREATE ZIP WITH INDIVIDUAL PDF FILES ONLY
# ============================================================

def generate_individual_pdf_zip(
    excel_bytes,
    template_bytes,
    sheet_name,
    mapping,
    borrower_column,
    start_row,
    end_row,
    worker_count,
    progress_callback,
):
    with tempfile.TemporaryDirectory() as temp_folder:

        temp_folder = Path(temp_folder)

        excel_path = temp_folder / "data.xlsx"
        template_path = temp_folder / "template.docx"
        output_directory = temp_folder / "pdfs"

        output_directory.mkdir(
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

        start_index = max(
            0,
            int(start_row) - 1,
        )

        end_index = min(
            len(dataframe),
            int(end_row),
        )

        selected_dataframe = dataframe.iloc[
            start_index:end_index
        ].copy()

        selected_dataframe = (
            selected_dataframe.reset_index(drop=True)
        )

        if selected_dataframe.empty:
            raise ValueError(
                "No Excel rows were selected."
            )

        libreoffice_command = find_libreoffice()

        columns = list(
            selected_dataframe.columns
        )

        total_rows = len(
            selected_dataframe
        )

        maximum_workers = max(
            1,
            min(
                int(worker_count),
                4,
                total_rows,
            ),
        )

        results = {}
        errors = []

        with ThreadPoolExecutor(
            max_workers=maximum_workers
        ) as executor:

            future_map = {}

            for index, row in selected_dataframe.iterrows():

                original_row_number = (
                    start_index + index + 1
                )

                future = executor.submit(
                    process_one_borrower,
                    index,
                    original_row_number,
                    row.to_dict(),
                    columns,
                    template_path,
                    output_directory,
                    mapping,
                    borrower_column,
                    libreoffice_command,
                )

                future_map[future] = (
                    original_row_number
                )

            completed_count = 0

            for future in as_completed(future_map):

                row_number = future_map[future]

                try:
                    (
                        result_index,
                        borrower_name,
                        pdf_path,
                    ) = future.result()

                    results[result_index] = (
                        borrower_name,
                        pdf_path,
                    )

                except Exception as error:

                    errors.append(
                        f"Data row {row_number}: {error}"
                    )

                completed_count += 1

                progress_callback(
                    completed_count,
                    total_rows,
                )

        if errors:

            first_errors = " | ".join(
                errors[:5]
            )

            raise RuntimeError(
                f"{len(errors)} row(s) failed. "
                f"{first_errors}"
            )

        zip_buffer = io.BytesIO()

        with zipfile.ZipFile(
            zip_buffer,
            mode="w",
            compression=zipfile.ZIP_DEFLATED,
            compresslevel=6,
        ) as archive:

            for index in sorted(results):

                borrower_name, pdf_path = (
                    results[index]
                )

                # PDF goes directly inside the ZIP.
                archive.write(
                    pdf_path,
                    arcname=pdf_path.name,
                )

        zip_buffer.seek(0)

        return (
            zip_buffer.getvalue(),
            total_rows,
        )


# ============================================================
# STREAMLIT USER INTERFACE
# ============================================================

left_column, right_column = st.columns(2)

with left_column:

    excel_upload = st.file_uploader(
        "1. Upload Excel file",
        type=["xlsx"],
    )

with right_column:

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

        if preview_dataframe.empty:

            st.error(
                "The selected Excel sheet has no data rows."
            )

            st.stop()

        total_excel_rows = len(
            preview_dataframe
        )

        st.success(
            f"Excel contains "
            f"{total_excel_rows:,} data rows."
        )

        st.dataframe(
            preview_dataframe.head(10),
            use_container_width=True,
        )

        excel_columns = list(
            preview_dataframe.columns
        )

        if "Borrower Name" in excel_columns:

            default_borrower_index = (
                excel_columns.index(
                    "Borrower Name"
                )
            )

        else:
            default_borrower_index = 0

        borrower_column = st.selectbox(
            "Column used for PDF filenames",
            excel_columns,
            index=default_borrower_index,
        )

        with st.expander(
            "Column-to-Word mapping",
            expanded=False,
        ):

            st.caption(
                "Change a mapping only when the Word "
                "template uses a different field label."
            )

            mapping = {}

            for column in excel_columns:

                default_label = DEFAULT_LABELS.get(
                    str(column),
                    str(column).strip(),
                )

                selected_label = st.text_input(
                    f"Excel column: {column}",
                    value=default_label,
                    key=f"mapping_{column}",
                )

                if selected_label.strip():

                    mapping[column] = (
                        selected_label.strip()
                    )

        range_column1, range_column2, worker_column = (
            st.columns(3)
        )

        with range_column1:

            start_row = st.number_input(
                "Start data row",
                min_value=1,
                max_value=total_excel_rows,
                value=1,
                step=1,
            )

        with range_column2:

            end_row = st.number_input(
                "End data row",
                min_value=1,
                max_value=total_excel_rows,
                value=min(
                    total_excel_rows,
                    100,
                ),
                step=1,
            )

        with worker_column:

            parallel_workers = st.selectbox(
                "Parallel workers",
                options=[1, 2, 3, 4],
                index=2,
                help=(
                    "Use 3 on Streamlit Community Cloud. "
                    "If errors occur, reduce to 2."
                ),
            )

        selected_count = max(
            0,
            int(end_row)
            - int(start_row)
            + 1,
        )

        st.info(
            f"The application will create "
            f"{selected_count:,} separate borrower PDF(s) "
            f"inside one ZIP file."
        )

        progress_bar = st.progress(0)
        progress_text = st.empty()

        def update_progress(
            completed,
            total,
        ):
            percentage = int(
                completed
                * 100
                / max(total, 1)
            )

            progress_bar.progress(
                min(100, percentage)
            )

            progress_text.write(
                f"Creating borrower PDFs: "
                f"{completed:,} / {total:,}"
            )

        if st.button(
            "Generate individual PDF ZIP",
            type="primary",
            use_container_width=True,
        ):

            if int(start_row) > int(end_row):

                st.error(
                    "Start row cannot be greater "
                    "than end row."
                )

            else:

                try:

                    progress_bar.progress(0)

                    progress_text.write(
                        "Starting PDF generation..."
                    )

                    zip_bytes, processed_rows = (
                        generate_individual_pdf_zip(
                            excel_bytes=excel_bytes,
                            template_bytes=template_bytes,
                            sheet_name=selected_sheet,
                            mapping=mapping,
                            borrower_column=borrower_column,
                            start_row=start_row,
                            end_row=end_row,
                            worker_count=parallel_workers,
                            progress_callback=update_progress,
                        )
                    )

                    progress_bar.progress(100)

                    progress_text.write(
                        "Completed"
                    )

                    st.success(
                        f"Successfully created "
                        f"{processed_rows:,} individual "
                        f"borrower PDF(s)."
                    )

                    st.download_button(
                        label="Download individual PDFs ZIP",
                        data=zip_bytes,
                        file_name=(
                            f"Borrower_PDFs_"
                            f"{int(start_row)}_to_"
                            f"{int(end_row)}.zip"
                        ),
                        mime="application/zip",
                        type="primary",
                        use_container_width=True,
                    )

                except subprocess.TimeoutExpired:

                    st.error(
                        "A PDF conversion exceeded the time "
                        "limit. Reduce Parallel workers to 2 "
                        "or process a smaller row range."
                    )

                except Exception as error:

                    st.error(
                        f"Could not generate the ZIP: {error}"
                    )

                    st.exception(error)

    except Exception as error:

        st.error(
            f"Could not read the Excel file: {error}"
        )

else:

    st.info(
        "Upload both the Excel file and Word template "
        "to continue."
    )
