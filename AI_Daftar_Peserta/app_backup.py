import streamlit as st
import pandas as pd
import re
from io import BytesIO

import pdfplumber
from pypdf import PdfReader

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.platypus import (
    SimpleDocTemplate,
    Table,
    TableStyle,
    Paragraph,
    Spacer,
    Image as PDFImage
)

from PIL import Image


# =========================================================
# CONFIG
# =========================================================

st.set_page_config(
    page_title="AI Daftar Peserta",
    page_icon="📋",
    layout="wide"
)


# =========================================================
# STYLE
# =========================================================

st.markdown("""
<style>

.block-container {
    max-width: 1100px;
    padding-top: 35px;
    padding-bottom: 60px;
}

.title {
    font-size: 40px;
    font-weight: 800;
    color: #172033;
    letter-spacing: -1px;
    margin-bottom: 4px;
}

.subtitle {
    font-size: 16px;
    color: #64748B;
    margin-bottom: 25px;
}

.section-title {
    font-size: 22px;
    font-weight: 750;
    color: #172033;
    margin-top: 25px;
    margin-bottom: 12px;
}

</style>
""", unsafe_allow_html=True)


# =========================================================
# HEADER
# =========================================================

st.markdown(
    '<div class="title">📋 AI Daftar Peserta</div>',
    unsafe_allow_html=True
)

st.markdown(
    '<div class="subtitle">'
    'Upload data peserta dan buat daftar peserta secara otomatis.'
    '</div>',
    unsafe_allow_html=True
)

st.divider()


# =========================================================
# INFORMASI KELAS
# =========================================================

st.markdown(
    '<div class="section-title">📚 Informasi Kelas</div>',
    unsafe_allow_html=True
)

col1, col2 = st.columns(2)

with col1:
    nama_kelas = st.text_input(
        "Nama Kelas",
        placeholder="Contoh: Memahami Struktur Data SEVIMA Platform"
    )

with col2:
    tanggal = st.text_input(
        "Hari/Tanggal",
        placeholder="Contoh: Kamis, 23 Juli 2026"
    )

col3, col4 = st.columns(2)

with col3:
    jam = st.text_input(
        "Jam",
        placeholder="Contoh: 13.00 - Selesai"
    )

with col4:
    tempat = st.text_input(
        "Tempat",
        placeholder="Contoh: Wakanda Hall, SEVIMA HQ"
    )


# =========================================================
# LOGO
# =========================================================

st.markdown(
    '<div class="section-title">🖼️ Logo</div>',
    unsafe_allow_html=True
)

logo_file = st.file_uploader(
    "Upload logo (opsional)",
    type=["png", "jpg", "jpeg"]
)


# =========================================================
# PDF
# =========================================================

st.markdown(
    '<div class="section-title">📄 Data Peserta</div>',
    unsafe_allow_html=True
)

pdf_file = st.file_uploader(
    "Upload PDF daftar peserta",
    type=["pdf"]
)


# =========================================================
# ROLE
# =========================================================

ROLE_LIST = [

    "Senior Software Engineer",
    "Senior QA Engineer",
    "Associate QA Engineer",
    "Junior QA Engineer",

    "Senior Product Support",
    "Junior Product Support",

    "Software Engineer",
    "Product Support",
    "QA Engineer",
    "Data Analyst",

    "Product Manager",
    "Product Owner",

    "UI/UX Designer",
    "UX Designer",
    "UI Designer",

    "Business Analyst",
    "Project Manager",

    "Team Leader",
    "Team Lead",

    "Supervisor",
    "Manager",
    "Staff",

    "L&D Strategic",
    "Content Lead",
    "Data Migration Lead",

    "Developer",
    "Backend Developer",
    "Frontend Developer",
    "Mobile Developer",

    "QA",
    "Engineer",
    "Analyst"

]

ROLE_LIST = sorted(
    list(set(ROLE_LIST)),
    key=len,
    reverse=True
)


# =========================================================
# FUNCTION NORMALIZE
# =========================================================

def normalize_text(text):

    if text is None:
        return ""

    text = str(text)

    text = text.replace("\n", " ")

    text = re.sub(
        r"\s+",
        " ",
        text
    )

    return text.strip()


# =========================================================
# FUNCTION EMAIL
# =========================================================

def is_email(text):

    text = normalize_text(text)

    return bool(
        re.search(
            r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b",
            text
        )
    )


# =========================================================
# FUNCTION NOMOR
# =========================================================

def extract_number(text):

    text = normalize_text(text)

    match = re.match(
        r"^\s*(\d{1,4})[\s.)-]*",
        text
    )

    if match:
        return int(match.group(1))

    return None


# =========================================================
# FUNCTION ROLE
# =========================================================

def find_role(text):

    text = normalize_text(text)

    for role in ROLE_LIST:

        if re.search(
            r"\b" + re.escape(role) + r"\b",
            text,
            flags=re.IGNORECASE
        ):

            return role

    return ""


# =========================================================
# FUNCTION REMOVE EMAIL
# =========================================================

def remove_email(text):

    return re.sub(
        r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b",
        "",
        text
    )


# =========================================================
# FUNCTION REMOVE ROLE
# =========================================================

def remove_role(
    text,
    role
):

    if not role:
        return text

    return re.sub(
        r"\b" + re.escape(role) + r"\b",
        "",
        text,
        flags=re.IGNORECASE
    )


# =========================================================
# FUNCTION CLEAN NAME
# =========================================================

def clean_name(text):

    text = normalize_text(text)

    text = remove_email(text)

    text = re.sub(
        r"^\d{1,4}[\s.)-]*",
        "",
        text
    )

    text = re.sub(
        r"\s+",
        " ",
        text
    )

    text = text.strip(
        " |,-:;"
    )

    return text


# =========================================================
# FUNCTION EXTRACT TABLES WITH PDFPLUMBER
# =========================================================

def extract_pdf_tables(pdf_file):

    pdf_file.seek(0)

    all_rows = []

    try:

        with pdfplumber.open(pdf_file) as pdf:

            for page in pdf.pages:

                tables = page.extract_tables()

                for table in tables:

                    if not table:
                        continue

                    for row in table:

                        if not row:
                            continue

                        cleaned = []

                        for cell in row:

                            if cell is None:
                                cell = ""

                            cleaned.append(
                                normalize_text(cell)
                            )

                        if any(cleaned):

                            all_rows.append(
                                cleaned
                            )

    except Exception:
        return []

    return all_rows


# =========================================================
# FUNCTION EXTRACT WORDS BY POSITION
# =========================================================

def extract_positioned_rows(pdf_file):

    pdf_file.seek(0)

    pages_rows = []

    try:

        with pdfplumber.open(pdf_file) as pdf:

            for page in pdf.pages:

                words = page.extract_words(
                    x_tolerance=2,
                    y_tolerance=3,
                    keep_blank_chars=False
                )

                if not words:
                    continue

                grouped = []

                for word in words:

                    top = word.get(
                        "top",
                        0
                    )

                    placed = False

                    for row in grouped:

                        if abs(
                            row["top"] - top
                        ) <= 4:

                            row["words"].append(
                                word
                            )

                            placed = True

                            break

                    if not placed:

                        grouped.append({
                            "top": top,
                            "words": [word]
                        })

                grouped.sort(
                    key=lambda x: x["top"]
                )

                page_rows = []

                for row in grouped:

                    row["words"].sort(
                        key=lambda x: x["x0"]
                    )

                    page_rows.append(
                        row["words"]
                    )

                pages_rows.extend(
                    page_rows
                )

    except Exception:
        return []

    return pages_rows


# =========================================================
# FUNCTION PARSE TABLE ROW
# =========================================================

def parse_table_row(row):

    if not row:
        return None

    cells = [
        normalize_text(cell)
        for cell in row
    ]

    cells = [
        cell
        for cell in cells
        if cell
    ]

    if not cells:
        return None

    # ---------------------------------------------
    # Cari nomor
    # ---------------------------------------------

    nomor = None

    number_index = None

    for index, cell in enumerate(cells):

        found = extract_number(cell)

        if found is not None:

            nomor = found

            number_index = index

            break

    if nomor is None:
        return None


    # ---------------------------------------------
    # Gabungkan isi
    # ---------------------------------------------

    content = " ".join(
        cells[number_index:]
    )

    content = normalize_text(
        content
    )


    # ---------------------------------------------
    # Buang nomor
    # ---------------------------------------------

    content = re.sub(
        r"^\s*\d{1,4}[\s.)-]*",
        "",
        content
    )


    # ---------------------------------------------
    # Cari email
    # ---------------------------------------------

    email_match = re.search(
        r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b",
        content
    )

    email = ""

    if email_match:

        email = email_match.group(0)

        content = content.replace(
            email,
            ""
        )


    # ---------------------------------------------
    # Cari role
    # ---------------------------------------------

    role = find_role(
        content
    )


    # ---------------------------------------------
    # Buang role
    # ---------------------------------------------

    without_role = remove_role(
        content,
        role
    )


    # ---------------------------------------------
    # Tentukan kandidat nama
    # ---------------------------------------------

    candidate_parts = []

    for cell in cells:

        if cell == str(nomor):
            continue

        if is_email(cell):
            continue

        if role and re.search(
            r"\b" + re.escape(role) + r"\b",
            cell,
            flags=re.IGNORECASE
        ):
            continue

        candidate_parts.append(
            cell
        )


    # ---------------------------------------------
    # Nama
    # ---------------------------------------------

    nama = ""

    # Prioritas:
    # sel yang terlihat seperti nama
    for part in candidate_parts:

        cleaned = clean_name(part)

        if not cleaned:
            continue

        # Hindari data yang terlalu mirip status/kategori
        if cleaned.lower() in [
            "aktif",
            "active",
            "status",
            "email",
            "role",
            "tim",
            "team",
            "nama"
        ]:
            continue

        # Hindari URL
        if "http://" in cleaned.lower():
            continue

        if "www." in cleaned.lower():
            continue

        # Kalau minimal 2 kata, sangat mungkin nama
        if len(cleaned.split()) >= 2:

            nama = cleaned

            break


    # fallback
    if not nama:

        nama = clean_name(
            without_role
        )


    # ---------------------------------------------
    # TIM
    # ---------------------------------------------

    tim = ""

    # Tim biasanya merupakan cell yang:
    # - bukan nomor
    # - bukan email
    # - bukan role
    # - bukan nama
    for part in candidate_parts:

        cleaned = clean_name(part)

        if not cleaned:
            continue

        if cleaned == nama:
            continue

        if role and cleaned.lower() == role.lower():
            continue

        if len(cleaned.split()) <= 8:

            tim = cleaned

            break


    return {

        "NO": nomor,
        "NAMA": nama,
        "ROLE": role,
        "TIM": tim,
        "_EMAIL": email

    }


# =========================================================
# FUNCTION PARSE POSITIONED ROW
# =========================================================

def parse_positioned_row(words):

    if not words:
        return None

    text = " ".join(
        word["text"]
        for word in words
    )

    text = normalize_text(
        text
    )

    nomor = extract_number(
        text
    )

    if nomor is None:
        return None

    # ---------------------------------------------
    # Ambil semua token
    # ---------------------------------------------

    tokens = []

    for word in words:

        value = normalize_text(
            word.get(
                "text",
                ""
            )
        )

        if value:
            tokens.append({
                "text": value,
                "x0": word.get("x0", 0),
                "x1": word.get("x1", 0)
            })

    # ---------------------------------------------
    # Email
    # ---------------------------------------------

    email = ""

    for token in tokens:

        if is_email(
            token["text"]
        ):

            email = token["text"]

    # ---------------------------------------------
    # Role
    # ---------------------------------------------

    role = find_role(
        text
    )

    # ---------------------------------------------
    # Candidate
    # ---------------------------------------------

    candidate = []

    for token in tokens:

        value = token["text"]

        if value == str(nomor):
            continue

        if value == email:
            continue

        if role and re.search(
            r"\b" + re.escape(role) + r"\b",
            value,
            flags=re.IGNORECASE
        ):
            continue

        candidate.append(
            value
        )

    # ---------------------------------------------
    # Nama
    # ---------------------------------------------

    nama_candidates = []

    current = []

    for value in candidate:

        if len(value) <= 1:
            continue

        current.append(value)

        if len(current) >= 2:

            nama_candidates.append(
                " ".join(current)
            )


    nama = ""

    if nama_candidates:

        # Biasanya kandidat terpanjang
        nama = max(
            nama_candidates,
            key=len
        )

    # ---------------------------------------------
    # Fallback nama
    # ---------------------------------------------

    if not nama:

        nama = clean_name(
            " ".join(candidate)
        )


    # ---------------------------------------------
    # TIM
    # ---------------------------------------------

    tim = ""

    remaining = []

    for value in candidate:

        current_text = " ".join(
            remaining
        )

        if nama and value in nama:
            continue

        remaining.append(
            value
        )

    if remaining:

        tim = normalize_text(
            " ".join(remaining)
        )

        if tim == nama:
            tim = ""

    return {

        "NO": nomor,
        "NAMA": nama,
        "ROLE": role,
        "TIM": tim,
        "_EMAIL": email

    }


# =========================================================
# FUNCTION MAIN PARSER
# =========================================================

def parse_participants(pdf_file):

    # =====================================================
    # METHOD 1
    # PDF TABLE EXTRACTION
    # =====================================================

    table_rows = extract_pdf_tables(
        pdf_file
    )

    participants = []

    for row in table_rows:

        parsed = parse_table_row(
            row
        )

        if not parsed:
            continue

        if not parsed["NAMA"]:
            continue

        participants.append(
            parsed
        )


    # =====================================================
    # METHOD 2
    # POSITIONED TEXT
    # =====================================================

    if len(participants) < 2:

        positioned_rows = extract_positioned_rows(
            pdf_file
        )

        positioned_participants = []

        for row in positioned_rows:

            parsed = parse_positioned_row(
                row
            )

            if not parsed:
                continue

            if not parsed["NAMA"]:
                continue

            positioned_participants.append(
                parsed
            )

        if len(positioned_participants) > len(
            participants
        ):

            participants = positioned_participants


    # =====================================================
    # REMOVE DUPLICATES
    # =====================================================

    unique = {}

    for participant in participants:

        key = (

            participant.get(
                "NO",
                0
            ),

            participant.get(
                "NAMA",
                ""
            ).lower()

        )

        if key not in unique:

            unique[key] = participant


    participants = list(
        unique.values()
    )


    # =====================================================
    # SORT BY NO
    # =====================================================

    participants.sort(
        key=lambda x: x.get(
            "NO",
            999999
        )
    )


    # =====================================================
    # CLEAN FINAL
    # =====================================================

    final = []

    for participant in participants:

        final.append({

            "NO":
                participant.get(
                    "NO",
                    len(final) + 1
                ),

            "NAMA":
                normalize_text(
                    participant.get(
                        "NAMA",
                        ""
                    )
                ),

            "ROLE":
                normalize_text(
                    participant.get(
                        "ROLE",
                        ""
                    )
                ),

            "TIM":
                normalize_text(
                    participant.get(
                        "TIM",
                        ""
                    )
                )

        })


    # =====================================================
    # RE-NUMBER
    # =====================================================

    for index, participant in enumerate(
        final,
        start=1
    ):

        participant["NO"] = index


    return final


# =========================================================
# LOGO CROP
# =========================================================

def crop_logo_whitespace(
    logo_bytes
):

    image = Image.open(
        BytesIO(logo_bytes)
    ).convert("RGBA")

    alpha = image.getchannel(
        "A"
    )

    bbox = alpha.getbbox()

    if bbox:
        image = image.crop(
            bbox
        )

    output = BytesIO()

    image.save(
        output,
        format="PNG"
    )

    output.seek(0)

    return output, image.size


# =========================================================
# LOGO SIZE
# =========================================================

def calculate_logo_size(
    width,
    height,
    max_width,
    max_height
):

    if not width or not height:

        return (
            max_width,
            max_height
        )

    scale = min(
        max_width / width,
        max_height / height
    )

    return (
        width * scale,
        height * scale
    )


# =========================================================
# SAFE FILENAME
# =========================================================

def safe_filename(name):

    name = str(name)

    name = re.sub(
        r'[\\/:*?"<>|]+',
        "",
        name
    )

    name = re.sub(
        r"\s+",
        "_",
        name
    )

    return name[:80] or "Daftar_Peserta"


# =========================================================
# CREATE EXCEL
# =========================================================

def create_excel(
    data,
    nama_kelas,
    tanggal,
    jam,
    tempat,
    logo_file=None
):

    wb = Workbook()

    ws = wb.active

    ws.title = "Daftar Peserta"


    dark = "172033"
    accent = "2563EB"
    light = "F8FAFC"
    white = "FFFFFF"
    border_color = "D9E0E8"
    gray = "64748B"


    # =====================================================
    # COLUMN
    # =====================================================

    ws.column_dimensions["A"].width = 7
    ws.column_dimensions["B"].width = 36
    ws.column_dimensions["C"].width = 23
    ws.column_dimensions["D"].width = 20


    # =====================================================
    # LOGO
    # =====================================================

    if logo_file:

        try:

            logo_bytes = logo_file.getvalue()

            cropped_logo, _ = crop_logo_whitespace(
                logo_bytes
            )

            logo = XLImage(
                cropped_logo
            )

            new_width, new_height = calculate_logo_size(
                logo.width,
                logo.height,
                90,
                45
            )

            logo.width = int(
                new_width
            )

            logo.height = int(
                new_height
            )

            ws.add_image(
                logo,
                "A1"
            )

            ws.row_dimensions[
                1
            ].height = 45

        except Exception:
            pass


    # =====================================================
    # TITLE
    # =====================================================

    ws.merge_cells(
        "A2:D2"
    )

    ws["A2"] = (
        "DAFTAR PESERTA PELATIHAN"
    )

    ws["A2"].font = Font(
        name="Calibri",
        size=17,
        bold=True,
        color=dark
    )

    ws["A2"].alignment = Alignment(
        horizontal="center",
        vertical="center"
    )

    ws.row_dimensions[
        2
    ].height = 27


    # =====================================================
    # CLASS
    # =====================================================

    ws.merge_cells(
        "A3:D3"
    )

    ws["A3"] = nama_kelas

    ws["A3"].font = Font(
        name="Calibri",
        size=12,
        bold=True,
        color=accent
    )

    ws["A3"].alignment = Alignment(
        horizontal="center",
        vertical="center",
        wrap_text=True
    )

    ws.row_dimensions[
        3
    ].height = 25


    # =====================================================
    # INFO
    # =====================================================

    info = [

        ("Hari/Tanggal", tanggal),

        ("Jam", jam),

        ("Tempat", tempat)

    ]

    for row_number, (
        label,
        value
    ) in enumerate(
        info,
        start=5
    ):

        label_cell = ws.cell(
            row=row_number,
            column=1,
            value=label
        )

        label_cell.font = Font(
            name="Calibri",
            size=11,
            bold=True,
            color=dark
        )

        colon_cell = ws.cell(
            row=row_number,
            column=2,
            value=":"
        )

        colon_cell.font = Font(
            name="Calibri",
            size=11,
            bold=True,
            color=dark
        )

        colon_cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

        ws.merge_cells(
            start_row=row_number,
            start_column=3,
            end_row=row_number,
            end_column=4
        )

        value_cell = ws.cell(
            row=row_number,
            column=3,
            value=value
        )

        value_cell.font = Font(
            name="Calibri",
            size=11,
            color=gray
        )

        value_cell.alignment = Alignment(
            vertical="center",
            wrap_text=True
        )


    # =====================================================
    # HEADER
    # =====================================================

    header_row = 9

    headers = [

        "NO",

        "NAMA PESERTA",

        "ROLE",

        "TIM"

    ]

    for col_number, header in enumerate(
        headers,
        start=1
    ):

        cell = ws.cell(
            row=header_row,
            column=col_number,
            value=header
        )

        cell.font = Font(
            name="Calibri",
            size=10,
            bold=True,
            color=white
        )

        cell.fill = PatternFill(
            "solid",
            fgColor=accent
        )

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )


    # =====================================================
    # BORDER
    # =====================================================

    thin = Side(
        style="thin",
        color=border_color
    )

    table_border = Border(
        left=thin,
        right=thin,
        top=thin,
        bottom=thin
    )


    # =====================================================
    # DATA
    # =====================================================

    for row_number, peserta in enumerate(
        data,
        start=10
    ):

        nomor = row_number - 9

        cells = [

            ws.cell(
                row=row_number,
                column=1,
                value=nomor
            ),

            ws.cell(
                row=row_number,
                column=2,
                value=peserta.get(
                    "NAMA",
                    ""
                )
            ),

            ws.cell(
                row=row_number,
                column=3,
                value=peserta.get(
                    "ROLE",
                    ""
                )
            ),

            ws.cell(
                row=row_number,
                column=4,
                value=peserta.get(
                    "TIM",
                    ""
                )
            )

        ]

        for cell in cells:

            cell.border = table_border

            cell.font = Font(
                name="Calibri",
                size=11,
                color=dark
            )

            cell.alignment = Alignment(
                vertical="center",
                wrap_text=True
            )

        cells[0].alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

        if nomor % 2 == 0:

            fill = PatternFill(
                "solid",
                fgColor=light
            )

            for cell in cells:
                cell.fill = fill

        ws.row_dimensions[
            row_number
        ].height = 27


    # =====================================================
    # SETTINGS
    # =====================================================

    ws.freeze_panes = "A10"

    if data:

        ws.auto_filter.ref = (
            f"A9:D{9 + len(data)}"
        )

    ws.page_setup.orientation = "portrait"

    ws.page_setup.paperSize = (
        ws.PAPERSIZE_A4
    )

    ws.page_setup.fitToWidth = 1

    ws.page_setup.fitToHeight = 0

    ws.sheet_properties.pageSetUpPr.fitToPage = True

    ws.print_title_rows = "9:9"

    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.25
    ws.page_margins.bottom = 0.4


    # =====================================================
    # OUTPUT
    # =====================================================

    output = BytesIO()

    wb.save(
        output
    )

    output.seek(0)

    return output


# =========================================================
# CREATE PDF
# =========================================================

def create_pdf(
    data,
    nama_kelas,
    tanggal,
    jam,
    tempat,
    logo_file=None
):

    output = BytesIO()

    doc = SimpleDocTemplate(

        output,

        pagesize=A4,

        leftMargin=25,

        rightMargin=25,

        topMargin=15,

        bottomMargin=25

    )


    dark = colors.HexColor(
        "#172033"
    )

    accent = colors.HexColor(
        "#2563EB"
    )

    light = colors.HexColor(
        "#F8FAFC"
    )

    border = colors.HexColor(
        "#D9E0E8"
    )

    gray = colors.HexColor(
        "#64748B"
    )


    title_style = ParagraphStyle(
        "Title",
        fontName="Helvetica-Bold",
        fontSize=17,
        leading=18,
        alignment=TA_CENTER,
        textColor=dark
    )

    class_style = ParagraphStyle(
        "Class",
        fontName="Helvetica-Bold",
        fontSize=12,
        leading=14,
        alignment=TA_CENTER,
        textColor=accent
    )

    info_label_style = ParagraphStyle(
        "InfoLabel",
        fontName="Helvetica-Bold",
        fontSize=11,
        leading=13,
        textColor=dark
    )

    info_colon_style = ParagraphStyle(
        "InfoColon",
        fontName="Helvetica-Bold",
        fontSize=11,
        leading=13,
        alignment=TA_CENTER,
        textColor=dark
    )

    info_value_style = ParagraphStyle(
        "InfoValue",
        fontName="Helvetica",
        fontSize=11,
        leading=13,
        textColor=gray
    )

    header_style = ParagraphStyle(
        "Header",
        fontName="Helvetica-Bold",
        fontSize=10,
        leading=11,
        alignment=TA_CENTER,
        textColor=colors.white
    )

    cell_style = ParagraphStyle(
        "Cell",
        fontName="Helvetica",
        fontSize=11,
        leading=13,
        alignment=TA_LEFT,
        textColor=dark
    )

    center_style = ParagraphStyle(
        "Center",
        fontName="Helvetica",
        fontSize=11,
        leading=13,
        alignment=TA_CENTER,
        textColor=dark
    )


    story = []


    # =====================================================
    # LOGO
    # =====================================================

    if logo_file:

        try:

            logo_bytes = logo_file.getvalue()

            cropped_logo, size = crop_logo_whitespace(
                logo_bytes
            )

            original_width, original_height = size

            logo_width, logo_height = calculate_logo_size(
                original_width,
                original_height,
                90,
                45
            )

            logo = PDFImage(
                cropped_logo,
                width=logo_width,
                height=logo_height
            )

            logo.hAlign = "LEFT"

            story.append(
                logo
            )

            story.append(
                Spacer(
                    1,
                    1
                )
            )

        except Exception:
            pass


    # =====================================================
    # TITLE
    # =====================================================

    story.append(
        Paragraph(
            "DAFTAR PESERTA PELATIHAN",
            title_style
        )
    )

    story.append(
        Spacer(
            1,
            4
        )
    )


    # =====================================================
    # CLASS TITLE
    # =====================================================

    story.append(
        Paragraph(
            str(nama_kelas),
            class_style
        )
    )


    # ENTER 1X
    story.append(
        Spacer(
            1,
            8
        )
    )


    # =====================================================
    # INFO
    # =====================================================

    info_data = [

        [
            Paragraph(
                "Hari/Tanggal",
                info_label_style
            ),

            Paragraph(
                ":",
                info_colon_style
            ),

            Paragraph(
                str(tanggal),
                info_value_style
            )
        ],

        [
            Paragraph(
                "Jam",
                info_label_style
            ),

            Paragraph(
                ":",
                info_colon_style
            ),

            Paragraph(
                str(jam),
                info_value_style
            )
        ],

        [
            Paragraph(
                "Tempat",
                info_label_style
            ),

            Paragraph(
                ":",
                info_colon_style
            ),

            Paragraph(
                str(tempat),
                info_value_style
            )
        ]

    ]


    info_table = Table(
        info_data,
        colWidths=[
            90,
            12,
            420
        ]
    )

    info_table.setStyle(
        TableStyle([

            (
                "VALIGN",
                (0, 0),
                (-1, -1),
                "MIDDLE"
            ),

            (
                "LEFTPADDING",
                (0, 0),
                (-1, -1),
                1
            ),

            (
                "RIGHTPADDING",
                (0, 0),
                (-1, -1),
                1
            ),

            (
                "TOPPADDING",
                (0, 0),
                (-1, -1),
                1
            ),

            (
                "BOTTOMPADDING",
                (0, 0),
                (-1, -1),
                1
            )

        ])
    )

    story.append(
        info_table
    )

    story.append(
        Spacer(
            1,
            4
        )
    )


    # =====================================================
    # PARTICIPANT TABLE
    # =====================================================

    table_data = [

        [

            Paragraph(
                "NO",
                header_style
            ),

            Paragraph(
                "NAMA PESERTA",
                header_style
            ),

            Paragraph(
                "ROLE",
                header_style
            ),

            Paragraph(
                "TIM",
                header_style
            )

        ]

    ]


    for index, peserta in enumerate(
        data
    ):

        table_data.append([

            Paragraph(
                str(index + 1),
                center_style
            ),

            Paragraph(
                str(
                    peserta.get(
                        "NAMA",
                        ""
                    )
                ),
                cell_style
            ),

            Paragraph(
                str(
                    peserta.get(
                        "ROLE",
                        ""
                    )
                ),
                cell_style
            ),

            Paragraph(
                str(
                    peserta.get(
                        "TIM",
                        ""
                    )
                ),
                cell_style
            )

        ])


    peserta_table = Table(

        table_data,

        colWidths=[
            35,
            205,
            135,
            137
        ],

        repeatRows=1

    )


    commands = [

        (
            "BACKGROUND",
            (0, 0),
            (-1, 0),
            accent
        ),

        (
            "GRID",
            (0, 0),
            (-1, -1),
            0.5,
            border
        ),

        (
            "VALIGN",
            (0, 0),
            (-1, -1),
            "MIDDLE"
        ),

        (
            "ALIGN",
            (0, 0),
            (0, -1),
            "CENTER"
        ),

        (
            "LEFTPADDING",
            (0, 0),
            (-1, -1),
            5
        ),

        (
            "RIGHTPADDING",
            (0, 0),
            (-1, -1),
            5
        ),

        (
            "TOPPADDING",
            (0, 0),
            (-1, -1),
            5
        ),

        (
            "BOTTOMPADDING",
            (0, 0),
            (-1, -1),
            5
        )

    ]


    for row_index in range(
        1,
        len(table_data)
    ):

        if row_index % 2 == 0:

            commands.append(
                (
                    "BACKGROUND",
                    (0, row_index),
                    (-1, row_index),
                    light
                )
            )


    peserta_table.setStyle(
        TableStyle(
            commands
        )
    )

    story.append(
        peserta_table
    )


    doc.build(
        story
    )

    output.seek(0)

    return output


# =========================================================
# PROCESS PDF
# =========================================================

if pdf_file:

    st.success(
        f"PDF berhasil diupload: {pdf_file.name}"
    )

    if st.button(
        "🔍 Baca Data Peserta",
        use_container_width=True
    ):

        with st.spinner(
            "Sedang membaca tabel PDF..."
        ):

            try:

                participants = parse_participants(
                    pdf_file
                )

                st.session_state[
                    "participants"
                ] = participants

                # Ambil teks mentah untuk debug
                pdf_file.seek(0)

                reader = PdfReader(
                    pdf_file
                )

                raw_text = ""

                for page in reader.pages:

                    text = page.extract_text()

                    if text:
                        raw_text += (
                            text + "\n"
                        )

                st.session_state[
                    "pdf_text"
                ] = raw_text

            except Exception as e:

                st.error(
                    f"Gagal membaca PDF: {e}"
                )


# =========================================================
# DISPLAY DATA
# =========================================================

if "participants" in st.session_state:

    participants = st.session_state[
        "participants"
    ]

    st.divider()

    st.markdown(
        '<div class="section-title">'
        '👥 Data Peserta yang Berhasil Dibaca'
        '</div>',
        unsafe_allow_html=True
    )

    if len(participants) == 0:

        st.error(
            "❌ Sistem belum menemukan data peserta dari PDF."
        )

        st.info(
            "Kemungkinan struktur tabel PDF berbeda. "
            "Cek teks PDF mentah di bagian bawah."
        )

    else:

        st.success(
            f"Berhasil menemukan "
            f"{len(participants)} peserta."
        )

    df = pd.DataFrame(
        participants
    )

    required_columns = [

        "NO",
        "NAMA",
        "ROLE",
        "TIM"

    ]

    for column in required_columns:

        if column not in df.columns:

            df[column] = ""

    df = df[
        required_columns
    ]


    # =====================================================
    # EDITOR
    # =====================================================

    st.write(
        "Cek data di bawah. "
        "Kamu bisa mengubah Nama, Role, atau Tim sebelum generate."
    )

    edited_df = st.data_editor(

        df,

        use_container_width=True,

        hide_index=True,

        num_rows="dynamic",

        column_config={

            "NO":
                st.column_config.NumberColumn(
                    "NO",
                    disabled=True
                ),

            "NAMA":
                st.column_config.TextColumn(
                    "NAMA PESERTA",
                    required=True
                ),

            "ROLE":
                st.column_config.TextColumn(
                    "ROLE"
                ),

            "TIM":
                st.column_config.TextColumn(
                    "TIM"
                )

        }

    )


    # =====================================================
    # FORMAT
    # =====================================================

    st.divider()

    st.markdown(
        '<div class="section-title">'
        '📄 Generate Daftar Peserta'
        '</div>',
        unsafe_allow_html=True
    )

    format_file = st.radio(

        "Pilih format file:",

        [
            "📊 Excel",
            "📄 PDF"
        ],

        horizontal=True

    )


    # =====================================================
    # GENERATE
    # =====================================================

    if st.button(
        "✨ Generate Daftar Peserta",
        type="primary",
        use_container_width=True
    ):

        if not nama_kelas:

            st.warning(
                "⚠️ Isi Nama Kelas terlebih dahulu."
            )

        elif not tanggal:

            st.warning(
                "⚠️ Isi Hari/Tanggal terlebih dahulu."
            )

        elif not jam:

            st.warning(
                "⚠️ Isi Jam terlebih dahulu."
            )

        elif not tempat:

            st.warning(
                "⚠️ Isi Tempat terlebih dahulu."
            )

        elif len(edited_df) == 0:

            st.warning(
                "⚠️ Tidak ada peserta."
            )

        else:

            final_data = []

            for _, row in edited_df.iterrows():

                nama = str(
                    row.get(
                        "NAMA",
                        ""
                    )
                ).strip()

                if not nama:
                    continue

                final_data.append({

                    "NO":
                        len(final_data) + 1,

                    "NAMA":
                        nama,

                    "ROLE":
                        str(
                            row.get(
                                "ROLE",
                                ""
                            )
                        ).strip(),

                    "TIM":
                        str(
                            row.get(
                                "TIM",
                                ""
                            )
                        ).strip()

                })


            if not final_data:

                st.warning(
                    "⚠️ Tidak ada peserta yang memiliki nama."
                )

                st.stop()


            clean_name = safe_filename(
                nama_kelas
            )


            # =================================================
            # EXCEL
            # =================================================

            if format_file == "📊 Excel":

                with st.spinner(
                    "Sedang membuat Excel..."
                ):

                    excel_output = create_excel(

                        final_data,

                        nama_kelas,

                        tanggal,

                        jam,

                        tempat,

                        logo_file

                    )

                st.success(
                    f"🎉 Excel berhasil dibuat! "
                    f"Total {len(final_data)} peserta."
                )

                st.download_button(

                    label="⬇️ Download Excel",

                    data=excel_output,

                    file_name=(
                        f"Daftar_Peserta_"
                        f"{clean_name}.xlsx"
                    ),

                    mime=(
                        "application/vnd.openxmlformats-officedocument."
                        "spreadsheetml.sheet"
                    ),

                    use_container_width=True

                )


            # =================================================
            # PDF
            # =================================================

            else:

                with st.spinner(
                    "Sedang membuat PDF..."
                ):

                    pdf_output = create_pdf(

                        final_data,

                        nama_kelas,

                        tanggal,

                        jam,

                        tempat,

                        logo_file

                    )

                st.success(
                    f"🎉 PDF berhasil dibuat! "
                    f"Total {len(final_data)} peserta."
                )

                st.download_button(

                    label="⬇️ Download PDF",

                    data=pdf_output,

                    file_name=(
                        f"Daftar_Peserta_"
                        f"{clean_name}.pdf"
                    ),

                    mime="application/pdf",

                    use_container_width=True

                )


# =========================================================
# DEBUG
# =========================================================

if "pdf_text" in st.session_state:

    with st.expander(
        "🔎 Lihat teks PDF mentah"
    ):

        st.text_area(

            "Teks yang dibaca sistem",

            st.session_state[
                "pdf_text"
            ],

            height=250

        )