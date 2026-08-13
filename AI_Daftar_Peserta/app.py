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
    page_title="ROSTERAI",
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
    '<div class="title">📋 ROSTERAI</div>',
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
# BASIC TEXT FUNCTIONS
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


def is_email(text):

    text = normalize_text(text)

    return bool(
        re.search(
            r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b",
            text
        )
    )


def extract_number(text):

    text = normalize_text(text)

    match = re.match(
        r"^\s*(\d{1,4})[\s.)-]*",
        text
    )

    if match:
        return int(match.group(1))

    return None


def clean_value(text):

    text = normalize_text(text)

    text = re.sub(
        r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b",
        "",
        text
    )

    text = re.sub(
        r"^\s*\d{1,4}[\s.)-]*",
        "",
        text
    )

    text = re.sub(
        r"\s+",
        " ",
        text
    )

    return text.strip(
        " |,-:;."
    )


# =========================================================
# HEADER DETECTION
# =========================================================

def normalize_header(text):

    text = normalize_text(text).lower()

    text = re.sub(
        r"[^a-z0-9]",
        "",
        text
    )

    return text


def detect_header_type(text):

    normalized = normalize_header(text)

    if not normalized:
        return None

    # Nama
    if normalized in [
        "nama",
        "name",
        "namapeserta",
        "participantname",
        "namalengkap",
        "fullname"
    ]:
        return "NAMA"

    # Role
    if normalized in [
        "role",
        "roles",
        "jabatan",
        "position",
        "jobtitle",
        "job"
    ]:
        return "ROLE"

    # Tim
    if normalized in [
        "tim",
        "team",
        "teamb",
        "kelompok",
        "group"
    ]:
        return "TIM"

    # Nomor
    if normalized in [
        "no",
        "nomor",
        "number",
        "no."
    ]:
        return "NO"

    # Email
    if normalized in [
        "email",
        "emailaddress",
        "mail"
    ]:
        return "EMAIL"

    return None


# =========================================================
# FIND COLUMN POSITIONS FROM PDF TABLE
# =========================================================

def detect_table_columns(table):

    if not table:
        return None

    best_header = None
    best_score = 0

    for row_index, row in enumerate(table):

        if not row:
            continue

        detected = {}

        for col_index, cell in enumerate(row):

            header_type = detect_header_type(
                cell
            )

            if header_type:
                detected[
                    header_type
                ] = col_index

        important = set(
            detected.keys()
        ) & {
            "NAMA",
            "ROLE",
            "TIM"
        }

        score = len(important)

        if score > best_score:

            best_score = score

            best_header = {
                "row_index": row_index,
                "columns": detected
            }

    if best_score >= 2:
        return best_header

    return None


# =========================================================
# PARSE STRUCTURED TABLE
# =========================================================

def parse_structured_table(table):

    if not table:
        return []

    structure = detect_table_columns(
        table
    )

    if not structure:
        return []

    header_row = structure[
        "row_index"
    ]

    columns = structure[
        "columns"
    ]

    results = []

    for row in table[
        header_row + 1:
    ]:

        if not row:
            continue

        values = []

        for cell in row:

            values.append(
                normalize_text(cell)
            )

        if not any(values):
            continue

        # ---------------------------------------------
        # NO
        # ---------------------------------------------

        nomor = ""

        if "NO" in columns:

            index = columns["NO"]

            if index < len(row):

                nomor = extract_number(
                    row[index]
                )

        # ---------------------------------------------
        # NAMA
        # ---------------------------------------------

        nama = ""

        if "NAMA" in columns:

            index = columns["NAMA"]

            if index < len(row):

                nama = clean_value(
                    row[index]
                )

        # ---------------------------------------------
        # ROLE
        # ---------------------------------------------

        role = ""

        if "ROLE" in columns:

            index = columns["ROLE"]

            if index < len(row):

                role = clean_value(
                    row[index]
                )

        # ---------------------------------------------
        # TIM
        # ---------------------------------------------

        tim = ""

        if "TIM" in columns:

            index = columns["TIM"]

            if index < len(row):

                tim = clean_value(
                    row[index]
                )

        # ---------------------------------------------
        # EMAIL
        # ---------------------------------------------

        email = ""

        if "EMAIL" in columns:

            index = columns["EMAIL"]

            if index < len(row):

                email = normalize_text(
                    row[index]
                )

        # ---------------------------------------------
        # VALIDATION
        # ---------------------------------------------

        if not nama:

            continue

        # Jangan masukkan header sebagai peserta
        if detect_header_type(nama):

            continue

        results.append({

            "NO": nomor,

            "NAMA": nama,

            "ROLE": role,

            "TIM": tim

        })

    return results


# =========================================================
# FALLBACK TABLE PARSER
# =========================================================

def parse_unknown_table(table):

    if not table:
        return []

    results = []

    for row in table:

        if not row:
            continue

        cells = [
            clean_value(cell)
            for cell in row
        ]

        cells = [
            cell
            for cell in cells
            if cell
        ]

        if not cells:
            continue

        # Skip header
        joined_lower = " ".join(
            cells
        ).lower()

        if (
            "nama" in joined_lower
            and (
                "role" in joined_lower
                or "tim" in joined_lower
            )
        ):
            continue

        # ---------------------------------------------
        # Nomor
        # ---------------------------------------------

        nomor = None

        number_index = None

        for index, cell in enumerate(cells):

            found = extract_number(
                cell
            )

            if found is not None:

                nomor = found

                number_index = index

                break

        if nomor is None:
            continue

        # ---------------------------------------------
        # Buang nomor
        # ---------------------------------------------

        remaining = []

        for index, cell in enumerate(cells):

            if index == number_index:
                continue

            if is_email(cell):
                continue

            remaining.append(
                cell
            )

        if len(remaining) < 3:
            continue

        # ---------------------------------------------
        # Heuristik ringan
        #
        # Karena struktur tabel tidak dikenali,
        # gunakan urutan data yang ada.
        # ---------------------------------------------

        nama = remaining[0]

        role = remaining[-2]

        tim = remaining[-1]

        # Jika role/tim terlalu pendek,
        # coba gunakan pola lain
        if len(remaining) >= 4:

            possible_name = remaining[0]

            possible_role = remaining[1]

            possible_team = remaining[2]

            if (
                len(possible_name.split()) >= 2
                and len(possible_role) > 2
            ):

                nama = possible_name

                role = possible_role

                tim = possible_team

        if not nama:
            continue

        results.append({

            "NO": nomor,

            "NAMA": nama,

            "ROLE": role,

            "TIM": tim

        })

    return results


# =========================================================
# EXTRACT PDF TABLES
# =========================================================

def extract_pdf_tables(pdf_file):

    pdf_file.seek(0)

    all_participants = []

    try:

        with pdfplumber.open(
            pdf_file
        ) as pdf:

            for page in pdf.pages:

                tables = page.extract_tables()

                for table in tables:

                    if not table:
                        continue

                    # -------------------------------------
                    # Coba parser berdasarkan header
                    # -------------------------------------

                    parsed = parse_structured_table(
                        table
                    )

                    # -------------------------------------
                    # Kalau gagal, fallback
                    # -------------------------------------

                    if not parsed:

                        parsed = parse_unknown_table(
                            table
                        )

                    all_participants.extend(
                        parsed
                    )

    except Exception:

        return []

    return all_participants


# =========================================================
# POSITIONED TEXT
# =========================================================

def extract_positioned_words(pdf_file):

    pdf_file.seek(0)

    pages = []

    try:

        with pdfplumber.open(
            pdf_file
        ) as pdf:

            for page in pdf.pages:

                words = page.extract_words(
                    x_tolerance=2,
                    y_tolerance=3,
                    keep_blank_chars=False
                )

                if not words:
                    continue

                pages.append(
                    words
                )

    except Exception:

        return []

    return pages


# =========================================================
# FIND HEADER POSITIONS
# =========================================================

def find_positioned_headers(words):

    headers = {}

    for word in words:

        text = word.get(
            "text",
            ""
        )

        header = detect_header_type(
            text
        )

        if header:

            headers[
                header
            ] = {

                "x0":
                    word.get(
                        "x0",
                        0
                    ),

                "x1":
                    word.get(
                        "x1",
                        0
                    ),

                "top":
                    word.get(
                        "top",
                        0
                    )

            }

    important = set(
        headers.keys()
    ) & {
        "NAMA",
        "ROLE",
        "TIM"
    }

    if len(important) >= 2:

        return headers

    return None


# =========================================================
# GROUP WORDS BY ROW
# =========================================================

def group_words_by_row(words):

    grouped = []

    for word in words:

        top = word.get(
            "top",
            0
        )

        found = False

        for row in grouped:

            if abs(
                row["top"] - top
            ) <= 4:

                row["words"].append(
                    word
                )

                found = True

                break

        if not found:

            grouped.append({

                "top": top,

                "words": [
                    word
                ]

            })

    grouped.sort(
        key=lambda x: x["top"]
    )

    for row in grouped:

        row["words"].sort(
            key=lambda x: x.get(
                "x0",
                0
            )
        )

    return grouped


# =========================================================
# POSITIONED PARSER
# =========================================================

def parse_positioned_page(words):

    headers = find_positioned_headers(
        words
    )

    if not headers:
        return []

    grouped = group_words_by_row(
        words
    )

    header_top = min(
        value["top"]
        for value in headers.values()
    )

    # ---------------------------------------------
    # Tentukan batas kolom
    # ---------------------------------------------

    column_centers = {}

    for key, value in headers.items():

        column_centers[
            key
        ] = (
            value["x0"]
            + value["x1"]
        ) / 2

    ordered_columns = sorted(
        column_centers.items(),
        key=lambda x: x[1]
    )

    boundaries = {}

    for index, (
        column_name,
        center
    ) in enumerate(
        ordered_columns
    ):

        if index == 0:

            left = 0

        else:

            previous_center = (
                ordered_columns[
                    index - 1
                ][1]
            )

            left = (
                previous_center
                + center
            ) / 2

        if index == len(
            ordered_columns
        ) - 1:

            right = 100000

        else:

            next_center = (
                ordered_columns[
                    index + 1
                ][1]
            )

            right = (
                center
                + next_center
            ) / 2

        boundaries[
            column_name
        ] = (
            left,
            right
        )

    results = []

    for row in grouped:

        if row["top"] <= header_top + 5:

            continue

        columns_text = {

            "NO": [],

            "NAMA": [],

            "ROLE": [],

            "TIM": [],

            "EMAIL": []

        }

        for word in row["words"]:

            x = (
                word.get("x0", 0)
                + word.get("x1", 0)
            ) / 2

            value = normalize_text(
                word.get(
                    "text",
                    ""
                )
            )

            if not value:
                continue

            for column_name, (
                left,
                right
            ) in boundaries.items():

                if left <= x < right:

                    columns_text[
                        column_name
                    ].append(
                        value
                    )

                    break

        # ---------------------------------------------
        # Gabungkan
        # ---------------------------------------------

        values = {}

        for key in columns_text:

            values[key] = normalize_text(
                " ".join(
                    columns_text[key]
                )
            )

        # ---------------------------------------------
        # Validasi nama
        # ---------------------------------------------

        nama = clean_value(
            values.get(
                "NAMA",
                ""
            )
        )

        role = clean_value(
            values.get(
                "ROLE",
                ""
            )
        )

        tim = clean_value(
            values.get(
                "TIM",
                ""
            )
        )

        nomor = extract_number(
            values.get(
                "NO",
                ""
            )
        )

        # Jika tidak ada nama, skip
        if not nama:
            continue

        # Hindari header
        if detect_header_type(
            nama
        ):
            continue

        results.append({

            "NO": nomor,

            "NAMA": nama,

            "ROLE": role,

            "TIM": tim

        })

    return results


# =========================================================
# MAIN PARSER
# =========================================================

def parse_participants(pdf_file):

    participants = []

    # =====================================================
    # METHOD 1
    # TABLE
    # =====================================================

    table_participants = extract_pdf_tables(
        pdf_file
    )

    participants.extend(
        table_participants
    )

    # =====================================================
    # METHOD 2
    # POSITION BASED
    # =====================================================

    if len(participants) < 2:

        pages = extract_positioned_words(
            pdf_file
        )

        positioned = []

        for words in pages:

            parsed = parse_positioned_page(
                words
            )

            positioned.extend(
                parsed
            )

        if len(positioned) > len(
            participants
        ):

            participants = positioned

    # =====================================================
    # REMOVE DUPLICATES
    # =====================================================

    unique = {}

    for participant in participants:

        nama = normalize_text(
            participant.get(
                "NAMA",
                ""
            )
        )

        role = normalize_text(
            participant.get(
                "ROLE",
                ""
            )
        )

        tim = normalize_text(
            participant.get(
                "TIM",
                ""
            )
        )

        if not nama:
            continue

        key = (

            nama.lower(),

            role.lower(),

            tim.lower()

        )

        if key not in unique:

            unique[key] = {

                "NO":
                    participant.get(
                        "NO"
                    ),

                "NAMA":
                    nama,

                "ROLE":
                    role,

                "TIM":
                    tim

            }

    participants = list(
        unique.values()
    )

    # =====================================================
    # SORT
    # =====================================================

    participants.sort(
        key=lambda x:
        (
            x.get("NO")
            if isinstance(
                x.get("NO"),
                int
            )
            else 999999
        )
    )

    # =====================================================
    # RENUMBER
    # =====================================================

    for index, participant in enumerate(
        participants,
        start=1
    ):

        participant["NO"] = index

    return participants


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

    ws.column_dimensions["A"].width = 7
    ws.column_dimensions["B"].width = 36
    ws.column_dimensions["C"].width = 23
    ws.column_dimensions["D"].width = 20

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

    story.append(
        Paragraph(
            str(nama_kelas),
            class_style
        )
    )

    story.append(
        Spacer(
            1,
            8
        )
    )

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
            "ROSTERAI sedang membaca data peserta..."
        ):

            try:

                participants = parse_participants(
                    pdf_file
                )

                st.session_state[
                    "participants"
                ] = participants

                # -----------------------------------------
                # Raw text
                # -----------------------------------------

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
            "❌ ROSTERAI belum menemukan data peserta dari PDF."
        )

        st.info(
            "Struktur PDF belum berhasil dikenali. "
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

            filename_class = safe_filename(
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
                        f"{filename_class}.xlsx"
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
                        f"{filename_class}.pdf"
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

            "Teks yang dibaca ROSTERAI",

            st.session_state[
                "pdf_text"
            ],

            height=250

        )