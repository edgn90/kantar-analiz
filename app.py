import io
import os
import re
from datetime import datetime

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from reportlab.graphics.shapes import Drawing, Line, Rect, String
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)
import streamlit as st

st.set_page_config(
    page_title="Mamografi İşlem Raporlama Paneli",
    layout="wide",
    initial_sidebar_state="expanded",
)

REQUIRED_COLUMNS = [
    "Erişim Numarası",
    "Kurum",
    "Kayıt Tarihi",
    "İptal Tarihi",
]

# KVKK Veri Minimizasyonu: Yalnızca istatistiksel analiz için gerekli sütunlar belleğe alınır.
# "Hasta Adı Soyadı" gibi doğrudan kimlik belirleyici sütunlar okuma aşamasında dışarıda bırakılır.
ALLOWED_READ_COLUMNS = {
    "Erişim Numarası",
    "Kurum",
    "Kayıt Tarihi",
    "İptal Tarihi",
    "Hasta Yaşı",
    "Not",
}

TURKISH_DAYS = {
    0: "Pazartesi",
    1: "Salı",
    2: "Çarşamba",
    3: "Perşembe",
    4: "Cuma",
    5: "Cumartesi",
    6: "Pazar",
}

SHIFT_IN_HOURS = "Mesai İçi (08:00–17:00)"
SHIFT_AFTER_17 = "17:00 Sonrası (Ek Mesai / Esnek Çalışma)"
SHIFT_BEFORE_8 = "08:00 Öncesi (Mesai Dışı)"


def register_pdf_fonts() -> tuple[str, str]:
    """Türkçe karakterleri destekleyen sistem fontlarını (DejaVuSans / Arial / SegoeUI) kaydeder."""
    if "CustomTR" in pdfmetrics.getRegisteredFontNames() and "CustomTR-Bold" in pdfmetrics.getRegisteredFontNames():
        return "CustomTR", "CustomTR-Bold"

    font_pairs = [
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        ("/usr/share/fonts/dejavu/DejaVuSans.ttf", "/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf"),
        (r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\arialbd.ttf"),
        (r"C:\Windows\Fonts\segoeui.ttf", r"C:\Windows\Fonts\segoeuib.ttf"),
        ("/System/Library/Fonts/Supplemental/Arial.ttf", "/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
    ]
    for reg_path, bold_path in font_pairs:
        if os.path.exists(reg_path) and os.path.exists(bold_path):
            pdfmetrics.registerFont(TTFont("CustomTR", reg_path))
            pdfmetrics.registerFont(TTFont("CustomTR-Bold", bold_path))
            return "CustomTR", "CustomTR-Bold"

    return "Helvetica", "Helvetica-Bold"


def normalize_text(series: pd.Series) -> pd.Series:
    return (
        series.fillna("BELİRTİLMEMİŞ")
        .astype(str)
        .apply(lambda x: re.sub(r"\s+", " ", x).strip())
    )


def classify_institution(name: str) -> str:
    upper_name = name.upper()
    if "MOBİL" in upper_name:
        return "Mobil Tarama"
    if "KANSER ERKEN TEŞHİS" in upper_name or "KETEM" in upper_name:
        return "KETEM"
    if "SAĞLIKLI HAYAT" in upper_name or "SHM" in upper_name:
        return "Sağlıklı Hayat Merkezi (SHM)"
    if (
        "HASTANESİ" in upper_name
        or "HASTANE" in upper_name
        or "EAH" in upper_name
        or "EK HİZMET" in upper_name
    ):
        return "Hastane"
    if "İLÇE SAĞLIK" in upper_name:
        return "İlçe Sağlık Müdürlüğü"
    return "Diğer"


def classify_shift(hour: int) -> str:
    if 8 <= hour < 17:
        return SHIFT_IN_HOURS
    if hour >= 17:
        return SHIFT_AFTER_17
    return SHIFT_BEFORE_8


@st.cache_data(show_spinner=False)
def load_and_clean_files(
    uploaded_files_bytes: list[tuple[str, bytes]], drop_duplicates: bool
) -> pd.DataFrame:
    frames = []
    for file_name, file_bytes in uploaded_files_bytes:
        excel_buffer = io.BytesIO(file_bytes)
        xls = pd.ExcelFile(excel_buffer)
        for sheet in xls.sheet_names:
            # Bellek seviyesinde KVKK minimizasyonu: usecols ile yalnızca izin verilen sütunlar okunur
            df_sheet = pd.read_excel(
                xls,
                sheet_name=sheet,
                usecols=lambda col: str(col).strip() in ALLOWED_READ_COLUMNS,
            )
            df_sheet.columns = [str(c).strip() for c in df_sheet.columns]
            missing = [col for col in REQUIRED_COLUMNS if col not in df_sheet.columns]
            if missing:
                raise ValueError(
                    f"'{file_name}' ({sheet}) dosyasında zorunlu sütunlar eksik: {', '.join(missing)}"
                )
            df_sheet["Kaynak Dosya"] = file_name
            frames.append(df_sheet)

    if not frames:
        return pd.DataFrame()

    df = pd.concat(frames, ignore_index=True)

    df["Kurum"] = normalize_text(df["Kurum"])
    df["Erişim Numarası"] = df["Erişim Numarası"].astype(str).str.strip()

    if drop_duplicates:
        df = df.drop_duplicates(subset=["Erişim Numarası"], keep="first").copy()

    df["Kayıt Tarihi"] = pd.to_datetime(df["Kayıt Tarihi"], errors="coerce")
    df["İptal Tarihi"] = pd.to_datetime(df["İptal Tarihi"], errors="coerce")
    df = df.dropna(subset=["Kayıt Tarihi"]).copy()

    df["Tarih"] = df["Kayıt Tarihi"].dt.date
    df["Gün Adı"] = df["Kayıt Tarihi"].dt.dayofweek.map(TURKISH_DAYS)
    df["Hafta Sonu"] = df["Kayıt Tarihi"].dt.dayofweek >= 5
    df["Saat"] = df["Kayıt Tarihi"].dt.hour
    df["Mesai Dilimi"] = df["Saat"].apply(classify_shift)
    df["Durum"] = df["İptal Tarihi"].isna().map({True: "Aktif", False: "İptal"})
    df["Kurum Tipi"] = df["Kurum"].apply(classify_institution)

    if "Hasta Yaşı" in df.columns:
        df["Hasta Yaşı"] = pd.to_numeric(df["Hasta Yaşı"], errors="coerce")

    return df


def style_worksheet(ws, freeze_cell: str = "B2", bold_last_row: bool = False) -> None:
    header_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F5F8FC", end_color="F5F8FC", fill_type="solid")
    total_fill = PatternFill(start_color="D9E2EC", end_color="D9E2EC", fill_type="solid")
    total_font = Font(name="Calibri", size=10, bold=True, color="102A43")
    body_font = Font(name="Calibri", size=10, color="1F2933")

    thin_side = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    max_row = ws.max_row
    max_col = ws.max_column

    for row_idx in range(1, max_row + 1):
        is_header = row_idx == 1
        is_total = bold_last_row and (row_idx == max_row)
        for col_idx in range(1, max_col + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = border
            if is_header:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif is_total:
                cell.fill = total_fill
                cell.font = total_font
                cell.alignment = Alignment(
                    horizontal="left" if col_idx == 1 else "right", vertical="center"
                )
            else:
                cell.font = body_font
                if row_idx % 2 == 0:
                    cell.fill = zebra_fill
                cell.alignment = Alignment(
                    horizontal="left" if col_idx == 1 else "right", vertical="center"
                )

    ws.freeze_panes = freeze_cell
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    for col_idx in range(1, max_col + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for row_idx in range(1, max_row + 1):
            val = str(ws.cell(row=row_idx, column=col_idx).value or "")
            if len(val) > max_len:
                max_len = len(val)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 11), 54)


def build_excel_export(
    pivot_df: pd.DataFrame,
    kurum_summary: pd.DataFrame,
    daily_summary: pd.DataFrame,
    type_summary: pd.DataFrame,
    shift_kurum_summary: pd.DataFrame,
) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        pivot_out = pivot_df.reset_index().rename(columns={"index": "Kurum"})
        pivot_out.to_excel(writer, sheet_name="Kurum_Gun_Matrisi", index=False)

        kurum_export = kurum_summary.rename(
            columns={
                "Kurum Tipi": "Kurum Türü",
                "Toplam_Kayit": "Toplam Kayıt",
                "Aktif_Islem": "Aktif İşlem",
                "Iptal_Sayisi": "İptal Sayısı",
                "Iptal_Orani_%": "İptal Oranı (%)",
                "Calisilan_Gun": "Aktif Gün",
                "Gunluk_Aktif_Ort": "Günlük Ort. Aktif",
                "Ort_Hasta_Yasi": "Ort. Yaş",
                "Pay_%": "Toplam Pay (%)",
            }
        )
        kurum_export.to_excel(writer, sheet_name="Kurum_Ozeti", index=False)

        daily_export = daily_summary[
            ["Tarih_Str", "Gün Adı", "Aktif_Islem", "Iptal_Sayisi", "Toplam_Kayit", "Aktif_Kurum_Sayisi"]
        ].rename(
            columns={
                "Tarih_Str": "Tarih",
                "Aktif_Islem": "Aktif İşlem",
                "Iptal_Sayisi": "İptal Sayısı",
                "Toplam_Kayit": "Toplam Kayıt",
                "Aktif_Kurum_Sayisi": "Aktif Kurum Sayısı",
            }
        )
        daily_export.to_excel(writer, sheet_name="Gunluk_Ozet", index=False)

        type_export = type_summary.rename(
            columns={
                "Kurum Tipi": "Kurum Türü",
                "Kurum_Sayisi": "Kurum Sayısı",
                "Toplam_Kayit": "Toplam Kayıt",
                "Aktif_Islem": "Aktif İşlem",
                "Iptal_Sayisi": "İptal Sayısı",
                "Iptal_Orani_%": "İptal Oranı (%)",
                "Pay_%": "Toplam Pay (%)",
            }
        )
        type_export.to_excel(writer, sheet_name="Kurum_Turu_Ozeti", index=False)

        shift_export = shift_kurum_summary.rename(
            columns={
                "Kurum Tipi": "Kurum Türü",
                "Mesai_Ici": "Mesai İçi (08:00-17:00)",
                "Ek_Mesai_17_Sonrasi": "17:00 Sonrası (Ek Mesai)",
                "Mesai_Oncesi_08": "08:00 Öncesi",
                "Toplam": "Toplam Seçili İşlem",
                "Ek_Mesai_Orani_%": "17:00 Sonrası Payı (%)",
            }
        )
        shift_export.to_excel(writer, sheet_name="Mesai_Saatlik_Analizi", index=False)

        style_worksheet(writer.sheets["Kurum_Gun_Matrisi"], freeze_cell="B2", bold_last_row=True)
        style_worksheet(writer.sheets["Kurum_Ozeti"], freeze_cell="B2", bold_last_row=False)
        style_worksheet(writer.sheets["Gunluk_Ozet"], freeze_cell="B2", bold_last_row=False)
        style_worksheet(writer.sheets["Kurum_Turu_Ozeti"], freeze_cell="B2", bold_last_row=False)
        style_worksheet(writer.sheets["Mesai_Saatlik_Analizi"], freeze_cell="B2", bold_last_row=False)

    return output.getvalue()


def build_pdf_export(
    pivot_df: pd.DataFrame,
    sorted_dates: list[str],
    kurum_summary: pd.DataFrame,
    daily_summary: pd.DataFrame,
    meta_info: dict,
) -> bytes:
    font_regular, font_bold = register_pdf_fonts()
    buffer = io.BytesIO()

    page_w, page_h = landscape(A4)
    margin = 12 * mm
    doc = SimpleDocTemplate(
        buffer,
        pagesize=landscape(A4),
        leftMargin=margin,
        rightMargin=margin,
        topMargin=14 * mm,
        bottomMargin=14 * mm,
        title="Mamografi İşlem Sayıları Raporu",
    )

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "ReportTitle",
        parent=styles["Heading1"],
        fontName=font_bold,
        fontSize=14,
        leading=18,
        textColor=colors.HexColor("#102A43"),
        spaceAfter=4,
    )
    subtitle_style = ParagraphStyle(
        "ReportSubtitle",
        parent=styles["Normal"],
        fontName=font_regular,
        fontSize=8.5,
        leading=12,
        textColor=colors.HexColor("#486581"),
        spaceAfter=8,
    )
    section_style = ParagraphStyle(
        "SectionHeader",
        parent=styles["Heading2"],
        fontName=font_bold,
        fontSize=10.5,
        leading=14,
        textColor=colors.HexColor("#1B365D"),
        spaceBefore=6,
        spaceAfter=5,
    )
    cell_left_style = ParagraphStyle(
        "CellLeft",
        parent=styles["Normal"],
        fontName=font_regular,
        fontSize=7.2,
        leading=8.8,
        textColor=colors.HexColor("#1F2933"),
    )
    cell_bold_left_style = ParagraphStyle(
        "CellBoldLeft",
        parent=styles["Normal"],
        fontName=font_bold,
        fontSize=7.2,
        leading=8.8,
        textColor=colors.HexColor("#102A43"),
    )

    elements = []

    elements.append(
        Paragraph("MAMOGRAFİ İŞLEM SAYILARI RAPORU (KURUM VE GÜN BAZLI)", title_style)
    )
    elements.append(
        Paragraph(
            f"Tarih Aralığı: <b>{meta_info['date_range']}</b> &nbsp;|&nbsp; "
            f"İşlem Kapsamı: <b>{meta_info['status_choice']}</b> &nbsp;|&nbsp; "
            f"Rapor Oluşturma: <b>{meta_info['generated_at']}</b>",
            subtitle_style,
        )
    )

    kpi_data = [
        [
            "Seçili İşlem Sayısı",
            "Aktif İşlem",
            "İptal Edilen Kayıt",
            "İptal Oranı",
            "Aktif Kurum / Gün",
            "Günlük Ort. İşlem",
        ],
        [
            meta_info["selected_count"],
            meta_info["active_count"],
            meta_info["cancelled_count"],
            meta_info["cancel_rate"],
            meta_info["kurum_day"],
            meta_info["daily_avg"],
        ],
    ]
    usable_width = page_w - 2 * margin
    kpi_table = Table(kpi_data, colWidths=[usable_width / 6.0] * 6)
    kpi_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B365D")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), font_bold),
                ("FONTSIZE", (0, 0), (-1, 0), 8),
                ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#F0F4F8")),
                ("TEXTCOLOR", (0, 1), (-1, 1), colors.HexColor("#102A43")),
                ("FONTNAME", (0, 1), (-1, 1), font_bold),
                ("FONTSIZE", (0, 1), (-1, 1), 10),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#BCCCDC")),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ]
        )
    )
    elements.append(kpi_table)
    elements.append(Spacer(1, 6 * mm))

    elements.append(Paragraph("1. Kurum Bazlı İşlem Özeti", section_style))

    kurum_headers = [
        "Sıra",
        "Kurum Adı",
        "Kurum Türü",
        "Aktif",
        "İptal",
        "Toplam",
        "İptal (%)",
        "Aktif Gün",
        "Günlük Ort.",
        "Pay (%)",
    ]
    kurum_rows = [kurum_headers]
    for idx, (_, row) in enumerate(kurum_summary.iterrows(), start=1):
        kurum_rows.append(
            [
                str(idx),
                Paragraph(str(row["Kurum"]), cell_left_style),
                Paragraph(str(row["Kurum Tipi"]), cell_left_style),
                f"{int(row['Aktif_Islem']):,}".replace(",", "."),
                f"{int(row['Iptal_Sayisi']):,}".replace(",", "."),
                f"{int(row['Toplam_Kayit']):,}".replace(",", "."),
                f"%{row['Iptal_Orani_%']:.2f}",
                str(int(row["Calisilan_Gun"])),
                f"{row['Gunluk_Aktif_Ort']:.1f}",
                f"%{row['Pay_%']:.2f}",
            ]
        )

    kurum_col_widths = [
        11 * mm,
        106 * mm,
        42 * mm,
        16 * mm,
        15 * mm,
        17 * mm,
        17 * mm,
        16 * mm,
        17 * mm,
        16 * mm,
    ]
    kurum_table = Table(kurum_rows, colWidths=kurum_col_widths, repeatRows=1)
    kurum_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B365D")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), font_bold),
                ("FONTSIZE", (0, 0), (-1, 0), 7.5),
                ("FONTNAME", (0, 1), (-1, -1), font_regular),
                ("FONTSIZE", (0, 1), (-1, -1), 7.3),
                ("ALIGN", (0, 0), (0, -1), "CENTER"),
                ("ALIGN", (1, 0), (2, -1), "LEFT"),
                ("ALIGN", (3, 0), (-1, -1), "RIGHT"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
                ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
                ("TOPPADDING", (0, 0), (-1, -1), 3.2),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3.2),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    elements.append(kurum_table)
    elements.append(PageBreak())

    elements.append(Paragraph("2. Gün Bazlı İşlem Dağılımı", section_style))
    daily_headers = [
        "Tarih",
        "Gün",
        "Aktif İşlem",
        "İptal Edilen",
        "Toplam Kayıt",
        "Aktif Kurum Sayısı",
    ]
    daily_rows = [daily_headers]
    for _, row in daily_summary.iterrows():
        daily_rows.append(
            [
                str(row["Tarih_Str"]),
                str(row["Gün Adı"]),
                f"{int(row['Aktif_Islem']):,}".replace(",", "."),
                f"{int(row['Iptal_Sayisi']):,}".replace(",", "."),
                f"{int(row['Toplam_Kayit']):,}".replace(",", "."),
                str(int(row["Aktif_Kurum_Sayisi"])),
            ]
        )

    daily_table = Table(
        daily_rows,
        colWidths=[35 * mm, 35 * mm, 35 * mm, 35 * mm, 35 * mm, 42 * mm],
        repeatRows=1,
    )
    daily_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B365D")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), font_bold),
                ("FONTSIZE", (0, 0), (-1, 0), 8),
                ("FONTNAME", (0, 1), (-1, -1), font_regular),
                ("FONTSIZE", (0, 1), (-1, -1), 7.8),
                ("ALIGN", (0, 0), (1, -1), "LEFT"),
                ("ALIGN", (2, 0), (-1, -1), "RIGHT"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
                ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
                ("TOPPADDING", (0, 0), (-1, -1), 3.5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
            ]
        )
    )
    elements.append(daily_table)
    elements.append(PageBreak())

    chunk_size = 13
    date_chunks = [
        sorted_dates[i : i + chunk_size] for i in range(0, len(sorted_dates), chunk_size)
    ]

    for chunk_idx, date_chunk in enumerate(date_chunks, start=1):
        is_last_chunk = chunk_idx == len(date_chunks)
        range_label = f"{date_chunk[0]} – {date_chunk[-1]}"
        elements.append(
            Paragraph(
                f"3. Kurum x Gün İşlem Matrisi ({range_label} | Bölüm {chunk_idx}/{len(date_chunks)})",
                section_style,
            )
        )

        short_headers = [d[:5] for d in date_chunk]
        extra_headers = ["TOPLAM", "G.ORT"] if is_last_chunk else []
        mat_headers = ["Kurum Adı"] + short_headers + extra_headers
        mat_rows = [mat_headers]

        for kurum_name, row in pivot_df.iterrows():
            is_total_row = kurum_name == "GENEL TOPLAM"
            p_style = cell_bold_left_style if is_total_row else cell_left_style
            r_cells = [Paragraph(str(kurum_name), p_style)]
            for d_col in date_chunk:
                val = int(row[d_col])
                r_cells.append(str(val) if val > 0 else "-")
            if is_last_chunk:
                r_cells.append(f"{int(row['TOPLAM']):,}".replace(",", "."))
                r_cells.append(f"{row['GÜNLÜK ORT.']:.1f}")
            mat_rows.append(r_cells)

        num_data_cols = len(date_chunk) + len(extra_headers)
        kurum_col_w = 88 * mm
        rem_w = usable_width - kurum_col_w
        data_col_w = rem_w / max(num_data_cols, 1)
        col_widths = [kurum_col_w] + [data_col_w] * num_data_cols

        mat_table = Table(mat_rows, colWidths=col_widths, repeatRows=1)
        mat_style_cmds = [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B365D")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), font_bold),
            ("FONTSIZE", (0, 0), (-1, 0), 7),
            ("FONTNAME", (0, 1), (-1, -2), font_regular),
            ("FONTSIZE", (0, 1), (-1, -1), 6.8),
            ("FONTNAME", (0, -1), (-1, -1), font_bold),
            ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#D9E2EC")),
            ("ALIGN", (0, 0), (0, -1), "LEFT"),
            ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#F8FAFC")]),
            ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#CBD5E1")),
            ("TOPPADDING", (0, 0), (-1, -1), 2.8),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2.8),
            ("LEFTPADDING", (0, 0), (-1, -1), 3),
            ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ]
        if is_last_chunk:
            mat_style_cmds.append(("FONTNAME", (-2, 1), (-1, -1), font_bold))
            mat_style_cmds.append(("BACKGROUND", (-2, 1), (-1, -2), colors.HexColor("#F0F4F8")))

        mat_table.setStyle(TableStyle(mat_style_cmds))
        elements.append(mat_table)

        if not is_last_chunk:
            elements.append(PageBreak())

    def draw_footer(canvas_obj, doc_obj):
        canvas_obj.saveState()
        canvas_obj.setFont(font_regular, 7.5)
        canvas_obj.setFillColor(colors.HexColor("#627D98"))
        canvas_obj.drawString(
            margin,
            8 * mm,
            "Mamografi İşlem Raporlama Sistemi | Kurum ve Gün Bazlı İstatistiksel Çıktı",
        )
        canvas_obj.drawRightString(
            page_w - margin,
            8 * mm,
            f"Sayfa {doc_obj.page}",
        )
        canvas_obj.restoreState()

    doc.build(elements, onFirstPage=draw_footer, onLaterPages=draw_footer)
    return buffer.getvalue()


def build_matrix_excel_export(matrix_df: pd.DataFrame) -> bytes:
    """Sadece Kurum x Gün İşlem Matrisini içeren tek sayfalık Excel (.xlsx) çıktısı üretir."""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        matrix_out = matrix_df.reset_index().rename(columns={"index": "Kurum"})
        matrix_out.to_excel(writer, sheet_name="Kurum_Gun_Matrisi", index=False)
        style_worksheet(writer.sheets["Kurum_Gun_Matrisi"], freeze_cell="B2", bold_last_row=True)
    return output.getvalue()


def build_matrix_pdf_export(
    matrix_df: pd.DataFrame,
    sorted_dates: list[str],
    meta_info: dict,
) -> bytes:
    """Sadece Kurum x Gün İşlem Matrisini içeren A4 Yatay PDF çıktısı üretir."""
    font_regular, font_bold = register_pdf_fonts()
    buffer = io.BytesIO()

    page_w, page_h = landscape(A4)
    margin = 12 * mm
    usable_width = page_w - 2 * margin
    doc = SimpleDocTemplate(
        buffer,
        pagesize=landscape(A4),
        leftMargin=margin,
        rightMargin=margin,
        topMargin=14 * mm,
        bottomMargin=14 * mm,
        title="Kurum x Gün Mamografi İşlem Matrisi",
    )

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "MatrixReportTitle",
        parent=styles["Heading1"],
        fontName=font_bold,
        fontSize=13.5,
        leading=17,
        textColor=colors.HexColor("#102A43"),
        spaceAfter=3,
    )
    subtitle_style = ParagraphStyle(
        "MatrixReportSubtitle",
        parent=styles["Normal"],
        fontName=font_regular,
        fontSize=8.5,
        leading=12,
        textColor=colors.HexColor("#486581"),
        spaceAfter=7,
    )
    section_style = ParagraphStyle(
        "MatrixSectionHeader",
        parent=styles["Heading2"],
        fontName=font_bold,
        fontSize=10,
        leading=13,
        textColor=colors.HexColor("#1B365D"),
        spaceBefore=4,
        spaceAfter=5,
    )
    cell_left_style = ParagraphStyle(
        "MatrixCellLeft",
        parent=styles["Normal"],
        fontName=font_regular,
        fontSize=7.2,
        leading=8.8,
        textColor=colors.HexColor("#1F2933"),
    )
    cell_bold_left_style = ParagraphStyle(
        "MatrixCellBoldLeft",
        parent=styles["Normal"],
        fontName=font_bold,
        fontSize=7.2,
        leading=8.8,
        textColor=colors.HexColor("#102A43"),
    )

    elements = []
    elements.append(
        Paragraph("KURUM x GÜN MAMOGRAFİ İŞLEM MATRİSİ", title_style)
    )
    elements.append(
        Paragraph(
            f"Tarih Aralığı: <b>{meta_info['date_range']}</b> &nbsp;|&nbsp; "
            f"İşlem Kapsamı: <b>{meta_info['status_choice']}</b> &nbsp;|&nbsp; "
            f"Rapor Oluşturma: <b>{meta_info['generated_at']}</b>",
            subtitle_style,
        )
    )

    chunk_size = 13
    date_chunks = [
        sorted_dates[i : i + chunk_size] for i in range(0, len(sorted_dates), chunk_size)
    ]
    if not date_chunks:
        date_chunks = [[]]

    for chunk_idx, date_chunk in enumerate(date_chunks, start=1):
        is_last_chunk = chunk_idx == len(date_chunks)
        range_label = f"{date_chunk[0]} – {date_chunk[-1]}" if date_chunk else "-"
        elements.append(
            Paragraph(
                f"Kurum x Gün İşlem Matrisi ({range_label} | Bölüm {chunk_idx}/{len(date_chunks)})",
                section_style,
            )
        )

        short_headers = [d[:5] for d in date_chunk]
        extra_headers = ["TOPLAM", "G.ORT"] if is_last_chunk else []
        mat_headers = ["Kurum Adı"] + short_headers + extra_headers
        mat_rows = [mat_headers]

        for kurum_name, row in matrix_df.iterrows():
            is_total_row = kurum_name == "GENEL TOPLAM"
            p_style = cell_bold_left_style if is_total_row else cell_left_style
            r_cells = [Paragraph(str(kurum_name), p_style)]
            for d_col in date_chunk:
                val = int(row[d_col])
                r_cells.append(str(val) if val > 0 else "-")
            if is_last_chunk:
                r_cells.append(f"{int(row['TOPLAM']):,}".replace(",", "."))
                r_cells.append(f"{row['GÜNLÜK ORT.']:.1f}")
            mat_rows.append(r_cells)

        num_data_cols = len(date_chunk) + len(extra_headers)
        kurum_col_w = 88 * mm
        rem_w = usable_width - kurum_col_w
        data_col_w = rem_w / max(num_data_cols, 1)
        col_widths = [kurum_col_w] + [data_col_w] * num_data_cols

        mat_table = Table(mat_rows, colWidths=col_widths, repeatRows=1)
        mat_style_cmds = [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B365D")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), font_bold),
            ("FONTSIZE", (0, 0), (-1, 0), 7),
            ("FONTNAME", (0, 1), (-1, -2), font_regular),
            ("FONTSIZE", (0, 1), (-1, -1), 6.8),
            ("FONTNAME", (0, -1), (-1, -1), font_bold),
            ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#D9E2EC")),
            ("ALIGN", (0, 0), (0, -1), "LEFT"),
            ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#F8FAFC")]),
            ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#CBD5E1")),
            ("TOPPADDING", (0, 0), (-1, -1), 2.8),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2.8),
            ("LEFTPADDING", (0, 0), (-1, -1), 3),
            ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ]
        if is_last_chunk:
            mat_style_cmds.append(("FONTNAME", (-2, 1), (-1, -1), font_bold))
            mat_style_cmds.append(("BACKGROUND", (-2, 1), (-1, -2), colors.HexColor("#F0F4F8")))

        mat_table.setStyle(TableStyle(mat_style_cmds))
        elements.append(mat_table)

        if not is_last_chunk:
            elements.append(PageBreak())

    def draw_footer(canvas_obj, doc_obj):
        canvas_obj.saveState()
        canvas_obj.setFont(font_regular, 7.5)
        canvas_obj.setFillColor(colors.HexColor("#627D98"))
        canvas_obj.drawString(
            margin,
            8 * mm,
            "Mamografi İşlem Raporlama Sistemi | Kurum x Gün İşlem Matrisi",
        )
        canvas_obj.drawRightString(
            page_w - margin,
            8 * mm,
            f"Sayfa {doc_obj.page}",
        )
        canvas_obj.restoreState()

    doc.build(elements, onFirstPage=draw_footer, onLaterPages=draw_footer)
    return buffer.getvalue()


def _create_scorecard_drawing(
    inst_daily_df: pd.DataFrame,
    inst_hourly_series: pd.Series,
    inst_daily_avg: float,
    prov_daily_avg: float,
    total_width: float,
    total_height: float,
    font_regular: str,
    font_bold: str,
) -> Drawing:
    """Kuruma özel tek sayfalık karne için harici kütüphane gerektirmeyen vektörel çift grafik üretir."""
    d = Drawing(total_width, total_height)
    gap = 12.0
    panel_w = (total_width - gap) / 2.0

    def draw_bar_panel(
        x_offset: float,
        title: str,
        labels: list[str],
        values: list[int],
        bar_colors: list,
        ref_lines: list[tuple[float, object, str]],
        label_step: int,
    ) -> None:
        # Panel çerçevesi
        d.add(
            Rect(
                x_offset,
                0,
                panel_w,
                total_height,
                fillColor=colors.white,
                strokeColor=colors.HexColor("#DCE4EC"),
                strokeWidth=0.5,
            )
        )
        d.add(
            String(
                x_offset + 8,
                total_height - 13,
                title,
                fontName=font_bold,
                fontSize=7.4,
                fillColor=colors.HexColor("#102A43"),
            )
        )

        # Lejant / referans açıklamaları
        leg_x = x_offset + 8
        leg_y = total_height - 23
        for idx_r, (r_val, r_col, r_lbl) in enumerate(ref_lines):
            lx = leg_x + idx_r * 112
            d.add(Line(lx, leg_y + 2.5, lx + 11, leg_y + 2.5, strokeColor=r_col, strokeWidth=1.2, strokeDashArray=[2, 2]))
            d.add(
                String(
                    lx + 14,
                    leg_y,
                    r_lbl,
                    fontName=font_regular,
                    fontSize=6.0,
                    fillColor=colors.HexColor("#334E68"),
                )
            )

        plot_x = x_offset + 24
        plot_y = 20.0
        plot_w = panel_w - 32
        plot_h = total_height - 48.0

        max_ref = max([r[0] for r in ref_lines], default=0.0)
        max_val = max(max(values, default=0), max_ref, 1.0) * 1.12

        # Yatay ızgara çizgileri (3 kademe)
        for step_idx in range(4):
            frac = step_idx / 3.0
            gy = plot_y + frac * plot_h
            g_val = int(round(frac * max_val))
            d.add(
                Line(
                    plot_x,
                    gy,
                    plot_x + plot_w,
                    gy,
                    strokeColor=colors.HexColor("#E2E8F0") if step_idx > 0 else colors.HexColor("#9FB3C8"),
                    strokeWidth=0.45 if step_idx > 0 else 0.7,
                )
            )
            d.add(
                String(
                    plot_x - 3,
                    gy - 2,
                    str(g_val),
                    fontName=font_regular,
                    fontSize=5.8,
                    fillColor=colors.HexColor("#486581"),
                    textAnchor="end",
                )
            )

        n = len(values)
        if n > 0:
            slot_w = plot_w / n
            bar_w = max(min(slot_w * 0.64, 14.0), 1.8)
            for i, val in enumerate(values):
                bx = plot_x + i * slot_w + (slot_w - bar_w) / 2.0
                bh = (val / max_val) * plot_h if max_val > 0 else 0.0
                if bh > 0:
                    d.add(
                        Rect(
                            bx,
                            plot_y,
                            bar_w,
                            bh,
                            fillColor=bar_colors[i],
                            strokeColor=None,
                        )
                    )
                if i % label_step == 0:
                    d.add(
                        String(
                            plot_x + (i + 0.5) * slot_w,
                            plot_y - 9,
                            labels[i],
                            fontName=font_regular,
                            fontSize=5.5,
                            fillColor=colors.HexColor("#334E68"),
                            textAnchor="middle",
                        )
                    )

        # Yatay referans çizgileri (Kurum Ort. ve İl Ort.)
        for r_val, r_col, _ in ref_lines:
            if r_val > 0 and max_val > 0:
                ry = plot_y + min(r_val / max_val, 1.0) * plot_h
                d.add(
                    Line(
                        plot_x,
                        ry,
                        plot_x + plot_w,
                        ry,
                        strokeColor=r_col,
                        strokeWidth=1.1,
                        strokeDashArray=[3, 2],
                    )
                )

    # Sol panel: Günlük aktif işlem seyri
    x_labels = [d_str[:5] for d_str in inst_daily_df["Tarih_Str"]]
    y_vals = inst_daily_df["Aktif_Islem"].tolist()
    day_step = max(1, len(x_labels) // 7)
    draw_bar_panel(
        x_offset=0.0,
        title="Günlük Aktif İşlem Seyri",
        labels=x_labels,
        values=y_vals,
        bar_colors=[colors.HexColor("#1B365D")] * len(y_vals),
        ref_lines=[
            (inst_daily_avg, colors.HexColor("#2B6CB0"), f"Kurum Ort. ({inst_daily_avg:.1f})"),
            (prov_daily_avg, colors.HexColor("#D97706"), f"İl Kurum Ort. ({prov_daily_avg:.1f})"),
        ],
        label_step=day_step,
    )

    # Sağ panel: Saatlik yoğunluk profili (08:00-17:00 Mesai İçi vs 17:00+ Ek Mesai)
    hours = list(range(8, 22))
    h_vals = [int(inst_hourly_series.get(h, 0)) for h in hours]
    h_labels = [f"{h:02d}" for h in hours]
    h_colors = [colors.HexColor("#1B365D") if h < 17 else colors.HexColor("#D97706") for h in hours]
    draw_bar_panel(
        x_offset=panel_w + gap,
        title="Saatlik Yoğunluk (Lacivert: 08-17 | Turuncu: 17:00+)",
        labels=h_labels,
        values=h_vals,
        bar_colors=h_colors,
        ref_lines=[],
        label_step=2,
    )

    return d


def build_kurum_scorecard_pdf(
    selected_kurum: str,
    base_filtered: pd.DataFrame,
    kurum_summary: pd.DataFrame,
    sorted_dates: list[str],
    date_range_str: str,
    weekday_day_count: int,
) -> bytes:
    """Seçilen tek bir kurumun günlük performansını, aktif/iptal oranını ve il ortalamasıyla kıyasını içeren 1 sayfalık A4 PDF karne üretir."""
    font_regular, font_bold = register_pdf_fonts()
    buffer = io.BytesIO()

    page_w, page_h = A4  # 210mm x 297mm (Tek sayfa dikey kurumsal karne)
    margin_lr = 12 * mm
    margin_tb = 10 * mm
    usable_w = page_w - 2 * margin_lr

    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        leftMargin=margin_lr,
        rightMargin=margin_lr,
        topMargin=margin_tb,
        bottomMargin=margin_tb,
        title=f"Kurum Performans Karnesi - {selected_kurum}",
    )

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "CardTitle",
        parent=styles["Heading1"],
        fontName=font_bold,
        fontSize=12,
        leading=15,
        textColor=colors.white,
        spaceAfter=2,
    )
    header_sub_style = ParagraphStyle(
        "CardHeaderSub",
        parent=styles["Normal"],
        fontName=font_regular,
        fontSize=8,
        leading=11,
        textColor=colors.HexColor("#D9E2EC"),
    )
    sec_style = ParagraphStyle(
        "CardSec",
        parent=styles["Heading2"],
        fontName=font_bold,
        fontSize=9.2,
        leading=12,
        textColor=colors.HexColor("#1B365D"),
        spaceBefore=4,
        spaceAfter=3,
    )
    note_style = ParagraphStyle(
        "CardNote",
        parent=styles["Normal"],
        fontName=font_regular,
        fontSize=7.6,
        leading=10.5,
        textColor=colors.HexColor("#1F2933"),
    )

    # Kurum ve İl Geneli Metrik Hesaplamaları
    inst_all = base_filtered[base_filtered["Kurum"] == selected_kurum].copy()
    inst_active = inst_all[inst_all["Durum"] == "Aktif"]
    inst_cancelled = inst_all[inst_all["Durum"] == "İptal"]

    inst_total_cnt = len(inst_all)
    inst_active_cnt = len(inst_active)
    inst_cancel_cnt = len(inst_cancelled)
    inst_cancel_rate = (inst_cancel_cnt / inst_total_cnt * 100) if inst_total_cnt > 0 else 0.0
    inst_active_days = int(inst_active["Tarih"].nunique())
    inst_daily_avg = inst_active_cnt / max(weekday_day_count, 1)

    inst_in_hours = int(((inst_active["Saat"] >= 8) & (inst_active["Saat"] < 17)).sum())
    inst_after_17 = int((inst_active["Saat"] >= 17).sum())
    inst_after_17_rate = (inst_after_17 / inst_active_cnt * 100) if inst_active_cnt > 0 else 0.0

    # İl Geneli ve Kurum Türü Ortalamaları
    prov_active_all = base_filtered[base_filtered["Durum"] == "Aktif"]
    prov_total_cnt = len(base_filtered)
    prov_active_cnt = len(prov_active_all)
    prov_cancel_cnt = int((base_filtered["Durum"] == "İptal").sum())
    prov_cancel_rate = (prov_cancel_cnt / prov_total_cnt * 100) if prov_total_cnt > 0 else 0.0
    prov_share = (inst_active_cnt / prov_active_cnt * 100) if prov_active_cnt > 0 else 0.0

    active_kurums_df = kurum_summary[kurum_summary["Aktif_Islem"] > 0]
    prov_kurum_avg_total = float(active_kurums_df["Aktif_Islem"].mean()) if not active_kurums_df.empty else 0.0
    prov_kurum_avg_daily = float(active_kurums_df["Gunluk_Aktif_Ort"].mean()) if not active_kurums_df.empty else 0.0

    prov_after_17_cnt = int((prov_active_all["Saat"] >= 17).sum())
    prov_after_17_rate = (prov_after_17_cnt / prov_active_cnt * 100) if prov_active_cnt > 0 else 0.0

    # Kurum Sıralaması ve Kurum Türü Ortalaması
    kurum_row_match = kurum_summary[kurum_summary["Kurum"] == selected_kurum]
    kurum_type = str(kurum_row_match["Kurum Tipi"].iloc[0]) if not kurum_row_match.empty else "-"
    rank_list = kurum_summary["Kurum"].tolist()
    inst_rank = (rank_list.index(selected_kurum) + 1) if selected_kurum in rank_list else "-"
    total_kurum_cnt = len(rank_list)

    peer_df = active_kurums_df[active_kurums_df["Kurum Tipi"] == kurum_type]
    peer_avg_total = float(peer_df["Aktif_Islem"].mean()) if not peer_df.empty else prov_kurum_avg_total
    peer_avg_daily = float(peer_df["Gunluk_Aktif_Ort"].mean()) if not peer_df.empty else prov_kurum_avg_daily
    peer_all_records = base_filtered[base_filtered["Kurum Tipi"] == kurum_type]
    peer_cancel_rate = (
        float((peer_all_records["Durum"] == "İptal").sum()) / len(peer_all_records) * 100
        if len(peer_all_records) > 0
        else prov_cancel_rate
    )
    peer_active_records = peer_all_records[peer_all_records["Durum"] == "Aktif"]
    peer_after_17_rate = (
        float((peer_active_records["Saat"] >= 17).sum()) / len(peer_active_records) * 100
        if len(peer_active_records) > 0
        else prov_after_17_rate
    )

    elements = []

    # 1. Üst Kurumsal Başlık Bandı
    banner_table = Table(
        [
            [Paragraph("MAMOGRAFİ TARAMA HİZMETLERİ — KURUM PERFORMANS KARNESİ", title_style)],
            [
                Paragraph(
                    f"<b>Kurum:</b> {selected_kurum}<br/>"
                    f"<b>Kurum Türü:</b> {kurum_type} &nbsp;|&nbsp; "
                    f"<b>Dönem:</b> {date_range_str} &nbsp;|&nbsp; "
                    f"<b>Düzenleme:</b> {datetime.now().strftime('%d.%m.%Y %H:%M')}",
                    header_sub_style,
                )
            ],
        ],
        colWidths=[usable_w],
    )
    banner_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#1B365D")),
                ("LEFTPADDING", (0, 0), (-1, -1), 8),
                ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                ("TOPPADDING", (0, 0), (0, 0), 6),
                ("BOTTOMPADDING", (0, 0), (0, 0), 2),
                ("TOPPADDING", (0, 1), (0, 1), 1),
                ("BOTTOMPADDING", (0, 1), (0, 1), 6),
            ]
        )
    )
    elements.append(banner_table)
    elements.append(Spacer(1, 3 * mm))

    # 2. 6'lı KPI Özeti
    kpi_rows = [
        [
            "Aktif İşlem (İl Sırası)",
            "İl Toplam Payı",
            "Günlük Ort. İşlem",
            "İptal Sayısı / Oranı",
            "Mesai İçi (08–17)",
            "17:00+ Ek Mesai",
        ],
        [
            f"{inst_active_cnt:,}".replace(",", ".") + f"  (#{inst_rank}/{total_kurum_cnt})",
            f"%{prov_share:.2f}",
            f"{inst_daily_avg:.1f}  ({inst_active_days} gün)",
            f"{inst_cancel_cnt}  (%{inst_cancel_rate:.2f})",
            f"{inst_in_hours:,}".replace(",", "."),
            f"{inst_after_17}  (%{inst_after_17_rate:.1f})",
        ],
    ]
    kpi_tbl = Table(kpi_rows, colWidths=[usable_w / 6.0] * 6)
    kpi_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#243B53")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), font_bold),
                ("FONTSIZE", (0, 0), (-1, 0), 6.8),
                ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#F0F4F8")),
                ("TEXTCOLOR", (0, 1), (-1, 1), colors.HexColor("#102A43")),
                ("FONTNAME", (0, 1), (-1, 1), font_bold),
                ("FONTSIZE", (0, 1), (-1, 1), 8.2),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#BCCCDC")),
                ("TOPPADDING", (0, 0), (-1, -1), 3.5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
            ]
        )
    )
    elements.append(kpi_tbl)
    elements.append(Spacer(1, 2.5 * mm))

    # 3. İl Ortalaması ve Kurum Türü Kıyaslama Tablosu
    elements.append(Paragraph("1. İl Geneli ve Eşdeğer Kurum Türü Ortalamaları ile Kıyaslama", sec_style))

    diff_total_pct = (
        ((inst_active_cnt - prov_kurum_avg_total) / prov_kurum_avg_total * 100)
        if prov_kurum_avg_total > 0
        else 0.0
    )
    diff_daily_pct = (
        ((inst_daily_avg - prov_kurum_avg_daily) / prov_kurum_avg_daily * 100)
        if prov_kurum_avg_daily > 0
        else 0.0
    )
    diff_cancel_pts = inst_cancel_rate - prov_cancel_rate
    diff_after17_pts = inst_after_17_rate - prov_after_17_rate

    comp_rows = [
        [
            "Performans Göstergesi",
            "Seçili Kurum",
            f"{kurum_type} Ort.",
            "İl Kurum Ort.",
            "İl Ortalamasına Göre Fark",
        ],
        [
            "Dönem Toplam Aktif İşlem Sayısı",
            f"{inst_active_cnt:,}".replace(",", "."),
            f"{peer_avg_total:,.1f}".replace(",", "."),
            f"{prov_kurum_avg_total:,.1f}".replace(",", "."),
            f"{diff_total_pct:+.1f}%",
        ],
        [
            "Hafta İçi İş Günü Başına Günlük Ort. İşlem",
            f"{inst_daily_avg:.1f}",
            f"{peer_avg_daily:.1f}",
            f"{prov_kurum_avg_daily:.1f}",
            f"{diff_daily_pct:+.1f}%",
        ],
        [
            "Kayıt İptal Oranı (%) [Düşük Olması Olumlu]",
            f"%{inst_cancel_rate:.2f}",
            f"%{peer_cancel_rate:.2f}",
            f"%{prov_cancel_rate:.2f}",
            f"{diff_cancel_pts:+.2f} puan",
        ],
        [
            "17:00 Sonrası Ek Mesai / Esnek Çalışma Payı (%)",
            f"%{inst_after_17_rate:.2f}",
            f"%{peer_after_17_rate:.2f}",
            f"%{prov_after_17_rate:.2f}",
            f"{diff_after17_pts:+.2f} puan",
        ],
    ]

    if "Hasta Yaşı" in base_filtered.columns and inst_active["Hasta Yaşı"].notna().any():
        inst_age = float(inst_active["Hasta Yaşı"].mean())
        peer_age = float(peer_active_records["Hasta Yaşı"].mean()) if peer_active_records["Hasta Yaşı"].notna().any() else inst_age
        prov_age = float(prov_active_all["Hasta Yaşı"].mean()) if prov_active_all["Hasta Yaşı"].notna().any() else inst_age
        comp_rows.append(
            [
                "Ortalama Tarama Yaşı (Yıl)",
                f"{inst_age:.1f}",
                f"{peer_age:.1f}",
                f"{prov_age:.1f}",
                f"{inst_age - prov_age:+.1f} yıl",
            ]
        )

    comp_tbl = Table(
        comp_rows,
        colWidths=[68 * mm, 26 * mm, 32 * mm, 28 * mm, 32 * mm],
    )
    comp_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B365D")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), font_bold),
                ("FONTSIZE", (0, 0), (-1, 0), 7.2),
                ("FONTNAME", (0, 1), (-1, -1), font_regular),
                ("FONTNAME", (1, 1), (1, -1), font_bold),
                ("FONTSIZE", (0, 1), (-1, -1), 7.2),
                ("ALIGN", (0, 0), (0, -1), "LEFT"),
                ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
                ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
                ("TOPPADDING", (0, 0), (-1, -1), 2.8),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2.8),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    elements.append(comp_tbl)
    elements.append(Spacer(1, 2.5 * mm))

    # 4. Günlük Seyir & Saatlik Yoğunluk Grafiği (Vektörel ReportLab Drawing)
    elements.append(Paragraph("2. Günlük Performans Seyri ve Saatlik Çalışma Profili", sec_style))

    inst_daily_map = inst_active.groupby(pd.to_datetime(inst_active["Tarih"]).dt.strftime("%d.%m.%Y")).size()
    inst_cancel_map = inst_cancelled.groupby(pd.to_datetime(inst_cancelled["Tarih"]).dt.strftime("%d.%m.%Y")).size()

    daily_records = []
    for d_str in sorted_dates:
        daily_records.append(
            {
                "Tarih_Str": d_str,
                "Aktif_Islem": int(inst_daily_map.get(d_str, 0)),
                "Iptal_Islem": int(inst_cancel_map.get(d_str, 0)),
            }
        )
    inst_daily_df = pd.DataFrame(daily_records)
    inst_hourly_series = inst_active.groupby("Saat").size()

    chart_drawing = _create_scorecard_drawing(
        inst_daily_df=inst_daily_df,
        inst_hourly_series=inst_hourly_series,
        inst_daily_avg=inst_daily_avg,
        prov_daily_avg=prov_kurum_avg_daily,
        total_width=usable_w,
        total_height=49 * mm,
        font_regular=font_regular,
        font_bold=font_bold,
    )
    elements.append(chart_drawing)
    elements.append(Spacer(1, 2 * mm))

    # 5. Günlük İşlem Dökümü (Tek sayfaya sığması için 3 yan yana sütun bloğu)
    elements.append(Paragraph("3. Dönem İçi Günlük İşlem Dökümü (Aktif / İptal)", sec_style))

    n_days = len(daily_records)
    n_rows = max(1, (n_days + 2) // 3)
    grid_headers = ["Tarih", "Aktif", "İptal", "Tarih", "Aktif", "İptal", "Tarih", "Aktif", "İptal"]
    grid_rows = [grid_headers]

    for r in range(n_rows):
        row_cells = []
        for c in range(3):
            idx = c * n_rows + r
            if idx < n_days:
                rec = daily_records[idx]
                row_cells.extend(
                    [
                        rec["Tarih_Str"],
                        str(rec["Aktif_Islem"]),
                        str(rec["Iptal_Islem"]) if rec["Iptal_Islem"] > 0 else "-",
                    ]
                )
            else:
                row_cells.extend(["", "", ""])
        grid_rows.append(row_cells)

    block_w = usable_w / 3.0
    grid_col_widths = [block_w * 0.46, block_w * 0.29, block_w * 0.25] * 3
    grid_tbl = Table(grid_rows, colWidths=grid_col_widths)
    grid_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#243B53")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), font_bold),
                ("FONTSIZE", (0, 0), (-1, 0), 6.6),
                ("FONTNAME", (0, 1), (-1, -1), font_regular),
                ("FONTSIZE", (0, 1), (-1, -1), 6.5),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
                ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#CBD5E1")),
                ("LINEAFTER", (2, 0), (2, -1), 0.9, colors.HexColor("#829AB1")),
                ("LINEAFTER", (5, 0), (5, -1), 0.9, colors.HexColor("#829AB1")),
                ("TOPPADDING", (0, 0), (-1, -1), 1.8),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 1.8),
            ]
        )
    )
    elements.append(grid_tbl)
    elements.append(Spacer(1, 2.5 * mm))

    # 6. Kurumsal Değerlendirme ve Geri Bildirim Özeti
    cancel_eval = (
        f"İl ortalamasının (%{prov_cancel_rate:.2f}) altında kalarak olumlu seyretmektedir."
        if inst_cancel_rate <= prov_cancel_rate
        else f"İl ortalamasının (%{prov_cancel_rate:.2f}) üzerindedir; kayıt iptal nedenlerinin gözden geçirilmesi önerilir."
    )
    volume_eval = (
        f"günlük ortalama {inst_daily_avg:.1f} işlem ile il kurum ortalamasının ({prov_kurum_avg_daily:.1f}) üzerinde performans göstermiştir."
        if inst_daily_avg >= prov_kurum_avg_daily
        else f"günlük ortalama {inst_daily_avg:.1f} işlem gerçekleştirmiştir (İl kurum ortalaması: {prov_kurum_avg_daily:.1f})."
    )
    shift_eval = (
        f"17:00 sonrası ek mesai / esnek çalışma kapsamında {inst_after_17} aktif çekim (%{inst_after_17_rate:.1f}) yapılmıştır."
        if inst_after_17 > 0
        else "Tüm aktif çekimler 08:00–17:00 mesai saatleri içerisinde gerçekleştirilmiştir."
    )

    feedback_text = (
        f"<b>Kurumsal Değerlendirme Notu:</b> İncelenen dönemde kurumunuz toplam <b>{inst_active_cnt:,}</b> ".replace(",", ".")
        + f"aktif mamografi işlemi ile il genelinde <b>{total_kurum_cnt} kurum arasında {inst_rank}. sırada</b> yer almış ve "
        + f"{volume_eval} İptal oranı (%{inst_cancel_rate:.2f}) {cancel_eval} {shift_eval}"
    )

    fb_tbl = Table([[Paragraph(feedback_text, note_style)]], colWidths=[usable_w])
    fb_tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F0F4F8")),
                ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#9FB3C8")),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    elements.append(fb_tbl)

    def draw_scorecard_footer(canvas_obj, doc_obj):
        canvas_obj.saveState()
        canvas_obj.setFont(font_regular, 7)
        canvas_obj.setFillColor(colors.HexColor("#627D98"))
        canvas_obj.drawString(
            margin_lr,
            5.5 * mm,
            "KVKK Uyumlu İstatistiksel Geri Bildirim Karnesi — Hasta kimlik verileri işlenmemiştir.",
        )
        canvas_obj.drawRightString(page_w - margin_lr, 5.5 * mm, f"Sayfa {doc_obj.page} / 1")
        canvas_obj.restoreState()

    doc.build(elements, onFirstPage=draw_scorecard_footer, onLaterPages=draw_scorecard_footer)
    return buffer.getvalue()


# --- BAŞLIK ---
st.title("Kurum ve Gün Bazlı Mamografi İşlem Raporlama Sistemi")
st.caption(
    "PACS / HBYS Erişim Listesi (AccessionList_*.xlsx) dosyalarınızı yükleyerek kurum ve gün bazında işlem sayılarını inceleyin; Excel ve PDF formatında rapor alın."
)

# --- DOSYA YÜKLEME ALANI ---
uploaded_files = st.file_uploader(
    "Excel Dosyalarını Yükleyin (Birden fazla dosya seçebilirsiniz)",
    type=["xlsx", "xls"],
    accept_multiple_files=True,
    help="KVKK Minimizasyonu: Hasta Adı Soyadı sütunu okuma aşamasında (usecols) dışarıda bırakılarak belleğe hiç alınmaz.",
)

if not uploaded_files:
    st.info(
        "Başlamak için yukarıdaki alandan bir veya birden fazla AccessionList Excel dosyası yükleyin. "
        "(KVKK Veri Minimizasyonu kapsamında Hasta Adı Soyadı sütunu dosya okuma aşamasında belleğe hiç alınmaz.)"
    )
    st.stop()

files_payload = [(f.name, f.getvalue()) for f in uploaded_files]

with st.sidebar:
    st.header("Raporlama Filtreleri")
    drop_dups = st.checkbox(
        "Mükerrer Erişim Numaralarını Temizle",
        value=True,
        help="Birden fazla dosya yüklendiğinde aynı Erişim Numarasına sahip kayıtları tekilleştirir.",
    )

try:
    df_all = load_and_clean_files(files_payload, drop_dups)
except Exception as exc:
    st.error(f"Dosya okunurken hata oluştu: {exc}")
    st.stop()

if df_all.empty:
    st.warning("Yüklenen dosyalarda geçerli kayıt bulunamadı.")
    st.stop()

with st.sidebar:
    status_choice = st.radio(
        "İşlem Durumu",
        options=["Sadece Aktif İşlemler", "Tüm Kayıtlar (Aktif + İptal)", "Sadece İptal Edilenler"],
        index=0,
        help="İptal Tarihi boş olan kayıtlar 'Aktif İşlem' olarak kabul edilir.",
    )

    min_date = df_all["Tarih"].min()
    max_date = df_all["Tarih"].max()
    date_range = st.date_input(
        "Kayıt Tarihi Aralığı",
        value=(min_date, max_date),
        min_value=min_date,
        max_value=max_date,
    )

    exclude_weekends = st.checkbox("Hafta Sonlarını (Cmt-Paz) Hariç Tut", value=False)

    shift_choice = st.selectbox(
        "Çalışma Zamanı Dilimi",
        options=[
            "Tümü (Mesai İçi + 17:00 Sonrası)",
            SHIFT_IN_HOURS,
            SHIFT_AFTER_17,
        ],
        index=0,
    )

    all_types = sorted(df_all["Kurum Tipi"].unique().tolist())
    selected_types = st.multiselect(
        "Kurum Türü",
        options=all_types,
        default=all_types,
    )

    available_kurums = sorted(
        df_all[df_all["Kurum Tipi"].isin(selected_types)]["Kurum"].unique().tolist()
    )
    selected_kurums = st.multiselect(
        "Kurum Seçimi (Boş bırakılırsa tümü)",
        options=available_kurums,
        default=[],
        placeholder="Tüm kurumlar dahil...",
    )

# --- FİLTRE UYGULAMA ---
if isinstance(date_range, tuple) and len(date_range) == 2:
    start_date, end_date = date_range
else:
    start_date = end_date = date_range if not isinstance(date_range, tuple) else date_range[0]

base_filtered = df_all[
    (df_all["Tarih"] >= start_date)
    & (df_all["Tarih"] <= end_date)
    & (df_all["Kurum Tipi"].isin(selected_types))
].copy()

if exclude_weekends:
    base_filtered = base_filtered[~base_filtered["Hafta Sonu"]]

if shift_choice == SHIFT_IN_HOURS:
    base_filtered = base_filtered[base_filtered["Mesai Dilimi"] == SHIFT_IN_HOURS]
elif shift_choice == SHIFT_AFTER_17:
    base_filtered = base_filtered[base_filtered["Mesai Dilimi"] == SHIFT_AFTER_17]

if selected_kurums:
    base_filtered = base_filtered[base_filtered["Kurum"].isin(selected_kurums)]

if status_choice == "Sadece Aktif İşlemler":
    df_filtered = base_filtered[base_filtered["Durum"] == "Aktif"].copy()
elif status_choice == "Sadece İptal Edilenler":
    df_filtered = base_filtered[base_filtered["Durum"] == "İptal"].copy()
else:
    df_filtered = base_filtered.copy()

if df_filtered.empty:
    st.warning("Seçilen filtrelere uygun kayıt bulunamadı. Lütfen filtreleri genişletin.")
    st.stop()

# --- KPI ÖZET METRİKLERİ ---
total_active = int((base_filtered["Durum"] == "Aktif").sum())
total_cancelled = int((base_filtered["Durum"] == "İptal").sum())
total_all = len(base_filtered)
cancel_rate = (total_cancelled / total_all * 100) if total_all > 0 else 0.0

unique_kurum_count = df_filtered["Kurum"].nunique()
unique_day_count = df_filtered["Tarih"].nunique()
weekday_day_count = len(pd.bdate_range(start_date, end_date))
effective_business_days = max(weekday_day_count, 1)
daily_counts_series = df_filtered.groupby("Tarih").size()
avg_daily = (len(df_filtered) / effective_business_days) if not df_filtered.empty else 0.0
peak_day = daily_counts_series.idxmax() if not daily_counts_series.empty else None
peak_day_val = int(daily_counts_series.max()) if not daily_counts_series.empty else 0

kpi1, kpi2, kpi3, kpi4, kpi5 = st.columns(5)
kpi1.metric("Seçili İşlem Sayısı", f"{len(df_filtered):,}".replace(",", "."))
kpi2.metric("Aktif İşlem (Filtre İçi)", f"{total_active:,}".replace(",", "."))
kpi3.metric(
    "İptal Edilen Kayıt",
    f"{total_cancelled:,}".replace(",", "."),
    delta=f"%{cancel_rate:.2f} iptal oranı",
    delta_color="inverse",
)
kpi4.metric("Aktif Kurum / Gün", f"{unique_kurum_count} Kurum / {unique_day_count} Gün")
kpi5.metric(
    "Günlük Ort. İşlem",
    f"{avg_daily:,.1f}".replace(",", "."),
    delta=f"Zirve: {peak_day.strftime('%d.%m.%Y')} ({peak_day_val})" if peak_day else None,
)

st.divider()

# --- VERİ TABLOLARINI HAZIRLA ---
df_filtered["Tarih_Str"] = pd.to_datetime(df_filtered["Tarih"]).dt.strftime("%d.%m.%Y")
sorted_dates = (
    df_filtered[["Tarih", "Tarih_Str"]]
    .drop_duplicates()
    .sort_values("Tarih")["Tarih_Str"]
    .tolist()
)

pivot_matrix = pd.pivot_table(
    df_filtered,
    index="Kurum",
    columns="Tarih_Str",
    values="Erişim Numarası",
    aggfunc="count",
    fill_value=0,
)
pivot_matrix = pivot_matrix.reindex(columns=sorted_dates, fill_value=0)
pivot_matrix["TOPLAM"] = pivot_matrix.sum(axis=1)
pivot_matrix["GÜNLÜK ORT."] = (pivot_matrix["TOPLAM"] / effective_business_days).round(1)
pivot_matrix = pivot_matrix.sort_values("TOPLAM", ascending=False)

total_row = pivot_matrix[sorted_dates + ["TOPLAM"]].sum(axis=0)
total_row["GÜNLÜK ORT."] = round(total_row["TOPLAM"] / effective_business_days, 1)
pivot_with_totals = pd.concat(
    [pivot_matrix, pd.DataFrame(total_row).T.rename(index={0: "GENEL TOPLAM"})]
)

agg_dict = {
    "Toplam_Kayit": ("Erişim Numarası", "count"),
    "Aktif_Islem": ("Durum", lambda s: (s == "Aktif").sum()),
    "Iptal_Sayisi": ("Durum", lambda s: (s == "İptal").sum()),
    "Calisilan_Gun": ("Tarih", "nunique"),
}
if "Hasta Yaşı" in base_filtered.columns:
    agg_dict["Ort_Hasta_Yasi"] = ("Hasta Yaşı", "mean")

kurum_grp = (
    base_filtered.groupby(["Kurum", "Kurum Tipi"])
    .agg(**agg_dict)
    .reset_index()
)
kurum_grp["Iptal_Orani_%"] = (
    kurum_grp["Iptal_Sayisi"] / kurum_grp["Toplam_Kayit"] * 100
).round(2)
kurum_grp["Gunluk_Aktif_Ort"] = (
    kurum_grp["Aktif_Islem"] / effective_business_days
).round(1)
kurum_grp["Pay_%"] = (
    kurum_grp["Aktif_Islem"] / max(kurum_grp["Aktif_Islem"].sum(), 1) * 100
).round(2)
if "Ort_Hasta_Yasi" in kurum_grp.columns:
    kurum_grp["Ort_Hasta_Yasi"] = kurum_grp["Ort_Hasta_Yasi"].round(1)
kurum_grp = kurum_grp.sort_values("Aktif_Islem", ascending=False)

daily_grp = (
    base_filtered.groupby(["Tarih", "Gün Adı", "Hafta Sonu"])
    .agg(
        Toplam_Kayit=("Erişim Numarası", "count"),
        Aktif_Islem=("Durum", lambda s: (s == "Aktif").sum()),
        Iptal_Sayisi=("Durum", lambda s: (s == "İptal").sum()),
        Aktif_Kurum_Sayisi=("Kurum", "nunique"),
    )
    .reset_index()
    .sort_values("Tarih")
)
daily_grp["Tarih_Str"] = pd.to_datetime(daily_grp["Tarih"]).dt.strftime("%d.%m.%Y")

type_grp = (
    base_filtered.groupby("Kurum Tipi")
    .agg(
        Kurum_Sayisi=("Kurum", "nunique"),
        Toplam_Kayit=("Erişim Numarası", "count"),
        Aktif_Islem=("Durum", lambda s: (s == "Aktif").sum()),
        Iptal_Sayisi=("Durum", lambda s: (s == "İptal").sum()),
    )
    .reset_index()
    .sort_values("Aktif_Islem", ascending=False)
)
type_grp["Iptal_Orani_%"] = (type_grp["Iptal_Sayisi"] / type_grp["Toplam_Kayit"] * 100).round(2)
type_grp["Pay_%"] = (
    type_grp["Aktif_Islem"] / max(type_grp["Aktif_Islem"].sum(), 1) * 100
).round(2)

# Mesai İçi / Mesai Dışı (17:00 Sonrası) Kurum Özeti
shift_kurum_grp = (
    df_filtered.groupby(["Kurum", "Kurum Tipi"])
    .agg(
        Mesai_Ici=("Saat", lambda s: int(((s >= 8) & (s < 17)).sum())),
        Ek_Mesai_17_Sonrasi=("Saat", lambda s: int((s >= 17).sum())),
        Mesai_Oncesi_08=("Saat", lambda s: int((s < 8).sum())),
        Toplam=("Erişim Numarası", "count"),
    )
    .reset_index()
    .sort_values(["Ek_Mesai_17_Sonrasi", "Toplam"], ascending=[False, False])
)
shift_kurum_grp["Ek_Mesai_Orani_%"] = (
    shift_kurum_grp["Ek_Mesai_17_Sonrasi"] / shift_kurum_grp["Toplam"].clip(lower=1) * 100
).round(2)

# --- EXCEL VE PDF İNDİRME BUTONLARI ---
timestamp_str = datetime.now().strftime("%Y%m%d_%H%M")
excel_bytes = build_excel_export(
    pivot_with_totals, kurum_grp, daily_grp, type_grp, shift_kurum_grp
)

date_range_label = f"{start_date.strftime('%d.%m.%Y')} - {end_date.strftime('%d.%m.%Y')}"
pdf_meta = {
    "date_range": date_range_label,
    "status_choice": status_choice,
    "generated_at": datetime.now().strftime("%d.%m.%Y %H:%M"),
    "selected_count": f"{len(df_filtered):,}".replace(",", "."),
    "active_count": f"{total_active:,}".replace(",", "."),
    "cancelled_count": f"{total_cancelled:,}".replace(",", "."),
    "cancel_rate": f"%{cancel_rate:.2f}",
    "kurum_day": f"{unique_kurum_count} Kurum / {unique_day_count} Gün",
    "daily_avg": f"{avg_daily:,.1f}".replace(",", "."),
}
pdf_bytes = build_pdf_export(pivot_with_totals, sorted_dates, kurum_grp, daily_grp, pdf_meta)

dl_col1, dl_col2, _ = st.columns([1.3, 1.3, 3.4])
with dl_col1:
    st.download_button(
        label="Excel Raporu İndir (.xlsx)",
        data=excel_bytes,
        file_name=f"Mamografi_Kurum_Gun_Raporu_{timestamp_str}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )
with dl_col2:
    st.download_button(
        label="PDF Raporu İndir (A4 Yatay .pdf)",
        data=pdf_bytes,
        file_name=f"Mamografi_Kurum_Gun_Raporu_{timestamp_str}.pdf",
        mime="application/pdf",
        use_container_width=True,
    )

# --- KURUMA ÖZEL TEK SAYFALIK KARNE (PDF) ---
with st.expander("Kuruma Özel Tek Sayfalık Karne (PDF) Oluştur", expanded=False):
    sc_col1, sc_col2 = st.columns([2.6, 1.4])
    with sc_col1:
        scorecard_kurum = st.selectbox(
            "Karne Hazırlanacak Kurumu Seçin",
            options=kurum_grp["Kurum"].tolist(),
            key="scorecard_kurum_select",
        )
    with sc_col2:
        st.write("")
        st.write("")
        scorecard_pdf_bytes = build_kurum_scorecard_pdf(
            selected_kurum=scorecard_kurum,
            base_filtered=base_filtered,
            kurum_summary=kurum_grp,
            sorted_dates=sorted_dates,
            date_range_str=date_range_label,
            weekday_day_count=weekday_day_count,
        )
        safe_kurum_slug = re.sub(r"[^A-Za-z0-9ÇĞİÖŞÜçğıöşü_-]+", "_", scorecard_kurum)[:45]
        st.download_button(
            label="Kurum Karnesini İndir (Tek Sayfa PDF)",
            data=scorecard_pdf_bytes,
            file_name=f"Kurum_Karnesi_{safe_kurum_slug}_{timestamp_str}.pdf",
            mime="application/pdf",
            type="primary",
            use_container_width=True,
        )

# --- RAPOR SEKMELERİ ---
tab1, tab2, tab3, tab4, tab5 = st.tabs(
    [
        "Kurum x Gün Matrisi",
        "Kurum Bazlı Rapor",
        "Gün Gün Trend & Dağılım",
        "Kurum Türü & İptal Analizi",
        "Mesai İçi / Dışı Saatlik Dağılım",
    ]
)

with tab1:
    st.subheader("Kurum Bazında Günlük İşlem Sayıları Matrisi")
    col_opt1, col_opt2 = st.columns([1, 3])
    with col_opt1:
        use_heatmap = st.checkbox("Renk Yoğunluğu (Isı Haritası) Göster", value=True)
    with col_opt2:
        kurum_search = st.text_input(
            "Tabloda Kurum Ara", placeholder="Örn: PENDİK, KETEM, DEVLET HASTANESİ..."
        )

    display_pivot = pivot_with_totals.copy()
    if kurum_search.strip():
        mask = display_pivot.index.str.contains(kurum_search.strip(), case=False, na=False)
        mask[-1] = True
        display_pivot = display_pivot[mask]

    mat_excel_bytes = build_matrix_excel_export(display_pivot)
    mat_pdf_bytes = build_matrix_pdf_export(display_pivot, sorted_dates, pdf_meta)

    mat_dl1, mat_dl2, _ = st.columns([1.3, 1.3, 3.4])
    with mat_dl1:
        st.download_button(
            label="Kurum x Gün Matrisi İndir (.xlsx)",
            data=mat_excel_bytes,
            file_name=f"Kurum_Gun_Matrisi_{timestamp_str}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
            key="dl_matrix_xlsx",
        )
    with mat_dl2:
        st.download_button(
            label="Kurum x Gün Matrisi İndir (.pdf)",
            data=mat_pdf_bytes,
            file_name=f"Kurum_Gun_Matrisi_{timestamp_str}.pdf",
            mime="application/pdf",
            use_container_width=True,
            key="dl_matrix_pdf",
        )

    if use_heatmap and len(display_pivot) > 1:
        styled_pivot = (
            display_pivot.style.background_gradient(
                cmap="Blues",
                subset=pd.IndexSlice[display_pivot.index[:-1], sorted_dates],
            )
            .format("{:.0f}", subset=sorted_dates + ["TOPLAM"])
            .format("{:.1f}", subset=["GÜNLÜK ORT."])
        )
        st.dataframe(styled_pivot, use_container_width=True, height=620)
    else:
        st.dataframe(display_pivot, use_container_width=True, height=620)

with tab2:
    st.subheader("Kurum Bazlı Performans ve Hacim Özeti")
    top_n = st.slider(
        "Grafikte Gösterilecek Kurum Sayısı",
        min_value=5,
        max_value=min(50, max(5, len(kurum_grp))),
        value=min(20, len(kurum_grp)),
    )

    fig_kurum = px.bar(
        kurum_grp.head(top_n).sort_values("Aktif_Islem", ascending=True),
        x="Aktif_Islem",
        y="Kurum",
        color="Kurum Tipi",
        orientation="h",
        text="Aktif_Islem",
        title=f"En Yüksek Aktif İşlem Hacmine Sahip İlk {top_n} Kurum",
        labels={"Aktif_Islem": "Aktif İşlem Sayısı", "Kurum": "", "Kurum Tipi": "Kurum Türü"},
    )
    fig_kurum.update_traces(textposition="outside")
    fig_kurum.update_layout(height=max(420, top_n * 28), yaxis=dict(tickfont=dict(size=11)))
    st.plotly_chart(fig_kurum, use_container_width=True)

    st.markdown("#### Tüm Kurumlar Detay Tablosu")
    st.dataframe(
        kurum_grp.rename(
            columns={
                "Kurum Tipi": "Kurum Türü",
                "Toplam_Kayit": "Toplam Kayıt",
                "Aktif_Islem": "Aktif İşlem",
                "Iptal_Sayisi": "İptal Sayısı",
                "Iptal_Orani_%": "İptal Oranı (%)",
                "Calisilan_Gun": "Aktif Gün",
                "Gunluk_Aktif_Ort": "Günlük Ort. Aktif",
                "Ort_Hasta_Yasi": "Ort. Yaş",
                "Pay_%": "Toplam Pay (%)",
            }
        ),
        use_container_width=True,
        hide_index=True,
    )

with tab3:
    st.subheader("Gün Gün İşlem Seyri ve Kurum Karşılaştırması")

    fig_daily = go.Figure()
    fig_daily.add_trace(
        go.Bar(
            x=daily_grp["Tarih_Str"],
            y=daily_grp["Aktif_Islem"],
            name="Aktif İşlem",
            marker_color="#1B365D",
        )
    )
    fig_daily.add_trace(
        go.Bar(
            x=daily_grp["Tarih_Str"],
            y=daily_grp["Iptal_Sayisi"],
            name="İptal Edilen",
            marker_color="#C53030",
        )
    )
    fig_daily.update_layout(
        barmode="stack",
        title="Günlük Aktif ve İptal Edilen İşlem Sayıları",
        xaxis_title="Tarih",
        yaxis_title="İşlem Sayısı",
        hovermode="x unified",
        height=420,
    )
    st.plotly_chart(fig_daily, use_container_width=True)

    st.markdown("#### Seçili Kurumların Günlük Trend Karşılaştırması")
    default_top5 = kurum_grp["Kurum"].head(5).tolist()
    compare_kurums = st.multiselect(
        "Karşılaştırılacak Kurumları Seçin",
        options=kurum_grp["Kurum"].tolist(),
        default=default_top5,
    )
    if compare_kurums:
        comp_df = (
            df_filtered[df_filtered["Kurum"].isin(compare_kurums)]
            .groupby(["Tarih", "Tarih_Str", "Kurum"])
            .size()
            .reset_index(name="İşlem Sayısı")
            .sort_values("Tarih")
        )
        fig_comp = px.line(
            comp_df,
            x="Tarih_Str",
            y="İşlem Sayısı",
            color="Kurum",
            markers=True,
            title="Seçilen Kurumların Günlük İşlem Değişimi",
            labels={"Tarih_Str": "Tarih"},
        )
        fig_comp.update_layout(height=420, hovermode="x unified")
        st.plotly_chart(fig_comp, use_container_width=True)

    col_d1, col_d2 = st.columns(2)
    with col_d1:
        weekday_order = ["Pazartesi", "Salı", "Çarşamba", "Perşembe", "Cuma", "Cumartesi", "Pazar"]
        weekday_df = (
            df_filtered.groupby("Gün Adı")
            .size()
            .reindex(weekday_order, fill_value=0)
            .reset_index(name="Toplam İşlem")
        )
        fig_wd = px.bar(
            weekday_df,
            x="Gün Adı",
            y="Toplam İşlem",
            title="Haftanın Günlerine Göre İşlem Dağılımı",
            text="Toplam İşlem",
        )
        fig_wd.update_traces(textposition="outside")
        st.plotly_chart(fig_wd, use_container_width=True)

    with col_d2:
        st.markdown("#### Günlük Özet Tablosu")
        st.dataframe(
            daily_grp[
                ["Tarih_Str", "Gün Adı", "Aktif_Islem", "Iptal_Sayisi", "Toplam_Kayit", "Aktif_Kurum_Sayisi"]
            ].rename(
                columns={
                    "Tarih_Str": "Tarih",
                    "Aktif_Islem": "Aktif İşlem",
                    "Iptal_Sayisi": "İptal",
                    "Toplam_Kayit": "Toplam",
                    "Aktif_Kurum_Sayisi": "Kurum Sayısı",
                }
            ),
            use_container_width=True,
            hide_index=True,
            height=380,
        )

with tab4:
    st.subheader("Kurum Türü Dağılımı ve İptal Oranı Analizi")
    col_type, col_can = st.columns(2)

    with col_type:
        st.markdown("#### Kurum Türüne Göre İşlem Dağılımı")
        fig_type = px.pie(
            type_grp,
            names="Kurum Tipi",
            values="Aktif_Islem",
            hole=0.42,
            title="Aktif İşlemlerin Kurum Türüne Göre Payı",
        )
        st.plotly_chart(fig_type, use_container_width=True)

        st.dataframe(
            type_grp.rename(
                columns={
                    "Kurum Tipi": "Kurum Türü",
                    "Kurum_Sayisi": "Kurum Sayısı",
                    "Toplam_Kayit": "Toplam",
                    "Aktif_Islem": "Aktif",
                    "Iptal_Sayisi": "İptal",
                    "Iptal_Orani_%": "İptal (%)",
                    "Pay_%": "Pay (%)",
                }
            ),
            use_container_width=True,
            hide_index=True,
        )

    with col_can:
        st.markdown("#### En Yüksek İptal Oranına Sahip Kurumlar (En az 20 kayıt)")
        high_cancel = kurum_grp[kurum_grp["Toplam_Kayit"] >= 20].sort_values(
            "Iptal_Orani_%", ascending=False
        )
        st.dataframe(
            high_cancel[["Kurum", "Toplam_Kayit", "Aktif_Islem", "Iptal_Sayisi", "Iptal_Orani_%"]].rename(
                columns={
                    "Toplam_Kayit": "Toplam",
                    "Aktif_Islem": "Aktif",
                    "Iptal_Sayisi": "İptal",
                    "Iptal_Orani_%": "İptal (%)",
                }
            ),
            use_container_width=True,
            hide_index=True,
            height=520,
        )

with tab5:
    st.subheader("Mesai İçi (08:00–17:00) ve 17:00 Sonrası Ek Mesai Saatlik Dağılımı")

    in_hours_cnt = int(((df_filtered["Saat"] >= 8) & (df_filtered["Saat"] < 17)).sum())
    after_17_cnt = int((df_filtered["Saat"] >= 17).sum())
    before_8_cnt = int((df_filtered["Saat"] < 8).sum())
    total_shift_cnt = len(df_filtered)

    in_hours_pct = (in_hours_cnt / total_shift_cnt * 100) if total_shift_cnt > 0 else 0.0
    after_17_pct = (after_17_cnt / total_shift_cnt * 100) if total_shift_cnt > 0 else 0.0
    after_17_kurum_cnt = int((shift_kurum_grp["Ek_Mesai_17_Sonrasi"] > 0).sum())

    hourly_all = df_filtered.groupby("Saat").size()
    peak_hour = int(hourly_all.idxmax()) if not hourly_all.empty else 9
    peak_hour_cnt = int(hourly_all.max()) if not hourly_all.empty else 0

    sk1, sk2, sk3, sk4 = st.columns(4)
    sk1.metric(
        "Mesai İçi (08:00–17:00)",
        f"{in_hours_cnt:,}".replace(",", "."),
        delta=f"%{in_hours_pct:.2f} pay",
    )
    sk2.metric(
        "17:00 Sonrası (Ek Mesai)",
        f"{after_17_cnt:,}".replace(",", "."),
        delta=f"%{after_17_pct:.2f} pay",
    )
    sk3.metric(
        "17:00 Sonrası Çalışan Kurum",
        f"{after_17_kurum_cnt} Kurum",
    )
    sk4.metric(
        "En Yoğun Saat Dilimi",
        f"{peak_hour:02d}:00–{peak_hour + 1:02d}:00",
        delta=f"{peak_hour_cnt:,} işlem".replace(",", "."),
    )

    hourly_scope = st.selectbox(
        "Saatlik Profil Kapsamı",
        options=["Tüm Seçili Kurumlar (İl Geneli)"] + kurum_grp["Kurum"].tolist(),
        key="hourly_scope_select",
    )

    if hourly_scope == "Tüm Seçili Kurumlar (İl Geneli)":
        scope_df = df_filtered
    else:
        scope_df = df_filtered[df_filtered["Kurum"] == hourly_scope]

    hours_range = list(range(min(8, int(scope_df["Saat"].min())), max(22, int(scope_df["Saat"].max()) + 1)))
    hour_counts = scope_df.groupby("Saat").size().reindex(hours_range, fill_value=0).reset_index()
    hour_counts.columns = ["Saat", "İşlem Sayısı"]
    hour_counts["Saat Dilimi"] = hour_counts["Saat"].apply(lambda h: f"{h:02d}:00")
    hour_counts["Çalışma Dilimi"] = hour_counts["Saat"].apply(classify_shift)

    fig_hourly = px.bar(
        hour_counts,
        x="Saat Dilimi",
        y="İşlem Sayısı",
        color="Çalışma Dilimi",
        text="İşlem Sayısı",
        title=f"Saatlik Mamografi Çekim Yoğunluğu — {hourly_scope}",
        color_discrete_map={
            SHIFT_IN_HOURS: "#1B365D",
            SHIFT_AFTER_17: "#D97706",
            SHIFT_BEFORE_8: "#64748B",
        },
    )
    fig_hourly.update_traces(textposition="outside")
    fig_hourly.update_layout(height=420, xaxis_title="Saat Dilimi", yaxis_title="İşlem Sayısı")
    st.plotly_chart(fig_hourly, use_container_width=True)

    col_s1, col_s2 = st.columns([1.15, 1.35])
    with col_s1:
        after17_only = shift_kurum_grp[shift_kurum_grp["Ek_Mesai_17_Sonrasi"] > 0].head(15)
        if not after17_only.empty:
            fig_after17 = px.bar(
                after17_only.sort_values("Ek_Mesai_17_Sonrasi", ascending=True),
                x="Ek_Mesai_17_Sonrasi",
                y="Kurum",
                orientation="h",
                text="Ek_Mesai_17_Sonrasi",
                title="17:00 Sonrası En Fazla Çekim Yapan Kurumlar",
                labels={"Ek_Mesai_17_Sonrasi": "17:00 Sonrası İşlem", "Kurum": ""},
            )
            fig_after17.update_traces(marker_color="#D97706", textposition="outside")
            fig_after17.update_layout(height=max(380, len(after17_only) * 28), yaxis=dict(tickfont=dict(size=10.5)))
            st.plotly_chart(fig_after17, use_container_width=True)
        else:
            st.info("Seçili filtrelerde 17:00 sonrası kayıt bulunmamaktadır.")

    with col_s2:
        st.markdown("#### Kurum Bazlı Mesai İçi / 17:00 Sonrası Özet Tablosu")
        st.dataframe(
            shift_kurum_grp.rename(
                columns={
                    "Kurum Tipi": "Kurum Türü",
                    "Mesai_Ici": "Mesai İçi (08-17)",
                    "Ek_Mesai_17_Sonrasi": "17:00 Sonrası",
                    "Mesai_Oncesi_08": "08:00 Öncesi",
                    "Toplam": "Toplam",
                    "Ek_Mesai_Orani_%": "17:00+ Payı (%)",
                }
            ),
            use_container_width=True,
            hide_index=True,
            height=420,
        )
