import streamlit as st
import pandas as pd
import io
import os
import re
import glob
import base64
import hashlib
import zipfile
import urllib.request
from PIL import Image, ImageDraw, ImageFont, ImageChops
from xhtml2pdf import pisa
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfbase.pdfmetrics import registerFontFamily
import plotly.express as px
import plotly.graph_objects as go

try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    HAS_MATPLOTLIB = True
except Exception:
    HAS_MATPLOTLIB = False

# Sayfa Yapılandırması
st.set_page_config(page_title="KAN-TAR Analiz Sistemi", layout="wide", page_icon="📊")

# İstanbul'un 39 İlçesi (Sabit ve Eksiksiz Liste)
ISTANBUL_39_ILCELER = [
    "Adalar", "Arnavutköy", "Ataşehir", "Avcılar", "Bağcılar", "Bahçelievler",
    "Bakırköy", "Başakşehir", "Bayrampaşa", "Beşiktaş", "Beykoz", "Beylikdüzü",
    "Beyoğlu", "Büyükçekmece", "Çatalca", "Çekmeköy", "Esenler", "Esenyurt",
    "Eyüpsultan", "Fatih", "Gaziosmanpaşa", "Güngören", "Kadıköy", "Kağıthane",
    "Kartal", "Küçükçekmece", "Maltepe", "Pendik", "Sancaktepe", "Sarıyer",
    "Silivri", "Sultanbeyli", "Sultangazi", "Şile", "Şişli", "Tuzla", "Ümraniye",
    "Üsküdar", "Zeytinburnu"
]

AY_ISIMLERI_TR = {
    1: "Ocak",
    2: "Şubat",
    3: "Mart",
    4: "Nisan",
    5: "Mayıs",
    6: "Haziran",
    7: "Temmuz",
    8: "Ağustos",
    9: "Eylül",
    10: "Ekim",
    11: "Kasım",
    12: "Aralık",
}


def safe_int(val, default=0):
    try:
        if pd.isna(val):
            return default
        if isinstance(val, str):
            val = val.replace(".", "").replace(",", ".")
        return int(round(float(val)))
    except Exception:
        return default


def normalize_tr_text(text):
    """Türkçe karakterleri normalize ederek büyük/küçük harf duyarsız karşılaştırma anahtarı üretir."""
    if text is None or (isinstance(text, float) and pd.isna(text)):
        return ""
    s = str(text)
    tr_map = str.maketrans({
        'İ': 'i', 'I': 'i', 'ı': 'i',
        'Ş': 's', 'ş': 's',
        'Ğ': 'g', 'ğ': 'g',
        'Ü': 'u', 'ü': 'u',
        'Ö': 'o', 'ö': 'o',
        'Ç': 'c', 'ç': 'c',
    })
    s = s.translate(tr_map).lower()
    s = s.replace('\u00a0', ' ').replace('\n', ' ').replace('\r', ' ').replace('\t', ' ')
    s = re.sub(r'[–—−]', '-', s)
    s = re.sub(r'\s+', ' ', s).strip()
    return s


def _canonicalize_ahb_key(text):
    """
    SİNA / KAN-TAR ile ASM eşleştirme tablosundaki Birim Adı yazım farklarını
    (ör. '001 NO'LU AHB', '1 NOLU AHB', 'NO.LU', 'İLÇE - 001 NOLU AHB' vb.)
    ortak bir kanonik anahtara dönüştürür.
    """
    s = normalize_tr_text(text)
    if not s:
        return ""
    s = re.sub(r'\b0+(\d+)\b', r'\1', s)
    s = re.sub(r"\bno\s*['’`\"]?\s*lu\b", "nolu", s)
    s = re.sub(r"\bno\s*\.\s*lu\b", "nolu", s)
    s = re.sub(r'\baile\s+hekimligi\s+birimi\b', 'ahb', s)
    s = re.sub(r'\baile\s+hekimi\b', 'ahb', s)
    s = re.sub(r'\b(\d+)\s*-\s*nolu\b', r'\1 nolu', s)
    s = re.sub(r'[^a-z0-9\s]', ' ', s)
    s = re.sub(r'\s+', ' ', s).strip()
    return s


_ILCE_NORM_LIST = sorted(
    [(d, normalize_tr_text(d)) for d in ISTANBUL_39_ILCELER],
    key=lambda x: len(x[1]),
    reverse=True,
)


def _extract_district_and_ahb_no(text, ilce_hint=None):
    """
    Metinden (ilçe_adı, ahb_numarası) ikilisini çıkarır.
    Örn: 'BAKIRKÖY 012 NOLU AHB' -> ('Bakırköy', 12)
         '012 NO\'LU AHB' + ilce_hint='Bakırköy' -> ('Bakırköy', 12)
    """
    canon = _canonicalize_ahb_key(text)
    if not canon:
        return None

    detected_ilce = None
    if ilce_hint:
        hint_norm = normalize_tr_text(ilce_hint)
        for d_orig, d_norm in _ILCE_NORM_LIST:
            if d_norm == hint_norm or d_norm in hint_norm:
                detected_ilce = d_orig
                break

    if detected_ilce is None:
        for d_orig, d_norm in _ILCE_NORM_LIST:
            if re.match(rf'^{re.escape(d_norm)}(?:\s|$)', canon):
                detected_ilce = d_orig
                break
        if detected_ilce is None:
            for d_orig, d_norm in _ILCE_NORM_LIST:
                if re.search(rf'(?:^|\s){re.escape(d_norm)}(?:\s|$)', canon):
                    detected_ilce = d_orig
                    break

    m = re.search(r'\b(\d{1,3})\s*(?:nolu|no)?\s*ahb\b', canon)
    if not m:
        m = re.search(r'\b(\d{1,3})\b', canon)

    if detected_ilce and m:
        return (detected_ilce, int(m.group(1)))
    return None


def _tr_title_district(val):
    """İlçe adını İstanbul'un 39 ilçe standart yazımına eşler (örn. BAKIRKÖY -> Bakırköy)."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return "Belirtilmemiş"
    raw = str(val).strip()
    if not raw or raw.lower() in ("nan", "none"):
        return "Belirtilmemiş"
    norm = normalize_tr_text(raw)
    if norm in ("eyup", "eyup sultan"):
        return "Eyüpsultan"
    for d_orig, d_norm in _ILCE_NORM_LIST:
        if norm == d_norm:
            return d_orig
    tr_upper_map = {'i': 'İ', 'ı': 'I', 'ş': 'Ş', 'ğ': 'Ğ', 'ü': 'Ü', 'ö': 'Ö', 'ç': 'Ç'}
    words = raw.split()
    out = []
    for w in words:
        first = w[0]
        first_up = tr_upper_map.get(first, first.upper())
        out.append(first_up + w[1:].lower())
    return " ".join(out)


def _format_coverpage_period_label(year, month, fallback=""):
    """(2026, 2) -> 'Şubat 2026' formatında standart dönem etiketi üretir."""
    ay_ad = AY_ISIMLERI_TR.get(int(month))
    if ay_ad and int(year) > 0:
        return f"{ay_ad} {int(year)}"
    if ay_ad:
        return ay_ad
    return fallback


def _extract_coverpage_period(xls):
    """
    KAN-TAR Excel dosyasındaki 'Coverpage' (veya benzeri) sayfasından 'Donem' hücresini okur.
    Örn: Donem -> '2026/2' veya '2026/02' -> (2026, 2, 'Şubat 2026') döndürür.
    Bulunamazsa None döner.
    """
    cover_sheet = next(
        (s for s in xls.sheet_names if normalize_tr_text(s) in ("coverpage", "cover page", "kapak")),
        None,
    )
    if cover_sheet is None:
        return None

    try:
        df_cov = pd.read_excel(xls, sheet_name=cover_sheet, header=None, nrows=40)
    except Exception:
        return None

    n_rows, n_cols = df_cov.shape
    for r in range(n_rows):
        for c in range(n_cols):
            cell_norm = normalize_tr_text(df_cov.iat[r, c])
            if not cell_norm:
                continue

            if cell_norm in ("donem", "donemi", "rapor donemi", "tarama donemi") or (
                cell_norm.startswith("donem") and len(cell_norm) <= 20
            ):
                candidates = []
                for dc in range(1, min(6, n_cols - c)):
                    candidates.append(df_cov.iat[r, c + dc])
                if r + 1 < n_rows:
                    candidates.append(df_cov.iat[r + 1, c])

                for val in candidates:
                    if pd.isna(val):
                        continue
                    s_val = str(val).strip()
                    if not s_val or s_val.lower() in ("nan", "none"):
                        continue

                    m_ym = re.search(r'(20\d{2})\s*[/.\-]\s*(\d{1,2})', s_val)
                    if m_ym:
                        y_v, m_v = int(m_ym.group(1)), int(m_ym.group(2))
                        if 1 <= m_v <= 12:
                            return (y_v, m_v, _format_coverpage_period_label(y_v, m_v, s_val))

                    m_my = re.search(r'(\d{1,2})\s*[/.\-]\s*(20\d{2})', s_val)
                    if m_my:
                        m_v, y_v = int(m_my.group(1)), int(m_my.group(2))
                        if 1 <= m_v <= 12:
                            return (y_v, m_v, _format_coverpage_period_label(y_v, m_v, s_val))

    return None


def build_period_hints_from_df(df):
    """DataFrame içindeki 'Dosya (Ay)' -> (Yıl, Ay) eşleşmelerini çıkarır."""
    hints = {}
    if df is None or df.empty or 'Dosya (Ay)' not in df.columns:
        return hints
    if '_Dönem_Yıl' in df.columns and '_Dönem_Ay' in df.columns:
        sub = df[['Dosya (Ay)', '_Dönem_Yıl', '_Dönem_Ay']].drop_duplicates()
        for _, r in sub.iterrows():
            lbl = str(r['Dosya (Ay)'])
            y_v = safe_int(r['_Dönem_Yıl'], 0)
            m_v = safe_int(r['_Dönem_Ay'], 0)
            if y_v > 0 and 1 <= m_v <= 12:
                hints[lbl] = (y_v, m_v)
    return hints


def _parse_month_components(label, coverpage_period=None):
    """
    Dönem etiketinden (yıl, ay_no, temiz_etiket) çıkarır.
    Öncelik sırası:
    1) Coverpage 'Donem' bilgisi (örn. '2026/2' -> (2026, 2, 'Şubat 2026'))
    2) Etiket içindeki yıl/ay metni veya dosya adı ön eki (örn. '1) Ocak...', '2026-02', 'Şubat 2026')
    """
    if coverpage_period is not None:
        y_c, m_c, lbl_c = coverpage_period
        if 1 <= int(m_c) <= 12:
            return (int(y_c), int(m_c), lbl_c)

    raw = str(label).strip()
    clean = re.sub(r'\.(xlsx|xls)$', '', raw, flags=re.IGNORECASE).strip()

    year = 0
    m_year = re.search(r'(20\d{2})', clean)
    if m_year:
        year = int(m_year.group(1))

    norm = normalize_tr_text(clean)
    ay_anahtarlar = [
        (1, ["ocak", "january", "jan"]),
        (2, ["subat", "february", "feb"]),
        (3, ["mart", "march", "mar"]),
        (4, ["nisan", "april", "apr"]),
        (5, ["mayis", "may"]),
        (6, ["haziran", "june", "jun"]),
        (7, ["temmuz", "july", "jul"]),
        (8, ["agustos", "august", "aug"]),
        (9, ["eylul", "september", "sep"]),
        (10, ["ekim", "october", "oct"]),
        (11, ["kasim", "november", "nov"]),
        (12, ["aralik", "december", "dec"]),
    ]
    month_num = 0
    for m_no, kws in ay_anahtarlar:
        if any(re.search(rf'(?:^|[^a-z]){kw}(?:[^a-z]|$)', norm) for kw in kws):
            month_num = m_no
            break

    if month_num == 0:
        m_prefix = re.match(r'^0?(\d{1,2})\s*[)\-_.\s]', clean)
        if m_prefix:
            cand = int(m_prefix.group(1))
            if 1 <= cand <= 12:
                month_num = cand

    if month_num > 0:
        clean_lbl = _format_coverpage_period_label(year, month_num, clean)
    else:
        clean_lbl = re.sub(r'^\d+\s*[)\-_.\s]+', '', clean).strip() or clean

    return (year, month_num, clean_lbl)


def build_month_order_map(labels, period_hints=None):
    """Dönem etiketlerini Ocak -> Aralık kronolojik sırasına göre sıralama anahtarına eşler."""
    period_hints = period_hints or {}
    parsed = []
    for lbl in dict.fromkeys(labels):
        y, m, clean_lbl = _parse_month_components(lbl, coverpage_period=period_hints.get(lbl))
        parsed.append((lbl, y, m, clean_lbl))

    known_years = sorted({y for _, y, _, _ in parsed if y > 0})
    default_year = known_years[0] if len(known_years) == 1 else 0

    order_map = {}
    for lbl, y, m, clean_lbl in parsed:
        eff_y = y if y > 0 else default_year
        if m > 0:
            order_map[lbl] = (0, eff_y, m, clean_lbl)
        else:
            order_map[lbl] = (1, eff_y, 99, clean_lbl)
    return order_map


def sort_month_labels(labels, period_hints=None):
    order_map = build_month_order_map(labels, period_hints=period_hints)
    return sorted(dict.fromkeys(labels), key=lambda x: order_map.get(x, (9, 9999, 99, str(x))))


def _format_aylar_tek_tek(secilen_aylar, period_hints=None):
    """Seçilen ayları kronolojik sırayla temiz adlarıyla tek tek listeler (örn: Ocak 2026, Şubat 2026)."""
    if not secilen_aylar:
        return "-"
    period_hints = period_hints or {}
    sirali = sort_month_labels(secilen_aylar, period_hints=period_hints)
    temiz_liste = []
    for a in sirali:
        _, _, clean_lbl = _parse_month_components(a, coverpage_period=period_hints.get(a))
        temiz_liste.append(clean_lbl)
    return ", ".join(temiz_liste)


def _sanitize_filename_token(text):
    """Dosya adlarında Türkçe karakter ve boşlukları güvenli ASCII biçime çevirir."""
    tr_map = str.maketrans({
        'İ': 'I', 'I': 'I', 'ı': 'i',
        'Ş': 'S', 'ş': 's',
        'Ğ': 'G', 'ğ': 'g',
        'Ü': 'U', 'ü': 'u',
        'Ö': 'O', 'ö': 'o',
        'Ç': 'C', 'ç': 'c',
    })
    s = str(text).translate(tr_map)
    s = re.sub(r'[^A-Za-z0-9\-]+', '_', s)
    s = re.sub(r'_+', '_', s).strip('_')
    return s


def _build_kapsam_filename_suffix(secilen_aylar, period_hints=None):
    """Seçilen aylardan rapor dosya adına eklenecek kısa ve temiz dönem eki üretir."""
    if not secilen_aylar:
        return ""
    period_hints = period_hints or {}
    sirali = sort_month_labels(secilen_aylar, period_hints=period_hints)
    parcalar = []
    for a in sirali:
        _, _, clean_lbl = _parse_month_components(a, coverpage_period=period_hints.get(a))
        tok = _sanitize_filename_token(clean_lbl)
        if tok:
            parcalar.append(tok)
    if not parcalar:
        return ""
    if len(parcalar) <= 4:
        return "_".join(parcalar)
    return f"{parcalar[0]}_{parcalar[-1]}_{len(parcalar)}Ay"


def style_gradient_safe(styler, subset_col, cmap_type="Blues"):
    """
    Streamlit Cloud'da matplotlib eksik veya sorunlu olsa bile Styler tablosuna
    hücre arka plan renk gradyanı uygulayan güvenli yardımcı fonksiyon.
    """
    if HAS_MATPLOTLIB:
        try:
            return styler.background_gradient(subset=[subset_col], cmap=cmap_type)
        except Exception:
            pass

    palettes = {
        "Blues": ((247, 251, 255), (8, 81, 156)),
        "Purples": ((252, 251, 253), (84, 39, 143)),
        "Greens": ((247, 252, 245), (0, 109, 44)),
    }
    c_min, c_max = palettes.get(cmap_type, palettes["Blues"])

    def _color_val(val):
        try:
            v = float(val)
            if pd.isna(v):
                return ""
            ratio = max(0.0, min(1.0, v / 100.0))
            r = int(round(c_min[0] + (c_max[0] - c_min[0]) * ratio))
            g = int(round(c_min[1] + (c_max[1] - c_min[1]) * ratio))
            b = int(round(c_min[2] + (c_max[2] - c_min[2]) * ratio))
            fg = "#ffffff" if ratio > 0.58 else "#111111"
            return f"background-color: rgb({r}, {g}, {b}); color: {fg};"
        except Exception:
            return ""

    return styler.map(_color_val, subset=[subset_col])


# --- TÜRKÇE FONT AYARLARI (PDF VE GRAFİKLER İÇİN) ---
def _is_valid_ttf(path):
    return os.path.exists(path) and os.path.getsize(path) > 10000


def _download_font(url, dest_path):
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=15) as resp:
            data = resp.read()
        if len(data) > 10000:
            with open(dest_path, "wb") as f:
                f.write(data)
            return True
    except Exception:
        pass
    return False


@st.cache_resource
def get_turkish_font_paths():
    """Türkçe karakterleri eksiksiz destekleyen DejaVuSans font yollarını döndürür."""
    font_dir = "/tmp/kantar_fonts"
    os.makedirs(font_dir, exist_ok=True)
    reg_target = os.path.join(font_dir, "DejaVuSans.ttf")
    bold_target = os.path.join(font_dir, "DejaVuSans-Bold.ttf")

    system_reg_candidates = [
        reg_target,
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/dejavu/DejaVuSans.ttf",
        "DejaVuSans.ttf",
    ]
    system_bold_candidates = [
        bold_target,
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf",
        "DejaVuSans-Bold.ttf",
    ]

    reg_path = next((p for p in system_reg_candidates if _is_valid_ttf(p)), None)
    bold_path = next((p for p in system_bold_candidates if _is_valid_ttf(p)), None)

    if not reg_path:
        urls_reg = [
            "https://github.com/dejavu-fonts/dejavu-fonts/raw/version_2_37/ttf/DejaVuSans.ttf",
            "https://raw.githubusercontent.com/prawnpdf/prawn/master/data/fonts/DejaVuSans.ttf",
        ]
        for u in urls_reg:
            if _download_font(u, reg_target):
                reg_path = reg_target
                break

    if not bold_path:
        urls_bold = [
            "https://github.com/dejavu-fonts/dejavu-fonts/raw/version_2_37/ttf/DejaVuSans-Bold.ttf",
            "https://raw.githubusercontent.com/prawnpdf/prawn/master/data/fonts/DejaVuSans-Bold.ttf",
        ]
        for u in urls_bold:
            if _download_font(u, bold_target):
                bold_path = bold_target
                break

    return reg_path, bold_path


@st.cache_resource
def setup_fonts():
    reg_path, bold_path = get_turkish_font_paths()
    if reg_path and _is_valid_ttf(reg_path):
        try:
            pdfmetrics.registerFont(TTFont("DejaVuSans", reg_path))
            if bold_path and _is_valid_ttf(bold_path):
                pdfmetrics.registerFont(TTFont("DejaVuSans-Bold", bold_path))
                registerFontFamily(
                    "DejaVuSans",
                    normal="DejaVuSans",
                    bold="DejaVuSans-Bold",
                    italic="DejaVuSans",
                    boldItalic="DejaVuSans-Bold",
                )
            else:
                registerFontFamily(
                    "DejaVuSans",
                    normal="DejaVuSans",
                    bold="DejaVuSans",
                    italic="DejaVuSans",
                    boldItalic="DejaVuSans",
                )
            return "DejaVuSans"
        except Exception:
            pass
    return "Helvetica"


PDF_FONT = setup_fonts()


# --- KURUMSAL ANTET (ust_bilgi.png) VE KAN-TAR LOGOSU (logo.png) YÜKLEYİCİ ---
def _trim_vertical_whitespace(img_rgba, pad=8):
    """Üst ve alt kenarlardaki boş (beyaz/şeffaf) alanı otomatik kırpar."""
    try:
        w, h = img_rgba.size
        if w < 10 or h < 10:
            return img_rgba
        white_bg = Image.new("RGBA", (w, h), (255, 255, 255, 255))
        composited = Image.alpha_composite(white_bg, img_rgba).convert("RGB")
        diff = ImageChops.difference(composited, Image.new("RGB", (w, h), (255, 255, 255)))
        bbox = diff.getbbox()
        if not bbox:
            return img_rgba
        top = max(0, bbox[1] - pad)
        bottom = min(h, bbox[3] + pad)
        if bottom - top < 12:
            return img_rgba
        return img_rgba.crop((0, top, w, bottom))
    except Exception:
        return img_rgba


def _image_bytes_to_png_base64(raw_bytes, auto_crop_vertical=False):
    """Görsel baytlarını Pillow ile temiz RGBA PNG formatına dönüştürüp base64 string döndürür."""
    try:
        img = Image.open(io.BytesIO(raw_bytes)).convert("RGBA")
        if auto_crop_vertical:
            img = _trim_vertical_whitespace(img, pad=6)
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        return base64.b64encode(buf.getvalue()).decode("ascii")
    except Exception:
        try:
            return base64.b64encode(raw_bytes).decode("ascii")
        except Exception:
            return None


@st.cache_data(show_spinner=False)
def _load_local_image_base64(path, mtime, auto_crop_vertical=False):
    try:
        with open(path, "rb") as f:
            return _image_bytes_to_png_base64(f.read(), auto_crop_vertical=auto_crop_vertical)
    except Exception:
        return None


def get_ust_bilgi_base64(uploaded_ust_bilgi=None):
    """GitHub deposundaki veya yan menüden yüklenen ust_bilgi.png antet görselini base64 olarak döndürür."""
    if uploaded_ust_bilgi is not None:
        try:
            return _image_bytes_to_png_base64(uploaded_ust_bilgi.getvalue(), auto_crop_vertical=True)
        except Exception:
            pass

    base_dir = os.path.dirname(os.path.abspath(__file__)) if "__file__" in globals() else os.getcwd()
    candidates = [
        os.path.join(base_dir, "ust_bilgi.png"),
        "ust_bilgi.png",
        os.path.join(base_dir, "ust_bilgi.PNG"),
        "ust_bilgi.PNG",
        os.path.join(base_dir, "ust_bilgi.jpg"),
        "ust_bilgi.jpg",
        os.path.join(base_dir, "ust_bilgi.jpeg"),
        "ust_bilgi.jpeg",
    ]
    for path in candidates:
        if os.path.exists(path):
            b64 = _load_local_image_base64(path, os.path.getmtime(path), auto_crop_vertical=True)
            if b64:
                return b64
    return None


def get_kantar_logo_base64(uploaded_logo=None):
    """GitHub deposundaki logo.png (KAN-TAR logosu) görselini base64 olarak döndürür."""
    if uploaded_logo is not None:
        try:
            return _image_bytes_to_png_base64(uploaded_logo.getvalue(), auto_crop_vertical=False)
        except Exception:
            pass

    base_dir = os.path.dirname(os.path.abspath(__file__)) if "__file__" in globals() else os.getcwd()
    candidates = [
        os.path.join(base_dir, "logo.png"),
        "logo.png",
        os.path.join(base_dir, "logo.PNG"),
        "logo.PNG",
        os.path.join(base_dir, "logo.jpg"),
        "logo.jpg",
        os.path.join(base_dir, "logo.jpeg"),
        "logo.jpeg",
    ]
    for path in candidates:
        if os.path.exists(path):
            b64 = _load_local_image_base64(path, os.path.getmtime(path), auto_crop_vertical=False)
            if b64:
                return b64
    return None


def _build_bilgi_notu_header_html(
    ust_bilgi_b64,
    kantar_logo_b64,
    konu_metni,
    tarih_metni,
    hazirlayan_birim,
    sunulacak_makam,
    kapsam_aylar_metni,
    kapsam_etiket="Kapsam Dönemleri",
    ek_sag_satir="",
    compact=False,
):
    """
    PDF üst başlığını standart Resmi Bilgi Notu formatında oluşturur:
    1) En üstte tam genişlikte kurumsal ust_bilgi.png anteti
    2) Altında 2 sütunlu Resmi Bilgi Notu künye bandı (sol: KONU / HAZIRLAYAN BİRİM / SUNULACAK MAKAM / KAPSAM, sağ: TARİH / KAN-TAR logosu)
    """
    pad_box = "5px 8px" if compact else "7px 10px"
    font_sz = "8.2px" if compact else "9px"
    title_sz = "11.5px" if compact else "13px"
    logo_h = "32px" if compact else "40px"
    mb_banner = "4px" if compact else "6px"
    mb_kunye = "7px" if compact else "10px"

    if ust_bilgi_b64:
        antet_html = f"""
        <div style="text-align: center; margin-bottom: {mb_banner}; line-height: 0;">
            <img src="data:image/png;base64,{ust_bilgi_b64}" style="width: 100%; height: auto; display: block;" />
        </div>
        """
    else:
        antet_html = f"""
        <div style="text-align: center; border-bottom: 2px solid #0b3c5d; padding-bottom: 5px; margin-bottom: {mb_banner};">
            <div style="font-size: 11px; font-weight: bold; color: #0b3c5d;">T.C. İSTANBUL VALİLİĞİ — İL SAĞLIK MÜDÜRLÜĞÜ</div>
            <div style="font-size: 9px; color: #34495e;">Halk Sağlığı Hizmetleri Başkanlığı</div>
        </div>
        """

    logo_html = (
        f'<img src="data:image/png;base64,{kantar_logo_b64}" style="height: {logo_h}; width: auto; max-width: 165px; display: inline-block;" />'
        if kantar_logo_b64
        else '<span style="font-size: 12px; font-weight: bold; color: #0b3c5d;">KAN-TAR ANALİZ SİSTEMİ</span>'
    )

    return f"""
    {antet_html}
    <table style="width: 100%; border-collapse: collapse; margin-bottom: {mb_kunye}; background-color: #f8fafc; border: 1.2px solid #0b3c5d; border-left: 4px solid #0b3c5d;">
        <tr>
            <td style="width: 72%; padding: {pad_box}; border: none; border-right: 1px solid #d5dfe8; text-align: left; vertical-align: middle; font-size: {font_sz}; color: #1f2d3d; line-height: 1.38;">
                <div style="font-size: {title_sz}; font-weight: bold; color: #0b3c5d; letter-spacing: 0.4px; margin-bottom: 3px;">BİLGİ NOTU</div>
                <div><b>KONU:</b> {konu_metni}</div>
                <div><b>HAZIRLAYAN BİRİM:</b> {hazirlayan_birim}</div>
                <div><b>SUNULACAK MAKAM:</b> {sunulacak_makam}</div>
                <div><b>{kapsam_etiket.upper()}:</b> {kapsam_aylar_metni}</div>
            </td>
            <td style="width: 28%; padding: {pad_box}; border: none; text-align: right; vertical-align: middle; font-size: {font_sz}; color: #1f2d3d; line-height: 1.38;">
                <div style="margin-bottom: 4px;">{logo_html}</div>
                <div><b>TARİH:</b> {tarih_metni}</div>
                {ek_sag_satir}
            </td>
        </tr>
    </table>
    """


# --- İLÇE-ASM-AHB EŞLEŞTİRME LİSTESİ YÜKLEYİCİ ---
def _mapping_file_priority(path):
    """GitHub deposundaki ilce_asm_ahb dosyaları arasında en güncel olanı önceliklendirir."""
    base = os.path.basename(path)
    norm = normalize_tr_text(base)
    score = 0
    if "ilce_asm_ahb" in norm or "ilce asm ahb" in norm:
        score += 100
    m = re.search(r'\((\d+)\)', base)
    if m:
        score += int(m.group(1))
    elif "yeni" in norm or "guncel" in norm or "son" in norm:
        score += 10
    try:
        mtime = os.path.getmtime(path)
    except Exception:
        mtime = 0
    return (score, mtime)


def _parse_mapping_excel_source(source):
    """
    ilce_asm_ahb Excel kaynağından AHB -> ASM ve AHB -> İlçe eşleştirme sözlüklerini üretir.
    Hem tam metin hem de normalize/kanonik anahtarlar + (İlçe, AHB No) birleşik anahtarı oluşturur.
    """
    xls = pd.ExcelFile(source)
    best_sheet = None
    best_header_idx = 0
    best_score = -1

    for sheet in xls.sheet_names:
        df_probe = pd.read_excel(xls, sheet_name=sheet, header=None, nrows=15)
        for i, row in df_probe.iterrows():
            cells = [normalize_tr_text(v) for v in row.tolist() if pd.notna(v) and str(v).strip() != ""]
            if not cells:
                continue
            score = 0
            if any(c in ("birim adi", "ahb adi", "ahb", "birim") or "birim adi" in c or "ahb adi" in c for c in cells):
                score += 4
            if any("asm" in c or "aile sagligi" in c for c in cells):
                score += 3
            if any("ilce" in c for c in cells):
                score += 2
            if score > best_score:
                best_score = score
                best_sheet = sheet
                best_header_idx = i

    if best_sheet is None or best_score < 4:
        best_sheet = xls.sheet_names[0]
        best_header_idx = 0

    df_map = pd.read_excel(xls, sheet_name=best_sheet, header=best_header_idx)
    df_map.columns = [str(c).strip() for c in df_map.columns]

    birim_col = next(
        (c for c in df_map.columns if normalize_tr_text(c) in ("birim adi", "ahb adi", "ahb", "birim")),
        next((c for c in df_map.columns if ("birim" in normalize_tr_text(c) or "ahb" in normalize_tr_text(c)) and "id" not in normalize_tr_text(c) and "kodu" not in normalize_tr_text(c)), None),
    )
    asm_col = next(
        (c for c in df_map.columns if normalize_tr_text(c) in ("asm adi", "asm", "aile sagligi merkezi", "aile sagligi merkezi adi")),
        next((c for c in df_map.columns if ("asm" in normalize_tr_text(c) or "aile sagligi" in normalize_tr_text(c)) and "id" not in normalize_tr_text(c) and "kodu" not in normalize_tr_text(c)), None),
    )
    ilce_col = next(
        (c for c in df_map.columns if normalize_tr_text(c) in ("ilce", "ilce adi")),
        next((c for c in df_map.columns if "ilce" in normalize_tr_text(c)), None),
    )

    if birim_col is None or asm_col is None:
        return {}, {}

    asm_dict = {}
    ilce_dict = {}
    for _, row in df_map.iterrows():
        raw_birim = str(row[birim_col]).strip() if pd.notna(row[birim_col]) else ""
        if not raw_birim or raw_birim.lower() in ("nan", "none"):
            continue

        raw_asm = str(row[asm_col]).strip() if pd.notna(row[asm_col]) else ""
        raw_ilce = _tr_title_district(row[ilce_col]) if (ilce_col and pd.notna(row[ilce_col])) else None

        norm_key = normalize_tr_text(raw_birim)
        canon_key = _canonicalize_ahb_key(raw_birim)
        dist_no_key = _extract_district_and_ahb_no(raw_birim, ilce_hint=raw_ilce)

        if raw_asm and raw_asm.lower() not in ("nan", "none"):
            asm_dict[raw_birim] = raw_asm
            if norm_key:
                asm_dict[f"__norm__{norm_key}"] = raw_asm
            if canon_key:
                asm_dict[f"__canon__{canon_key}"] = raw_asm
            if dist_no_key:
                asm_dict[f"__distno__{dist_no_key[0]}|{dist_no_key[1]}"] = raw_asm

        if raw_ilce and raw_ilce != "Belirtilmemiş":
            ilce_dict[raw_birim] = raw_ilce
            if norm_key:
                ilce_dict[f"__norm__{norm_key}"] = raw_ilce
            if canon_key:
                ilce_dict[f"__canon__{canon_key}"] = raw_ilce
            if dist_no_key:
                ilce_dict[f"__distno__{dist_no_key[0]}|{dist_no_key[1]}"] = raw_ilce

    return asm_dict, ilce_dict


@st.cache_data(show_spinner=False)
def load_asm_mapping_from_disk(candidate_signature):
    """GitHub deposundaki ilce_asm_ahb Excel dosyasını önbellekli olarak okur."""
    for path, _ in candidate_signature:
        if os.path.exists(path):
            asm_d, ilce_d = _parse_mapping_excel_source(path)
            if asm_d:
                return asm_d, ilce_d, os.path.basename(path)
    return {}, {}, None


@st.cache_data(show_spinner=False)
def load_asm_mapping_from_bytes(raw_bytes, file_name):
    """Yan menüden yüklenen özel eşleştirme dosyasını okur."""
    asm_d, ilce_d = _parse_mapping_excel_source(io.BytesIO(raw_bytes))
    return asm_d, ilce_d, file_name


def get_active_asm_mapping(uploaded_mapping=None):
    """
    Öncelik sırası:
    1) Kullanıcı yan menüden özel ilce_asm_ahb dosyası yüklediyse o dosya
    2) GitHub deposundaki en güncel ilce_asm_ahb*.xlsx / *.xls dosyası
    """
    if uploaded_mapping is not None:
        asm_d, ilce_d, name = load_asm_mapping_from_bytes(uploaded_mapping.getvalue(), uploaded_mapping.name)
        if asm_d:
            return asm_d, ilce_d, name

    base_dir = os.path.dirname(os.path.abspath(__file__)) if "__file__" in globals() else os.getcwd()
    search_dirs = list(dict.fromkeys([base_dir, os.getcwd()]))
    found_files = []
    for d in search_dirs:
        for pat in ("*ilce_asm_ahb*.xlsx", "*ilce_asm_ahb*.xls", "*ILCE_ASM_AHB*.xlsx", "*ILCE_ASM_AHB*.xls"):
            found_files.extend(glob.glob(os.path.join(d, pat)))

    unique_files = list(dict.fromkeys(os.path.abspath(p) for p in found_files if os.path.isfile(p)))
    unique_files.sort(key=_mapping_file_priority, reverse=True)

    if unique_files:
        sig = tuple((p, os.path.getmtime(p)) for p in unique_files)
        asm_d, ilce_d, name = load_asm_mapping_from_disk(sig)
        if asm_d:
            return asm_d, ilce_d, name

    return {}, {}, None


# --- 1. BASAMAK MAMOGRAFİ (HAM VERİ VEYA İLÇE ÖZETİ) YÜKLEYİCİ ---
_KURUM_TO_ILCE_SPECIAL = {
    "sultangazi haseki": "Sultangazi",
    "istinye": "Sarıyer",
    "suleymaniye": "Fatih",
    "samatya": "Fatih",
    "haseki": "Fatih",
    "istanbul egitim ve arastirma": "Fatih",
    "haydarpasa": "Üsküdar",
    "siyami ersek": "Üsküdar",
    "zeynep kamil": "Üsküdar",
    "goztepe": "Kadıköy",
    "suleyman yalcin": "Kadıköy",
    "erenkoy": "Kadıköy",
    "kanuni sultan suleyman": "Küçükçekmece",
    "mehmet akif ersoy": "Küçükçekmece",
    "sadi konuk": "Bakırköy",
    "mazhar osman": "Bakırköy",
    "lepra": "Bakırköy",
    "yedikule": "Zeytinburnu",
    "bagcilar egitim": "Bağcılar",
    "umraniye egitim": "Ümraniye",
    "lutfi kirdar": "Kartal",
    "kosuyolu": "Kartal",
    "marmara universitesi pendik": "Pendik",
    "ilhan varank": "Sancaktepe",
    "cam ve sakura": "Başakşehir",
    "basaksehir cam": "Başakşehir",
    "metin sabanci": "Üsküdar",
    "baltalimani": "Sarıyer",
    "hamidiye sisli etfal": "Sarıyer",
    "sisli hamidiye etfal": "Sarıyer",
    "seyran": "Kağıthane",
    "fatih sultan mehmet": "Ataşehir",
    "sureyyapasa": "Maltepe",
    "yakacik": "Kartal",
    "tuzla devlet": "Tuzla",
    "arnavutkoy devlet": "Arnavutköy",
    "catalca ilyas cokay": "Çatalca",
    "silivri devlet": "Silivri",
    "buyukcekmece mimar sinan": "Büyükçekmece",
    "esenyurt necmi kadioglu": "Esenyurt",
    "beylikduzu devlet": "Beylikdüzü",
    "avcilar murat koluk": "Avcılar",
    "bahcelievler devlet": "Bahçelievler",
    "esenler kadin dogum": "Esenler",
    "bayrampasa devlet": "Bayrampaşa",
    "gaziosmanpasa egitim": "Gaziosmanpaşa",
    "eyupsultan devlet": "Eyüpsultan",
    "beykoz devlet": "Beykoz",
    "sile devlet": "Şile",
    "sultanbeyli devlet": "Sultanbeyli",
    "maltepe devlet": "Maltepe",
    "taksim egitim": "Beyoğlu",
    "cemil tascioglu": "Şişli",
    "okmeydani": "Şişli",
}


def _resolve_mamografi_kurum_ilce(kurum_val):
    """
    1. Basamak Mamografi ham verisindeki 'Kurum' adından İstanbul'un 39 ilçesinden
    hangisine ait olduğunu tespit eder. Mobil KETEM / İl Geneli kayıtları None döner.
    """
    norm = normalize_tr_text(kurum_val)
    if not norm or norm in ("nan", "none"):
        return None
    if "mobil ketem" in norm or "il geneli" in norm or "belirtilmemis" in norm:
        return None

    for kw, ilce_name in _KURUM_TO_ILCE_SPECIAL.items():
        if kw in norm:
            return ilce_name

    cleaned = re.sub(r'^(?:t\.?c\.?\s*saglik\s*bakanligi\s*)?(?:istanbul\s*)?', '', norm)
    for d_orig, d_norm in _ILCE_NORM_LIST:
        if re.search(rf'(?:^|[^a-z]){re.escape(d_norm)}(?:[^a-z]|$)', cleaned) or d_norm in cleaned:
            return d_orig
    if "eyup" in cleaned:
        return "Eyüpsultan"
    return None


def _parse_mamografi_date_series(series):
    """
    Ham verideki çekim/kayıt tarihi sütununu güvenli biçimde pandas datetime serisine çevirir.
    """
    if pd.api.types.is_datetime64_any_dtype(series):
        return pd.to_datetime(series, errors="coerce")
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_datetime(series, unit="D", origin="1899-12-30", errors="coerce")

    s_str = series.astype(str).str.strip()
    sample = s_str[s_str.ne("") & s_str.ne("nan") & s_str.ne("None") & s_str.ne("NaT")].head(20)
    use_dayfirst = any(bool(re.match(r'^\d{1,2}[./-]\d{1,2}[./-]\d{2,4}', x)) for x in sample)
    parsed = pd.to_datetime(series, dayfirst=use_dayfirst, errors="coerce")
    if parsed.isna().any():
        fallback = pd.to_datetime(series, dayfirst=not use_dayfirst, errors="coerce")
        parsed = parsed.fillna(fallback)
    return parsed


@st.cache_data(show_spinner=False)
def load_birinci_basamak_mamografi(files):
    """
    1. Basamak Mamografi ham veri (AccessionList) veya ilçe özeti Excel dosyalarından
    ilçe bazlı aktif çekim sayılarını ve çekim tarihlerinden kapsadığı ay/ayları çıkarır.
    Listede hiç adı geçmeyen İstanbul ilçelerinin çekim sayısını otomatik olarak 0 kabul eder.
    """
    if not files:
        return None

    file_list = files if isinstance(files, (list, tuple)) else [files]
    norm_to_canonical = {normalize_tr_text(d): d for d in ISTANBUL_39_ILCELER}
    norm_to_canonical["eyup"] = "Eyüpsultan"

    total_counts = {d: 0 for d in ISTANBUL_39_ILCELER}
    monthly_counts = {}
    detected_periods_set = set()
    is_raw_any = False
    toplam_kayit = 0
    aktif_islem = 0
    iptal_sayisi = 0
    mobil_veya_belirtilmemis = 0
    eslesmeyen_kurumlar = set()

    for f in file_list:
        xls = pd.ExcelFile(f)
        sheet = 'Ilce_Bazli_Ozet' if 'Ilce_Bazli_Ozet' in xls.sheet_names else xls.sheet_names[0]
        df_probe = pd.read_excel(xls, sheet_name=sheet, header=None, nrows=15)

        header_idx = 0
        best_score = -1
        detected_mode = None  # "raw" veya "summary"

        for i, row in df_probe.iterrows():
            cells = [normalize_tr_text(v) for v in row.tolist() if pd.notna(v) and str(v).strip() != ""]
            if len(cells) < 2:
                continue

            # Ham veri tespiti (Kurum + Kayıt/Çekim Tarihi + Erişim Numarası / İptal Tarihi)
            has_kurum = any(c in ("kurum", "kurum adi", "birim", "birim adi") or "kurum" in c for c in cells)
            has_tarih = any(any(k in c for k in ("kayit tarihi", "cekim tarihi", "islem tarihi", "tarih")) for c in cells)
            has_raw_hint = any(any(k in c for k in ("erisim", "hasta", "iptal tarihi", "doktor", "accession")) for c in cells)

            raw_score = (3 if has_kurum else 0) + (3 if has_tarih else 0) + (2 if has_raw_hint else 0)

            # Özet tablo tespiti (İlçe + Aktif İşlem)
            sum_score = 0
            if any(c in ("ilce", "ilce adi") or ("ilce" in c and "kurum" not in c) for c in cells):
                sum_score += 2
            if any("aktif" in c for c in cells):
                sum_score += 3
            if any(k in c for c in cells for k in ("toplam kayit", "kurum sayisi", "iptal sayisi", "gecerli istem")):
                sum_score += 2

            if raw_score >= 6 and raw_score >= sum_score and raw_score > best_score:
                best_score = raw_score
                header_idx = i
                detected_mode = "raw"
            elif sum_score >= 4 and sum_score > best_score:
                best_score = sum_score
                header_idx = i
                detected_mode = "summary"

        # Hasta adı / erişim numarası gibi hassas sütunları bellek güvenliği ve hız için okuma sırasında dışarıda bırak
        df_mamo = pd.read_excel(
            xls,
            sheet_name=sheet,
            header=header_idx,
            usecols=lambda c: not any(
                k in normalize_tr_text(c)
                for k in ("hasta adi", "hasta soyadi", "ad soyad", "tc kimlik", "erisim numarasi", "accession")
            ),
        )
        df_mamo.columns = [str(c).strip() for c in df_mamo.columns]

        if detected_mode == "raw" or (
            detected_mode is None
            and any("kurum" in normalize_tr_text(c) for c in df_mamo.columns)
            and any("tarih" in normalize_tr_text(c) for c in df_mamo.columns)
        ):
            is_raw_any = True
            kurum_col = next(
                (c for c in df_mamo.columns if normalize_tr_text(c) in ("kurum", "kurum adi")),
                next((c for c in df_mamo.columns if "kurum" in normalize_tr_text(c)), None),
            )
            tarih_col = next(
                (c for c in df_mamo.columns if any(k in normalize_tr_text(c) for k in ("cekim tarihi", "kayit tarihi", "islem tarihi"))),
                next((c for c in df_mamo.columns if "tarih" in normalize_tr_text(c) and "iptal" not in normalize_tr_text(c)), None),
            )
            iptal_col = next(
                (c for c in df_mamo.columns if "iptal" in normalize_tr_text(c)),
                None,
            )

            if kurum_col is None:
                raise ValueError(f"'{f.name}' ham veri dosyasında 'Kurum' sütunu bulunamadı.")

            # Boş satırları temizle
            valid_mask = df_mamo[kurum_col].notna() & df_mamo[kurum_col].astype(str).str.strip().ne("")
            df_valid = df_mamo[valid_mask].copy()

            toplam_kayit += len(df_valid)

            if iptal_col is not None:
                iptal_series = df_valid[iptal_col]
                is_cancelled = iptal_series.notna() & ~iptal_series.astype(str).str.strip().str.lower().isin(
                    ("", "nan", "none", "nat", "-", "0", "hayır", "hayir", "aktif")
                )
            else:
                is_cancelled = pd.Series(False, index=df_valid.index)

            n_iptal = int(is_cancelled.sum())
            iptal_sayisi += n_iptal
            df_active = df_valid[~is_cancelled].copy()
            aktif_islem += len(df_active)

            # Çekim / Kayıt tarihlerinden ay ve yıl tespiti (tüm geçerli satırlardan dönem kapsamını bul)
            all_dates = _parse_mamografi_date_series(df_valid[tarih_col]) if tarih_col is not None else pd.Series(pd.NaT, index=df_valid.index)
            valid_all_dates = all_dates.dropna()
            for y_val, m_val in zip(valid_all_dates.dt.year.astype(int), valid_all_dates.dt.month.astype(int)):
                if 1 <= m_val <= 12:
                    detected_periods_set.add((y_val, m_val))

            active_dates = _parse_mamografi_date_series(df_active[tarih_col]) if tarih_col is not None else pd.Series(pd.NaT, index=df_active.index)

            unique_kurumlar = df_active[kurum_col].dropna().unique().tolist()
            kurum_ilce_cache = {}
            for k_val in unique_kurumlar:
                resolved = _resolve_mamografi_kurum_ilce(k_val)
                kurum_ilce_cache[k_val] = resolved
                if resolved is None:
                    k_norm = normalize_tr_text(k_val)
                    if "mobil ketem" not in k_norm and "il geneli" not in k_norm and "belirtilmemis" not in k_norm:
                        eslesmeyen_kurumlar.add(str(k_val).strip())

            df_active["_ilce"] = df_active[kurum_col].map(kurum_ilce_cache)
            df_active["_year"] = active_dates.dt.year
            df_active["_month"] = active_dates.dt.month

            mobil_veya_belirtilmemis += int(df_active["_ilce"].isna().sum())

            # İlçe bazlı toplam aktif çekim sayıları
            ilce_grp = df_active.dropna(subset=["_ilce"]).groupby("_ilce").size()
            for ilce_name, cnt in ilce_grp.items():
                total_counts[ilce_name] += int(cnt)

            # Ay-Yıl bazlı ilçe aktif çekim sayıları
            df_active_dated = df_active.dropna(subset=["_ilce", "_year", "_month"])
            if not df_active_dated.empty:
                ym_grp = df_active_dated.groupby(["_year", "_month", "_ilce"]).size()
                for (y_val, m_val, ilce_name), cnt in ym_grp.items():
                    ym_key = (int(y_val), int(m_val))
                    detected_periods_set.add(ym_key)
                    if ym_key not in monthly_counts:
                        monthly_counts[ym_key] = {d: 0 for d in ISTANBUL_39_ILCELER}
                    monthly_counts[ym_key][ilce_name] += int(cnt)
        else:
            # Geriye dönük uyumluluk: İlçe Bazlı Özet Excel
            ilce_col = next((c for c in df_mamo.columns if "ilce" in normalize_tr_text(c)), None)
            aktif_col = next(
                (c for c in df_mamo.columns if "aktif" in normalize_tr_text(c) and "ort" not in normalize_tr_text(c)),
                None,
            )
            if aktif_col is None:
                aktif_col = next(
                    (c for c in df_mamo.columns if any(k in normalize_tr_text(c) for k in ("islem", "gecerli", "sayi", "cekim"))),
                    None,
                )

            if ilce_col is None or aktif_col is None:
                raise ValueError(
                    f"'{f.name}' dosyasında ham veri ('Kurum', 'Kayıt Tarihi') veya özet ('İlçe', 'Aktif İşlem') sütunları bulunamadı."
                )

            # Özet dosyasının üst satırlarından tarih aralığı yakalamaya çalış
            summary_ym = None
            for _, prow in df_probe.head(4).iterrows():
                for cell_val in prow.tolist():
                    if pd.notna(cell_val):
                        m_rng = re.search(r'(\d{2})\.(\d{2})\.(20\d{2})', str(cell_val))
                        if m_rng:
                            m_v, y_v = int(m_rng.group(2)), int(m_rng.group(3))
                            if 1 <= m_v <= 12:
                                summary_ym = (y_v, m_v)
                                detected_periods_set.add(summary_ym)
                                break
                if summary_ym:
                    break

            for _, row in df_mamo.iterrows():
                raw_ilce = normalize_tr_text(row[ilce_col])
                if (
                    not raw_ilce
                    or raw_ilce in ("nan", "none")
                    or "toplam" in raw_ilce
                    or "belirtilmemis" in raw_ilce
                ):
                    continue

                canonical = norm_to_canonical.get(raw_ilce)
                if canonical is None:
                    for k, v in norm_to_canonical.items():
                        if k in raw_ilce:
                            canonical = v
                            break
                if canonical:
                    val_int = safe_int(row[aktif_col])
                    total_counts[canonical] += val_int
                    aktif_islem += val_int
                    toplam_kayit += val_int
                    if summary_ym is not None:
                        if summary_ym not in monthly_counts:
                            monthly_counts[summary_ym] = {d: 0 for d in ISTANBUL_39_ILCELER}
                        monthly_counts[summary_ym][canonical] += val_int

    detected_periods = sorted(detected_periods_set)
    detected_labels = [_format_coverpage_period_label(y, m) for (y, m) in detected_periods]

    return {
        "total_counts": total_counts,
        "monthly_counts": monthly_counts,
        "detected_periods": detected_periods,
        "detected_labels": detected_labels,
        "is_raw_data": is_raw_any,
        "toplam_kayit": toplam_kayit,
        "aktif_islem": aktif_islem,
        "iptal_sayisi": iptal_sayisi,
        "mobil_veya_belirtilmemis": mobil_veya_belirtilmemis,
        "eslesmeyen_kurumlar": sorted(eslesmeyen_kurumlar),
    }


def resolve_birinci_basamak_mamografi_for_periods(mamo_bundle, secilen_aylar=None, period_hints=None):
    """
    Yüklenen 1. Basamak Mamografi paketinden seçilen analiz aylarına karşılık gelen
    {ilce: aktif_islem_sayisi} sözlüğünü ve eşleşme durumunu döndürür.
    """
    if not mamo_bundle or not isinstance(mamo_bundle, dict):
        return None, []

    total_counts = mamo_bundle.get("total_counts", {})
    monthly_counts = mamo_bundle.get("monthly_counts", {})

    if not secilen_aylar or not monthly_counts:
        return dict(total_counts), list(mamo_bundle.get("detected_labels", []))

    period_hints = period_hints or {}
    target_ym_keys = set()
    for lbl in secilen_aylar:
        y_val, m_val, _ = _parse_month_components(lbl, coverpage_period=period_hints.get(lbl))
        if 1 <= m_val <= 12:
            if y_val > 0:
                if (y_val, m_val) in monthly_counts:
                    target_ym_keys.add((y_val, m_val))
            else:
                for (ky, km) in monthly_counts.keys():
                    if km == m_val:
                        target_ym_keys.add((ky, km))

    filtered_counts = {d: 0 for d in ISTANBUL_39_ILCELER}
    matched_sorted = sorted(target_ym_keys)
    for ym in matched_sorted:
        ym_map = monthly_counts.get(ym, {})
        for d in ISTANBUL_39_ILCELER:
            filtered_counts[d] += safe_int(ym_map.get(d, 0))

    matched_labels = [_format_coverpage_period_label(y, m) for (y, m) in matched_sorted]
    return filtered_counts, matched_labels


@st.cache_data(show_spinner=False)
def load_birinci_basamak_hpv(files):
    """
    1. Basamak HPV tarama Excel dosyalarından ilçe bazlı 'Toplam Tarama'
    (veya eşdeğer aktif işlem/tarama) sayılarını okur. Listede hiç adı geçmeyen
    İstanbul ilçelerinin tarama sayısını otomatik olarak 0 kabul eder.
    """
    if not files:
        return None

    file_list = files if isinstance(files, (list, tuple)) else [files]
    norm_to_canonical = {normalize_tr_text(d): d for d in ISTANBUL_39_ILCELER}
    norm_to_canonical["eyup"] = "Eyüpsultan"

    counts = {d: 0 for d in ISTANBUL_39_ILCELER}
    for f in file_list:
        xls = pd.ExcelFile(f)
        sheet = next(
            (s for s in xls.sheet_names if normalize_tr_text(s) in ("ilce_bazli_ozet", "ilce bazli ozet")),
            xls.sheet_names[0],
        )
        df_probe = pd.read_excel(xls, sheet_name=sheet, header=None, nrows=15)

        header_idx = 0
        best_score = -1
        for i, row in df_probe.iterrows():
            cells = [normalize_tr_text(v) for v in row.tolist() if pd.notna(v) and str(v).strip() != ""]
            if not cells:
                continue
            score = 0
            if any(c in ("ilce", "ilce adi") or "ilce" in c for c in cells):
                score += 2
            if any("toplam tarama" in c for c in cells):
                score += 4
            if any(k in c for c in cells for k in ("tarama", "aktif", "hpv", "islem", "numune")):
                score += 2
            if score > best_score:
                best_score = score
                header_idx = i

        df_hpv = pd.read_excel(xls, sheet_name=sheet, header=header_idx)
        df_hpv.columns = [str(c).strip() for c in df_hpv.columns]

        ilce_col = next(
            (c for c in df_hpv.columns if normalize_tr_text(c) in ("ilce", "ilce adi")),
            next((c for c in df_hpv.columns if "ilce" in normalize_tr_text(c)), None),
        )
        tarama_col = next(
            (c for c in df_hpv.columns if normalize_tr_text(c) == "toplam tarama"),
            next(
                (
                    c for c in df_hpv.columns
                    if "toplam tarama" in normalize_tr_text(c)
                    and "ort" not in normalize_tr_text(c)
                    and "pay" not in normalize_tr_text(c)
                    and "%" not in str(c)
                ),
                None,
            ),
        )
        if tarama_col is None:
            tarama_col = next(
                (
                    c for c in df_hpv.columns
                    if any(k in normalize_tr_text(c) for k in ("aktif", "tarama", "islem", "gecerli", "sayi", "numune"))
                    and "ort" not in normalize_tr_text(c)
                    and "pay" not in normalize_tr_text(c)
                    and "%" not in str(c)
                ),
                None,
            )

        if ilce_col is None or tarama_col is None:
            raise ValueError(f"'{f.name}' dosyasında 'İlçe' veya 'Toplam Tarama' sütunu bulunamadı.")

        for _, row in df_hpv.iterrows():
            raw_ilce = normalize_tr_text(row[ilce_col])
            if (
                not raw_ilce
                or raw_ilce in ("nan", "none")
                or "toplam" in raw_ilce
                or "belirtilmemis" in raw_ilce
            ):
                continue

            canonical = norm_to_canonical.get(raw_ilce)
            if canonical is None:
                for k, v in norm_to_canonical.items():
                    if k in raw_ilce:
                        canonical = v
                        break
            if canonical:
                counts[canonical] += safe_int(row[tarama_col])

    return counts


# --- VERİ OKUMA VE DÖNÜŞTÜRME FONKSİYONU (HEM YENİ PİVOT HEM ESKİ FORMAT) ---
@st.cache_data(show_spinner=False)
def load_data(files, asm_mapping, ilce_mapping=None):
    all_dfs = []
    ilce_mapping = ilce_mapping or {}

    for f in files:
        xls = pd.ExcelFile(f)
        coverpage_period = _extract_coverpage_period(xls)

        if 'Birim Bazında' in xls.sheet_names:
            df_raw = pd.read_excel(xls, sheet_name='Birim Bazında', header=None)

            header_idx = None
            for i, row in df_raw.iterrows():
                row_vals = [str(x).strip() for x in row.values if pd.notna(x)]
                if 'Birim Adı' in row_vals or 'Birim ID' in row_vals:
                    header_idx = i
                    break

            if header_idx is None:
                st.warning(f"'{f.name}' dosyasında 'Birim Adı' başlığı bulunamadı.")
                continue

            row_cat = df_raw.iloc[header_idx - 1].ffill() if header_idx > 0 else pd.Series([""] * df_raw.shape[1])
            row_sub = df_raw.iloc[header_idx]

            df_pivot = df_raw.iloc[header_idx + 1:].copy().reset_index(drop=True)
            df_pivot.columns = range(df_pivot.shape[1])

            birim_adi_col = None
            birim_id_col = None
            for idx, val in enumerate(row_sub):
                val_str = str(val).strip()
                if val_str == 'Birim Adı':
                    birim_adi_col = idx
                elif val_str == 'Birim ID':
                    birim_id_col = idx

            if birim_adi_col is None:
                continue

            temp_df = pd.DataFrame()
            temp_df['Birim Adı'] = df_pivot[birim_adi_col].astype(str).str.strip()
            temp_df['Birim ID'] = df_pivot[birim_id_col].apply(safe_int) if birim_id_col is not None else 0

            def get_col(df, keyword, val_type):
                for idx in range(len(row_sub)):
                    cat_str = normalize_tr_text(row_cat.iloc[idx])
                    sub_str = normalize_tr_text(row_sub.iloc[idx])
                    if keyword in cat_str:
                        if val_type == 'gereken' and 'gereken' in sub_str:
                            return df[idx].apply(safe_int)
                        elif val_type == 'yapilan' and ('yapilan' in sub_str or 'gecerli' in sub_str or 'tamamlanan' in sub_str):
                            return df[idx].apply(safe_int)
                return pd.Series(0, index=df.index)

            temp_df['Mamografi Gereken'] = get_col(df_pivot, 'mamograf', 'gereken')
            temp_df['Mamografi Yapılan'] = get_col(df_pivot, 'mamograf', 'yapilan')
            temp_df['Serviks Gereken'] = get_col(df_pivot, 'serviks', 'gereken')
            temp_df['Serviks Yapılan'] = get_col(df_pivot, 'serviks', 'yapilan')
            temp_df['Kolorektal Gereken'] = get_col(df_pivot, 'kolorektal', 'gereken')
            temp_df['Kolorektal Yapılan'] = get_col(df_pivot, 'kolorektal', 'yapilan')

            temp_df = temp_df[
                (temp_df['Birim Adı'] != '') &
                (temp_df['Birim Adı'] != 'nan') &
                (~temp_df['Birim Adı'].str.contains('Toplam|Genel', case=False, na=False))
            ].copy()

            if coverpage_period is not None:
                temp_df['Dosya (Ay)'] = coverpage_period[2]
                temp_df['_Dönem_Yıl'] = coverpage_period[0]
                temp_df['_Dönem_Ay'] = coverpage_period[1]
            else:
                temp_df['Dosya (Ay)'] = f.name
                temp_df['_Dönem_Yıl'] = 0
                temp_df['_Dönem_Ay'] = 0
            all_dfs.append(temp_df)

        else:
            df_old = pd.read_excel(xls, sheet_name=0)
            df_old.columns = [str(c).strip() for c in df_old.columns]

            col_mapping = {
                'Gereken Tarama': 'Mamografi Gereken', 'Oran(%)': 'Mamografi Oranı',
                'Gereken Tarama.1': 'Serviks Gereken', 'Oran(%).1': 'Serviks Oranı',
                'Gereken Tarama.2': 'Kolorektal Gereken', 'Oran(%).2': 'Kolorektal Oranı'
            }
            df_old = df_old.rename(columns=col_mapping)
            gerekli_kolonlar = ['Birim Adı', 'Mamografi Gereken', 'Mamografi Oranı', 'Serviks Gereken', 'Serviks Oranı', 'Kolorektal Gereken', 'Kolorektal Oranı']

            if not all(col in df_old.columns for col in gerekli_kolonlar):
                st.warning(f"'{f.name}' dosyası tanınan bir KAN-TAR formatında değil (Atlandı).")
                continue

            df_old = df_old[df_old['Birim Adı'].notna() & (df_old['Birim Adı'].astype(str).str.strip() != '')].copy()
            df_old['Birim Adı'] = df_old['Birim Adı'].astype(str).str.strip()
            if 'Birim ID' not in df_old.columns:
                df_old['Birim ID'] = 0
            else:
                df_old['Birim ID'] = df_old['Birim ID'].apply(safe_int)

            for t in ['Mamografi', 'Serviks', 'Kolorektal']:
                ger_col = f'{t} Gereken'
                oran_col = f'{t} Oranı'
                yap_col = f'{t} Yapılan'
                df_old[ger_col] = df_old[ger_col].apply(safe_int)
                if yap_col not in df_old.columns:
                    def calc_yap(row):
                        try:
                            o = float(str(row[oran_col]).replace(',', '.'))
                            return int(round(row[ger_col] * o / 100.0))
                        except Exception:
                            return 0
                    df_old[yap_col] = df_old.apply(calc_yap, axis=1)
                else:
                    df_old[yap_col] = df_old[yap_col].apply(safe_int)

            df_old_final = df_old[['Birim Adı', 'Birim ID', 'Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']].copy()
            if coverpage_period is not None:
                df_old_final['Dosya (Ay)'] = coverpage_period[2]
                df_old_final['_Dönem_Yıl'] = coverpage_period[0]
                df_old_final['_Dönem_Ay'] = coverpage_period[1]
            else:
                df_old_final['Dosya (Ay)'] = f.name
                df_old_final['_Dönem_Yıl'] = 0
                df_old_final['_Dönem_Ay'] = 0
            all_dfs.append(df_old_final)

    if not all_dfs:
        return pd.DataFrame()

    df_combined = pd.concat(all_dfs, ignore_index=True)
    numeric_cols = [
        'Birim ID',
        'Mamografi Gereken', 'Mamografi Yapılan',
        'Serviks Gereken', 'Serviks Yapılan',
        'Kolorektal Gereken', 'Kolorektal Yapılan',
        '_Dönem_Yıl', '_Dönem_Ay',
    ]
    for col in numeric_cols:
        if col in df_combined.columns:
            df_combined[col] = df_combined[col].apply(safe_int)

    # Aynı dosyada aynı Birim Adı mükerrer geçiyorsa toplulaştır
    group_keys = ['Dosya (Ay)', '_Dönem_Yıl', '_Dönem_Ay', 'Birim Adı']
    df_combined = df_combined.groupby(group_keys, as_index=False).agg({
        'Birim ID': 'first',
        'Mamografi Gereken': 'sum',
        'Mamografi Yapılan': 'sum',
        'Serviks Gereken': 'sum',
        'Serviks Yapılan': 'sum',
        'Kolorektal Gereken': 'sum',
        'Kolorektal Yapılan': 'sum',
    })

    # --- 3 KATMANLI AHB -> ASM VE İLÇE EŞLEŞTİRMESİ ---
    ilce_lookup_norms = [(d, normalize_tr_text(d)) for d in ISTANBUL_39_ILCELER]
    ilce_lookup_norms.sort(key=lambda x: len(x[1]), reverse=True)

    def _infer_district_from_name(birim_adi):
        norm_b = normalize_tr_text(birim_adi)
        for d_orig, d_norm in ilce_lookup_norms:
            if norm_b.startswith(d_norm + " ") or norm_b == d_norm:
                return d_orig
        for d_orig, d_norm in ilce_lookup_norms:
            if re.search(rf'(?:^|[^a-z]){re.escape(d_norm)}(?:[^a-z]|$)', norm_b):
                return d_orig
        if norm_b.startswith("eyup ") or " eyup " in f" {norm_b} ":
            return "Eyüpsultan"
        return None

    def resolve_asm_for_unique(birim_adi):
        if birim_adi in asm_mapping:
            return asm_mapping[birim_adi]
        norm_b = normalize_tr_text(birim_adi)
        if f"__norm__{norm_b}" in asm_mapping:
            return asm_mapping[f"__norm__{norm_b}"]
        canon_b = _canonicalize_ahb_key(birim_adi)
        if f"__canon__{canon_b}" in asm_mapping:
            return asm_mapping[f"__canon__{canon_b}"]
        dist_no = _extract_district_and_ahb_no(birim_adi)
        if dist_no and f"__distno__{dist_no[0]}|{dist_no[1]}" in asm_mapping:
            return asm_mapping[f"__distno__{dist_no[0]}|{dist_no[1]}"]
        return "ASM Eşleşmesi Yok"

    def resolve_district_for_unique(birim_adi):
        if birim_adi in ilce_mapping:
            return ilce_mapping[birim_adi]
        norm_b = normalize_tr_text(birim_adi)
        if f"__norm__{norm_b}" in ilce_mapping:
            return ilce_mapping[f"__norm__{norm_b}"]
        canon_b = _canonicalize_ahb_key(birim_adi)
        if f"__canon__{canon_b}" in ilce_mapping:
            return ilce_mapping[f"__canon__{canon_b}"]
        dist_no = _extract_district_and_ahb_no(birim_adi)
        if dist_no and f"__distno__{dist_no[0]}|{dist_no[1]}" in ilce_mapping:
            return ilce_mapping[f"__distno__{dist_no[0]}|{dist_no[1]}"]
        inferred = _infer_district_from_name(birim_adi)
        if inferred:
            return inferred
        return "Belirtilmemiş"

    unique_birimler = df_combined['Birim Adı'].unique()
    asm_resolved_cache = {b: resolve_asm_for_unique(b) for b in unique_birimler}
    ilce_resolved_cache = {b: resolve_district_for_unique(b) for b in unique_birimler}

    df_combined['ASM Adı'] = df_combined['Birim Adı'].map(asm_resolved_cache)
    df_combined['İlçe'] = df_combined['Birim Adı'].map(ilce_resolved_cache)
    return df_combined


# --- EXCEL VE PDF ÇIKTI FONKSİYONLARI ---
def get_excel(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=True, sheet_name='Rapor')
    return output.getvalue()


@st.cache_data(show_spinner=False)
def get_pdf(df, title, ust_bilgi_b64=None):
    header_html = ""
    if ust_bilgi_b64:
        header_html = f"""
        <div style="text-align: center; margin-bottom: 8px; line-height: 0;">
            <img src="data:image/png;base64,{ust_bilgi_b64}" style="width: 100%; height: auto; display: block;" />
        </div>
        """
    html = f"""
    <html>
    <head>
    <meta charset="utf-8">
    <style>
        @page {{ size: A4 landscape; margin: 1.2cm; }}
        body {{ font-family: '{PDF_FONT}', sans-serif; font-size: 9px; }}
        h2 {{ color: #0b3c5d; text-align: center; margin-bottom: 10px; font-size: 13px; }}
        table {{ width: 100%; border-collapse: collapse; margin-top: 6px; }}
        th, td {{ border: 1px solid #bdc3c7; padding: 5px; text-align: left; }}
        th {{ background-color: #2c3e50; color: white; font-weight: bold; }}
        tr:nth-child(even) {{ background-color: #f8f9fa; }}
    </style>
    </head>
    <body>
    {header_html}
    <h2>{title}</h2>
    {df.to_html(index=True)}
    </body>
    </html>
    """
    result = io.BytesIO()
    pisa.CreatePDF(io.BytesIO(html.encode('utf-8')), dest=result)
    return result.getvalue()


def render_on_demand_pdf_button(df_pdf, title, file_name, button_label, key, ust_bilgi_b64=None):
    """
    PDF baytlarını sayfa ilk yüklendiğinde değil, yalnızca kullanıcı ilgili PDF butonuna
    tıkladığında oluşturup önbelleğe alır ve indirmeye sunar.
    """
    state_key = f"ready_pdf_{key}"
    if state_key in st.session_state:
        st.download_button(
            label=f"⬇️ Hazır: {button_label}",
            data=st.session_state[state_key],
            file_name=file_name,
            mime="application/pdf",
            key=f"dl_{key}",
        )
    else:
        if st.button(button_label, key=f"prep_{key}"):
            with st.spinner("PDF hazırlanıyor..."):
                st.session_state[state_key] = get_pdf(df_pdf, title, ust_bilgi_b64=ust_bilgi_b64)
            st.rerun()


# --- İLÇE RAPORU GRAFİK OLUŞTURUCU (ASM BAŞARI ORANLARI BAR CHART) ---
def build_ilce_asm_ranking_df(ilce_detay, tarama_turu):
    """İlçe içindeki ASM'leri seçili tarama türünün başarı oranına göre yüksekten düşüğe sıralar."""
    ger_col = f"{tarama_turu} Gereken"
    yap_col = f"{tarama_turu} Yapılan"

    asm_grp = ilce_detay.groupby('ASM Adı', as_index=False)[[ger_col, yap_col]].sum()
    asm_grp['Oran (%)'] = (asm_grp[yap_col] / asm_grp[ger_col] * 100).where(asm_grp[ger_col] > 0, 0.0)
    asm_grp = asm_grp.sort_values(by=['Oran (%)', yap_col, 'ASM Adı'], ascending=[False, False, True]).reset_index(drop=True)
    return asm_grp


def _create_ilce_asm_chart_pillow_base64(asm_df, secilen_ilce, tarama_turu):
    """Matplotlib kullanılamadığında Pillow ile yüksek çözünürlüklü yatay bar grafiği üretir."""
    n = len(asm_df)
    if n == 0:
        return None

    reg_path, bold_path = get_turkish_font_paths()
    try:
        font_title = ImageFont.truetype(bold_path or reg_path, 22)
        font_label = ImageFont.truetype(reg_path, 16)
        font_val = ImageFont.truetype(bold_path or reg_path, 16)
        font_small = ImageFont.truetype(reg_path, 14)
    except Exception:
        font_title = ImageFont.load_default()
        font_label = ImageFont.load_default()
        font_val = ImageFont.load_default()
        font_small = ImageFont.load_default()

    width = 1400
    top_margin = 65
    bottom_margin = 45
    left_margin = 440
    right_margin = 130
    row_h = max(28, min(42, int(920 / max(n, 1))))
    height = top_margin + n * row_h + bottom_margin

    img = Image.new("RGB", (width, height), (255, 255, 255))
    draw = ImageDraw.Draw(img)

    title_text = f"{secilen_ilce} - {tarama_turu} Taraması ASM Başarı Oranları (%)"
    draw.text((width // 2, 24), title_text, fill=(11, 60, 93), font=font_title, anchor="mm")

    max_val = max(100.0, float(asm_df['Oran (%)'].max()) * 1.15)
    bar_area_w = width - left_margin - right_margin

    x_70 = left_margin + int((70.0 / max_val) * bar_area_w)
    for y in range(top_margin, height - bottom_margin, 10):
        draw.line([(x_70, y), (x_70, min(y + 5, height - bottom_margin))], fill=(22, 160, 133), width=2)
    draw.text((x_70, top_margin - 12), "Hedef: %70", fill=(22, 160, 133), font=font_small, anchor="mm")

    for idx, row in asm_df.iterrows():
        y_center = top_margin + idx * row_h + row_h // 2
        asm_name = str(row['ASM Adı'])
        if len(asm_name) > 42:
            asm_name = asm_name[:39] + "..."
        oran = float(row['Oran (%)'])

        if oran >= 70.0:
            bar_color = (30, 132, 73)
        elif oran >= 50.0:
            bar_color = (41, 128, 185)
        elif oran >= 25.0:
            bar_color = (230, 126, 34)
        else:
            bar_color = (192, 57, 43)

        draw.text((left_margin - 12, y_center), asm_name, fill=(34, 34, 34), font=font_label, anchor="rm")
        bar_w = max(2, int((oran / max_val) * bar_area_w))
        y0 = y_center - int(row_h * 0.34)
        y1 = y_center + int(row_h * 0.34)
        draw.rectangle([left_margin, y0, left_margin + bar_w, y1], fill=bar_color)
        draw.text((left_margin + bar_w + 8, y_center), f"%{oran:.2f}", fill=(20, 20, 20), font=font_val, anchor="lm")

    draw.line([(left_margin, top_margin), (left_margin, height - bottom_margin)], fill=(120, 120, 120), width=2)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return base64.b64encode(buf.getvalue()).decode("ascii")


def create_ilce_asm_chart_base64(ilce_detay, secilen_ilce, tarama_turu):
    """İlçe raporuna gömülmek üzere ASM başarı oranları yatay sütun grafiğini base64 PNG olarak üretir."""
    asm_df = build_ilce_asm_ranking_df(ilce_detay, tarama_turu)
    if asm_df.empty:
        return None

    if not HAS_MATPLOTLIB:
        return _create_ilce_asm_chart_pillow_base64(asm_df, secilen_ilce, tarama_turu)

    try:
        plt.rcParams["font.family"] = "DejaVu Sans"
        plt.rcParams["axes.unicode_minus"] = False

        plot_df = asm_df.iloc[::-1].reset_index(drop=True)
        n = len(plot_df)
        fig_height = max(3.6, min(11.5, n * 0.36 + 1.2))
        fig, ax = plt.subplots(figsize=(10.5, fig_height), dpi=170)

        labels = [
            (str(name)[:40] + "...") if len(str(name)) > 43 else str(name)
            for name in plot_df['ASM Adı']
        ]
        values = plot_df['Oran (%)'].tolist()
        colors = [
            "#1e8449" if v >= 70.0 else ("#2980b9" if v >= 50.0 else ("#e67e22" if v >= 25.0 else "#c0392b"))
            for v in values
        ]

        bars = ax.barh(range(n), values, color=colors, height=0.68, edgecolor="none")
        ax.axvline(70.0, color="#16a085", linestyle="--", linewidth=1.3, label="Hedef Baraj (%70)")

        max_v = max(100.0, max(values) * 1.15 if values else 100.0)
        ax.set_xlim(0, max_v)
        ax.set_yticks(range(n))
        ax.set_yticklabels(labels, fontsize=8.5, color="#222222")
        ax.set_xlabel("Başarı Oranı (%)", fontsize=9, fontweight="bold", color="#2c3e50")
        ax.set_title(
            f"{secilen_ilce} - {tarama_turu} Taraması ASM Başarı Oranları (%)",
            fontsize=11, fontweight="bold", color="#0b3c5d", pad=12
        )
        ax.grid(axis="x", linestyle=":", alpha=0.55, color="#bdc3c7")
        ax.set_axisbelow(True)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        ax.legend(loc="lower right", fontsize=8, frameon=True)

        for bar, v in zip(bars, values):
            ax.text(
                v + (max_v * 0.012),
                bar.get_y() + bar.get_height() / 2.0,
                f"%{v:.2f}",
                va="center",
                ha="left",
                fontsize=8,
                fontweight="bold",
                color="#1a1a1a",
            )

        plt.tight_layout()
        buf = io.BytesIO()
        plt.savefig(buf, format="png", dpi=170, bbox_inches="tight")
        plt.close(fig)
        return base64.b64encode(buf.getvalue()).decode("ascii")
    except Exception:
        return _create_ilce_asm_chart_pillow_base64(asm_df, secilen_ilce, tarama_turu)


# --- İSTANBUL İL GENELİ YÖNETİCİ ÖZETİ PDF OLUŞTURUCU ---
def create_istanbul_ilce_ranking_chart_base64(ilce_ozet_df, tarama_turu, baslik_etiket=None, goster_hedef_cizgisi=True):
    """
    İstanbul geneli yönetici özeti için 39 ilçenin seçili tarama oranını
    yüksekten düşüğe sıralayan dikey sütun grafiğini base64 PNG olarak üretir.
    """
    if ilce_ozet_df.empty:
        return None

    oran_col = f"{tarama_turu} Oranı"
    if oran_col not in ilce_ozet_df.columns:
        return None

    sub_df = ilce_ozet_df.sort_values(by=[oran_col, 'İlçe'], ascending=[False, True]).reset_index(drop=True)
    chart_title = baslik_etiket or f"{tarama_turu} Taraması İlçe Başarı Sıralaması (%)"

    if not HAS_MATPLOTLIB:
        return None

    try:
        plt.rcParams["font.family"] = "DejaVu Sans"
        plt.rcParams["axes.unicode_minus"] = False

        n = len(sub_df)
        fig, ax = plt.subplots(figsize=(11.5, 2.75), dpi=170)
        ilceler = sub_df['İlçe'].tolist()
        values = sub_df[oran_col].tolist()
        colors = [
            "#1e8449" if v >= 70.0 else ("#2980b9" if v >= 50.0 else ("#e67e22" if v >= 25.0 else "#c0392b"))
            for v in values
        ]

        bars = ax.bar(range(n), values, color=colors, width=0.66)
        if goster_hedef_cizgisi:
            ax.axhline(70.0, color="#16a085", linestyle="--", linewidth=1.2, label="%70 Hedef Barajı")

        max_v = max(100.0, max(values) * 1.18 if values else 100.0)
        ax.set_ylim(0, max_v)
        ax.set_xticks(range(n))
        ax.set_xticklabels(ilceler, rotation=52, ha="right", fontsize=7.2, color="#222222")
        ax.set_ylabel("Oran (%)", fontsize=8, fontweight="bold", color="#2c3e50")
        ax.set_title(chart_title, fontsize=9.8, fontweight="bold", color="#0b3c5d", pad=8)
        ax.grid(axis="y", linestyle=":", alpha=0.55, color="#bdc3c7")
        ax.set_axisbelow(True)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        if goster_hedef_cizgisi:
            ax.legend(loc="upper right", fontsize=7.5, frameon=True)

        for bar, v in zip(bars, values):
            ax.text(
                bar.get_x() + bar.get_width() / 2.0,
                v + (max_v * 0.015),
                f"{v:.1f}",
                ha="center",
                va="bottom",
                fontsize=5.8,
                fontweight="bold",
                color="#1f2d3d",
            )

        plt.tight_layout()
        buf = io.BytesIO()
        plt.savefig(buf, format="png", dpi=170, bbox_inches="tight")
        plt.close(fig)
        return base64.b64encode(buf.getvalue()).decode("ascii")
    except Exception:
        return None


def get_istanbul_yonetici_ozeti_pdf(
    df,
    secilen_aylar,
    ust_bilgi_b64=None,
    kantar_logo_b64=None,
    hazirlayan_birim="Kanser Tarama ve Önleme Programları Birimi",
    sunulacak_makam="İl Sağlık Müdürlüğü Makamına",
    birinci_basamak_map=None,
    birinci_basamak_hpv_map=None,
    period_hints=None,
):
    """
    İstanbul geneli için 3 tarama türünün (Mamografi, Serviks, Kolorektal) + varsa 1. Basamak Mamografi
    ve 1. Basamak HPV verilerinin özet kartlarını, ilçe sıralama grafiklerini ve
    39 ilçe performans tablosunu tek kurumsal Bilgi Notu PDF raporunda sunar.
    """
    bugun_str = pd.Timestamp.now().strftime("%d.%m.%Y")
    kapsam_aylar_str = _format_aylar_tek_tek(secilen_aylar, period_hints=period_hints)
    has_1bas = isinstance(birinci_basamak_map, dict)
    has_1bas_hpv = isinstance(birinci_basamak_hpv_map, dict)

    ilce_grup = df.groupby('İlçe')[
        ['Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']
    ].sum().reset_index()

    for t in ['Mamografi', 'Serviks', 'Kolorektal']:
        ilce_grup[f'{t} Oranı'] = (
            (ilce_grup[f'{t} Yapılan'] / ilce_grup[f'{t} Gereken'] * 100)
            .where(ilce_grup[f'{t} Gereken'] > 0, 0.0)
        )
        ilce_grup = ilce_grup.sort_values(
            by=[f'{t} Oranı', f'{t} Yapılan', 'İlçe'],
            ascending=[False, False, True],
        ).reset_index(drop=True)
        ilce_grup[f'{t} Sıra'] = ilce_grup.index + 1

    if has_1bas:
        ilce_grup['1. Basamak Mamografi'] = ilce_grup['İlçe'].map(
            lambda x: safe_int(birinci_basamak_map.get(x, 0))
        )
        ilce_grup['1. Basamak Mamografi Oranı'] = (
            (ilce_grup['1. Basamak Mamografi'] / ilce_grup['Mamografi Gereken'] * 100)
            .where(ilce_grup['Mamografi Gereken'] > 0, 0.0)
        )
        ilce_grup = ilce_grup.sort_values(
            by=['1. Basamak Mamografi Oranı', '1. Basamak Mamografi', 'İlçe'],
            ascending=[False, False, True],
        ).reset_index(drop=True)
        ilce_grup['1. Basamak Mamografi Sıra'] = ilce_grup.index + 1

    if has_1bas_hpv:
        ilce_grup['1. Basamak HPV'] = ilce_grup['İlçe'].map(
            lambda x: safe_int(birinci_basamak_hpv_map.get(x, 0))
        )
        ilce_grup['1. Basamak HPV Oranı'] = (
            (ilce_grup['1. Basamak HPV'] / ilce_grup['Serviks Gereken'] * 100)
            .where(ilce_grup['Serviks Gereken'] > 0, 0.0)
        )
        ilce_grup = ilce_grup.sort_values(
            by=['1. Basamak HPV Oranı', '1. Basamak HPV', 'İlçe'],
            ascending=[False, False, True],
        ).reset_index(drop=True)
        ilce_grup['1. Basamak HPV Sıra'] = ilce_grup.index + 1

    ilce_grup['Ortalama Oran'] = (
        ilce_grup['Mamografi Oranı'] + ilce_grup['Serviks Oranı'] + ilce_grup['Kolorektal Oranı']
    ) / 3.0
    ilce_grup['Baraj Geçen Tarama Sayısı'] = (
        (ilce_grup['Mamografi Oranı'] >= 70.0).astype(int) +
        (ilce_grup['Serviks Oranı'] >= 70.0).astype(int) +
        (ilce_grup['Kolorektal Oranı'] >= 70.0).astype(int)
    )

    ilce_grup = ilce_grup.sort_values(
        by=['Ortalama Oran', 'Mamografi Oranı', 'İlçe'],
        ascending=[False, False, True],
    ).reset_index(drop=True)

    def format_oran_exec(oran):
        if oran >= 70.0:
            renk = "#1e8449"
        elif oran >= 50.0:
            renk = "#2980b9"
        else:
            renk = "#c0392b"
        return f"<span style='color: {renk}; font-weight: bold;'>%{oran:.2f}</span>"

    ozet_kartlar = {}
    baraj_ozet_satirlar = ""
    for t in ['Mamografi', 'Serviks', 'Kolorektal']:
        top_ger = safe_int(df[f'{t} Gereken'].sum())
        top_yap = safe_int(df[f'{t} Yapılan'].sum())
        il_oran = (top_yap / top_ger * 100.0) if top_ger > 0 else 0.0
        gecen_ilceler = ilce_grup[ilce_grup[f'{t} Oranı'] >= 70.0]['İlçe'].tolist()
        gecen_sayi = len(gecen_ilceler)
        toplam_ilce_sayisi = len(ilce_grup)

        sirali_t = ilce_grup.sort_values(by=[f'{t} Oranı', f'{t} Yapılan', 'İlçe'], ascending=[False, False, True]).reset_index(drop=True)
        en_iyi = f"{sirali_t.iloc[0]['İlçe']} (%{sirali_t.iloc[0][f'{t} Oranı']:.2f})" if not sirali_t.empty else "-"
        en_dusuk = f"{sirali_t.iloc[-1]['İlçe']} (%{sirali_t.iloc[-1][f'{t} Oranı']:.2f})" if not sirali_t.empty else "-"

        top_ger_fmt = f"{top_ger:,}".replace(",", ".")
        top_yap_fmt = f"{top_yap:,}".replace(",", ".")

        ozet_kartlar[t] = {
            "il_oran_html": format_oran_exec(il_oran),
            "top_ger": top_ger_fmt,
            "top_yap": top_yap_fmt,
            "gecen_sayi": gecen_sayi,
            "en_iyi": en_iyi,
            "en_dusuk": en_dusuk,
        }

        gecen_isimler_str = ", ".join(gecen_ilceler) if gecen_ilceler else "Henüz %70 barajını geçen ilçe bulunmamaktadır"
        baraj_ozet_satirlar += f"""
        <tr>
            <td style="font-weight: bold; color: #0b3c5d;">{t}</td>
            <td style="text-align: center; font-weight: bold;">{gecen_sayi} / {toplam_ilce_sayisi} İlçe</td>
            <td style="text-align: left;">{gecen_isimler_str}</td>
        </tr>
        """

    birinci_basamak_ek_kutu = ""
    if has_1bas or has_1bas_hpv:
        b1_satirlar = []
        if has_1bas:
            top_mamo_ger = safe_int(df['Mamografi Gereken'].sum())
            top_1bas_yap = safe_int(ilce_grup['1. Basamak Mamografi'].sum())
            il_1bas_oran = (top_1bas_yap / top_mamo_ger * 100.0) if top_mamo_ger > 0 else 0.0
            sirali_1bas = ilce_grup.sort_values(
                by=['1. Basamak Mamografi Oranı', '1. Basamak Mamografi', 'İlçe'],
                ascending=[False, False, True],
            ).reset_index(drop=True)
            en_iyi_1bas = f"{sirali_1bas.iloc[0]['İlçe']} (%{sirali_1bas.iloc[0]['1. Basamak Mamografi Oranı']:.2f})" if not sirali_1bas.empty else "-"
            top_1bas_fmt = f"{top_1bas_yap:,}".replace(",", ".")
            b1_satirlar.append(
                f"<div><b>1. Basamak Mamografi: %{il_1bas_oran:.2f}</b> ({top_1bas_fmt} çekim) "
                f"— En Yüksek İlçe: <b>{en_iyi_1bas}</b></div>"
            )
        if has_1bas_hpv:
            top_serviks_ger = safe_int(df['Serviks Gereken'].sum())
            top_1bas_hpv_yap = safe_int(ilce_grup['1. Basamak HPV'].sum())
            il_1bas_hpv_oran = (top_1bas_hpv_yap / top_serviks_ger * 100.0) if top_serviks_ger > 0 else 0.0
            sirali_1bas_hpv = ilce_grup.sort_values(
                by=['1. Basamak HPV Oranı', '1. Basamak HPV', 'İlçe'],
                ascending=[False, False, True],
            ).reset_index(drop=True)
            en_iyi_1bas_hpv = f"{sirali_1bas_hpv.iloc[0]['İlçe']} (%{sirali_1bas_hpv.iloc[0]['1. Basamak HPV Oranı']:.2f})" if not sirali_1bas_hpv.empty else "-"
            top_1bas_hpv_fmt = f"{top_1bas_hpv_yap:,}".replace(",", ".")
            b1_satirlar.append(
                f"<div><b>1. Basamak HPV Taraması: %{il_1bas_hpv_oran:.2f}</b> ({top_1bas_hpv_fmt} tarama) "
                f"— En Yüksek İlçe: <b>{en_iyi_1bas_hpv}</b></div>"
            )
        birinci_basamak_ek_kutu = f"""
        <div style="margin-bottom: 8px; padding: 6px 9px; background-color: #eef6fc; border: 1px solid #b8d8f0; border-left: 4px solid #1f618d; font-size: 8.6px; color: #1b365d; line-height: 1.4;">
            {''.join(b1_satirlar)}
        </div>
        """

    toplam_birim_sayisi = df['Birim Adı'].nunique()
    toplam_asm_sayisi = df[df['ASM Adı'] != "ASM Eşleşmesi Yok"]['ASM Adı'].nunique()
    toplam_ilce_sayisi = len(ilce_grup)

    bilgi_notu_ust_html = _build_bilgi_notu_header_html(
        ust_bilgi_b64=ust_bilgi_b64,
        kantar_logo_b64=kantar_logo_b64,
        konu_metni="İstanbul İl Geneli Kanser Taramaları (KAN-TAR) Değerlendirme Özeti",
        tarih_metni=bugun_str,
        hazirlayan_birim=hazirlayan_birim,
        sunulacak_makam=sunulacak_makam,
        kapsam_aylar_metni=kapsam_aylar_str,
        kapsam_etiket="Kapsam Dönemleri",
        ek_sag_satir=f"<div><b>KAPSAM:</b> {toplam_ilce_sayisi} İlçe / {toplam_asm_sayisi} ASM / {toplam_birim_sayisi} AHB</div>",
        compact=False,
    )

    baraj_ozet_kutusu = f"""
    <div class="section-title">1. İL GENELİ TARAMA ÖZETİ VE %70 HEDEF BARAJI DURUMU</div>
    {birinci_basamak_ek_kutu}
    <table class="baraj-table">
        <tr>
            <th width="16%">Tarama Türü</th>
            <th width="18%">%70 Barajını Geçen</th>
            <th width="66%">%70 ve Üzeri Başarı Sağlayan İlçeler</th>
        </tr>
        {baraj_ozet_satirlar}
    </table>
    """

    chart_blocks = []
    chart_mamo = create_istanbul_ilce_ranking_chart_base64(
        ilce_grup, 'Mamografi', baslik_etiket="Mamografi İlçe Sıralaması (%)"
    )
    if chart_mamo:
        chart_blocks.append(
            f'<div style="text-align: center; margin-bottom: 5px;"><img src="data:image/png;base64,{chart_mamo}" style="width: 100%; height: auto;" /></div>'
        )
    if has_1bas:
        chart_1bas = create_istanbul_ilce_ranking_chart_base64(
            ilce_grup,
            '1. Basamak Mamografi',
            baslik_etiket="1. Basamak Mamografi İlçe Sıralaması (%)",
            goster_hedef_cizgisi=False,
        )
        if chart_1bas:
            chart_blocks.append(
                f'<div style="text-align: center; margin-bottom: 5px;"><img src="data:image/png;base64,{chart_1bas}" style="width: 100%; height: auto;" /></div>'
            )
    chart_serviks = create_istanbul_ilce_ranking_chart_base64(
        ilce_grup, 'Serviks', baslik_etiket="Serviks İlçe Sıralaması (%)"
    )
    if chart_serviks:
        chart_blocks.append(
            f'<div style="text-align: center; margin-bottom: 5px;"><img src="data:image/png;base64,{chart_serviks}" style="width: 100%; height: auto;" /></div>'
        )
    if has_1bas_hpv:
        chart_1bas_hpv = create_istanbul_ilce_ranking_chart_base64(
            ilce_grup,
            '1. Basamak HPV',
            baslik_etiket="1. Basamak HPV İlçe Sıralaması (%)",
            goster_hedef_cizgisi=False,
        )
        if chart_1bas_hpv:
            chart_blocks.append(
                f'<div style="text-align: center; margin-bottom: 5px;"><img src="data:image/png;base64,{chart_1bas_hpv}" style="width: 100%; height: auto;" /></div>'
            )
    chart_kolo = create_istanbul_ilce_ranking_chart_base64(
        ilce_grup, 'Kolorektal', baslik_etiket="Kolorektal İlçe Sıralaması (%)"
    )
    if chart_kolo:
        chart_blocks.append(
            f'<div style="text-align: center; margin-bottom: 5px;"><img src="data:image/png;base64,{chart_kolo}" style="width: 100%; height: auto;" /></div>'
        )

    grafikler_html = ""
    if chart_blocks:
        grafikler_html = f"""
        <div class="section-title" style="margin-top: 8px;">2. TARAMA TÜRLERİNE GÖRE İLÇE BAŞARI SIRALAMALARI (%)</div>
        {''.join(chart_blocks)}
        """

    def _compact_rate_cell(oran, sira, sub_text):
        return (
            f"{format_oran_exec(oran)} <span style='color:#444; font-size:6.8px;'>({safe_int(sira)}.)</span><br>"
            f"<span style='color:#555; font-size:6.4px;'>{sub_text}</span>"
        )

    tablo_satirlar = ""
    for idx, r in ilce_grup.iterrows():
        m_ger = f"{safe_int(r['Mamografi Gereken']):,}".replace(",", ".")
        m_yap = f"{safe_int(r['Mamografi Yapılan']):,}".replace(",", ".")
        s_ger = f"{safe_int(r['Serviks Gereken']):,}".replace(",", ".")
        s_yap = f"{safe_int(r['Serviks Yapılan']):,}".replace(",", ".")
        k_ger = f"{safe_int(r['Kolorektal Gereken']):,}".replace(",", ".")
        k_yap = f"{safe_int(r['Kolorektal Yapılan']):,}".replace(",", ".")

        gecilen_sayi = safe_int(r['Baraj Geçen Tarama Sayısı'])
        baraj_rozet_renk = "#1e8449" if gecilen_sayi == 3 else ("#b9770e" if gecilen_sayi >= 1 else "#c0392b")

        b1_td = ""
        if has_1bas:
            b1_sayi = f"{safe_int(r['1. Basamak Mamografi']):,}".replace(",", ".")
            b1_oran = float(r['1. Basamak Mamografi Oranı'])
            b1_sira = safe_int(r['1. Basamak Mamografi Sıra'])
            b1_td = f"<td>{_compact_rate_cell(b1_oran, b1_sira, f'{b1_sayi} çekim')}</td>"

        b1_hpv_td = ""
        if has_1bas_hpv:
            b1_hpv_sayi = f"{safe_int(r['1. Basamak HPV']):,}".replace(",", ".")
            b1_hpv_oran = float(r['1. Basamak HPV Oranı'])
            b1_hpv_sira = safe_int(r['1. Basamak HPV Sıra'])
            b1_hpv_td = f"<td>{_compact_rate_cell(b1_hpv_oran, b1_hpv_sira, f'{b1_hpv_sayi} tarama')}</td>"

        tablo_satirlar += f"""
        <tr>
            <td style="text-align: center; font-weight: bold;">{idx + 1}</td>
            <td style="text-align: left; font-weight: bold;">{r['İlçe']}</td>
            <td>{_compact_rate_cell(r['Mamografi Oranı'], r['Mamografi Sıra'], f"{m_yap} / {m_ger}")}</td>
            {b1_td}
            <td>{_compact_rate_cell(r['Serviks Oranı'], r['Serviks Sıra'], f"{s_yap} / {s_ger}")}</td>
            {b1_hpv_td}
            <td>{_compact_rate_cell(r['Kolorektal Oranı'], r['Kolorektal Sıra'], f"{k_yap} / {k_ger}")}</td>
            <td>{format_oran_exec(r['Ortalama Oran'])}<br><span style="color: {baraj_rozet_renk}; font-size: 6.4px; font-weight: bold;">{gecilen_sayi}/3 hedef</span></td>
        </tr>
        """

    if has_1bas and has_1bas_hpv:
        w_no, w_ilce, w_mamo, w_1bas, w_serv, w_1bas_hpv, w_kolo, w_ort = (
            "4%", "16%", "14%", "13%", "14%", "13%", "14%", "12%"
        )
    elif has_1bas:
        w_no, w_ilce, w_mamo, w_1bas, w_serv, w_1bas_hpv, w_kolo, w_ort = (
            "4%", "18%", "16%", "15%", "16%", "0%", "17%", "14%"
        )
    elif has_1bas_hpv:
        w_no, w_ilce, w_mamo, w_1bas, w_serv, w_1bas_hpv, w_kolo, w_ort = (
            "4%", "18%", "17%", "0%", "16%", "15%", "16%", "14%"
        )
    else:
        w_no, w_ilce, w_mamo, w_1bas, w_serv, w_1bas_hpv, w_kolo, w_ort = (
            "5%", "22%", "19%", "0%", "19%", "0%", "19%", "16%"
        )

    b1_th = f'<th width="{w_1bas}">1. Bas. Mamo.<br><span class="th-sub">Oran (Sıra) / Çekim</span></th>' if has_1bas else ""
    b1_hpv_th = f'<th width="{w_1bas_hpv}">1. Bas. HPV<br><span class="th-sub">Oran (Sıra) / Tarama</span></th>' if has_1bas_hpv else ""

    html = f"""
    <html>
    <head>
    <meta charset="utf-8">
    <style>
        @page {{ size: A4 portrait; margin: 0.9cm 0.9cm 1.0cm 0.9cm; }}
        body {{ font-family: '{PDF_FONT}', sans-serif; font-size: 8.5px; color: #222222; }}
        .section-title {{
            background-color: #2c3e50; color: white; padding: 5px 8px;
            font-weight: bold; font-size: 9.5px; margin-bottom: 6px;
        }}
        .kpi-table {{ width: 100%; border-collapse: collapse; margin-bottom: 8px; }}
        .kpi-table th {{ background-color: #0b3c5d; color: white; padding: 5px; font-size: 9px; border: 1px solid #0b3c5d; }}
        .kpi-table td {{ border: 1px solid #bdc3c7; padding: 6px; text-align: center; background-color: #f8f9fa; vertical-align: top; font-size: 8.5px; line-height: 1.4; }}
        .baraj-table {{ width: 100%; border-collapse: collapse; margin-bottom: 8px; }}
        .baraj-table th {{ background-color: #34495e; color: white; padding: 4px 6px; font-size: 8px; border: 1px solid #34495e; text-align: center; }}
        .baraj-table td {{ border: 1px solid #bdc3c7; padding: 4px 6px; font-size: 8px; background-color: #ffffff; line-height: 1.35; }}
        .exec-table {{ width: 100%; border-collapse: collapse; }}
        .exec-table th {{ background-color: #34495e; color: white; padding: 4px 3px; font-size: 7.4px; border: 1px solid #34495e; text-align: center; line-height: 1.25; }}
        .th-sub {{ font-size: 6.2px; font-weight: normal; color: #d6eaf8; }}
        .exec-table td {{ border: 1px solid #d5d8dc; padding: 3px 3px; font-size: 7.4px; text-align: center; line-height: 1.2; }}
        .exec-table tr:nth-child(even) {{ background-color: #f9f9f9; }}
    </style>
    </head>
    <body>
        {bilgi_notu_ust_html}

        {baraj_ozet_kutusu}

        <table class="kpi-table">
            <tr>
                <th width="33.3%">Mamografi Taraması</th>
                <th width="33.3%">Serviks Taraması</th>
                <th width="33.3%">Kolorektal Taraması</th>
            </tr>
            <tr>
                <td>
                    <div style="font-size: 12px; margin-bottom: 3px;">İl Geneli Oran: {ozet_kartlar['Mamografi']['il_oran_html']}</div>
                    <div>Gereken: <b>{ozet_kartlar['Mamografi']['top_ger']}</b> | Yapılan: <b>{ozet_kartlar['Mamografi']['top_yap']}</b></div>
                    <div>%70 Barajını Geçen: <b>{ozet_kartlar['Mamografi']['gecen_sayi']} / {toplam_ilce_sayisi} ilçe</b></div>
                    <div style="margin-top: 3px; font-size: 7.8px; color: #555;">En Yüksek: <b>{ozet_kartlar['Mamografi']['en_iyi']}</b><br>En Düşük: <b>{ozet_kartlar['Mamografi']['en_dusuk']}</b></div>
                </td>
                <td>
                    <div style="font-size: 12px; margin-bottom: 3px;">İl Geneli Oran: {ozet_kartlar['Serviks']['il_oran_html']}</div>
                    <div>Gereken: <b>{ozet_kartlar['Serviks']['top_ger']}</b> | Yapılan: <b>{ozet_kartlar['Serviks']['top_yap']}</b></div>
                    <div>%70 Barajını Geçen: <b>{ozet_kartlar['Serviks']['gecen_sayi']} / {toplam_ilce_sayisi} ilçe</b></div>
                    <div style="margin-top: 3px; font-size: 7.8px; color: #555;">En Yüksek: <b>{ozet_kartlar['Serviks']['en_iyi']}</b><br>En Düşük: <b>{ozet_kartlar['Serviks']['en_dusuk']}</b></div>
                </td>
                <td>
                    <div style="font-size: 12px; margin-bottom: 3px;">İl Geneli Oran: {ozet_kartlar['Kolorektal']['il_oran_html']}</div>
                    <div>Gereken: <b>{ozet_kartlar['Kolorektal']['top_ger']}</b> | Yapılan: <b>{ozet_kartlar['Kolorektal']['top_yap']}</b></div>
                    <div>%70 Barajını Geçen: <b>{ozet_kartlar['Kolorektal']['gecen_sayi']} / {toplam_ilce_sayisi} ilçe</b></div>
                    <div style="margin-top: 3px; font-size: 7.8px; color: #555;">En Yüksek: <b>{ozet_kartlar['Kolorektal']['en_iyi']}</b><br>En Düşük: <b>{ozet_kartlar['Kolorektal']['en_dusuk']}</b></div>
                </td>
            </tr>
        </table>

        {grafikler_html}

        <div style="page-break-before: always;"></div>
        <div class="section-title">3. İSTANBUL İLÇELERİ KARŞILAŞTIRMALI PERFORMANS TABLOSU (39 İLÇE)</div>
        <table class="exec-table">
            <thead>
                <tr>
                    <th width="{w_no}">No</th>
                    <th width="{w_ilce}">İlçe</th>
                    <th width="{w_mamo}">Mamografi<br><span class="th-sub">Oran (Sıra) / Yapılan</span></th>
                    {b1_th}
                    <th width="{w_serv}">Serviks<br><span class="th-sub">Oran (Sıra) / Yapılan</span></th>
                    {b1_hpv_th}
                    <th width="{w_kolo}">Kolorektal<br><span class="th-sub">Oran (Sıra) / Yapılan</span></th>
                    <th width="{w_ort}">Genel Ort.<br><span class="th-sub">3 Tarama / Hedef</span></th>
                </tr>
            </thead>
            <tbody>
                {tablo_satirlar}
            </tbody>
        </table>
    </body>
    </html>
    """
    result = io.BytesIO()
    pisa.CreatePDF(io.BytesIO(html.encode('utf-8')), dest=result)
    return result.getvalue()


# --- İLÇE BAZLI ÖZEL PDF KARNESİ OLUŞTURUCU ---
def get_ilce_rapor_pdf(
    df,
    secilen_ilce,
    secilen_aylar,
    ust_bilgi_b64=None,
    kantar_logo_b64=None,
    hazirlayan_birim="Kanser Tarama ve Önleme Programları Birimi",
    sunulacak_makam="İl Sağlık Müdürlüğü Makamına",
    birinci_basamak_map=None,
    birinci_basamak_hpv_map=None,
    period_hints=None,
):
    bugun_str = pd.Timestamp.now().strftime("%d.%m.%Y")
    kapsam_aylar_str = _format_aylar_tek_tek(secilen_aylar, period_hints=period_hints)
    has_1bas = isinstance(birinci_basamak_map, dict)
    has_1bas_hpv = isinstance(birinci_basamak_hpv_map, dict)

    ilce_grup = df.groupby('İlçe')[['Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']].sum().reset_index()
    for t in ['Mamografi', 'Serviks', 'Kolorektal']:
        ilce_grup[f'{t} Oranı'] = (
            (ilce_grup[f'{t} Yapılan'] / ilce_grup[f'{t} Gereken'] * 100)
            .where(ilce_grup[f'{t} Gereken'] > 0, 0.0)
        )
        ilce_grup = ilce_grup.sort_values(by=[f'{t} Oranı', f'{t} Yapılan', 'İlçe'], ascending=[False, False, True]).reset_index(drop=True)
        ilce_grup[f'{t} Sıra'] = ilce_grup.index + 1

    if has_1bas:
        ilce_grup['1. Basamak Mamografi'] = ilce_grup['İlçe'].map(
            lambda x: safe_int(birinci_basamak_map.get(x, 0))
        )
        ilce_grup['1. Basamak Mamografi Oranı'] = (
            (ilce_grup['1. Basamak Mamografi'] / ilce_grup['Mamografi Gereken'] * 100)
            .where(ilce_grup['Mamografi Gereken'] > 0, 0.0)
        )
        ilce_grup['1. Basamak Mamografi Sıra'] = (
            ilce_grup['1. Basamak Mamografi Oranı']
            .rank(ascending=False, method='min')
            .astype(int)
        )

    if has_1bas_hpv:
        ilce_grup['1. Basamak HPV'] = ilce_grup['İlçe'].map(
            lambda x: safe_int(birinci_basamak_hpv_map.get(x, 0))
        )
        ilce_grup['1. Basamak HPV Oranı'] = (
            (ilce_grup['1. Basamak HPV'] / ilce_grup['Serviks Gereken'] * 100)
            .where(ilce_grup['Serviks Gereken'] > 0, 0.0)
        )
        ilce_grup['1. Basamak HPV Sıra'] = (
            ilce_grup['1. Basamak HPV Oranı']
            .rank(ascending=False, method='min')
            .astype(int)
        )

    ilce_ozet = ilce_grup[ilce_grup['İlçe'] == secilen_ilce].iloc[0]

    ilce_detay = df[df['İlçe'] == secilen_ilce].copy()
    ilce_detay = ilce_detay.groupby(['ASM Adı', 'Birim Adı', 'Birim ID'], as_index=False)[[
        'Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan'
    ]].sum()

    for t in ['Mamografi', 'Serviks', 'Kolorektal']:
        ilce_detay[f'{t} Oranı'] = (
            (ilce_detay[f'{t} Yapılan'] / ilce_detay[f'{t} Gereken'] * 100)
            .where(ilce_detay[f'{t} Gereken'] > 0, 0.0)
        )

    ilce_detay = ilce_detay.sort_values(by=['ASM Adı', 'Birim Adı'])

    def format_oran(oran):
        if oran >= 70.0:
            renk = "#1e8449"
        elif oran >= 50.0:
            renk = "#2980b9"
        else:
            renk = "#c0392b"
        return f"<span style='color: {renk}; font-weight: bold;'>%{oran:.2f}</span>"

    m_yap_str = f"{safe_int(ilce_ozet['Mamografi Yapılan']):,}".replace(",", ".")
    m_ger_str = f"{safe_int(ilce_ozet['Mamografi Gereken']):,}".replace(",", ".")
    s_yap_str = f"{safe_int(ilce_ozet['Serviks Yapılan']):,}".replace(",", ".")
    s_ger_str = f"{safe_int(ilce_ozet['Serviks Gereken']):,}".replace(",", ".")
    k_yap_str = f"{safe_int(ilce_ozet['Kolorektal Yapılan']):,}".replace(",", ".")
    k_ger_str = f"{safe_int(ilce_ozet['Kolorektal Gereken']):,}".replace(",", ".")

    birinci_bas_mamografi_alt_html = ""
    if has_1bas:
        b1_sayi = safe_int(ilce_ozet['1. Basamak Mamografi'])
        b1_sayi_str = f"{b1_sayi:,}".replace(",", ".")
        b1_oran = float(ilce_ozet['1. Basamak Mamografi Oranı'])
        b1_sira = safe_int(ilce_ozet['1. Basamak Mamografi Sıra'])
        birinci_bas_mamografi_alt_html = f"""
        <div style='margin-top: 4px; padding-top: 4px; border-top: 1px dashed #bdc3c7; font-size: 8.5px; color: #1b365d;'>
            <b>1. Basamak Mamografi:</b> {format_oran(b1_oran)} ({b1_sayi_str})<br>
            <span style='font-size: 8px; color: #555;'>1. Basamak İl Sırası: <b>{b1_sira}.</b></span>
        </div>
        """

    birinci_bas_hpv_alt_html = ""
    if has_1bas_hpv:
        b1_hpv_sayi = safe_int(ilce_ozet['1. Basamak HPV'])
        b1_hpv_sayi_str = f"{b1_hpv_sayi:,}".replace(",", ".")
        b1_hpv_oran = float(ilce_ozet['1. Basamak HPV Oranı'])
        b1_hpv_sira = safe_int(ilce_ozet['1. Basamak HPV Sıra'])
        birinci_bas_hpv_alt_html = f"""
        <div style='margin-top: 4px; padding-top: 4px; border-top: 1px dashed #bdc3c7; font-size: 8.5px; color: #1b365d;'>
            <b>1. Basamak HPV:</b> {format_oran(b1_hpv_oran)} ({b1_hpv_sayi_str})<br>
            <span style='font-size: 8px; color: #555;'>1. Basamak İl Sırası: <b>{b1_hpv_sira}.</b></span>
        </div>
        """

    bilgi_notu_ust_html = _build_bilgi_notu_header_html(
        ust_bilgi_b64=ust_bilgi_b64,
        kantar_logo_b64=kantar_logo_b64,
        konu_metni=f"{secilen_ilce} İlçesi Kanser Taramaları (KAN-TAR) Performans Değerlendirmesi",
        tarih_metni=bugun_str,
        hazirlayan_birim=hazirlayan_birim,
        sunulacak_makam=sunulacak_makam,
        kapsam_aylar_metni=kapsam_aylar_str,
        kapsam_etiket="Kapsam Dönemleri",
        ek_sag_satir=f"<div><b>İLÇE:</b> {secilen_ilce}</div>",
        compact=True,
    )

    html_content = f"""
    <html>
    <head>
    <meta charset="utf-8">
    <style>
        @page {{ size: A4 portrait; margin: 1.0cm 1.0cm 1.2cm 1.0cm; }}
        body {{ font-family: '{PDF_FONT}', sans-serif; font-size: 9px; color: #222222; }}
        .kpi-table {{ width: 100%; border-collapse: collapse; margin-bottom: 12px; }}
        .kpi-table th {{ background-color: #0b3c5d; color: white; padding: 6px; font-size: 10px; border: 1px solid #0b3c5d; }}
        .kpi-table td {{ border: 1px solid #bdc3c7; padding: 7px; text-align: center; background-color: #f8f9fa; font-size: 9.5px; vertical-align: top; }}
        .section-title {{ background-color: #2c3e50; color: white; padding: 5px 8px; font-weight: bold; font-size: 10.5px; margin-top: 10px; margin-bottom: 8px; }}
        .chart-box {{ text-align: center; margin-bottom: 10px; border: 1px solid #e1e8ed; padding: 4px; background-color: #ffffff; }}
        .asm-table {{ width: 100%; border-collapse: collapse; margin-bottom: 12px; page-break-inside: avoid; }}
        .asm-header {{ background-color: #e8eef5; color: #0b3c5d; font-weight: bold; padding: 5px; border: 1px solid #bdc3c7; text-align: left; font-size: 9.5px; }}
        .asm-summary {{ background-color: #f4f6f7; font-size: 8.5px; padding: 4px; border: 1px solid #bdc3c7; text-align: center; }}
        .birim-table {{ width: 100%; border-collapse: collapse; }}
        .birim-table th {{ background-color: #34495e; color: white; padding: 4px; font-size: 8px; border: 1px solid #bdc3c7; text-align: center; }}
        .birim-table td {{ border: 1px solid #d5d8dc; padding: 4px; font-size: 8px; text-align: center; }}
        .birim-table tr:nth-child(even) {{ background-color: #f9f9f9; }}
    </style>
    </head>
    <body>
        {bilgi_notu_ust_html}

        <div class="section-title">1. İLÇE GENEL PERFORMANSI VE İSTANBUL SIRALAMASI</div>
        <table class="kpi-table">
            <tr>
                <th width="33.3%">Mamografi Taraması</th>
                <th width="33.3%">Serviks Taraması</th>
                <th width="33.3%">Kolorektal Taraması</th>
            </tr>
            <tr>
                <td>
                    <div><b>Toplam Tarama:</b> {format_oran(ilce_ozet['Mamografi Oranı'])}</div>
                    <div style='font-size: 8.5px; color: #333; margin-top: 2px;'>({m_yap_str} / {m_ger_str})</div>
                    <div style='font-size: 9px; color: #555; margin-top: 1px;'>İstanbul Sırası: <b>{safe_int(ilce_ozet['Mamografi Sıra'])}.</b></div>
                    {birinci_bas_mamografi_alt_html}
                </td>
                <td>
                    <div><b>Toplam Tarama:</b> {format_oran(ilce_ozet['Serviks Oranı'])}</div>
                    <div style='font-size: 8.5px; color: #333; margin-top: 2px;'>({s_yap_str} / {s_ger_str})</div>
                    <div style='font-size: 9px; color: #555; margin-top: 1px;'>İstanbul Sırası: <b>{safe_int(ilce_ozet['Serviks Sıra'])}.</b></div>
                    {birinci_bas_hpv_alt_html}
                </td>
                <td>
                    <div><b>Toplam Tarama:</b> {format_oran(ilce_ozet['Kolorektal Oranı'])}</div>
                    <div style='font-size: 8.5px; color: #333; margin-top: 2px;'>({k_yap_str} / {k_ger_str})</div>
                    <div style='font-size: 9px; color: #555; margin-top: 1px;'>İstanbul Sırası: <b>{safe_int(ilce_ozet['Kolorektal Sıra'])}.</b></div>
                </td>
            </tr>
        </table>

        <div class="section-title">2. TARAMA TÜRLERİNE GÖRE ASM BAŞARI ORANLARI (%)</div>
    """

    for tarama_turu in ['Mamografi', 'Serviks', 'Kolorektal']:
        chart_b64 = create_ilce_asm_chart_base64(ilce_detay, secilen_ilce, tarama_turu)
        if chart_b64:
            html_content += f"""
            <div class="chart-box">
                <img src="data:image/png;base64,{chart_b64}" style="width: 100%; height: auto;" />
            </div>
            """

    html_content += """
        <div style="page-break-before: always;"></div>
        <div class="section-title">3. AİLE SAĞLIĞI MERKEZİ (ASM) VE AİLE HEKİMLİĞİ BİRİMİ (AHB) DETAYLARI</div>
    """

    asm_grup = ilce_detay.groupby('ASM Adı')[['Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']].sum().reset_index()

    for _, asm_row in asm_grup.iterrows():
        asm_adi = asm_row['ASM Adı']
        asm_birimleri = ilce_detay[ilce_detay['ASM Adı'] == asm_adi]

        asm_m_ger = safe_int(asm_row['Mamografi Gereken'])
        asm_m_yap = safe_int(asm_row['Mamografi Yapılan'])
        asm_s_ger = safe_int(asm_row['Serviks Gereken'])
        asm_s_yap = safe_int(asm_row['Serviks Yapılan'])
        asm_k_ger = safe_int(asm_row['Kolorektal Gereken'])
        asm_k_yap = safe_int(asm_row['Kolorektal Yapılan'])

        m_oran = (asm_row['Mamografi Yapılan'] / asm_row['Mamografi Gereken'] * 100) if asm_row['Mamografi Gereken'] > 0 else 0
        s_oran = (asm_row['Serviks Yapılan'] / asm_row['Serviks Gereken'] * 100) if asm_row['Serviks Gereken'] > 0 else 0
        k_oran = (asm_row['Kolorektal Yapılan'] / asm_row['Kolorektal Gereken'] * 100) if asm_row['Kolorektal Gereken'] > 0 else 0

        html_content += f"""
        <table class="asm-table">
            <tr>
                <td colspan="10" class="asm-header">🏥 {asm_adi} (Toplam {len(asm_birimleri)} AHB)</td>
            </tr>
            <tr>
                <td colspan="10" class="asm-summary">
                    <b>ASM Ort. Mamografi:</b> {format_oran(m_oran)}<br>
                    <span style='font-size: 7.5px; color: #555;'>({asm_m_yap:,} / {asm_m_ger:,})</span> &nbsp;&nbsp;|&nbsp;&nbsp;
                    <b>ASM Ort. Serviks:</b> {format_oran(s_oran)}<br>
                    <span style='font-size: 7.5px; color: #555;'>({asm_s_yap:,} / {asm_s_ger:,})</span> &nbsp;&nbsp;|&nbsp;&nbsp;
                    <b>ASM Ort. Kolorektal:</b> {format_oran(k_oran)}<br>
                    <span style='font-size: 7.5px; color: #555;'>({asm_k_yap:,} / {asm_k_ger:,})</span>
                </td>
            </tr>
        </table>
        <table class="birim-table" style="margin-top: -12px; margin-bottom: 12px;">
            <tr>
                <th rowspan="2" width="28%">Birim Adı</th>
                <th colspan="3" width="24%">Mamografi</th>
                <th colspan="3" width="24%">Serviks</th>
                <th colspan="3" width="24%">Kolorektal</th>
            </tr>
            <tr>
                <th>Ger.</th><th>Yap.</th><th>Oran</th>
                <th>Ger.</th><th>Yap.</th><th>Oran</th>
                <th>Ger.</th><th>Yap.</th><th>Oran</th>
            </tr>
        """.replace(",", ".")

        for _, birim_row in asm_birimleri.iterrows():
            m_ger = safe_int(birim_row['Mamografi Gereken'])
            m_yap = safe_int(birim_row['Mamografi Yapılan'])
            s_ger = safe_int(birim_row['Serviks Gereken'])
            s_yap = safe_int(birim_row['Serviks Yapılan'])
            k_ger = safe_int(birim_row['Kolorektal Gereken'])
            k_yap = safe_int(birim_row['Kolorektal Yapılan'])

            html_content += f"<tr>"
            html_content += f"<td style='text-align: left; font-weight: bold;'>{birim_row['Birim Adı']}</td>"
            html_content += f"<td>{m_ger}</td><td>{m_yap}</td><td>{format_oran(birim_row['Mamografi Oranı'])}</td>"
            html_content += f"<td>{s_ger}</td><td>{s_yap}</td><td>{format_oran(birim_row['Serviks Oranı'])}</td>"
            html_content += f"<td>{k_ger}</td><td>{k_yap}</td><td>{format_oran(birim_row['Kolorektal Oranı'])}</td>"
            html_content += f"</tr>"

        html_content += "</table>"

    html_content += "</body></html>"

    result = io.BytesIO()
    pisa.CreatePDF(io.BytesIO(html_content.encode('utf-8')), dest=result)
    return result.getvalue()


@st.fragment
def render_ilce_bazli_rapor_fragment(
    df,
    df_filtrelenmis_ay,
    secilen_ilce,
    secilen_aylar,
    ust_bilgi_b64,
    kantar_logo_b64,
    hazirlayan_birim,
    sunulacak_makam,
    birinci_basamak_map=None,
    birinci_basamak_hpv_map=None,
    period_hints=None,
):
    st.subheader("📑 İlçe & İstanbul Geneli Yönetici Özeti PDF Raporları")
    sirali_ay_isimleri = sort_month_labels(secilen_aylar, period_hints=period_hints)
    kapsam_dosya_eki = _build_kapsam_filename_suffix(secilen_aylar, period_hints=period_hints)
    kapsam_suffix = f"_{kapsam_dosya_eki}" if kapsam_dosya_eki else ""
    logo_hash = hashlib.md5(
        f"{ust_bilgi_b64 or ''}|{kantar_logo_b64 or ''}|{hazirlayan_birim}|{sunulacak_makam}".encode("utf-8")
    ).hexdigest()[:8]
    b1_sig = (
        hashlib.md5(
            f"{sorted((birinci_basamak_map or {}).items())}|{sorted((birinci_basamak_hpv_map or {}).items())}".encode("utf-8")
        ).hexdigest()[:8]
        if (isinstance(birinci_basamak_map, dict) or isinstance(birinci_basamak_hpv_map, dict))
        else "nob1"
    )

    def render_istanbul_yonetici_ozeti_bolumu(key_prefix="main"):
        st.markdown("#### 🏛️ İstanbul İl Geneli Yönetici Özeti Raporu (PDF)")
        st.info(
            "**3 tarama türündeki (Mamografi, Serviks, Kolorektal) il geneli sayı ve oranlarını**, **%70 hedef "
            "barajını geçen ilçe sayılarını**, **ilçe sıralama grafiklerini** ve **39 ilçe karşılaştırmalı performans tablosunu** "
            "tek kurumsal Bilgi Notu PDF raporunda sunar."
        )
        if st.button("🏛️ İstanbul İl Geneli Yönetici Özeti PDF Hazırla", key=f"prep_istanbul_exec_{key_prefix}"):
            with st.spinner("İstanbul İl Geneli Yönetici Özeti PDF hazırlanıyor..."):
                il_ozet_pdf = get_istanbul_yonetici_ozeti_pdf(
                    df,
                    secilen_aylar,
                    ust_bilgi_b64=ust_bilgi_b64,
                    kantar_logo_b64=kantar_logo_b64,
                    hazirlayan_birim=hazirlayan_birim,
                    sunulacak_makam=sunulacak_makam,
                    birinci_basamak_map=birinci_basamak_map,
                    birinci_basamak_hpv_map=birinci_basamak_hpv_map,
                    period_hints=period_hints,
                )
            st.download_button(
                label="⬇️ İstanbul İl Geneli Yönetici Özeti İndir (PDF)",
                data=il_ozet_pdf,
                file_name=f"Istanbul_Il_Geneli_KANTAR_Yonetici_Ozeti{kapsam_suffix}.pdf",
                mime="application/pdf",
                key=f"istanbul_yonetici_ozeti_pdf_btn_{key_prefix}"
            )

    if secilen_ilce == "Tüm İlçeler":
        render_istanbul_yonetici_ozeti_bolumu(key_prefix="all")
        st.markdown("---")
        st.markdown("#### 📦 39 İlçe Detaylı PDF Karneleri (Toplu ZIP İndirme)")
        st.info("Sol menüden **'Tüm İlçeler'** seçiliyken aşağıdan İstanbul genelindeki tüm ilçelerin detaylı PDF karnelerini tek tıkla **ZIP arşivi** olarak indirebilirsiniz.")

        mevcut_ilceler = sorted([ilc for ilc in df['İlçe'].unique().tolist() if ilc != "Belirtilmemiş"])
        st.write(f"**Sistemde Tespit Edilen İlçe Sayısı:** {len(mevcut_ilceler)} İlçe")

        if not mevcut_ilceler:
            st.warning("PDF oluşturulacak geçerli bir ilçe bulunamadı.")
            return

        zip_cache_key = f"toplu_zip_v10_{'_'.join(sirali_ay_isimleri)}_{len(mevcut_ilceler)}_{safe_int(df['Mamografi Yapılan'].sum())}_{logo_hash}_{b1_sig}"

        if st.button("📦 Tüm İlçelerin PDF Karnelerini Oluştur (ZIP)", key="toplu_zip_olustur_btn"):
            zip_buffer = io.BytesIO()
            progress_bar = st.progress(0)
            status_text = st.empty()

            with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                for i, ilce_adi in enumerate(mevcut_ilceler):
                    status_text.text(f"PDF hazırlanıyor ({i+1}/{len(mevcut_ilceler)}): {ilce_adi}...")
                    ilce_pdf_bytes = get_ilce_rapor_pdf(
                        df,
                        ilce_adi,
                        secilen_aylar,
                        ust_bilgi_b64=ust_bilgi_b64,
                        kantar_logo_b64=kantar_logo_b64,
                        hazirlayan_birim=hazirlayan_birim,
                        sunulacak_makam=sunulacak_makam,
                        birinci_basamak_map=birinci_basamak_map,
                        birinci_basamak_hpv_map=birinci_basamak_hpv_map,
                        period_hints=period_hints,
                    )
                    safe_ilce_token = _sanitize_filename_token(ilce_adi)
                    zf.writestr(f"{safe_ilce_token}_Ilce_KANTAR_Raporu{kapsam_suffix}.pdf", ilce_pdf_bytes)
                    progress_bar.progress((i + 1) / len(mevcut_ilceler))

            status_text.success(f"✅ Toplam {len(mevcut_ilceler)} ilçe için PDF raporları başarıyla oluşturuldu!")
            st.session_state[zip_cache_key] = zip_buffer.getvalue()

        if zip_cache_key in st.session_state:
            st.download_button(
                label=f"⬇️ Tüm İlçeler PDF Raporlarını İndir ({len(mevcut_ilceler)} İlçe - ZIP)",
                data=st.session_state[zip_cache_key],
                file_name=f"Istanbul_Tum_Ilceler_KANTAR_Raporlari{kapsam_suffix}.zip",
                mime="application/zip",
                key="toplu_zip_indir_btn"
            )
    else:
        ek_notlar = []
        if isinstance(birinci_basamak_map, dict):
            ek_notlar.append("1. Basamak Mamografi sayısı, oranı ve il sıralaması")
        if isinstance(birinci_basamak_hpv_map, dict):
            ek_notlar.append("1. Basamak HPV sayısı, oranı ve il sıralaması")
        ek_not_metni = f" ({', '.join(ek_notlar)} dahil)" if ek_notlar else ""
        st.info(
            f"**{secilen_ilce}** ilçesi için İstanbul geneli il sıralaması, "
            f"**3 tarama türünün ASM başarı oranları grafikleri** ve tüm ASM/AHB detaylarını "
            f"içeren kurumsal PDF raporunu{ek_not_metni} indirebilirsiniz."
        )
        if st.button(f"📄 {secilen_ilce} İlçe PDF Karnesi Hazırla", key=f"prep_single_ilce_{secilen_ilce}"):
            with st.spinner(f"{secilen_ilce} İlçe Raporu hazırlanıyor..."):
                ilce_pdf = get_ilce_rapor_pdf(
                    df,
                    secilen_ilce,
                    secilen_aylar,
                    ust_bilgi_b64=ust_bilgi_b64,
                    kantar_logo_b64=kantar_logo_b64,
                    hazirlayan_birim=hazirlayan_birim,
                    sunulacak_makam=sunulacak_makam,
                    birinci_basamak_map=birinci_basamak_map,
                    birinci_basamak_hpv_map=birinci_basamak_hpv_map,
                    period_hints=period_hints,
                )
            safe_secilen_token = _sanitize_filename_token(secilen_ilce)
            st.download_button(
                label=f"⬇️ {secilen_ilce} İlçe Raporunu İndir (PDF)",
                data=ilce_pdf,
                file_name=f"{safe_secilen_token}_Ilce_KANTAR_Raporu{kapsam_suffix}.pdf",
                mime="application/pdf",
                key="ilce_ozel_pdf_btn"
            )

        st.markdown("---")
        render_istanbul_yonetici_ozeti_bolumu(key_prefix="single")

        st.markdown("---")
        st.subheader(f"📊 {secilen_ilce} - ASM Performans Özeti (Ekranda İnceleme)")

        ilce_asm_ekran = df_filtrelenmis_ay[df_filtrelenmis_ay['İlçe'] == secilen_ilce].groupby('ASM Adı', as_index=False)[[
            'Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan'
        ]].sum()

        for emoji, t, cmap_name in [
            ("🎀", "Mamografi", "Blues"),
            ("🧬", "Serviks", "Purples"),
            ("🩺", "Kolorektal", "Greens"),
        ]:
            st.markdown(f"#### {emoji} {t} Taraması - ASM Başarı Sıralaması")
            asm_rank_df = build_ilce_asm_ranking_df(
                df_filtrelenmis_ay[df_filtrelenmis_ay['İlçe'] == secilen_ilce], t
            )
            if not asm_rank_df.empty:
                fig_asm = px.bar(
                    asm_rank_df.iloc[::-1],
                    x='Oran (%)',
                    y='ASM Adı',
                    orientation='h',
                    text=asm_rank_df.iloc[::-1]['Oran (%)'].apply(lambda x: f"%{x:.2f}"),
                    title=f"{secilen_ilce} - {t} Taraması ASM Başarı Oranları (%)",
                    color='Oran (%)',
                    color_continuous_scale=cmap_name,
                )
                fig_asm.add_vline(x=70, line_dash="dash", line_color="#16a085", annotation_text="Hedef (%70)")
                fig_asm.update_traces(textposition="outside")
                fig_asm.update_layout(
                    height=max(320, len(asm_rank_df) * 32 + 110),
                    yaxis_title="",
                    xaxis_title="Başarı Oranı (%)",
                    coloraxis_showscale=False,
                )
                st.plotly_chart(fig_asm, use_container_width=True)

        for t in ['Mamografi', 'Serviks', 'Kolorektal']:
            ilce_asm_ekran[f'{t} Oranı (%)'] = (ilce_asm_ekran[f'{t} Yapılan'] / ilce_asm_ekran[f'{t} Gereken'] * 100).where(ilce_asm_ekran[f'{t} Gereken'] > 0, 0.0)

        ilce_asm_ekran.index += 1
        st.dataframe(ilce_asm_ekran.style.format({
            'Mamografi Gereken': "{:.0f}", 'Mamografi Yapılan': "{:.0f}", 'Mamografi Oranı (%)': "{:.2f}%",
            'Serviks Gereken': "{:.0f}", 'Serviks Yapılan': "{:.0f}", 'Serviks Oranı (%)': "{:.2f}%",
            'Kolorektal Gereken': "{:.0f}", 'Kolorektal Yapılan': "{:.0f}", 'Kolorektal Oranı (%)': "{:.2f}%"
        }), use_container_width=True)


@st.fragment
def render_aylik_trend_fragment(df_filtrelenmis_ay, secilen_ilce, secilen_aylar, ust_bilgi_b64, period_hints=None):
    st.subheader(f"📈 Aylık Tarama Trendleri & Dönemsel Karşılaştırma ({secilen_ilce})")

    if len(secilen_aylar) < 2:
        st.info("💡 Aylık trend grafiğini ve aylar arası değişim analizini görmek için sol menüden **en az 2 ay** seçmelisiniz.")
        return

    trend_df_raw = df_filtrelenmis_ay.copy()
    if secilen_ilce != "Tüm İlçeler":
        trend_df_raw = trend_df_raw[trend_df_raw['İlçe'] == secilen_ilce]

    if trend_df_raw.empty:
        st.warning("Seçilen filtreye uygun veri bulunamadı.")
        return

    sirali_aylar = sort_month_labels(trend_df_raw['Dosya (Ay)'].unique().tolist(), period_hints=period_hints)
    ay_etiket_haritasi = {
        a: _parse_month_components(a, coverpage_period=(period_hints or {}).get(a))[2]
        for a in sirali_aylar
    }
    sirali_temiz_aylar = [ay_etiket_haritasi[a] for a in sirali_aylar]

    trend_grup = trend_df_raw.groupby('Dosya (Ay)')[['Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']].sum().reset_index()
    trend_grup['Ay Sıra'] = trend_grup['Dosya (Ay)'].map({a: i for i, a in enumerate(sirali_aylar)})
    trend_grup = trend_grup.sort_values('Ay Sıra').reset_index(drop=True)
    trend_grup['Dönem'] = trend_grup['Dosya (Ay)'].map(ay_etiket_haritasi)

    for t in ['Mamografi', 'Serviks', 'Kolorektal']:
        trend_grup[f'{t} Oranı (%)'] = (
            (trend_grup[f'{t} Yapılan'] / trend_grup[f'{t} Gereken'] * 100)
            .where(trend_grup[f'{t} Gereken'] > 0, 0.0)
        )

    st.markdown("#### 📊 Aylık Oran Değişim Grafiği (%)")
    df_melted = pd.melt(
        trend_grup,
        id_vars=['Dönem'],
        value_vars=['Mamografi Oranı (%)', 'Serviks Oranı (%)', 'Kolorektal Oranı (%)'],
        var_name='Tarama Türü',
        value_name='Başarı Oranı (%)'
    )
    df_melted['Tarama Türü'] = df_melted['Tarama Türü'].str.replace(' Oranı (%)', '', regex=False)

    fig_trend = px.line(
        df_melted,
        x='Dönem',
        y='Başarı Oranı (%)',
        color='Tarama Türü',
        markers=True,
        text=df_melted['Başarı Oranı (%)'].apply(lambda x: f"%{x:.1f}"),
        title=f"{secilen_ilce} - Aylara Göre Tarama Başarı Oranları Trendi",
        color_discrete_map={'Mamografi': '#1f77b4', 'Serviks': '#9467bd', 'Kolorektal': '#2ca02c'}
    )
    fig_trend.update_traces(textposition="top center", line=dict(width=3), marker=dict(size=9))
    fig_trend.add_hline(y=70, line_dash="dash", line_color="red", annotation_text="Hedef Barajı (%70)")
    fig_trend.update_xaxes(categoryorder='array', categoryarray=sirali_temiz_aylar)
    fig_trend.update_layout(yaxis_range=[0, max(105, df_melted['Başarı Oranı (%)'].max() + 12)], hovermode="x unified")
    st.plotly_chart(fig_trend, use_container_width=True)

    st.markdown("#### 🔄 İlk Ay ve Son Ay Arasındaki Performans Farkı")
    ilk_ay = trend_grup.iloc[0]
    son_ay = trend_grup.iloc[-1]

    col_m, col_s, col_k = st.columns(3)

    def metric_goster(col, baslik, oran_kolon):
        ilk_deger = ilk_ay[oran_kolon]
        son_deger = son_ay[oran_kolon]
        fark = son_deger - ilk_deger
        col.metric(
            label=f"{baslik} ({son_ay['Dönem']})",
            value=f"%{son_deger:.2f}",
            delta=f"{fark:+.2f} Puan ({ilk_ay['Dönem']}'a göre)"
        )

    metric_goster(col_m, "🎀 Mamografi", "Mamografi Oranı (%)")
    metric_goster(col_s, "🧬 Serviks", "Serviks Oranı (%)")
    metric_goster(col_k, "🩺 Kolorektal", "Kolorektal Oranı (%)")

    st.markdown("---")
    st.markdown("#### 📋 Aylık Sayısal Özet Tablosu")
    gosterim_trend = trend_grup[['Dönem', 'Mamografi Gereken', 'Mamografi Yapılan', 'Mamografi Oranı (%)',
                                 'Serviks Gereken', 'Serviks Yapılan', 'Serviks Oranı (%)',
                                 'Kolorektal Gereken', 'Kolorektal Yapılan', 'Kolorektal Oranı (%)']].copy()
    gosterim_trend.index += 1

    st.dataframe(gosterim_trend.style.format({
        'Mamografi Gereken': "{:.0f}", 'Mamografi Yapılan': "{:.0f}", 'Mamografi Oranı (%)': "{:.2f}%",
        'Serviks Gereken': "{:.0f}", 'Serviks Yapılan': "{:.0f}", 'Serviks Oranı (%)': "{:.2f}%",
        'Kolorektal Gereken': "{:.0f}", 'Kolorektal Yapılan': "{:.0f}", 'Kolorektal Oranı (%)': "{:.2f}%"
    }), use_container_width=True)

    col_t1, col_t2 = st.columns(2)
    with col_t1:
        st.download_button(
            label="📥 Trend Tablosunu İndir (Excel)",
            data=get_excel(gosterim_trend),
            file_name=f"Aylik_Trend_Ozeti_{secilen_ilce}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="trend_excel_btn"
        )
    with col_t2:
        render_on_demand_pdf_button(
            df_pdf=gosterim_trend,
            title=f"{secilen_ilce} - Aylık Tarama Trend Raporu",
            file_name=f"Aylik_Trend_Ozeti_{secilen_ilce}.pdf",
            button_label="📄 Trend Tablosunu İndir (PDF)",
            key=f"trend_pdf_{secilen_ilce}_{'_'.join(sirali_temiz_aylar)}",
            ust_bilgi_b64=ust_bilgi_b64,
        )

    # --- BÖLÜM 2: SEÇİLİ AY ARALIĞINDA KÜMÜLATİF MATRİS & BİR ÖNCEKİ AYA GÖRE DEĞİŞİM ---
    st.markdown("---")
    st.subheader(f"🗓️ Seçili Ay Aralığında Aylık Oran Matrisi & Bir Önceki Aya Göre Değişim ({secilen_ilce})")
    st.caption(
        "Her sütunda ilgili ayın başarı oranı (%), ay isimleri arasındaki fark sütunlarında ise **bir önceki aya göre "
        "yüzde puan (puan) değişimi** gösterilmektedir. Satır bazında ise **İlk Ay → Son Ay** net değişimi hesaplanır."
    )

    if secilen_ilce == "Tüm İlçeler":
        varlik_adi = "İlçe"
        matris_grup_kolonlari = ['İlçe', 'Dosya (Ay)']
    else:
        varlik_adi = "ASM Adı"
        matris_grup_kolonlari = ['ASM Adı', 'Dosya (Ay)']

    matris_ham = trend_df_raw.groupby(matris_grup_kolonlari, as_index=False)[
        ['Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']
    ].sum()
    matris_ham['Dönem'] = matris_ham['Dosya (Ay)'].map(ay_etiket_haritasi)

    if len(sirali_temiz_aylar) >= 2:
        def _style_matrix_rate_cell(val):
            try:
                v = float(val)
                if pd.isna(v):
                    return ""
                if v >= 70.0:
                    return "background-color: #d4efdf; color: #145a32; font-weight: bold;"
                elif v >= 50.0:
                    return "background-color: #ebf5fb; color: #1b4f72;"
                return ""
            except Exception:
                return ""

        def _style_matrix_diff_cell(val):
            try:
                v = float(val)
                if pd.isna(v):
                    return ""
                if v > 0.005:
                    return "background-color: #eafaf1; color: #1e8449; font-weight: bold;"
                elif v < -0.005:
                    return "background-color: #fdedec; color: #c0392b; font-weight: bold;"
                return "color: #7f8c8d;"
            except Exception:
                return ""

        def render_tarama_matris_ve_degisim(tarama_turu):
            ger_c = f"{tarama_turu} Gereken"
            yap_c = f"{tarama_turu} Yapılan"

            sub = matris_ham[[varlik_adi, 'Dönem', ger_c, yap_c]].copy()
            sub['Oran'] = (sub[yap_c] / sub[ger_c] * 100.0).where(sub[ger_c] > 0, 0.0)

            piv_oran = sub.pivot(index=varlik_adi, columns='Dönem', values='Oran').reindex(columns=sirali_temiz_aylar)
            piv_yap = sub.pivot(index=varlik_adi, columns='Dönem', values=yap_c).reindex(columns=sirali_temiz_aylar).fillna(0)
            piv_ger = sub.pivot(index=varlik_adi, columns='Dönem', values=ger_c).reindex(columns=sirali_temiz_aylar).fillna(0)

            # En son aya göre yüksekten düşüğe sırala
            son_ay_col = sirali_temiz_aylar[-1]
            piv_oran = piv_oran.sort_values(by=son_ay_col, ascending=False, na_position='last')
            piv_yap = piv_yap.reindex(piv_oran.index)
            piv_ger = piv_ger.reindex(piv_oran.index)

            matris_out = pd.DataFrame(index=piv_oran.index)
            matris_out.index.name = varlik_adi

            rate_cols = []
            diff_cols = []

            for i, ay_lbl in enumerate(sirali_temiz_aylar):
                matris_out[ay_lbl] = piv_oran[ay_lbl]
                rate_cols.append(ay_lbl)
                if i > 0:
                    prev_lbl = sirali_temiz_aylar[i - 1]
                    diff_col_name = f"Δ ({prev_lbl} → {ay_lbl})"
                    matris_out[diff_col_name] = piv_oran[ay_lbl] - piv_oran[prev_lbl]
                    diff_cols.append(diff_col_name)

            ilk_lbl = sirali_temiz_aylar[0]
            son_lbl = sirali_temiz_aylar[-1]
            net_fark_col = f"Net Değişim ({ilk_lbl} → {son_lbl})"
            matris_out[net_fark_col] = piv_oran[son_lbl] - piv_oran[ilk_lbl]
            diff_cols.append(net_fark_col)

            # Tarama sayısı değişimi (İlk Ay Yapılan vs Son Ay Yapılan)
            ilk_yap_col = f"{ilk_lbl} Yapılan"
            son_yap_col = f"{son_lbl} Yapılan"
            sayi_fark_col = "Sayı Farkı"
            matris_out[ilk_yap_col] = piv_yap[ilk_lbl].apply(safe_int)
            matris_out[son_yap_col] = piv_yap[son_lbl].apply(safe_int)
            matris_out[sayi_fark_col] = matris_out[son_yap_col] - matris_out[ilk_yap_col]

            # Özet metrikler: Son ayda artan / azalan birim sayısı
            son_step_diff = piv_oran[son_lbl] - piv_oran[sirali_temiz_aylar[-2]]
            artan_sayisi = int((son_step_diff > 0.005).sum())
            azalan_sayisi = int((son_step_diff < -0.005).sum())
            sabit_sayisi = int(len(son_step_diff) - artan_sayisi - azalan_sayisi)

            c_m1, c_m2, c_m3 = st.columns(3)
            c_m1.metric(
                f"📈 Son Ayda Oranı Artan ({sirali_temiz_aylar[-2]} → {son_lbl})",
                f"{artan_sayisi} {varlik_adi}"
            )
            c_m2.metric(
                f"📉 Son Ayda Oranı Düşen ({sirali_temiz_aylar[-2]} → {son_lbl})",
                f"{azalan_sayisi} {varlik_adi}"
            )
            c_m3.metric(
                "➖ Değişmeyen",
                f"{sabit_sayisi} {varlik_adi}"
            )

            fmt_dict = {}
            for rc in rate_cols:
                fmt_dict[rc] = lambda x: f"%{x:.2f}" if pd.notna(x) else "-"
            for dc in diff_cols:
                fmt_dict[dc] = lambda x: f"{x:+.2f} puan" if pd.notna(x) else "-"
            fmt_dict[ilk_yap_col] = "{:.0f}"
            fmt_dict[son_yap_col] = "{:.0f}"
            fmt_dict[sayi_fark_col] = "{:+d}"

            styler = (
                matris_out.style
                .format(fmt_dict)
                .map(_style_matrix_rate_cell, subset=rate_cols)
                .map(_style_matrix_diff_cell, subset=diff_cols)
            )
            st.dataframe(styler, use_container_width=True)

            # Görsel karşılaştırma: Bir önceki aya göre en çok yükselen ve düşen 10
            valid_step = son_step_diff.dropna()
            if not valid_step.empty:
                top_inc = valid_step.sort_values(ascending=False).head(8)
                top_dec = valid_step.sort_values(ascending=True).head(8)
                comp_series = pd.concat([top_inc, top_dec]).drop_duplicates()
                comp_df = pd.DataFrame({
                    varlik_adi: comp_series.index,
                    'Puan Değişimi': comp_series.values
                }).sort_values('Puan Değişimi', ascending=True)
                comp_df['Durum'] = comp_df['Puan Değişimi'].apply(
                    lambda x: 'Artış (+)' if x >= 0 else 'Düşüş (-)'
                )

                fig_diff = px.bar(
                    comp_df,
                    x='Puan Değişimi',
                    y=varlik_adi,
                    orientation='h',
                    color='Durum',
                    text=comp_df['Puan Değişimi'].apply(lambda x: f"{x:+.2f}"),
                    title=f"{tarama_turu}: Son Ay ({sirali_temiz_aylar[-2]} → {son_lbl}) En Yüksek Puan Değişimleri",
                    color_discrete_map={'Artış (+)': '#1e8449', 'Düşüş (-)': '#c0392b'}
                )
                fig_diff.update_traces(textposition='outside')
                fig_diff.update_layout(
                    height=max(320, len(comp_df) * 28 + 110),
                    yaxis_title="",
                    xaxis_title="Başarı Oranı Değişimi (Yüzde Puan)"
                )
                st.plotly_chart(fig_diff, use_container_width=True)

            # Excel / PDF indirilebilir tablo
            export_df = matris_out.reset_index().copy()
            export_df.index += 1
            for rc in rate_cols:
                export_df[rc] = export_df[rc].apply(lambda x: f"%{x:.2f}" if pd.notna(x) else "-")
            for dc in diff_cols:
                export_df[dc] = export_df[dc].apply(lambda x: f"{x:+.2f}" if pd.notna(x) else "-")

            c_ex, c_pd = st.columns(2)
            with c_ex:
                st.download_button(
                    label=f"📥 {tarama_turu} Aylık Değişim Matrisi (Excel)",
                    data=get_excel(export_df),
                    file_name=f"{tarama_turu}_Aylik_Degisim_Matrisi_{secilen_ilce}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"matris_ex_{tarama_turu}_{secilen_ilce}"
                )
            with c_pd:
                render_on_demand_pdf_button(
                    df_pdf=export_df,
                    title=f"{secilen_ilce} - {tarama_turu} Aylık Oran ve Değişim Matrisi",
                    file_name=f"{tarama_turu}_Aylik_Degisim_Matrisi_{secilen_ilce}.pdf",
                    button_label=f"📄 {tarama_turu} Aylık Değişim Matrisi (PDF)",
                    key=f"matris_pdf_{tarama_turu}_{secilen_ilce}_{'_'.join(sirali_temiz_aylar)}",
                    ust_bilgi_b64=ust_bilgi_b64,
                )

        m_tab1, m_tab2, m_tab3 = st.tabs([
            "🎀 Mamografi",
            "🧬 Serviks",
            "🩺 Kolorektal"
        ])
        with m_tab1:
            render_tarama_matris_ve_degisim("Mamografi")
        with m_tab2:
            render_tarama_matris_ve_degisim("Serviks")
        with m_tab3:
            render_tarama_matris_ve_degisim("Kolorektal")


@st.fragment
def render_acil_mudahale_fragment(df_filtrelenmis_ay, secilen_ilce, ust_bilgi_b64, period_hints=None):
    st.subheader(f"🚨 Acil Müdahale / Sıfır Tarama Yapan AHB Birimleri ({secilen_ilce})")
    st.info(
        "Hedef nüfusu (Gereken Tarama > 0) bulunmasına rağmen seçili aylarda **hiç tarama yapmamış (Yapılan = 0)** "
        "olan birimler aşağıda **tarama türlerine göre ayrı ayrı** listelenmektedir. "
        "Birden fazla ayda sıfır tarama yapan birimler **tek satırda** birleştirilerek hangi aylarda sıfır çektiği yan sütunda gösterilir."
    )

    acil_df = df_filtrelenmis_ay.copy()
    if secilen_ilce != "Tüm İlçeler":
        acil_df = acil_df[acil_df['İlçe'] == secilen_ilce]

    def clean_month_name_acil(filename):
        return _parse_month_components(filename, coverpage_period=(period_hints or {}).get(filename))[2]

    def acil_tarama_tablosu_goster(tarama_turu):
        ger_col = f"{tarama_turu} Gereken"
        yap_col = f"{tarama_turu} Yapılan"

        df_zero = acil_df[(acil_df[ger_col] > 0) & (acil_df[yap_col] == 0)].copy()

        if df_zero.empty:
            st.success(f"🎉 Harika! Seçilen kriterlerde **{tarama_turu}** taramasında sıfır çekim yapan birim bulunmuyor.")
            return

        sirali_ay_dosyalari = sort_month_labels(df_zero['Dosya (Ay)'].unique().tolist(), period_hints=period_hints)
        ay_sira_map = {a: i for i, a in enumerate(sirali_ay_dosyalari)}
        df_zero['_AySira'] = df_zero['Dosya (Ay)'].map(ay_sira_map)
        df_zero = df_zero.sort_values(['İlçe', 'ASM Adı', 'Birim Adı', '_AySira'])

        df_birim_ozet = df_zero.groupby(['İlçe', 'ASM Adı', 'Birim Adı', 'Birim ID'], as_index=False).agg(
            Sıfır_Ay_Sayısı=('Dosya (Ay)', 'nunique'),
            Sıfır_Tarama_Ayları=('Dosya (Ay)', lambda s: ", ".join(clean_month_name_acil(x) for x in dict.fromkeys(s))),
            Toplam_Gereken_Tarama=(ger_col, 'sum')
        )

        df_birim_ozet = df_birim_ozet.sort_values(
            by=['Sıfır_Ay_Sayısı', 'Toplam_Gereken_Tarama', 'İlçe', 'Birim Adı'],
            ascending=[False, False, True, True]
        ).reset_index(drop=True)
        df_birim_ozet.index += 1

        st.warning(
            f"⚠️ **{tarama_turu}** taramasında toplam **{len(df_birim_ozet)}** birimin "
            f"(toplam **{len(df_zero)}** aylık kayıt) hiç tarama yapmadığı tespit edildi."
        )

        styler_acil = df_birim_ozet.style.format({
            'Birim ID': "{:.0f}",
            'Sıfır_Ay_Sayısı': "{:.0f}",
            'Toplam_Gereken_Tarama': "{:.0f}"
        })
        st.dataframe(styler_acil, use_container_width=True)

        c1, c2 = st.columns(2)
        with c1:
            st.download_button(
                label=f"📥 {tarama_turu} Sıfır Tarama Listesi (Excel)",
                data=get_excel(df_birim_ozet),
                file_name=f"Sifir_Tarama_{tarama_turu}_{secilen_ilce}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"acil_ex_{tarama_turu}_{secilen_ilce}"
            )
        with c2:
            render_on_demand_pdf_button(
                df_pdf=df_birim_ozet,
                title=f"{secilen_ilce} - {tarama_turu} Taraması Sıfır Olan Birimler",
                file_name=f"Sifir_Tarama_{tarama_turu}_{secilen_ilce}.pdf",
                button_label=f"📄 {tarama_turu} Sıfır Tarama Listesi (PDF)",
                key=f"acil_pdf_{tarama_turu}_{secilen_ilce}",
                ust_bilgi_b64=ust_bilgi_b64,
            )

    tab_a1, tab_a2, tab_a3 = st.tabs([
        "🎀 Mamografi Sıfır Taramalar",
        "🧬 Serviks Sıfır Taramalar",
        "🩺 Kolorektal Sıfır Taramalar"
    ])
    with tab_a1:
        acil_tarama_tablosu_goster("Mamografi")
    with tab_a2:
        acil_tarama_tablosu_goster("Serviks")
    with tab_a3:
        acil_tarama_tablosu_goster("Kolorektal")


# --- ARAYÜZ VE YAN MENÜ ---
st.title("📊 KAN-TAR Analiz ve Raporlama Sistemi")
st.markdown("İstanbul İlçe Sağlık Müdürlükleri ve ASM Bazlı Kanser Tarama (Mamografi, Serviks, Kolorektal) Performans Paneli")

st.sidebar.header("1. Veri Yükleme")
yuklenen_dosyalar = st.sidebar.file_uploader("KAN-TAR Excel Dosyalarını Yükleyin", type=["xlsx", "xls"], accept_multiple_files=True)
yuklenen_1bas_mamo_dosyalar = st.sidebar.file_uploader(
    "1. Basamak Mamografi Excel Dosyasını Yükleyin",
    type=["xlsx", "xls"],
    accept_multiple_files=True,
    key="birinci_basamak_mamo_uploader",
)

birinci_basamak_bundle = None
birinci_basamak_map = None
if yuklenen_1bas_mamo_dosyalar:
    try:
        birinci_basamak_bundle = load_birinci_basamak_mamografi(yuklenen_1bas_mamo_dosyalar)
        birinci_basamak_map = dict(birinci_basamak_bundle["total_counts"])
        toplam_1bas_aktif = sum(birinci_basamak_map.values())
        kapsam_labels = birinci_basamak_bundle.get("detected_labels", [])
        kapsam_metni = f" | Kapsam: {', '.join(kapsam_labels)}" if kapsam_labels else ""
        if birinci_basamak_bundle.get("is_raw_data"):
            st.sidebar.success(
                f"✅ 1. Basamak Mamografi ham verisi işlendi{kapsam_metni} "
                f"(İlçe Aktif Çekim: {toplam_1bas_aktif:,} | Toplam Kayıt: {birinci_basamak_bundle['toplam_kayit']:,} | İptal: {birinci_basamak_bundle['iptal_sayisi']:,})"
            )
            if birinci_basamak_bundle.get("eslesmeyen_kurumlar"):
                st.sidebar.warning(
                    f"⚠️ İlçe eşleşmesi bulunamayan kurum(lar): {', '.join(birinci_basamak_bundle['eslesmeyen_kurumlar'])}"
                )
        else:
            st.sidebar.success(
                f"✅ 1. Basamak Mamografi özeti yüklendi{kapsam_metni} (Toplam Aktif İşlem: {toplam_1bas_aktif:,})"
            )
    except Exception as e:
        st.sidebar.error(f"1. Basamak Mamografi dosyası okunamadı: {e}")

yuklenen_1bas_hpv_dosyalar = st.sidebar.file_uploader(
    "1. Basamak HPV Tarama Excel Dosyasını Yükleyin",
    type=["xlsx", "xls"],
    accept_multiple_files=True,
    key="birinci_basamak_hpv_uploader",
)

birinci_basamak_hpv_map = None
if yuklenen_1bas_hpv_dosyalar:
    try:
        birinci_basamak_hpv_map = load_birinci_basamak_hpv(yuklenen_1bas_hpv_dosyalar)
        toplam_1bas_hpv_aktif = sum(birinci_basamak_hpv_map.values())
        st.sidebar.success(f"✅ 1. Basamak HPV Taraması yüklendi (Toplam Tarama: {toplam_1bas_hpv_aktif:,})")
    except Exception as e:
        st.sidebar.error(f"1. Basamak HPV Tarama dosyası okunamadı: {e}")

asm_mapping, ilce_mapping, aktif_eslestirme_adi = get_active_asm_mapping()
ust_bilgi_b64 = get_ust_bilgi_base64()
kantar_logo_b64 = get_kantar_logo_base64()

with st.sidebar.expander("📝 Bilgi Notu Künye Bilgileri"):
    hazirlayan_birim_input = st.text_input("Hazırlayan Birim", value="Kanser Tarama ve Önleme Programları Birimi")
    sunulacak_makam_input = st.text_input("Sunulacak Makam", value="İl Sağlık Müdürlüğü Makamına")

if yuklenen_dosyalar:
    try:
        df_ham = load_data(yuklenen_dosyalar, asm_mapping, ilce_mapping)
        period_hints = build_period_hints_from_df(df_ham)
        
        st.sidebar.header("2. Filtreleme Seçenekleri")
        
        with st.sidebar.form(key="filtre_form"):
            ay_secenekleri = sort_month_labels(df_ham['Dosya (Ay)'].unique().tolist(), period_hints=period_hints)
            secilen_aylar = st.multiselect("Analiz Edilecek Ayları Seçin", options=ay_secenekleri, default=ay_secenekleri)
            
            st.markdown("---")
            
            ilce_secenekleri = ["Tüm İlçeler"] + sorted(df_ham['İlçe'].unique().tolist())
            secilen_ilce = st.selectbox("İlçe Seçin", ilce_secenekleri)
            
            st.markdown("---")
            
            st.subheader("3. Oran Filtresi (ASM ve Birimler İçin)")
            min_oran, max_oran = st.slider(
                "Gösterilecek Başarı Oranı Aralığı (%)",
                min_value=0, max_value=100, value=(0, 100), step=1
            )
            
            calistir_butonu = st.form_submit_button(label="Çalıştır 🚀")

        if secilen_aylar:
            if birinci_basamak_bundle is not None:
                birinci_basamak_map, eslesen_1bas_aylar = resolve_birinci_basamak_mamografi_for_periods(
                    birinci_basamak_bundle,
                    secilen_aylar=secilen_aylar,
                    period_hints=period_hints,
                )
                if birinci_basamak_bundle.get("detected_labels"):
                    if eslesen_1bas_aylar:
                        st.sidebar.caption(
                            f"📌 1. Basamak Mamografi Aktif Dönem: {', '.join(eslesen_1bas_aylar)} "
                            f"(Aktif Çekim: {sum(birinci_basamak_map.values()):,})"
                        )
                    else:
                        st.sidebar.warning(
                            f"⚠️ Seçili aylar için 1. Basamak Mamografi verisinde kayıt bulunamadı "
                            f"(Yüklü veri kapsamı: {', '.join(birinci_basamak_bundle['detected_labels'])})."
                        )
            df_filtrelenmis_ay = df_ham[df_ham['Dosya (Ay)'].isin(secilen_aylar)]
            kapsam_dosya_eki = _build_kapsam_filename_suffix(secilen_aylar, period_hints=period_hints)
            kapsam_suffix = f"_{kapsam_dosya_eki}" if kapsam_dosya_eki else ""
            
            agg_funcs = {
                'Birim ID': 'first',
                'İlçe': 'first',
                'ASM Adı': 'first',
                'Mamografi Gereken': 'sum', 'Mamografi Yapılan': 'sum',
                'Serviks Gereken': 'sum', 'Serviks Yapılan': 'sum',
                'Kolorektal Gereken': 'sum', 'Kolorektal Yapılan': 'sum'
            }
            df = df_filtrelenmis_ay.groupby('Birim Adı').agg(agg_funcs).reset_index()

            for t in ['Mamografi', 'Serviks', 'Kolorektal']:
                df[f'{t} Oranı (%)'] = (df[f'{t} Yapılan'] / df[f'{t} Gereken'] * 100).where(df[f'{t} Gereken'] > 0, 0.0)

            tab1, tab2, tab3, tab4, tab5, tab6, tab7 = st.tabs([
                "🎀 Mamografi Taraması", 
                "🧬 Serviks Taraması", 
                "🩺 Kolorektal Taraması",
                "📑 İlçe Bazlı Rapor (PDF)",
                "📈 Aylık Trend & Karşılaştırma",
                "🚨 Acil Müdahale / Sıfır Taramalar",
                "⚠️ ASM Eşleşmesi Bulunamayanlar"
            ])

            # --- TARAMA SEKMELERİ FONKSİYONU ---
            def tablo_goster(tarama_turu):
                gereken_kolon = f'{tarama_turu} Gereken'
                yapilan_kolon = f'{tarama_turu} Yapılan'
                oran_kolon = f'{tarama_turu} Oranı (%)'

                cmap_secimi = {
                    'Mamografi': 'Blues',
                    'Serviks': 'Purples',
                    'Kolorektal': 'Greens'
                }.get(tarama_turu, 'Blues')

                st.subheader(f"📍 İlçe Bazlı Özet ({tarama_turu}) - İstanbul Geneli Sıralaması")
                ilce_grup = df.groupby('İlçe')[[gereken_kolon, yapilan_kolon]].sum().reset_index()
                ilce_grup[oran_kolon] = (
                    (ilce_grup[yapilan_kolon] / ilce_grup[gereken_kolon] * 100)
                    .where(ilce_grup[gereken_kolon] > 0, 0.0)
                )
                ilce_grup = ilce_grup.sort_values(by=[oran_kolon, yapilan_kolon, 'İlçe'], ascending=[False, False, True]).reset_index(drop=True)
                ilce_grup['İstanbul Sırası'] = ilce_grup.index + 1

                # Mamografi sekmesinde 1. Basamak Mamografi dosyası yüklendiyse yan sütun olarak ekle
                has_1bas_mamo = (tarama_turu == "Mamografi" and isinstance(birinci_basamak_map, dict))
                if has_1bas_mamo:
                    ilce_grup['1. Basamak Mamografi'] = ilce_grup['İlçe'].map(
                        lambda x: safe_int(birinci_basamak_map.get(x, 0))
                    )
                    ilce_grup['1. Basamak Oran (%)'] = (
                        (ilce_grup['1. Basamak Mamografi'] / ilce_grup[gereken_kolon] * 100)
                        .where(ilce_grup[gereken_kolon] > 0, 0.0)
                    )
                    ilce_grup['1. Basamak İstanbul Sırası'] = (
                        ilce_grup['1. Basamak Oran (%)']
                        .rank(ascending=False, method='min')
                        .astype(int)
                    )

                # Serviks sekmesinde 1. Basamak HPV dosyası yüklendiyse yan sütun olarak ekle
                has_1bas_hpv = (tarama_turu == "Serviks" and isinstance(birinci_basamak_hpv_map, dict))
                if has_1bas_hpv:
                    ilce_grup['1. Basamak HPV'] = ilce_grup['İlçe'].map(
                        lambda x: safe_int(birinci_basamak_hpv_map.get(x, 0))
                    )
                    ilce_grup['1. Basamak HPV Oran (%)'] = (
                        (ilce_grup['1. Basamak HPV'] / ilce_grup[gereken_kolon] * 100)
                        .where(ilce_grup[gereken_kolon] > 0, 0.0)
                    )
                    ilce_grup['1. Basamak HPV İstanbul Sırası'] = (
                        ilce_grup['1. Basamak HPV Oran (%)']
                        .rank(ascending=False, method='min')
                        .astype(int)
                    )

                if secilen_ilce != "Tüm İlçeler":
                    gosterim_ilce = ilce_grup[ilce_grup['İlçe'] == secilen_ilce].copy()
                    ilce_baslik = secilen_ilce
                else:
                    gosterim_ilce = ilce_grup.copy()
                    ilce_baslik = "Tüm İlçeler"

                gosterim_ilce = gosterim_ilce.reset_index(drop=True)
                gosterim_ilce.index += 1

                ilce_fmt_dict = {
                    gereken_kolon: "{:.0f}",
                    yapilan_kolon: "{:.0f}",
                    oran_kolon: "{:.2f}%",
                    'İstanbul Sırası': "{:.0f}",
                }
                if has_1bas_mamo:
                    ilce_fmt_dict['1. Basamak Mamografi'] = "{:.0f}"
                    ilce_fmt_dict['1. Basamak Oran (%)'] = "{:.2f}%"
                    ilce_fmt_dict['1. Basamak İstanbul Sırası'] = "{:.0f}"
                if has_1bas_hpv:
                    ilce_fmt_dict['1. Basamak HPV'] = "{:.0f}"
                    ilce_fmt_dict['1. Basamak HPV Oran (%)'] = "{:.2f}%"
                    ilce_fmt_dict['1. Basamak HPV İstanbul Sırası'] = "{:.0f}"

                st.dataframe(style_gradient_safe(gosterim_ilce.style.format(ilce_fmt_dict), oran_kolon, cmap_secimi), use_container_width=True)

                c1, c2 = st.columns(2)
                with c1:
                    st.download_button(label="📥 İlçe Özeti İndir (Excel)", data=get_excel(gosterim_ilce), file_name=f"{tarama_turu}_Ilce_Ozeti{kapsam_suffix}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key=f"{tarama_turu}_ilce_ex")
                with c2:
                    render_on_demand_pdf_button(
                        df_pdf=gosterim_ilce,
                        title=f"{ilce_baslik} - {tarama_turu} İlçe Özeti",
                        file_name=f"{tarama_turu}_Ilce_Ozeti{kapsam_suffix}.pdf",
                        button_label="📄 İlçe Özeti İndir (PDF)",
                        key=f"{tarama_turu}_ilce_pdf_{secilen_ilce}",
                        ust_bilgi_b64=ust_bilgi_b64,
                    )

                # --- 1. BASAMAK MAMOGRAFİ İLÇE BAŞARI SIRALAMASI VE GRAFİĞİ ---
                if has_1bas_mamo:
                    st.markdown("---")
                    st.subheader(f"🏥 1. Basamak Mamografi İlçe Başarı Sıralaması ({ilce_baslik})")

                    tum_ilce_mamo = df.groupby('İlçe', as_index=False)[['Mamografi Gereken', 'Mamografi Yapılan']].sum()
                    tum_ilce_mamo['1. Basamak Mamografi'] = tum_ilce_mamo['İlçe'].map(
                        lambda x: safe_int(birinci_basamak_map.get(x, 0))
                    )
                    tum_ilce_mamo['1. Basamak Oran (%)'] = (
                        (tum_ilce_mamo['1. Basamak Mamografi'] / tum_ilce_mamo['Mamografi Gereken'] * 100)
                        .where(tum_ilce_mamo['Mamografi Gereken'] > 0, 0.0)
                    )
                    tum_ilce_mamo = tum_ilce_mamo.sort_values(
                        by=['1. Basamak Oran (%)', '1. Basamak Mamografi', 'İlçe'],
                        ascending=[False, False, True],
                    ).reset_index(drop=True)
                    tum_ilce_mamo['1. Basamak İstanbul Sırası'] = tum_ilce_mamo.index + 1

                    if secilen_ilce != "Tüm İlçeler":
                        gosterim_1bas = tum_ilce_mamo[tum_ilce_mamo['İlçe'] == secilen_ilce].copy()
                    else:
                        gosterim_1bas = tum_ilce_mamo.copy()

                    b1_top_ger = gosterim_1bas['Mamografi Gereken'].sum()
                    b1_top_yap = gosterim_1bas['1. Basamak Mamografi'].sum()
                    b1_genel_oran = (b1_top_yap / b1_top_ger * 100) if b1_top_ger > 0 else 0.0

                    m1_b1, m2_b1, m3_b1 = st.columns(3)
                    m1_b1.metric("Mamografi Hedef Nüfus", f"{int(b1_top_ger):,}".replace(",", "."))
                    m2_b1.metric("1. Basamak Mamografi Çekimi", f"{int(b1_top_yap):,}".replace(",", "."))
                    m3_b1.metric("1. Basamak Mamografi Oranı", f"%{b1_genel_oran:.2f}")

                    if secilen_ilce == "Tüm İlçeler" and not gosterim_1bas.empty:
                        fig_1bas = px.bar(
                            gosterim_1bas.iloc[::-1],
                            x='1. Basamak Oran (%)',
                            y='İlçe',
                            orientation='h',
                            text=gosterim_1bas.iloc[::-1]['1. Basamak Oran (%)'].apply(
                                lambda x: f"%{x:.2f}"
                            ),
                            title="İlçelere Göre 1. Basamak Mamografi Başarı Oranları (%)",
                            color='1. Basamak Oran (%)',
                            color_continuous_scale='Tealgrn',
                        )
                        fig_1bas.update_traces(textposition="outside")
                        fig_1bas.update_layout(
                            height=max(420, len(gosterim_1bas) * 24 + 120),
                            yaxis_title="",
                            xaxis_title="1. Basamak Başarı Oranı (%)",
                            coloraxis_showscale=False,
                        )
                        st.plotly_chart(fig_1bas, use_container_width=True)

                    tablo_1bas = gosterim_1bas[[
                        'İlçe', 'Mamografi Gereken', '1. Basamak Mamografi', '1. Basamak Oran (%)', '1. Basamak İstanbul Sırası'
                    ]].reset_index(drop=True)
                    tablo_1bas.index += 1

                    fmt_1bas = {
                        'Mamografi Gereken': "{:.0f}",
                        '1. Basamak Mamografi': "{:.0f}",
                        '1. Basamak Oran (%)': "{:.2f}%",
                        '1. Basamak İstanbul Sırası': "{:.0f}",
                    }
                    st.dataframe(
                        style_gradient_safe(tablo_1bas.style.format(fmt_1bas), '1. Basamak Oran (%)', 'Blues'),
                        use_container_width=True,
                    )

                    c1_b1, c2_b1 = st.columns(2)
                    with c1_b1:
                        st.download_button(
                            label="📥 1. Basamak Mamografi Sıralaması İndir (Excel)",
                            data=get_excel(tablo_1bas),
                            file_name=f"1_Basamak_Mamografi_Ilce_Siralama{kapsam_suffix}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key="mamografi_1bas_ilce_ex"
                        )
                    with c2_b1:
                        render_on_demand_pdf_button(
                            df_pdf=tablo_1bas,
                            title=f"{ilce_baslik} - 1. Basamak Mamografi İlçe Sıralaması",
                            file_name=f"1_Basamak_Mamografi_Ilce_Siralama{kapsam_suffix}.pdf",
                            button_label="📄 1. Basamak Mamografi Sıralaması İndir (PDF)",
                            key=f"mamografi_1bas_ilce_pdf_{secilen_ilce}",
                            ust_bilgi_b64=ust_bilgi_b64,
                        )

                # --- 1. BASAMAK HPV İLÇE BAŞARI SIRALAMASI VE GRAFİĞİ ---
                if has_1bas_hpv:
                    st.markdown("---")
                    st.subheader(f"🧬 1. Basamak HPV İlçe Başarı Sıralaması ({ilce_baslik})")

                    tum_ilce_hpv = df.groupby('İlçe', as_index=False)[['Serviks Gereken', 'Serviks Yapılan']].sum()
                    tum_ilce_hpv['1. Basamak HPV'] = tum_ilce_hpv['İlçe'].map(
                        lambda x: safe_int(birinci_basamak_hpv_map.get(x, 0))
                    )
                    tum_ilce_hpv['1. Basamak HPV Oran (%)'] = (
                        (tum_ilce_hpv['1. Basamak HPV'] / tum_ilce_hpv['Serviks Gereken'] * 100)
                        .where(tum_ilce_hpv['Serviks Gereken'] > 0, 0.0)
                    )
                    tum_ilce_hpv = tum_ilce_hpv.sort_values(
                        by=['1. Basamak HPV Oran (%)', '1. Basamak HPV', 'İlçe'],
                        ascending=[False, False, True],
                    ).reset_index(drop=True)
                    tum_ilce_hpv['1. Basamak HPV İstanbul Sırası'] = tum_ilce_hpv.index + 1

                    if secilen_ilce != "Tüm İlçeler":
                        gosterim_1bas_hpv = tum_ilce_hpv[tum_ilce_hpv['İlçe'] == secilen_ilce].copy()
                    else:
                        gosterim_1bas_hpv = tum_ilce_hpv.copy()

                    b1_hpv_top_ger = gosterim_1bas_hpv['Serviks Gereken'].sum()
                    b1_hpv_top_yap = gosterim_1bas_hpv['1. Basamak HPV'].sum()
                    b1_hpv_genel_oran = (b1_hpv_top_yap / b1_hpv_top_ger * 100) if b1_hpv_top_ger > 0 else 0.0

                    m1_hpv, m2_hpv, m3_hpv = st.columns(3)
                    m1_hpv.metric("Serviks Hedef Nüfus", f"{int(b1_hpv_top_ger):,}".replace(",", "."))
                    m2_hpv.metric("1. Basamak HPV Taraması", f"{int(b1_hpv_top_yap):,}".replace(",", "."))
                    m3_hpv.metric("1. Basamak HPV Oranı", f"%{b1_hpv_genel_oran:.2f}")

                    if secilen_ilce == "Tüm İlçeler" and not gosterim_1bas_hpv.empty:
                        fig_1bas_hpv = px.bar(
                            gosterim_1bas_hpv.iloc[::-1],
                            x='1. Basamak HPV Oran (%)',
                            y='İlçe',
                            orientation='h',
                            text=gosterim_1bas_hpv.iloc[::-1]['1. Basamak HPV Oran (%)'].apply(
                                lambda x: f"%{x:.2f}"
                            ),
                            title="İlçelere Göre 1. Basamak HPV Başarı Oranları (%)",
                            color='1. Basamak HPV Oran (%)',
                            color_continuous_scale='Purples',
                        )
                        fig_1bas_hpv.update_traces(textposition="outside")
                        fig_1bas_hpv.update_layout(
                            height=max(420, len(gosterim_1bas_hpv) * 24 + 120),
                            yaxis_title="",
                            xaxis_title="1. Basamak HPV Başarı Oranı (%)",
                            coloraxis_showscale=False,
                        )
                        st.plotly_chart(fig_1bas_hpv, use_container_width=True)

                    tablo_1bas_hpv = gosterim_1bas_hpv[[
                        'İlçe', 'Serviks Gereken', '1. Basamak HPV', '1. Basamak HPV Oran (%)', '1. Basamak HPV İstanbul Sırası'
                    ]].reset_index(drop=True)
                    tablo_1bas_hpv.index += 1

                    fmt_1bas_hpv = {
                        'Serviks Gereken': "{:.0f}",
                        '1. Basamak HPV': "{:.0f}",
                        '1. Basamak HPV Oran (%)': "{:.2f}%",
                        '1. Basamak HPV İstanbul Sırası': "{:.0f}",
                    }
                    st.dataframe(
                        style_gradient_safe(tablo_1bas_hpv.style.format(fmt_1bas_hpv), '1. Basamak HPV Oran (%)', 'Purples'),
                        use_container_width=True,
                    )

                    c1_hpv, c2_hpv = st.columns(2)
                    with c1_hpv:
                        st.download_button(
                            label="📥 1. Basamak HPV Sıralaması İndir (Excel)",
                            data=get_excel(tablo_1bas_hpv),
                            file_name=f"1_Basamak_HPV_Ilce_Siralama{kapsam_suffix}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key="serviks_1bas_hpv_ilce_ex"
                        )
                    with c2_hpv:
                        render_on_demand_pdf_button(
                            df_pdf=tablo_1bas_hpv,
                            title=f"{ilce_baslik} - 1. Basamak HPV İlçe Sıralaması",
                            file_name=f"1_Basamak_HPV_Ilce_Siralama{kapsam_suffix}.pdf",
                            button_label="📄 1. Basamak HPV Sıralaması İndir (PDF)",
                            key=f"serviks_1bas_hpv_ilce_pdf_{secilen_ilce}",
                            ust_bilgi_b64=ust_bilgi_b64,
                        )

                st.markdown("---")

                if secilen_ilce != "Tüm İlçeler":
                    df_filtered = df[df['İlçe'] == secilen_ilce].copy()
                else:
                    df_filtered = df.copy()

                st.subheader(f"🏥 ASM Bazlı Özet ({tarama_turu}) - [{min_oran}% - {max_oran}% Aralığı]")
                asm_grup = df_filtered.groupby(['İlçe', 'ASM Adı'])[[gereken_kolon, yapilan_kolon]].sum().reset_index()
                asm_grup[oran_kolon] = (
                    (asm_grup[yapilan_kolon] / asm_grup[gereken_kolon] * 100)
                    .where(asm_grup[gereken_kolon] > 0, 0.0)
                )
                asm_grup = asm_grup[(asm_grup[oran_kolon] >= min_oran) & (asm_grup[oran_kolon] <= max_oran)]
                asm_grup = asm_grup.sort_values(by=[oran_kolon, yapilan_kolon], ascending=[False, False]).reset_index(drop=True)
                asm_grup.index += 1

                st.write(f"Filtreye uyan ASM sayısı: **{len(asm_grup)}**")
                st.dataframe(style_gradient_safe(asm_grup.style.format({gereken_kolon: "{:.0f}", yapilan_kolon: "{:.0f}", oran_kolon: "{:.2f}%"}), oran_kolon, cmap_secimi), use_container_width=True)

                c3, c4 = st.columns(2)
                with c3:
                    st.download_button(label="📥 ASM Özeti İndir (Excel)", data=get_excel(asm_grup), file_name=f"{tarama_turu}_ASM_Ozeti{kapsam_suffix}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key=f"{tarama_turu}_asm_ex")
                with c4:
                    render_on_demand_pdf_button(
                        df_pdf=asm_grup,
                        title=f"{ilce_baslik} - {tarama_turu} ASM Özeti",
                        file_name=f"{tarama_turu}_ASM_Ozeti{kapsam_suffix}.pdf",
                        button_label="📄 ASM Özeti İndir (PDF)",
                        key=f"{tarama_turu}_asm_pdf_{secilen_ilce}_{min_oran}_{max_oran}",
                        ust_bilgi_b64=ust_bilgi_b64,
                    )

                st.markdown("---")

                st.subheader(f"👨‍⚕️ AHB (Birim) Bazlı Detaylar ({tarama_turu}) - [{min_oran}% - {max_oran}% Aralığı]")
                birim_df = df_filtered[['İlçe', 'ASM Adı', 'Birim Adı', 'Birim ID', gereken_kolon, yapilan_kolon, oran_kolon]].copy()
                birim_df = birim_df[(birim_df[oran_kolon] >= min_oran) & (birim_df[oran_kolon] <= max_oran)]
                birim_df = birim_df.sort_values(by=[oran_kolon, yapilan_kolon], ascending=[False, False]).reset_index(drop=True)
                birim_df.index += 1

                st.write(f"Filtreye uyan AHB sayısı: **{len(birim_df)}**")
                st.dataframe(style_gradient_safe(birim_df.style.format({'Birim ID': "{:.0f}", gereken_kolon: "{:.0f}", yapilan_kolon: "{:.0f}", oran_kolon: "{:.2f}%"}), oran_kolon, cmap_secimi), use_container_width=True)

                c5, c6 = st.columns(2)
                with c5:
                    st.download_button(label="📥 AHB Detay İndir (Excel)", data=get_excel(birim_df), file_name=f"{tarama_turu}_AHB_Detay{kapsam_suffix}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key=f"{tarama_turu}_birim_ex")
                with c6:
                    render_on_demand_pdf_button(
                        df_pdf=birim_df,
                        title=f"{ilce_baslik} - {tarama_turu} AHB Detayları",
                        file_name=f"{tarama_turu}_AHB_Detay{kapsam_suffix}.pdf",
                        button_label="📄 AHB Detay İndir (PDF)",
                        key=f"{tarama_turu}_birim_pdf_{secilen_ilce}_{min_oran}_{max_oran}",
                        ust_bilgi_b64=ust_bilgi_b64,
                    )

            with tab1:
                tablo_goster("Mamografi")
            with tab2:
                tablo_goster("Serviks")
            with tab3:
                tablo_goster("Kolorektal")
            with tab4:
                render_ilce_bazli_rapor_fragment(
                    df=df,
                    df_filtrelenmis_ay=df_filtrelenmis_ay,
                    secilen_ilce=secilen_ilce,
                    secilen_aylar=secilen_aylar,
                    ust_bilgi_b64=ust_bilgi_b64,
                    kantar_logo_b64=kantar_logo_b64,
                    hazirlayan_birim=hazirlayan_birim_input,
                    sunulacak_makam=sunulacak_makam_input,
                    birinci_basamak_map=birinci_basamak_map,
                    birinci_basamak_hpv_map=birinci_basamak_hpv_map,
                    period_hints=period_hints,
                )
            with tab5:
                render_aylik_trend_fragment(
                    df_filtrelenmis_ay=df_filtrelenmis_ay,
                    secilen_ilce=secilen_ilce,
                    secilen_aylar=secilen_aylar,
                    ust_bilgi_b64=ust_bilgi_b64,
                    period_hints=period_hints,
                )
            with tab6:
                render_acil_mudahale_fragment(
                    df_filtrelenmis_ay=df_filtrelenmis_ay,
                    secilen_ilce=secilen_ilce,
                    ust_bilgi_b64=ust_bilgi_b64,
                    period_hints=period_hints,
                )
            with tab7:
                st.subheader("⚠️ ASM Eşleşmesi Bulunamayan AHB Birimleri")
                if not asm_mapping:
                    st.error(
                        "GitHub deposunda `ilce_asm_ahb` Excel dosyası bulunamadı veya okunamadı. "
                        "Lütfen depoya `ilce_asm_ahb.xlsx` dosyasını ekleyin."
                    )
                else:
                    eslesmeyen_ham = df_filtrelenmis_ay[df_filtrelenmis_ay['ASM Adı'] == "ASM Eşleşmesi Yok"].copy()
                    if secilen_ilce != "Tüm İlçeler":
                        eslesmeyen_ham = eslesmeyen_ham[eslesmeyen_ham['İlçe'] == secilen_ilce]

                    if eslesmeyen_ham.empty:
                        st.success(
                            f"🎉 Harika! Seçilen kapsamda `{aktif_eslestirme_adi}` listesindeki tüm AHB birimleri "
                            "başarıyla ASM'leri ile eşleşti."
                        )
                    else:
                        eslesmeyen_ozet = eslesmeyen_ham.groupby(['İlçe', 'Birim Adı', 'Birim ID'], as_index=False).agg(
                            Görüldüğü_Ay_Sayısı=('Dosya (Ay)', 'nunique'),
                            Aylar=('Dosya (Ay)', lambda s: _format_aylar_tek_tek(list(dict.fromkeys(s)), period_hints=period_hints)),
                        )
                        eslesmeyen_ozet = eslesmeyen_ozet.sort_values(['İlçe', 'Birim Adı']).reset_index(drop=True)
                        eslesmeyen_ozet.index += 1

                        st.warning(
                            f"⚠️ `{aktif_eslestirme_adi}` listesinde ASM karşılığı bulunmayan **{len(eslesmeyen_ozet)}** adet AHB birimi tespit edildi. "
                            "Aşağıdaki listeyi indirip eşleştirme tablonuzu güncelleyebilirsiniz."
                        )
                        st.dataframe(eslesmeyen_ozet, use_container_width=True)

                        c_e1, c_e2 = st.columns(2)
                        with c_e1:
                            st.download_button(
                                label="📥 Eşleşmeyen AHB Listesi (Excel)",
                                data=get_excel(eslesmeyen_ozet),
                                file_name=f"ASM_Eslesmesi_Bulunamayan_AHB{kapsam_suffix}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key="eslesmeyen_ahb_ex",
                            )
                        with c_e2:
                            render_on_demand_pdf_button(
                                df_pdf=eslesmeyen_ozet,
                                title=f"{secilen_ilce} - ASM Eşleşmesi Bulunamayan AHB Birimleri",
                                file_name=f"ASM_Eslesmesi_Bulunamayan_AHB{kapsam_suffix}.pdf",
                                button_label="📄 Eşleşmeyen AHB Listesi (PDF)",
                                key=f"eslesmeyen_ahb_pdf_{secilen_ilce}",
                                ust_bilgi_b64=ust_bilgi_b64,
                            )
        else:
            st.warning("Lütfen sol menüden analiz etmek için en az bir ay seçin.")
    except Exception as e:
        st.error(f"Dosya işlenirken bir hata oluştu: {e}")
else:
    st.info("👈 Lütfen sol menüden analiz edilecek Excel dosyasını (veya dosyalarını) sisteme yükleyin.")
