import streamlit as st
import pandas as pd
import pandera as pa
from pandera.errors import SchemaError
import io
import os
import glob
import base64
import zipfile
import urllib.request
import ssl
import re
from datetime import datetime
import plotly.express as px
from PIL import Image, ImageDraw, ImageFont
from xhtml2pdf import pisa
from xhtml2pdf.default import DEFAULT_FONT
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfbase.pdfmetrics import registerFontFamily

try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    plt.rcParams["font.sans-serif"] = ["DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    HAS_MATPLOTLIB = True
except Exception:
    HAS_MATPLOTLIB = False

# Sayfa Ayarları
st.set_page_config(page_title="KAN-TAR Analiz Sistemi", layout="wide")

fragment_decorator = getattr(st, "fragment", getattr(st, "experimental_fragment", lambda f: f))

ISTANBUL_39_ILCELER = [
    "Adalar", "Arnavutköy", "Ataşehir", "Avcılar", "Bağcılar", "Bahçelievler",
    "Bakırköy", "Başakşehir", "Bayrampaşa", "Beşiktaş", "Beykoz", "Beylikdüzü",
    "Beyoğlu", "Büyükçekmece", "Çatalca", "Çekmeköy", "Esenler", "Esenyurt",
    "Eyüpsultan", "Fatih", "Gaziosmanpaşa", "Güngören", "Kadıköy", "Kağıthane",
    "Kartal", "Küçükçekmece", "Maltepe", "Pendik", "Sancaktepe", "Sarıyer",
    "Silivri", "Sultanbeyli", "Sultangazi", "Şile", "Şişli", "Tuzla", "Ümraniye",
    "Üsküdar", "Zeytinburnu"
]


def safe_int(val, default=0):
    """
    NaN, inf veya None değerlerde 'cannot convert float NaN to integer'
    hatasını önleyerek güvenli tam sayı dönüşümü yapar.
    """
    try:
        if pd.isna(val) or val in (float("inf"), float("-inf")):
            return default
        return int(round(float(val)))
    except Exception:
        return default


def normalize_tr_text(text):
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
    s = re.sub(r'\s+', ' ', s).strip()
    return s


_ILCE_NORM_LIST = sorted(
    [(d, normalize_tr_text(d)) for d in ISTANBUL_39_ILCELER],
    key=lambda x: len(x[1]),
    reverse=True
)


def _canonicalize_ahb_key(text):
    """
    Farklı sistemlerden (SİNA, KAN-TAR, ilce_asm_ahb.xlsx) gelen AHB adlarını
    ortak kanonik anahtara dönüştürür:
    - Başındaki/sonundaki birim kodlarını ve hekim adlarını ayıklar
    - 'İSTANBUL' ön ekini ve noktalama işaretlerini temizler
    - 'EYÜP' / 'EYÜPSULTAN' farkını eşitler
    - 'AİLE HEKİMLİĞİ BİRİMİ' / 'AİLE HEKİMLİĞİ' / 'AHB' ve 'NOLU' / 'NO' farklarını tek biçime getirir
    """
    norm = normalize_tr_text(text)
    if not norm or norm == 'nan':
        return ""
    norm = re.sub(r'\([^)]*\)', ' ', norm)
    norm = re.sub(r'\[[^\]]*\]', ' ', norm)
    norm = re.sub(r'^\s*\d+(?:[.\-/]\d+)*\s*[-–—:/|]\s*', '', norm)
    if any(sep in norm for sep in (' - ', ' – ', ' — ', ' / ', ' | ')):
        parts = re.split(r'\s*(?:[-–—|/])\s*', norm)
        ahb_parts = [p for p in parts if any(k in p for k in ('aile hekimligi', 'ahb', 'nolu'))]
        if ahb_parts:
            norm = ' '.join(ahb_parts)
    norm = re.sub(r'[-–—.,:/|_]+', ' ', norm)
    norm = re.sub(r'\s+', ' ', norm).strip()
    norm = re.sub(r'^istanbul\s*', '', norm).strip()
    norm = re.sub(r'\beyup\b', 'eyupsultan', norm)
    norm = re.sub(r'\baile\s+hekimligi\s+birimi\b', 'ahb', norm)
    norm = re.sub(r'\baile\s+hekimligi\b', 'ahb', norm)
    norm = re.sub(r'\baile\s+hek\b', 'ahb', norm)
    norm = re.sub(r'\bno\s*lu\b', 'nolu', norm)
    norm = re.sub(r'(\d+)\s+no\b', r'\1 nolu', norm)
    norm = re.sub(r'(\d+)\s+ahb\b', r'\1 nolu ahb', norm)
    norm = re.sub(r'\s+', ' ', norm).strip()
    return norm


def _extract_district_and_ahb_no(text, ilce_hint=None):
    """
    Metinden İstanbul ilçe adını (normalize edilmiş) ve AHB birim numarasını çıkarır.
    """
    norm = normalize_tr_text(text)
    if not norm or norm == 'nan':
        return None, None

    detected_ilce_norm = None
    if ilce_hint:
        h_norm = normalize_tr_text(ilce_hint)
        if h_norm == 'eyup':
            h_norm = 'eyupsultan'
        for _, d_norm in _ILCE_NORM_LIST:
            if d_norm == h_norm:
                detected_ilce_norm = d_norm
                break

    if detected_ilce_norm is None:
        cleaned_for_ilce = re.sub(r'^istanbul\s*', '', norm)
        for _, d_norm in _ILCE_NORM_LIST:
            if d_norm in cleaned_for_ilce:
                detected_ilce_norm = d_norm
                break
        if detected_ilce_norm is None and re.search(r'\beyup\b', cleaned_for_ilce):
            detected_ilce_norm = 'eyupsultan'

    cleaned_num_text = re.sub(r'^\s*\d+(?:[.\-/]\d+)*\s*[-–—:/|]\s*', '', norm)
    m = re.search(r'(\d+)\s*\.?\s*(?:nolu|no\s*lu|no\b|aile\s*hekimligi|aile\s*hek\b|ahb\b)', cleaned_num_text)
    if m:
        ahb_no = int(m.group(1))
    else:
        nums = re.findall(r'\d+', cleaned_num_text)
        ahb_no = int(nums[-1]) if nums else None

    return detected_ilce_norm, ahb_no


def _tr_title_district(val):
    if pd.isna(val):
        return None
    s = str(val).strip()
    if not s or s.lower() == 'nan':
        return None
    tr_lower_map = str.maketrans({'İ': 'i', 'I': 'ı', 'Ş': 'ş', 'Ğ': 'ğ', 'Ü': 'ü', 'Ö': 'ö', 'Ç': 'ç'})
    s_low = s.translate(tr_lower_map).lower()
    if not s_low:
        return None
    first = s_low[0]
    first_up_map = {'i': 'İ', 'ı': 'I', 'ş': 'Ş', 'ğ': 'Ğ', 'ü': 'Ü', 'ö': 'Ö', 'ç': 'Ç'}
    first_up = first_up_map.get(first, first.upper())
    return first_up + s_low[1:]


AY_ISIMLERI_TR = {
    1: "Ocak", 2: "Şubat", 3: "Mart", 4: "Nisan",
    5: "Mayıs", 6: "Haziran", 7: "Temmuz", 8: "Ağustos",
    9: "Eylül", 10: "Ekim", 11: "Kasım", 12: "Aralık",
}


def _format_coverpage_period_label(year, month, fallback=""):
    """
    Coverpage sayfasından okunan (yıl, ay) ikilisini okunabilir Türkçe dönem etiketine
    dönüştürür (ör. (2026, 11) -> 'Kasım 2026').
    """
    if isinstance(month, int) and 1 <= month <= 12:
        ay_adi = AY_ISIMLERI_TR[month]
        if isinstance(year, int) and year > 0:
            return f"{ay_adi} {year}"
        return ay_adi
    return str(fallback).strip()


def _extract_coverpage_period(xls):
    """
    Excel dosyasındaki 'Coverpage' sayfasından 'Donem: YYYY-MM' hücresini okuyarak
    (year, month) ikilisi döndürür. Sayfa veya dönem bilgisi yoksa (0, None) döner.
    """
    cover_sheet = next(
        (s for s in xls.sheet_names if normalize_tr_text(s) == 'coverpage'),
        None
    )
    if not cover_sheet:
        return 0, None

    try:
        df_cov = pd.read_excel(xls, sheet_name=cover_sheet, header=None, nrows=30)
    except Exception:
        return 0, None

    ay_sozlugu = {
        'ocak': 1, 'subat': 2, 'mart': 3, 'nisan': 4,
        'mayis': 5, 'haziran': 6, 'temmuz': 7, 'agustos': 8,
        'eylul': 9, 'ekim': 10, 'kasim': 11, 'aralik': 12,
    }

    for _, row in df_cov.iterrows():
        cells = [normalize_tr_text(v) for v in row.tolist() if pd.notna(v) and str(v).strip() != ""]
        if not cells:
            continue

        candidates = cells + ([" ".join(cells)] if len(cells) > 1 else [])
        for cell_norm in candidates:
            m_donem = re.search(r'donem\s*[:=\-]?\s*(20\d{2})\s*[-/.]\s*0?(\d{1,2})(?:\b|[-/.])', cell_norm)
            if m_donem:
                y, m = int(m_donem.group(1)), int(m_donem.group(2))
                if 1 <= m <= 12:
                    return y, m

            m_donem_rev = re.search(r'donem\s*[:=\-]?\s*0?(\d{1,2})\s*[-/.]\s*(20\d{2})\b', cell_norm)
            if m_donem_rev:
                m, y = int(m_donem_rev.group(1)), int(m_donem_rev.group(2))
                if 1 <= m <= 12:
                    return y, m

            if 'donem' in cell_norm:
                y_m = re.search(r'(20\d{2})', cell_norm)
                y_val = int(y_m.group(1)) if y_m else 0
                for ay_adi, ay_no in ay_sozlugu.items():
                    if re.search(rf'(?:^|[^a-z]){ay_adi}(?:[^a-z]|$)', cell_norm):
                        return y_val, ay_no

            m_iso = re.fullmatch(r'(20\d{2})\s*[-/.]\s*0?(\d{1,2})(?:\s*[-/.]\s*\d{1,2}(?:\s+00:00:00)?)?', cell_norm)
            if m_iso:
                y, m = int(m_iso.group(1)), int(m_iso.group(2))
                if 1 <= m <= 12:
                    return y, m

    return 0, None


def build_period_hints_from_df(df):
    """
    DataFrame üzerindeki 'Dosya (Ay)' ve 'Coverpage_Donem' sütunlarından
    {donem_etiketi: (yil, ay)} sözlüğü oluşturur.
    """
    if df is None or 'Dosya (Ay)' not in df.columns or 'Coverpage_Donem' not in df.columns:
        return {}

    hints = {}
    pairs = df[['Dosya (Ay)', 'Coverpage_Donem']].dropna().drop_duplicates()
    for _, row in pairs.iterrows():
        donem_str = str(row['Coverpage_Donem']).strip()
        m = re.fullmatch(r'(\d{4})-(\d{2})', donem_str)
        if m:
            y_val, m_val = int(m.group(1)), int(m.group(2))
            if 1 <= m_val <= 12:
                hints[row['Dosya (Ay)']] = (y_val, m_val)
    return hints


def _parse_month_components(label, coverpage_period=None):
    """
    Dosya adını dikkate almaz; yalnızca Coverpage sayfasından okunan (yıl, ay)
    bilgisini kullanarak kronolojik sıralama anahtarı döndürür.
    """
    raw_name = str(label).strip()

    if coverpage_period and isinstance(coverpage_period, (tuple, list)) and len(coverpage_period) == 2:
        cp_year, cp_month = coverpage_period
        year = int(cp_year) if isinstance(cp_year, int) and cp_year > 0 else 0
        month_num = int(cp_month) if isinstance(cp_month, int) and 1 <= cp_month <= 12 else 99
        return year, month_num, raw_name

    norm = normalize_tr_text(raw_name)
    ay_sozlugu = {
        'ocak': 1, 'subat': 2, 'mart': 3, 'nisan': 4,
        'mayis': 5, 'haziran': 6, 'temmuz': 7, 'agustos': 8,
        'eylul': 9, 'ekim': 10, 'kasim': 11, 'aralik': 12,
    }
    m_can = re.fullmatch(r'([a-z]+)(?:\s+(20\d{2}))?', norm)
    if m_can and m_can.group(1) in ay_sozlugu:
        y_val = int(m_can.group(2)) if m_can.group(2) else 0
        return y_val, ay_sozlugu[m_can.group(1)], raw_name

    return 0, 99, raw_name


def build_month_order_map(labels, period_hints=None):
    """
    Verilen dönem etiketlerini Coverpage sayfasından okunan (yıl, ay) bilgisine
    göre kronolojik olarak sıralayıp her etikete sıra indeksi atar.
    """
    unique_labels = list(dict.fromkeys(labels))
    period_hints = period_hints or {}
    parsed = {
        lbl: _parse_month_components(lbl, coverpage_period=period_hints.get(lbl))
        for lbl in unique_labels
    }
    known_years = {y for (y, _, _) in parsed.values() if y > 0}

    if len(known_years) <= 1:
        ordered = sorted(unique_labels, key=lambda l: (parsed[l][1], parsed[l][2]))
    else:
        default_year = max(known_years)
        ordered = sorted(
            unique_labels,
            key=lambda l: (parsed[l][0] if parsed[l][0] > 0 else default_year, parsed[l][1], parsed[l][2])
        )
    return {lbl: idx for idx, lbl in enumerate(ordered)}


def sort_month_labels(labels, period_hints=None):
    order_map = build_month_order_map(labels, period_hints=period_hints)
    return sorted(labels, key=lambda l: order_map.get(l, 999))


def _format_aylar_tek_tek(secilen_aylar, period_hints=None):
    """
    Seçilen dönem etiketlerini Coverpage (yıl, ay) sırasına göre tek tek virgülle
    ayrılmış metin haline getirir.
    """
    sirali = sort_month_labels(secilen_aylar, period_hints=period_hints)
    temiz_aylar = []
    for ay in sirali:
        temiz = re.sub(r'\.(xlsx|xls)$', '', str(ay).strip(), flags=re.IGNORECASE)
        temiz = temiz.replace('Birim Bazında', '').strip(' _-')
        if temiz:
            temiz_aylar.append(temiz)
    return ", ".join(temiz_aylar)


def _sanitize_filename_token(text):
    tr_ascii = str.maketrans({
        'İ': 'I', 'I': 'I', 'ı': 'i',
        'Ş': 'S', 'ş': 's',
        'Ğ': 'G', 'ğ': 'g',
        'Ü': 'U', 'ü': 'u',
        'Ö': 'O', 'ö': 'o',
        'Ç': 'C', 'ç': 'c',
    })
    s = str(text).translate(tr_ascii).strip()
    s = re.sub(r'\.(xlsx|xls)$', '', s, flags=re.IGNORECASE)
    s = re.sub(r'[^A-Za-z0-9\-]+', '_', s)
    s = re.sub(r'_+', '_', s).strip('_')
    return s


def _build_kapsam_filename_suffix(secilen_aylar, period_hints=None):
    """
    İndirilen Excel, PDF ve ZIP dosya adlarına eklenecek kapsam tarihi ekini üretir.
    Örn: Tek ay -> 'Kasim_2026', 2-3 ay -> 'Ekim_2026_Kasim_2026', 4+ ay -> 'Ocak_2026-Kasim_2026'.
    """
    if not secilen_aylar:
        return ""
    sirali = sort_month_labels(list(dict.fromkeys(secilen_aylar)), period_hints=period_hints)
    tokens = [_sanitize_filename_token(lbl) for lbl in sirali if _sanitize_filename_token(lbl)]
    if not tokens:
        return ""
    if len(tokens) <= 3:
        return "_".join(tokens)
    return f"{tokens[0]}-{tokens[-1]}"


def style_gradient_safe(styler, subset_col, cmap_type="Blues"):
    """
    matplotlib kurulu olmasa dahi DataFrame hücrelerine mavi veya kırmızı
    renk gradyanı uygulayan saf Python yardımcı fonksiyonu.
    """
    if subset_col not in styler.data.columns or styler.data.empty:
        return styler

    s = pd.to_numeric(styler.data[subset_col], errors="coerce").replace([float("inf"), float("-inf")], float("nan"))
    if s.dropna().empty:
        return styler

    vmin, vmax = float(s.min()), float(s.max())

    def _color_val(val):
        if pd.isna(val) or val in (float("inf"), float("-inf")):
            return ""
        ratio = 0.5 if vmax == vmin else max(0.0, min(1.0, (float(val) - vmin) / (vmax - vmin)))
        if cmap_type == "Reds":
            r = int(255 - ratio * (255 - 203))
            g = int(245 - ratio * (245 - 24))
            b = int(240 - ratio * (240 - 29))
        else:
            r = int(247 - ratio * (247 - 33))
            g = int(251 - ratio * (251 - 113))
            b = int(255 - ratio * (255 - 181))
        text_color = "#ffffff" if ratio > 0.65 else "#111111"
        return f"background-color: rgb({r}, {g}, {b}); color: {text_color};"

    return styler.apply(lambda col: [_color_val(v) for v in col], subset=[subset_col])


def _is_valid_ttf(path):
    return os.path.exists(path) and os.path.getsize(path) > 100_000


def _download_font(url, dest_path):
    try:
        ssl._create_default_https_context = ssl._create_unverified_context
    except Exception:
        pass
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=15) as resp, open(dest_path, "wb") as out:
            out.write(resp.read())
        return _is_valid_ttf(dest_path)
    except Exception:
        if os.path.exists(dest_path):
            try:
                os.remove(dest_path)
            except Exception:
                pass
        return False


@st.cache_resource
def get_turkish_font_paths():
    """
    Türkçe karakter destekli DejaVuSans ve DejaVuSans-Bold fontlarının
    yerel tam yollarını bulur veya güvenilir CDN'den indirir.
    """
    candidate_pairs = [
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        (os.path.abspath("DejaVuSans.ttf"), os.path.abspath("DejaVuSans-Bold.ttf")),
    ]

    try:
        import matplotlib as _mpl
        mpl_ttf_dir = os.path.join(os.path.dirname(_mpl.__file__), "mpl-data", "fonts", "ttf")
        candidate_pairs.insert(0, (
            os.path.join(mpl_ttf_dir, "DejaVuSans.ttf"),
            os.path.join(mpl_ttf_dir, "DejaVuSans-Bold.ttf"),
        ))
    except Exception:
        pass

    for reg_path, bold_path in candidate_pairs:
        if _is_valid_ttf(reg_path) and _is_valid_ttf(bold_path):
            return os.path.abspath(reg_path), os.path.abspath(bold_path)

    local_reg = os.path.abspath("DejaVuSans.ttf")
    local_bold = os.path.abspath("DejaVuSans-Bold.ttf")

    reg_ok = _is_valid_ttf(local_reg) or _download_font(
        "https://cdn.jsdelivr.net/npm/dejavu-fonts-ttf@2.37.3/ttf/DejaVuSans.ttf",
        local_reg,
    )
    bold_ok = _is_valid_ttf(local_bold) or _download_font(
        "https://cdn.jsdelivr.net/npm/dejavu-fonts-ttf@2.37.3/ttf/DejaVuSans-Bold.ttf",
        local_bold,
    )

    if reg_ok and bold_ok:
        return local_reg, local_bold
    return None, None


@st.cache_resource
def setup_fonts():
    """
    Fontları hem ReportLab çekirdeğine hem de xhtml2pdf DEFAULT_FONT haritasına kaydeder
    ve HTML şablonu için @font-face CSS bloğunu döndürür.
    """
    reg_path, bold_path = get_turkish_font_paths()
    if not reg_path or not bold_path:
        return False, ""

    try:
        if "DejaVuSans" not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont("DejaVuSans", reg_path))
        if "DejaVuSans-Bold" not in pdfmetrics.getRegisteredFontNames():
            pdfmetrics.registerFont(TTFont("DejaVuSans-Bold", bold_path))
        registerFontFamily("DejaVuSans", normal="DejaVuSans", bold="DejaVuSans-Bold")

        DEFAULT_FONT["helvetica"] = "DejaVuSans"
        DEFAULT_FONT["sans-serif"] = "DejaVuSans"

        font_face_css = f"""
        @font-face {{
            font-family: "DejaVuSans";
            src: url("{reg_path}");
            font-weight: normal;
            font-style: normal;
        }}
        @font-face {{
            font-family: "DejaVuSans";
            src: url("{bold_path}");
            font-weight: bold;
            font-style: normal;
        }}
        """
        return True, font_face_css
    except Exception:
        return False, ""


def _trim_vertical_whitespace(img_rgba, pad=8):
    """
    Tam A4 sayfa boyutunda (ör. 1387x1961) kaydedilmiş antet görsellerindeki
    alt/üst boş şeffaf veya beyaz alanları C tabanlı getbbox() ile kırpar; yatay genişliği korur.
    """
    try:
        w, h = img_rgba.size
        alpha = img_rgba.getchannel("A")
        gray = img_rgba.convert("L")
        white_bg = Image.new("L", (w, h), 255)
        composited_gray = Image.composite(gray, white_bg, alpha.point(lambda a: 255 if a > 12 else 0))
        mask = composited_gray.point(lambda p: 255 if p < 250 else 0)
        bbox = mask.getbbox()
        if not bbox:
            return img_rgba

        y_min = max(0, bbox[1] - pad)
        y_max = min(h, bbox[3] + pad)
        if y_max - y_min >= 20:
            return img_rgba.crop((0, y_min, w, y_max))
        return img_rgba
    except Exception:
        return img_rgba


@st.cache_data(show_spinner=False)
def _image_bytes_to_png_base64(raw_bytes, auto_crop_vertical=False):
    """
    Görseli xhtml2pdf ile %100 uyumlu RGB PNG formatına dönüştürüp base64 string olarak döndürür.
    auto_crop_vertical=True ise tam sayfa antet görsellerindeki boş alt/üst alanı otomatik kırpar.
    """
    try:
        img = Image.open(io.BytesIO(raw_bytes)).convert("RGBA")
        if auto_crop_vertical:
            img = _trim_vertical_whitespace(img, pad=8)
        bg = Image.new("RGBA", img.size, (255, 255, 255, 255))
        img_rgb = Image.alpha_composite(bg, img).convert("RGB")
        buf = io.BytesIO()
        img_rgb.save(buf, format="PNG")
        return base64.b64encode(buf.getvalue()).decode("utf-8")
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
    """
    Önce kenar çubuğundan yüklenen üst antet görselini, yoksa proje (GitHub) klasöründeki
    ust_bilgi.png (veya yüklenen antet görseli) dosyasını okur ve boş alt alanı kırparak hazırlar.
    """
    if uploaded_ust_bilgi is not None:
        try:
            b64 = _image_bytes_to_png_base64(uploaded_ust_bilgi.getvalue(), auto_crop_vertical=True)
            if b64:
                return b64
        except Exception:
            pass

    candidate_files = [
        "ust_bilgi.png",
        "ust_bilgi.jpg",
        "ust_bilgi.jpeg",
        "ust_bilgi_2.png",
        "Code_Generated_Image (6).png",
        "extracted_image1.png",
        "bnt3.png",
    ]
    for fname in candidate_files:
        if os.path.isfile(fname):
            b64 = _load_local_image_base64(fname, os.path.getmtime(fname), auto_crop_vertical=True)
            if b64:
                return b64
    return None


def get_kantar_logo_base64(uploaded_logo=None):
    """
    Önce kenar çubuğundan yüklenen logoyu, yoksa proje klasöründeki logo dosyasını okur.
    """
    if uploaded_logo is not None:
        try:
            b64 = _image_bytes_to_png_base64(uploaded_logo.getvalue(), auto_crop_vertical=False)
            if b64:
                return b64
        except Exception:
            pass

    candidate_files = [
        "kantar_logo.png",
        "kantar_logo.jpg",
        "kantar_logo.jpeg",
        "logo.png",
        "logo.jpg",
        "ChatGPT Görseli 16 Kas 2026 16_48_14.png",
    ]
    for fname in candidate_files:
        if os.path.isfile(fname):
            b64 = _load_local_image_base64(fname, os.path.getmtime(fname), auto_crop_vertical=False)
            if b64:
                return b64
    return None


def _build_bilgi_notu_header_html(
    ust_bilgi_b64,
    logo_b64,
    baslik_text,
    aylar_str,
    ek_bilgi_str="",
    hazirlayan_birim="Kanser Tarama ve Önleme Programları Birimi",
    sunulacak_makam="İl Sağlık Müdürlüğü Makamına",
    kapsam_aciklama="",
):
    """
    Proje klasöründe ust_bilgi.png varsa resmi T.C. Sağlık Bakanlığı İstanbul İl Sağlık Müdürlüğü
    BİLGİ NOTU üst antetini ve künye tablosunu üretir; yoksa standart başlık düzenine döner.
    """
    bugun_str = datetime.now().strftime("%d.%m.%Y")
    konu_metni = "Kanser Tarama Değerlendirme Raporu"
    aciklama_html = (
        f"<div style='font-size: 9px; color: #2c3e50; margin: 4px 0 8px 0; text-align: left; line-height: 1.45;'>{kapsam_aciklama}</div>"
        if kapsam_aciklama else ""
    )

    if ust_bilgi_b64:
        alt_not_html = (
            f"<div class='header-info' style='margin-top: 2px; margin-bottom: 10px;'>{ek_bilgi_str}</div>"
            if ek_bilgi_str else ""
        )
        return f"""
        <div class="antet-banner-box">
            <img src="data:image/png;base64,{ust_bilgi_b64}" width="538" />
        </div>
        <table class="bilgi-notu-kunye">
            <tr>
                <td class="kunye-etiket" width="24%">Hazırlanma Tarihi:</td>
                <td class="kunye-deger" width="76%">{bugun_str}</td>
            </tr>
            <tr>
                <td class="kunye-etiket">Hazırlayan Birim:</td>
                <td class="kunye-deger">{hazirlayan_birim}</td>
            </tr>
            <tr>
                <td class="kunye-etiket">Sunulacak Makam:</td>
                <td class="kunye-deger">{sunulacak_makam}</td>
            </tr>
            <tr>
                <td class="kunye-etiket">Konu:</td>
                <td class="kunye-deger"><b>{konu_metni}</b></td>
            </tr>
            <tr>
                <td class="kunye-etiket">Kapsam:</td>
                <td class="kunye-deger">{aylar_str}</td>
            </tr>
        </table>
        {aciklama_html}
        {alt_not_html}
        """

    alt_bilgi = (
        f"<b>Hazırlayan Birim:</b> {hazirlayan_birim}<br>"
        f"<b>Konu:</b> {konu_metni}<br>"
        f"<b>Kapsam:</b> {aylar_str}"
    )
    if ek_bilgi_str:
        alt_bilgi += f" | {ek_bilgi_str}"

    if logo_b64:
        return f"""
        <table class="top-header-table">
            <tr>
                <td width="18%" style="border: none;"></td>
                <td width="64%" style="border: none; text-align: center; vertical-align: middle;">
                    <h1 style="margin: 0 0 4px 0;">{baslik_text}</h1>
                    <div class="header-info" style="margin: 0; line-height: 1.5;">{alt_bilgi}</div>
                </td>
                <td width="18%" style="border: none; text-align: right; vertical-align: top; padding: 0;">
                    <img src="data:image/png;base64,{logo_b64}" width="105" />
                </td>
            </tr>
        </table>
        {aciklama_html}
        """

    return f"""
    <h1>{baslik_text}</h1>
    <div class="header-info" style="line-height: 1.5;">{alt_bilgi}</div>
    {aciklama_html}
    """


def _mapping_file_priority(path):
    """
    GitHub deposunda birden fazla eşleştirme dosyası varsa önce güncel ilce_asm_ahb*.xlsx
    dosyasını, ardından dosya adındaki yıl ve ay bilgisini önceliklendirerek en güncelini seçer.
    """
    base = os.path.basename(path)
    norm = normalize_tr_text(re.sub(r'\.(xlsx|xls)$', '', base, flags=re.IGNORECASE))
    is_ilce_asm_ahb = 1 if 'ilce_asm_ahb' in norm else 0
    year_match = re.search(r'(20\d{2})', norm)
    year = int(year_match.group(1)) if year_match else 0

    ay_sozlugu = [
        ('ocak', 1), ('subat', 2), ('mart', 3), ('nisan', 4),
        ('mayis', 5), ('haziran', 6), ('temmuz', 7), ('agustos', 8),
        ('eylul', 9), ('ekim', 10), ('kasim', 11), ('aralik', 12),
    ]
    month_num = 0
    for ay_adi, ay_no in ay_sozlugu:
        if re.search(rf'(?:^|[^a-z]){ay_adi}(?:[^a-z]|$)', norm):
            month_num = ay_no
            break

    try:
        mtime = os.path.getmtime(path)
    except Exception:
        mtime = 0.0

    return (is_ilce_asm_ahb, year, month_num, mtime, base)


def _parse_mapping_excel_source(source):
    """
    Eşleştirme Excel'indeki tüm sayfaları okur ve 3 katmanlı (Tam Eşleşme, Kanonik İsim
    Eşleşmesi ve (İlçe, AHB No) Birleşik Anahtar Eşleşmesi) ASM ve İlçe sözlüklerini üretir.
    """
    sheets = pd.read_excel(source, sheet_name=None)
    df_map = pd.concat(sheets.values(), ignore_index=True)
    df_map.columns = [str(c).strip() for c in df_map.columns]

    ahb_col = next((c for c in df_map.columns if 'ahb' in normalize_tr_text(c)), 'AHB BİRİMİ')
    asm_col = next((c for c in df_map.columns if normalize_tr_text(c) == 'asm'), 'ASM')
    ilce_col = next((c for c in df_map.columns if 'ilce' in normalize_tr_text(c)), None)

    valid_asm = df_map[df_map[ahb_col].notna() & df_map[asm_col].notna()].copy()
    valid_asm[ahb_col] = valid_asm[ahb_col].astype(str).str.strip()
    valid_asm[asm_col] = valid_asm[asm_col].astype(str).str.strip()
    valid_asm = valid_asm[
        (valid_asm[ahb_col] != '') &
        (valid_asm[asm_col] != '') &
        (valid_asm[asm_col].str.lower() != 'nan')
    ]

    exact_asm = {}
    canon_asm = {}
    ilce_no_asm = {}

    for _, r in valid_asm.iterrows():
        ahb_raw = r[ahb_col]
        asm_raw = r[asm_col]
        ilce_hint = r[ilce_col] if (ilce_col and ilce_col in df_map.columns and pd.notna(r[ilce_col])) else None

        n_key = normalize_tr_text(ahb_raw)
        if n_key:
            exact_asm[n_key] = asm_raw

        c_key = _canonicalize_ahb_key(ahb_raw)
        if c_key:
            canon_asm[c_key] = asm_raw

        d_norm, a_no = _extract_district_and_ahb_no(ahb_raw, ilce_hint=ilce_hint)
        if d_norm and a_no is not None:
            ilce_no_asm[(d_norm, a_no)] = asm_raw

    exact_ilce = {}
    canon_ilce = {}
    ilce_no_ilce = {}

    if ilce_col and ilce_col in df_map.columns:
        valid_ilce = df_map[df_map[ahb_col].notna() & df_map[ilce_col].notna()].copy()
        for _, r in valid_ilce.iterrows():
            d_clean = _tr_title_district(r[ilce_col])
            if d_clean:
                if normalize_tr_text(d_clean) == 'eyup':
                    d_clean = 'Eyüpsultan'
                ahb_raw = str(r[ahb_col]).strip()
                n_key = normalize_tr_text(ahb_raw)
                if n_key:
                    exact_ilce[n_key] = d_clean
                c_key = _canonicalize_ahb_key(ahb_raw)
                if c_key:
                    canon_ilce[c_key] = d_clean
                d_norm, a_no = _extract_district_and_ahb_no(ahb_raw, ilce_hint=d_clean)
                if d_norm and a_no is not None:
                    ilce_no_ilce[(d_norm, a_no)] = d_clean

    asm_bundle = {
        'exact': exact_asm,
        'canon': canon_asm,
        'ilce_no': ilce_no_asm,
        'count': len(exact_asm),
    }
    ilce_bundle = {
        'exact': exact_ilce,
        'canon': canon_ilce,
        'ilce_no': ilce_no_ilce,
    }
    return asm_bundle, ilce_bundle


@st.cache_data(show_spinner=False)
def load_asm_mapping_from_disk(candidate_signature):
    try:
        if not candidate_signature:
            return None, {}, None
        target_path = candidate_signature[0][0]
        asm_bundle, ilce_bundle = _parse_mapping_excel_source(target_path)
        return asm_bundle, ilce_bundle, os.path.basename(target_path)
    except Exception:
        return None, {}, None


@st.cache_data(show_spinner=False)
def load_asm_mapping_from_bytes(raw_bytes, file_name):
    try:
        asm_bundle, ilce_bundle = _parse_mapping_excel_source(io.BytesIO(raw_bytes))
        return asm_bundle, ilce_bundle, file_name
    except Exception:
        return None, {}, None


def get_active_asm_mapping(uploaded_mapping=None):
    """
    Önce kenar çubuğundan yüklenen güncel eşleştirme dosyasını, yoksa proje (GitHub)
    klasöründeki ilce_asm_ahb*.xlsx (veya ASM_AHB_Eslestirme*.xlsx) dosyalarından
    en güncel olanını otomatik seçip yükler.
    """
    if uploaded_mapping is not None:
        return load_asm_mapping_from_bytes(uploaded_mapping.getvalue(), uploaded_mapping.name)

    patterns = [
        "ilce_asm_ahb*.xlsx", "ilce_asm_ahb*.xls",
        "ILCE_ASM_AHB*.xlsx", "ILCE_ASM_AHB*.xls",
        "ASM_AHB_Eslestirme*.xlsx", "ASM_AHB_Eslestirme*.xls",
    ]
    seen = set()
    candidates = []
    for pat in patterns:
        for p in glob.glob(pat):
            if os.path.isfile(p) and not os.path.basename(p).startswith("~$") and p not in seen:
                seen.add(p)
                candidates.append(p)
    candidates.sort(key=_mapping_file_priority, reverse=True)
    signature = tuple((p, os.path.getmtime(p)) for p in candidates)
    return load_asm_mapping_from_disk(signature)


@st.cache_data(show_spinner=False)
def load_birinci_basamak_mamografi(files):
    """
    1. Basamak Mamografi dosyalarından ilçe bazlı 'Aktif İşlem' sayılarını okur.
    İster özet formatında (Ilce_Bazli_Ozet) ister ham kayıt listesi (AccessionList)
    formatında olsun otomatik tespit edip ayrıştırır.
    """
    if not files:
        return None

    file_list = files if isinstance(files, (list, tuple)) else [files]
    norm_to_canonical = {normalize_tr_text(d): d for d in ISTANBUL_39_ILCELER}
    norm_to_canonical["eyup"] = "Eyüpsultan"

    counts = {d: 0 for d in ISTANBUL_39_ILCELER}

    for f in file_list:
        xls = pd.ExcelFile(f)
        sheet = 'Ilce_Bazli_Ozet' if 'Ilce_Bazli_Ozet' in xls.sheet_names else xls.sheet_names[0]
        
        # Önce ham veri listesi (AccessionList) formatında olup olmadığını kontrol et
        df_test = pd.read_excel(xls, sheet_name=sheet, nrows=5)
        if 'Erişim Numarası' in df_test.columns and 'Kurum' in df_test.columns:
            df_raw = pd.read_excel(xls, sheet_name=sheet)
            # İptal Tarihi boş olanlar (NaT) aktif çekimlerdir
            if 'İptal Tarihi' in df_raw.columns:
                # Excel'den gelebilecek string veya farklı formatları garantilemek için datetime'a zorla
                df_raw['İptal Tarihi'] = pd.to_datetime(df_raw['İptal Tarihi'], errors='coerce')
                df_raw = df_raw[df_raw['İptal Tarihi'].isna()]
            
            # Ekstra güvenlik: Geçerli bir kayıt tarihi olmayan satırları da atla
            if 'Kayıt Tarihi' in df_raw.columns:
                df_raw['Kayıt Tarihi'] = pd.to_datetime(df_raw['Kayıt Tarihi'], errors='coerce')
                df_raw = df_raw[df_raw['Kayıt Tarihi'].notna()]
            
            for kurum in df_raw['Kurum'].dropna():
                raw_ilce = normalize_tr_text(str(kurum))
                canonical = norm_to_canonical.get(raw_ilce)
                if canonical is None:
                    for k, v in norm_to_canonical.items():
                        if k in raw_ilce:
                            canonical = v
                            break
                
                # Manuel eşleştirme sözlüğü (İlçe adı geçmeyen özel kurumlar)
                if canonical is None:
                    ozel_eslestirmeler = {
                        "sureyyapasa": "Maltepe",
                        "kanuni sultan suleyman": "Küçükçekmece",
                        "cam ve sakura": "Başakşehir",
                        "lutfi kirdar": "Kartal",
                        "sadi konuk": "Bakırköy",
                        "cemil tascioglu": "Şişli",
                        "haseki": "Fatih",
                        "samatya": "Fatih",
                        "suleymaniye": "Zeytinburnu",
                        "istanbul egitim ve arastirma": "Fatih",
                        "ilhan varank": "Sancaktepe",
                        "marmara universitesi": "Pendik",
                        "haydarpasa": "Kadıköy",
                        "erenkoy": "Kadıköy",
                        "baltalimani": "Sarıyer",
                        "yedikule": "Zeytinburnu",
                        "sisli etfal": "Şişli",
                        "istinye": "Sarıyer",
                        "taksim": "Beyoğlu",
                        "zeynep kamil": "Üsküdar",
                        "mobil ketem istanbul-3": "Mobil Ketem"
                    }
                    for anahtar, ilce in ozel_eslestirmeler.items():
                        if anahtar in raw_ilce:
                            canonical = ilce
                            break

                if canonical:
                    # Eğer 'Mobil Ketem' gibi İstanbul 39 ilçe listesinde olmayan bir değer dönerse 
                    # counts dictionary'sinde key hatası almamak için kontrol edelim
                    if canonical not in counts:
                        counts[canonical] = 0
                    counts[canonical] += 1
            continue

        # Eski format (Özet Tablosu) işlem mantığı
        df_raw = pd.read_excel(xls, sheet_name=sheet, header=None)

        header_idx = 0
        best_score = -1
        for i, row in df_raw.head(15).iterrows():
            cells = [normalize_tr_text(v) for v in row.tolist() if pd.notna(v) and str(v).strip() != ""]
            if len(cells) < 2:
                continue
            score = 0
            if any(c in ("ilce", "ilce adi") or "ilce" in c for c in cells):
                score += 2
            if any("aktif" in c for c in cells):
                score += 3
            if any(k in c for c in cells for k in ("toplam kayit", "kurum sayisi", "iptal", "gecerli istem", "cekim")):
                score += 2
            if score > best_score and score >= 4:
                best_score = score
                header_idx = i

        df_mamo = pd.read_excel(xls, sheet_name=sheet, header=header_idx)
        df_mamo.columns = [str(c).strip() for c in df_mamo.columns]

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
                f"'{getattr(f, 'name', 'dosya')}' dosyasında 'İlçe' ve 'Aktif İşlem' sütunları bulunamadı."
            )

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
                counts[canonical] += safe_int(row[aktif_col])

    return counts


@st.cache_data(show_spinner=False)
def load_birinci_basamak_hpv(files, secilen_aylar=None, period_hints=None):
    """
    1. Basamak HPV tarama dosyalarından ilçe bazlı tarama sayılarını okur.
    İster özet formatında (Ilce_Bazli_Ozet) ister ham kayıt listesi (BarkodList)
    formatında olsun otomatik tespit edip ayrıştırır.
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

        # Ham veri listesi (BarkodList) formatı kontrolü
        df_test = pd.read_excel(xls, sheet_name=sheet, nrows=5)
        if 'Istem Yapan Kurum' in df_test.columns:
            df_raw = pd.read_excel(xls, sheet_name=sheet)
            
            # İptal Zamanı boş olanlar (NaT) aktif taramalardır
            if 'İptal Zamanı' in df_raw.columns:
                df_raw['İptal Zamanı'] = pd.to_datetime(df_raw['İptal Zamanı'], errors='coerce')
                df_raw = df_raw[df_raw['İptal Zamanı'].isna()]

            # Geçerli bir istem zamanı olmayan satırları atla
            if 'İstem Zamanı' in df_raw.columns:
                df_raw['İstem Zamanı'] = pd.to_datetime(df_raw['İstem Zamanı'], errors='coerce')
                df_raw = df_raw[df_raw['İstem Zamanı'].notna()]
                
                # Ay filtresi aktifse, sadece seçilen aylara ait verileri tut
                if secilen_aylar and period_hints:
                    gecerli_yillar_aylar = set(period_hints.get(ay) for ay in secilen_aylar if period_hints.get(ay))
                    if gecerli_yillar_aylar:
                        def ay_kontrol(dt):
                            return (dt.year, dt.month) in gecerli_yillar_aylar
                        df_raw = df_raw[df_raw['İstem Zamanı'].apply(ay_kontrol)]

            for kurum in df_raw['Istem Yapan Kurum'].dropna():
                raw_ilce = normalize_tr_text(str(kurum))
                canonical = norm_to_canonical.get(raw_ilce)
                if canonical is None:
                    for k, v in norm_to_canonical.items():
                        if k in raw_ilce:
                            canonical = v
                            break
                
                # Manuel eşleştirme desteği (İlçe adı geçmeyen özel kurumlar)
                if canonical is None:
                    ozel_eslestirmeler = {
                        "sureyyapasa": "Maltepe",
                        "kanuni sultan suleyman": "Küçükçekmece",
                        "cam ve sakura": "Başakşehir",
                        "lutfi kirdar": "Kartal",
                        "sadi konuk": "Bakırköy",
                        "cemil tascioglu": "Şişli",
                        "haseki": "Fatih",
                        "samatya": "Fatih",
                        "suleymaniye": "Zeytinburnu",
                        "istanbul egitim ve arastirma": "Fatih",
                        "ilhan varank": "Sancaktepe",
                        "marmara universitesi": "Pendik",
                        "haydarpasa": "Kadıköy",
                        "erenkoy": "Kadıköy",
                        "baltalimani": "Sarıyer",
                        "yedikule": "Zeytinburnu",
                        "sisli etfal": "Şişli",
                        "istinye": "Sarıyer",
                        "taksim": "Beyoğlu",
                        "zeynep kamil": "Üsküdar",
                        "mobil ketem istanbul-3": "Mobil Ketem"
                    }
                    for anahtar, ilce in ozel_eslestirmeler.items():
                        if anahtar in raw_ilce:
                            canonical = ilce
                            break

                if canonical:
                    if canonical not in counts:
                        counts[canonical] = 0
                    counts[canonical] += 1
            continue

        # Eski format (Özet Tablosu) işlem mantığı
        df_raw = pd.read_excel(xls, sheet_name=sheet, header=None)

        header_idx = 0
        best_score = -1
        for i, row in df_raw.head(15).iterrows():
            cells = [normalize_tr_text(v) for v in row.tolist() if pd.notna(v) and str(v).strip() != ""]
            if len(cells) < 2:
                continue
            score = 0
            if any(c in ("ilce", "ilce adi") or "ilce" in c for c in cells):
                score += 2
            if any("toplam tarama" in c or "aktif" in c for c in cells):
                score += 3
            if any(k in c for c in cells for k in ("toplam kayit", "kurum sayisi", "iptal", "gecerli istem", "cekim", "tarama", "hpv", "test", "numune")):
                score += 2
            if score > best_score and score >= 4:
                best_score = score
                header_idx = i

        df_hpv = pd.read_excel(xls, sheet_name=sheet, header=header_idx)
        df_hpv.columns = [str(c).strip() for c in df_hpv.columns]

        ilce_col = next((c for c in df_hpv.columns if "ilce" in normalize_tr_text(c)), None)
        val_col = next(
            (
                c for c in df_hpv.columns
                if "toplam tarama" in normalize_tr_text(c)
                and "ort" not in normalize_tr_text(c)
                and "oran" not in normalize_tr_text(c)
            ),
            None,
        )
        if val_col is None:
            val_col = next(
                (c for c in df_hpv.columns if "aktif" in normalize_tr_text(c) and "ort" not in normalize_tr_text(c)),
                None,
            )
        if val_col is None:
            val_col = next(
                (
                    c for c in df_hpv.columns
                    if any(k in normalize_tr_text(c) for k in ("tarama", "islem", "gecerli", "sayi", "test", "hpv", "numune"))
                    and not any(ex in normalize_tr_text(c) for ex in ("ort", "oran", "ilce", "kurum"))
                ),
                None,
            )

        if ilce_col is None or val_col is None:
            raise ValueError(
                f"'{getattr(f, 'name', 'dosya')}' dosyasında 'İlçe' ve 'Toplam Tarama' sütunları bulunamadı."
            )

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
                        
            # Manuel eşleştirme
            if canonical is None:
                ozel_eslestirmeler = {
                    "sureyyapasa": "Maltepe",
                    "kanuni sultan suleyman": "Küçükçekmece",
                    "cam ve sakura": "Başakşehir",
                    "lutfi kirdar": "Kartal",
                    "sadi konuk": "Bakırköy",
                    "cemil tascioglu": "Şişli",
                    "haseki": "Fatih",
                    "samatya": "Fatih",
                    "suleymaniye": "Zeytinburnu",
                    "istanbul egitim ve arastirma": "Fatih",
                    "ilhan varank": "Sancaktepe",
                    "marmara universitesi": "Pendik",
                    "haydarpasa": "Kadıköy",
                    "erenkoy": "Kadıköy",
                    "baltalimani": "Sarıyer",
                    "yedikule": "Zeytinburnu",
                    "sisli etfal": "Şişli",
                    "istinye": "Sarıyer",
                    "taksim": "Beyoğlu",
                    "zeynep kamil": "Üsküdar",
                    "mobil ketem istanbul-3": "Mobil Ketem"
                }
                for anahtar, ilce in ozel_eslestirmeler.items():
                    if anahtar in raw_ilce:
                        canonical = ilce
                        break

            if canonical:
                if canonical not in counts:
                    counts[canonical] = 0
                counts[canonical] += safe_int(row[val_col])

    return counts


@st.cache_data(show_spinner=False)
def load_birinci_basamak_ggk(files):
    if not files:
        return None
    file_list = files if isinstance(files, (list, tuple)) else [files]
    norm_to_canonical = {normalize_tr_text(d): d for d in ISTANBUL_39_ILCELER}
    norm_to_canonical["eyup"] = "Eyüpsultan"
    counts = {d: 0 for d in ISTANBUL_39_ILCELER}
    for f in file_list:
        xls = pd.ExcelFile(f)
        sheet = next((s for s in xls.sheet_names if normalize_tr_text(s) in ("ilce_bazli_ozet", "ilce bazli ozet")), xls.sheet_names[0])
        df_raw = pd.read_excel(xls, sheet_name=sheet, header=None)
        header_idx = 0
        best_score = -1
        for i, row in df_raw.head(15).iterrows():
            cells = [normalize_tr_text(v) for v in row.tolist() if pd.notna(v) and str(v).strip() != ""]
            if len(cells) < 2: continue
            score = 0
            if any(c in ("ilce", "ilce adi") or "ilce" in c for c in cells): score += 2
            if any("toplam tarama" in c or "aktif" in c for c in cells): score += 3
            if any(k in c for c in cells for k in ("toplam kayit", "kurum sayisi", "iptal", "gecerli istem", "cekim", "tarama", "ggk", "gaitada gizli kan", "kolorektal", "test", "numune")): score += 2
            if score > best_score and score >= 4:
                best_score = score
                header_idx = i
        df_ggk = pd.read_excel(xls, sheet_name=sheet, header=header_idx)
        df_ggk.columns = [str(c).strip() for c in df_ggk.columns]
        ilce_col = next((c for c in df_ggk.columns if "ilce" in normalize_tr_text(c)), None)
        val_col = next((c for c in df_ggk.columns if "toplam tarama" in normalize_tr_text(c) and "ort" not in normalize_tr_text(c) and "oran" not in normalize_tr_text(c)), None)
        if val_col is None: val_col = next((c for c in df_ggk.columns if "aktif" in normalize_tr_text(c) and "ort" not in normalize_tr_text(c)), None)
        if val_col is None: val_col = next((c for c in df_ggk.columns if any(k in normalize_tr_text(c) for k in ("tarama", "islem", "gecerli", "sayi", "test", "ggk", "numune")) and not any(ex in normalize_tr_text(c) for ex in ("ort", "oran", "ilce", "kurum"))), None)
        if ilce_col is None or val_col is None: continue
        for _, row in df_ggk.iterrows():
            raw_ilce = normalize_tr_text(row[ilce_col])
            if not raw_ilce or raw_ilce in ("nan", "none") or "toplam" in raw_ilce or "belirtilmemis" in raw_ilce: continue
            canonical = norm_to_canonical.get(raw_ilce)
            if canonical is None:
                for k, v in norm_to_canonical.items():
                    if k in raw_ilce:
                        canonical = v
                        break
            if canonical:
                counts[canonical] += safe_int(row[val_col])
    return counts



# --- PANDERA SCHEMA DEFINITION ---
KAN_TAR_SCHEMA = pa.DataFrameSchema({
    "Birim Adı": pa.Column(str, coerce=True, nullable=True),
    "Mamografi Gereken": pa.Column(float, coerce=True, nullable=True),
    "Mamografi Oranı": pa.Column(float, coerce=True, nullable=True),
    "Serviks Gereken": pa.Column(float, coerce=True, nullable=True),
    "Serviks Oranı": pa.Column(float, coerce=True, nullable=True),
    "Kolorektal Gereken": pa.Column(float, coerce=True, nullable=True),
    "Kolorektal Oranı": pa.Column(float, coerce=True, nullable=True)
})

@st.cache_data(show_spinner=False)
def load_data(files, asm_mapping, ilce_mapping=None):
    tum_veriler = []
    ilce_mapping = ilce_mapping or {}
    
    for file in files:
        dosya_adi = file.name
        xls = pd.ExcelFile(file)
        cp_year, cp_month = _extract_coverpage_period(xls)
        if cp_month and 1 <= cp_month <= 12:
            coverpage_donem_str = f"{cp_year:04d}-{cp_month:02d}" if cp_year > 0 else f"0000-{cp_month:02d}"
            donem_etiketi = _format_coverpage_period_label(cp_year, cp_month, fallback=dosya_adi)
        else:
            coverpage_donem_str = ""
            donem_etiketi = dosya_adi
        
        if 'Birim Bazında' in xls.sheet_names:
            df_test = pd.read_excel(xls, sheet_name='Birim Bazında', nrows=5)
            if any('kronik hastalik' in str(c).lower().replace('ı', 'i') for c in df_test.columns):
                df_raw = pd.read_excel(xls, sheet_name='Birim Bazında')
                df_raw.columns = [str(c).strip().lower().replace('ı', 'i') for c in df_raw.columns]
                
                df_pivot = df_raw.pivot_table(
                    index=['birim adi'], 
                    columns='kronik hastalik', 
                    values=['aylik gereken', 'yapilan'],
                    aggfunc='sum'
                ).reset_index()
                
                df_pivot.columns = ['_'.join(col).strip('_') for col in df_pivot.columns.values]
                
                temp_df = pd.DataFrame()
                temp_df['Birim Adı'] = df_pivot['birim adi']
                temp_df['Birim ID'] = (
                    temp_df['Birim Adı']
                    .astype(str)
                    .str.extract(r'(\d+)\s*\.?(?:Nolu|No\b|AHB|Aile\s*Hek)', flags=re.IGNORECASE)[0]
                    .fillna("Bilinmiyor")
                )
                temp_df['Dosya (Ay)'] = donem_etiketi
                temp_df['Coverpage_Donem'] = coverpage_donem_str
                
                def get_col(df, keyword, val_type):
                    for c in df.columns:
                        if val_type in c.lower() and keyword.lower() in c.lower():
                            return (
                                pd.to_numeric(df[c], errors='coerce')
                                .replace([float('inf'), float('-inf')], 0)
                                .fillna(0)
                            )
                    return pd.Series([0.0]*len(df))
                
                temp_df['Mamografi Gereken'] = get_col(df_pivot, 'mamograf', 'gereken')
                temp_df['Mamografi Yapılan'] = get_col(df_pivot, 'mamograf', 'yapilan')
                temp_df['Serviks Gereken'] = get_col(df_pivot, 'serv', 'gereken')
                temp_df['Serviks Yapılan'] = get_col(df_pivot, 'serv', 'yapilan')
                temp_df['Kolorektal Gereken'] = get_col(df_pivot, 'kolorek', 'gereken')
                temp_df['Kolorektal Yapılan'] = get_col(df_pivot, 'kolorek', 'yapilan')
                
                tum_veriler.append(temp_df)
                continue
                
        df_temp = pd.read_excel(xls, header=None, nrows=15)
        header_idx = 1 
        for i, row in df_temp.iterrows():
            row_str = " ".join([str(h).lower() for h in row.tolist()])
            if "birim" in row_str and "oran" in row_str:
                header_idx = i
                break
                
        df_old = pd.read_excel(xls, header=header_idx)
        df_old.columns = [str(c).strip() for c in df_old.columns]
        
        sutun_degisiklikleri = {}
        for col in df_old.columns:
            if col.lower() == "birim adi": sutun_degisiklikleri[col] = "Birim Adı"
            elif col.lower() == "birim id": sutun_degisiklikleri[col] = "Birim ID"
        if sutun_degisiklikleri:
            df_old = df_old.rename(columns=sutun_degisiklikleri)
            
        df_old = df_old.rename(columns={
            'Birim Id': 'Birim ID',
            'Gereken Tarama': 'Mamografi Gereken', 'Oran(%)': 'Mamografi Oranı',
            'Gereken Tarama.1': 'Serviks Gereken', 'Oran(%).1': 'Serviks Oranı',
            'Gereken Tarama.2': 'Kolorektal Gereken', 'Oran(%).2': 'Kolorektal Oranı'
        })

        gerekli_kolonlar = ['Birim Adı', 'Mamografi Gereken', 'Mamografi Oranı', 'Serviks Gereken', 'Serviks Oranı', 'Kolorektal Gereken', 'Kolorektal Oranı']
        eksik_kolonlar = [k for k in gerekli_kolonlar if k not in df_old.columns]
        if eksik_kolonlar:
            raise ValueError(f"'{dosya_adi}' dosyasında eksik sütunlar bulundu: {', '.join(eksik_kolonlar)}. Lütfen dosyanızın KAN-TAR formatına uygun olduğundan emin olun.")
        
        # Pandera Schema Validation
        try:
            df_old = KAN_TAR_SCHEMA.validate(df_old)
        except SchemaError as e:
            hatali_sutun = e.schema.name if hasattr(e.schema, 'name') else 'Bilinmiyor'
            raise ValueError(f"'{dosya_adi}' dosyasında veri tipi uyumsuzluğu! Hatalı Sütun: '{hatali_sutun}'. Lütfen sütun verilerini kontrol edin.")

        if 'Birim ID' not in df_old.columns:
            df_old['Birim ID'] = (
                df_old['Birim Adı']
                .astype(str)
                .str.extract(r'(\d+)\s*\.?(?:Nolu|No\b|AHB|Aile\s*Hek)', flags=re.IGNORECASE)[0]
                .fillna("Bilinmiyor")
            )
        
        for t in ['Mamografi', 'Serviks', 'Kolorektal']:
            gereken = (
                pd.to_numeric(df_old[f'{t} Gereken'], errors='coerce')
                .replace([float('inf'), float('-inf')], 0)
                .fillna(0)
            )
            oran = (
                pd.to_numeric(df_old[f'{t} Oranı'], errors='coerce')
                .replace([float('inf'), float('-inf')], 0)
                .fillna(0)
            )
            df_old[f'{t} Gereken'] = gereken
            df_old[f'{t} Yapılan'] = (oran * gereken / 100).round().fillna(0)
            
        df_old_final = df_old[['Birim Adı', 'Birim ID', 'Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']].copy()
        df_old_final['Dosya (Ay)'] = donem_etiketi
        df_old_final['Coverpage_Donem'] = coverpage_donem_str
        tum_veriler.append(df_old_final)

    combined_df = pd.concat(tum_veriler, ignore_index=True)

    combined_df = combined_df[combined_df['Birim Adı'].notna()].copy()
    combined_df['Birim Adı'] = combined_df['Birim Adı'].astype(str).str.strip()
    combined_df = combined_df[
        (combined_df['Birim Adı'] != '') &
        (combined_df['Birim Adı'].str.lower() != 'nan') &
        (~combined_df['Birim Adı'].str.lower().isin(['toplam', 'genel toplam']))
    ].reset_index(drop=True)

    sayisal_sutunlar = [
        'Mamografi Gereken', 'Mamografi Yapılan',
        'Serviks Gereken', 'Serviks Yapılan',
        'Kolorektal Gereken', 'Kolorektal Yapılan'
    ]
    for col in sayisal_sutunlar:
        combined_df[col] = (
            pd.to_numeric(combined_df[col], errors='coerce')
            .replace([float('inf'), float('-inf')], 0)
            .fillna(0)
        )

    unique_birimler = combined_df['Birim Adı'].unique()
    ilceler_upper = [(d, d.upper().replace('İ', 'I')) for d in ISTANBUL_39_ILCELER]

    # Eşleştirme sözlüklerini katmanlı yapıya hazırla
    if isinstance(asm_mapping, dict) and 'exact' in asm_mapping:
        exact_asm = asm_mapping['exact']
        canon_asm = asm_mapping['canon']
        ilce_no_asm = asm_mapping['ilce_no']
        has_asm_map = True
    elif isinstance(asm_mapping, dict) and len(asm_mapping) > 0:
        exact_asm = asm_mapping
        canon_asm = {}
        ilce_no_asm = {}
        has_asm_map = True
    else:
        exact_asm, canon_asm, ilce_no_asm = {}, {}, {}
        has_asm_map = False

    if isinstance(ilce_mapping, dict) and 'exact' in ilce_mapping:
        exact_ilce = ilce_mapping['exact']
        canon_ilce = ilce_mapping['canon']
        ilce_no_ilce = ilce_mapping['ilce_no']
    elif isinstance(ilce_mapping, dict):
        exact_ilce = ilce_mapping
        canon_ilce, ilce_no_ilce = {}, {}
    else:
        exact_ilce, canon_ilce, ilce_no_ilce = {}, {}, {}

    def resolve_asm_for_unique(birim_adi):
        if not has_asm_map:
            return "Sistemde ilce_asm_ahb.xlsx bulunamadı"
        n_key = normalize_tr_text(birim_adi)
        if n_key in exact_asm:
            return exact_asm[n_key]
        c_key = _canonicalize_ahb_key(birim_adi)
        if c_key in canon_asm:
            return canon_asm[c_key]
        d_norm, a_no = _extract_district_and_ahb_no(birim_adi)
        if d_norm and a_no is not None and (d_norm, a_no) in ilce_no_asm:
            return ilce_no_asm[(d_norm, a_no)]
        return "Bilinmeyen/Eksik ASM"

    def resolve_district_for_unique(birim_adi):
        n_key = normalize_tr_text(birim_adi)
        if n_key in exact_ilce:
            return exact_ilce[n_key]
        c_key = _canonicalize_ahb_key(birim_adi)
        if c_key in canon_ilce:
            return canon_ilce[c_key]
        d_norm, a_no = _extract_district_and_ahb_no(birim_adi)
        if d_norm and a_no is not None and (d_norm, a_no) in ilce_no_ilce:
            return ilce_no_ilce[(d_norm, a_no)]
        birim_adi_upper = birim_adi.upper().replace('İ', 'I')
        for d, d_up in ilceler_upper:
            if d_up in birim_adi_upper:
                return d
        if "EYÜP" in birim_adi_upper or "EYUP" in birim_adi_upper:
            return "Eyüpsultan"
        return "Diğer/Kurum Tabiplikleri"

    birim_to_asm = {b: resolve_asm_for_unique(b) for b in unique_birimler}
    birim_to_district = {b: resolve_district_for_unique(b) for b in unique_birimler}

    combined_df['ASM Adı'] = combined_df['Birim Adı'].map(birim_to_asm)
    combined_df['İlçe'] = combined_df['Birim Adı'].map(birim_to_district)
    return combined_df


@st.cache_data(show_spinner=False)
def get_excel(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Sıralama')
    return output.getvalue()


@st.cache_data(show_spinner=False)
def get_pdf(df, title, ust_bilgi_b64=None):
    fonts_loaded, font_face_css = setup_fonts()
    font_family = '"DejaVuSans", sans-serif' if fonts_loaded else "Helvetica, Arial, sans-serif"
    antet_html = (
        f"<div style='text-align: center; margin-bottom: 8px;'><img src='data:image/png;base64,{ust_bilgi_b64}' width='535' /></div>"
        if ust_bilgi_b64 else ""
    )
    
    html_content = f"""
    <!DOCTYPE html>
    <html lang="tr">
    <head>
    <meta charset="UTF-8">
    <style>
        {font_face_css}
        @page {{ size: A4; margin: 1cm; }}
        body {{ font-family: {font_family}; font-size: 10px; color: #333; }}
        h2 {{ text-align: center; color: #333; font-family: {font_family}; }}
        table {{ border-collapse: collapse; width: 100%; }}
        th, td {{ border: 1px solid #ddd; padding: 5px; text-align: left; font-family: {font_family}; }}
        th {{ background-color: #f4f6f9; font-weight: bold; }}
    </style>
    </head>
    <body>
        {antet_html}
        <h2>{title}</h2>
        {df.to_html(index=False)}
    </body>
    </html>
    """
    pdf_buffer = io.BytesIO()
    pisa.CreatePDF(io.BytesIO(html_content.encode('utf-8')), dest=pdf_buffer, encoding='utf-8')
    return pdf_buffer.getvalue()


def render_on_demand_pdf_button(df_pdf, title, file_name, button_label, key, ust_bilgi_b64=None):
    """
    PDF derleme işlemini yalnızca kullanıcı ilgili PDF butonuna tıkladığında tetikler;
    oluşturulan dosyayı oturumda önbelleğe alıp indirme butonunu gösterir.
    """
    state_key = f"pdf_blob_{key}"
    sig_key = f"pdf_sig_{key}"
    current_sig = (
        title,
        len(df_pdf),
        tuple(df_pdf.columns),
        tuple(df_pdf.iloc[0].astype(str)) if not df_pdf.empty else (),
        tuple(df_pdf.iloc[-1].astype(str)) if not df_pdf.empty else (),
        len(ust_bilgi_b64) if ust_bilgi_b64 else 0,
        file_name,
    )

    if st.session_state.get(sig_key) != current_sig:
        st.session_state.pop(state_key, None)
        st.session_state[sig_key] = current_sig

    if state_key not in st.session_state:
        if st.button(button_label, key=f"{key}_prep"):
            with st.spinner("PDF hazırlanıyor..."):
                st.session_state[state_key] = get_pdf(df_pdf, title, ust_bilgi_b64=ust_bilgi_b64)

    if state_key in st.session_state:
        st.download_button(
            label=f"⬇️ {file_name} İndir",
            data=st.session_state[state_key],
            file_name=file_name,
            mime="application/pdf",
            key=f"{key}_dl"
        )


def build_ilce_asm_ranking_df(ilce_detay, tarama_turu):
    gereken_col = f"{tarama_turu} Gereken"
    yapilan_col = f"{tarama_turu} Yapılan"
    asm_df = ilce_detay.groupby('ASM Adı', as_index=False)[[gereken_col, yapilan_col]].sum()
    asm_df['Oran (%)'] = (
        (asm_df[yapilan_col] / asm_df[gereken_col] * 100)
        .replace([float('inf'), float('-inf')], 0)
        .fillna(0)
    )
    asm_df = asm_df.sort_values(by=['Oran (%)', 'ASM Adı'], ascending=[False, True]).reset_index(drop=True)
    asm_df['İlçe İçi Sıra'] = asm_df.index + 1
    asm_df['Sıralı ASM Etiketi'] = asm_df.apply(lambda r: f"{safe_int(r['İlçe İçi Sıra'])}. {r['ASM Adı']}", axis=1)
    return asm_df


def _create_ilce_asm_chart_pillow_base64(asm_df, secilen_ilce, tarama_turu):
    """
    matplotlib bulunmadığında Pillow ile Türkçe karakter destekli yatay sıralama grafiği çizer.
    """
    reg_path, bold_path = get_turkish_font_paths()
    width = 1350
    row_h = 34
    top_pad = 55
    bottom_pad = 58
    left_pad = 350
    right_pad = 110
    height = max(240, top_pad + bottom_pad + len(asm_df) * row_h)

    img = Image.new("RGB", (width, height), (255, 255, 255))
    draw = ImageDraw.Draw(img)

    try:
        title_font = ImageFont.truetype(bold_path, 17) if bold_path else ImageFont.load_default()
        label_font = ImageFont.truetype(reg_path, 13) if reg_path else ImageFont.load_default()
        bold_font = ImageFont.truetype(bold_path, 13) if bold_path else ImageFont.load_default()
        small_font = ImageFont.truetype(reg_path, 11) if reg_path else ImageFont.load_default()
    except Exception:
        title_font = label_font = bold_font = small_font = ImageFont.load_default()

    title = f"{secilen_ilce} İlçesi - {tarama_turu} Taraması ASM İlçe İçi Sıralaması ve Oranları"
    draw.text((width // 2, 22), title, fill=(44, 62, 80), font=title_font, anchor="mm")

    max_val = max(100.0, float(asm_df['Oran (%)'].max()) + 12.0)
    plot_x0 = left_pad
    plot_x1 = width - right_pad
    plot_w = plot_x1 - plot_x0
    plot_y0 = top_pad
    plot_y1 = height - bottom_pad

    for tick in [0, 25, 50, 70, 100]:
        if tick <= max_val:
            gx = plot_x0 + int((tick / max_val) * plot_w)
            draw.line([(gx, plot_y0), (gx, plot_y1)], fill=(230, 230, 230), width=1)
            draw.text((gx, plot_y1 + 14), f"%{tick}", fill=(100, 100, 100), font=small_font, anchor="mm")

    for idx, row in asm_df.iterrows():
        y_center = plot_y0 + idx * row_h + row_h // 2
        bar_h = 20
        val = 0.0 if pd.isna(row['Oran (%)']) else float(row['Oran (%)'])
        label = str(row['Sıralı ASM Etiketi'])
        if len(label) > 40:
            label = label[:37] + "..."
        draw.text((plot_x0 - 10, y_center), label, fill=(44, 62, 80), font=label_font, anchor="rm")

        bar_w = int((val / max_val) * plot_w)
        if val >= 70:
            color = (41, 128, 185)   # Mavi (#2980b9)
        elif val >= 50:
            color = (243, 156, 18)   # Turuncu (#f39c12)
        else:
            color = (192, 57, 43)    # Kırmızı (#c0392b)

        draw.rectangle([plot_x0, y_center - bar_h // 2, plot_x0 + bar_w, y_center + bar_h // 2], fill=color)
        draw.text((plot_x0 + bar_w + 8, y_center), f"%{val:.2f}", fill=(44, 62, 80), font=bold_font, anchor="lm")

    x70 = plot_x0 + int((70.0 / max_val) * plot_w)
    for y in range(plot_y0, plot_y1, 10):
        draw.line([(x70, y), (x70, min(y + 6, plot_y1))], fill=(214, 48, 49), width=2)
    draw.text((x70, plot_y1 + 34), "Bakanlık %70 Alt Sınır Hedefi", fill=(214, 48, 49), font=small_font, anchor="mm")

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return base64.b64encode(buf.getvalue()).decode("utf-8")


@st.cache_data(show_spinner=False)
def create_ilce_asm_chart_base64(ilce_detay, secilen_ilce, tarama_turu):
    asm_df = build_ilce_asm_ranking_df(ilce_detay, tarama_turu)
    if asm_df.empty:
        return None

    if not HAS_MATPLOTLIB:
        return _create_ilce_asm_chart_pillow_base64(asm_df, secilen_ilce, tarama_turu)

    plot_df = asm_df.iloc[::-1]
    fig_height = min(10.5, max(2.4, len(plot_df) * 0.34))
    fig, ax = plt.subplots(figsize=(11.5, fig_height), dpi=150)

    bar_colors = ['#2980b9' if val >= 70 else ('#f39c12' if val >= 50 else '#c0392b') for val in plot_df['Oran (%)']]
    bars = ax.barh(plot_df['Sıralı ASM Etiketi'], plot_df['Oran (%)'], color=bar_colors, height=0.62)

    ax.axvline(70, color='#d63031', linestyle='--', linewidth=1.4, label='Bakanlık %70 Alt Sınır Hedefi')
    ax.set_xlim(0, max(105, plot_df['Oran (%)'].max() + 14))
    ax.set_xlabel('Başarı Oranı (%)', fontsize=9)
    ax.set_title(f"{secilen_ilce} İlçesi - {tarama_turu} Taraması ASM İlçe İçi Sıralaması ve Oranları", fontsize=11, fontweight='bold', pad=8)
    ax.tick_params(axis='both', labelsize=8.5)
    ax.grid(axis='x', linestyle=':', alpha=0.5)
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)

    for bar, val in zip(bars, plot_df['Oran (%)']):
        ax.text(
            val + 1.2,
            bar.get_y() + bar.get_height() / 2,
            f"%{val:.2f}",
            va='center',
            ha='left',
            fontsize=8.5,
            fontweight='bold',
            color='#2c3e50'
        )

    ax.legend(loc='lower right', fontsize=8.5, frameon=True)
    plt.tight_layout()

    buf = io.BytesIO()
    fig.savefig(buf, format='png', bbox_inches='tight')
    plt.close(fig)
    return base64.b64encode(buf.getvalue()).decode('utf-8')


@st.cache_data(show_spinner=False)
def create_istanbul_ilce_ranking_chart_base64(ilce_ozet_df, tarama_turu, baslik_etiket=None, goster_hedef_cizgisi=True):
    """
    Tüm İstanbul ilçelerinin ilgili tarama türündeki il sıralamasını ve oranlarını
    yatay çubuk grafik olarak üretir.
    """
    if ilce_ozet_df.empty:
        return None

    oran_col = f"{tarama_turu} Oranı"
    sira_col = f"{tarama_turu} Sıra"
    grafik_baslik = baslik_etiket or f"İstanbul İl Geneli - {tarama_turu} Taraması İlçe Sıralaması ve Oranları"

    sub_df = ilce_ozet_df.sort_values(by=[oran_col, 'İlçe'], ascending=[False, True]).reset_index(drop=True)
    sub_df['Sıralı Etiket'] = sub_df.apply(lambda r: f"{safe_int(r[sira_col])}. {r['İlçe']}", axis=1)

    if not HAS_MATPLOTLIB:
        pillow_df = pd.DataFrame({
            'Sıralı ASM Etiketi': sub_df['Sıralı Etiket'],
            'Oran (%)': sub_df[oran_col]
        })
        return _create_ilce_asm_chart_pillow_base64(pillow_df, "İstanbul Geneli", tarama_turu)

    plot_df = sub_df.iloc[::-1]
    fig_height = min(9.2, max(3.2, len(plot_df) * 0.22))
    fig, ax = plt.subplots(figsize=(6.4, fig_height), dpi=150)

    if goster_hedef_cizgisi:
        bar_colors = ['#2980b9' if val >= 70 else ('#f39c12' if val >= 50 else '#c0392b') for val in plot_df[oran_col]]
        ax.axvline(70, color='#d63031', linestyle='--', linewidth=1.3, label='%70 Hedef')
        x_upper = max(105, float(plot_df[oran_col].max()) + 16)
    else:
        bar_colors = ['#1f618d' for _ in plot_df[oran_col]]
        x_upper = max(35, float(plot_df[oran_col].max()) * 1.2 + 5)

    bars = ax.barh(plot_df['Sıralı Etiket'], plot_df[oran_col], color=bar_colors, height=0.66)

    ax.set_xlim(0, x_upper)
    ax.set_title(grafik_baslik, fontsize=9.5, fontweight='bold', pad=6)
    ax.tick_params(axis='both', labelsize=7.6)
    ax.grid(axis='x', linestyle=':', alpha=0.5)
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)

    for bar, val in zip(bars, plot_df[oran_col]):
        ax.text(
            val + 0.8,
            bar.get_y() + bar.get_height() / 2,
            f"%{val:.1f}",
            va='center',
            ha='left',
            fontsize=7.3,
            fontweight='bold',
            color='#2c3e50'
        )

    if goster_hedef_cizgisi:
        ax.legend(loc='lower right', fontsize=7.5, frameon=True)
    plt.tight_layout()

    buf = io.BytesIO()
    fig.savefig(buf, format='png', bbox_inches='tight')
    plt.close(fig)
    return base64.b64encode(buf.getvalue()).decode('utf-8')


@st.cache_data(show_spinner=False)
def get_istanbul_yonetici_ozeti_pdf(
    df,
    secilen_aylar,
    logo_b64=None,
    ust_bilgi_b64=None,
    hazirlayan_birim="Kanser Tarama ve Önleme Programları Birimi",
    sunulacak_makam="İl Sağlık Müdürlüğü Makamına",
    birinci_basamak_map=None,
    birinci_basamak_hpv_map=None,
    birinci_basamak_ggk_map=None,
    period_hints=None,
):
    """
    Tüm İstanbul ilçelerinin 3 tarama türündeki il geneli sayı/oranlarını, %70 hedef barajını
    geçen ilçe özetini, 2 sütunlu kompakt sıralama grafiklerini ve dikey A4 sayfasına tek
    bakışta sığan hücre içi birleştirilmiş karşılaştırmalı ilçe tablosunu üretir.
    """
    fonts_loaded, font_face_css = setup_fonts()
    font_family = '"DejaVuSans", sans-serif' if fonts_loaded else "Helvetica, Arial, sans-serif"

    aylar_str = _format_aylar_tek_tek(secilen_aylar, period_hints=period_hints)
    has_1bas = isinstance(birinci_basamak_map, dict)
    has_1bas_hpv = isinstance(birinci_basamak_hpv_map, dict)
    has_1bas_ggk = isinstance(birinci_basamak_ggk_map, dict)

    df_ilceler = df[df['İlçe'] != "Diğer/Kurum Tabiplikleri"].copy()
    if df_ilceler.empty:
        df_ilceler = df.copy()

    ilce_grup = df_ilceler.groupby('İlçe', as_index=False)[
        ['Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']
    ].sum()

    for t in ['Mamografi', 'Serviks', 'Kolorektal']:
        ilce_grup[f'{t} Oranı'] = (
            (ilce_grup[f'{t} Yapılan'] / ilce_grup[f'{t} Gereken'] * 100)
            .replace([float('inf'), float('-inf')], 0)
            .fillna(0)
        )
        ilce_grup = ilce_grup.sort_values(by=[f'{t} Oranı', 'İlçe'], ascending=[False, True]).reset_index(drop=True)
        ilce_grup[f'{t} Sıra'] = ilce_grup.index + 1

    if has_1bas:
        ilce_grup['1. Basamak Mamografi'] = ilce_grup['İlçe'].map(
            lambda d: safe_int(birinci_basamak_map.get(d, 0))
        )
        ilce_grup['1. Basamak Mamografi Oranı'] = (
            (ilce_grup['1. Basamak Mamografi'] / ilce_grup['Mamografi Gereken'] * 100)
            .replace([float('inf'), float('-inf')], 0)
            .fillna(0)
        )
        ilce_grup = ilce_grup.sort_values(
            by=['1. Basamak Mamografi Oranı', '1. Basamak Mamografi', 'İlçe'],
            ascending=[False, False, True],
        ).reset_index(drop=True)
        ilce_grup['1. Basamak Mamografi Sıra'] = ilce_grup.index + 1

    if has_1bas_hpv:
        ilce_grup['1. Basamak HPV'] = ilce_grup['İlçe'].map(
            lambda d: safe_int(birinci_basamak_hpv_map.get(d, 0))
        )
        ilce_grup['1. Basamak HPV Oranı'] = (
            (ilce_grup['1. Basamak HPV'] / ilce_grup['Serviks Gereken'] * 100)
            .replace([float('inf'), float('-inf')], 0)
            .fillna(0)
        )
        ilce_grup = ilce_grup.sort_values(
            by=['1. Basamak HPV Oranı', '1. Basamak HPV', 'İlçe'],
            ascending=[False, False, True],
        ).reset_index(drop=True)
        ilce_grup['1. Basamak HPV Sıra'] = ilce_grup.index + 1

    if has_1bas_ggk:
        ilce_grup['1. Basamak GGK'] = ilce_grup['İlçe'].map(
            lambda d: safe_int(birinci_basamak_ggk_map.get(d, 0))
        )
        ilce_grup['1. Basamak GGK Oranı'] = (
            (ilce_grup['1. Basamak GGK'] / ilce_grup['Kolorektal Gereken'] * 100)
            .replace([float('inf'), float('-inf')], 0)
            .fillna(0)
        )
        ilce_grup = ilce_grup.sort_values(
            by=['1. Basamak GGK Oranı', '1. Basamak GGK', 'İlçe'],
            ascending=[False, False, True],
        ).reset_index(drop=True)
        ilce_grup['1. Basamak GGK Sıra'] = ilce_grup.index + 1

    ilce_grup['Ortalama Oran'] = (
        ilce_grup['Mamografi Oranı'] + ilce_grup['Serviks Oranı'] + ilce_grup['Kolorektal Oranı']
    ) / 3.0
    ilce_grup['Gecilen Baraj Sayisi'] = (
        (ilce_grup['Mamografi Oranı'] >= 70.0).astype(int) +
        (ilce_grup['Serviks Oranı'] >= 70.0).astype(int) +
        (ilce_grup['Kolorektal Oranı'] >= 70.0).astype(int)
    )
    ilce_grup = ilce_grup.sort_values(by=['Ortalama Oran', 'İlçe'], ascending=[False, True]).reset_index(drop=True)
    ilce_grup['Genel Sıra'] = ilce_grup.index + 1

    toplam_ilce_sayisi = len(ilce_grup)

    def format_oran_exec(oran):
        if pd.isna(oran) or oran in (float("inf"), float("-inf")):
            oran = 0.0
        if oran >= 70.0:
            return f"<span style='color: #1e8449; font-weight: bold;'>%{oran:.2f}</span>"
        if oran < 50.0:
            return f"<span style='color: #c0392b; font-weight: bold;'>%{oran:.2f}</span>"
        return f"<span style='color: #2c3e50; font-weight: bold;'>%{oran:.2f}</span>"

    ozet_kartlar = {}
    baraj_ozet_satirlar = ""
    for t in ['Mamografi', 'Serviks', 'Kolorektal']:
        top_ger = safe_int(df[f'{t} Gereken'].sum())
        top_yap = safe_int(df[f'{t} Yapılan'].sum())
        il_oran = (top_yap / top_ger * 100) if top_ger > 0 else 0.0

        sirali_t = ilce_grup.sort_values(by=[f'{t} Oranı', 'İlçe'], ascending=[False, True]).reset_index(drop=True)
        en_iyi_ad = sirali_t.iloc[0]['İlçe'] if not sirali_t.empty else "-"
        en_iyi_oran = float(sirali_t.iloc[0][f'{t} Oranı']) if not sirali_t.empty else 0.0
        en_dusuk_ad = sirali_t.iloc[-1]['İlçe'] if not sirali_t.empty else "-"
        en_dusuk_oran = float(sirali_t.iloc[-1][f'{t} Oranı']) if not sirali_t.empty else 0.0

        gecen_df = sirali_t[sirali_t[f'{t} Oranı'] >= 70.0]
        gecen_sayi = len(gecen_df)
        kalan_sayi = max(0, toplam_ilce_sayisi - gecen_sayi)
        gecen_ilceler_str = (
            ", ".join([f"{r['İlçe']} (%{r[f'{t} Oranı']:.1f})" for _, r in gecen_df.iterrows()])
            if not gecen_df.empty else "Hedef barajını geçen ilçe bulunmamaktadır."
        )

        ozet_kartlar[t] = {
            'top_ger': f"{top_ger:,}".replace(",", "."),
            'top_yap': f"{top_yap:,}".replace(",", "."),
            'il_oran_html': format_oran_exec(il_oran),
            'gecen_sayi': gecen_sayi,
            'kalan_sayi': kalan_sayi,
            'en_iyi': f"{en_iyi_ad} (%{en_iyi_oran:.2f})",
            'en_dusuk': f"{en_dusuk_ad} (%{en_dusuk_oran:.2f})",
        }

        baraj_ozet_satirlar += f"""
        <tr>
            <td class="left-align"><b>{t}</b></td>
            <td style="color: #1e8449; font-weight: bold;">{gecen_sayi} / {toplam_ilce_sayisi}</td>
            <td style="color: #c0392b; font-weight: bold;">{kalan_sayi}</td>
            <td class="left-align" style="font-size: 7.8px; line-height: 1.35;">{gecen_ilceler_str}</td>
        </tr>
        """

    birinci_bas_kart_html = ""
    if has_1bas:
        top_mamo_ger = safe_int(df['Mamografi Gereken'].sum())
        top_1bas_yap = sum(safe_int(birinci_basamak_map.get(d, 0)) for d in ISTANBUL_39_ILCELER)
        il_1bas_oran = (top_1bas_yap / top_mamo_ger * 100) if top_mamo_ger > 0 else 0.0
        sirali_1bas = ilce_grup.sort_values(
            by=['1. Basamak Mamografi Oranı', '1. Basamak Mamografi', 'İlçe'],
            ascending=[False, False, True],
        ).reset_index(drop=True)
        en_iyi_1bas = f"{sirali_1bas.iloc[0]['İlçe']} (%{sirali_1bas.iloc[0]['1. Basamak Mamografi Oranı']:.2f})" if not sirali_1bas.empty else "-"
        top_1bas_fmt = f"{top_1bas_yap:,}".replace(",", ".")
        birinci_bas_kart_html = f"""
        <div style="border-top: 1px dashed #bdc3c7; margin-top: 5px; padding-top: 5px; font-size: 8.3px; color: #1f4e78;">
            <div><b>1. Basamak Mamografi: %{il_1bas_oran:.2f}</b> ({top_1bas_fmt} çekim)</div>
            <div style="font-size: 7.7px; color: #555;">En Yüksek 1. Bas.: <b>{en_iyi_1bas}</b></div>
        </div>
        """

    birinci_bas_hpv_kart_html = ""
    if has_1bas_hpv:
        top_serv_ger = safe_int(df['Serviks Gereken'].sum())
        top_1bas_hpv_yap = sum(safe_int(birinci_basamak_hpv_map.get(d, 0)) for d in ISTANBUL_39_ILCELER)
        il_1bas_hpv_oran = (top_1bas_hpv_yap / top_serv_ger * 100) if top_serv_ger > 0 else 0.0
        sirali_1bas_hpv = ilce_grup.sort_values(
            by=['1. Basamak HPV Oranı', '1. Basamak HPV', 'İlçe'],
            ascending=[False, False, True],
        ).reset_index(drop=True)
        en_iyi_1bas_hpv = f"{sirali_1bas_hpv.iloc[0]['İlçe']} (%{sirali_1bas_hpv.iloc[0]['1. Basamak HPV Oranı']:.2f})" if not sirali_1bas_hpv.empty else "-"
        top_1bas_hpv_fmt = f"{top_1bas_hpv_yap:,}".replace(",", ".")
        birinci_bas_hpv_kart_html = f"""
        <div style="border-top: 1px dashed #bdc3c7; margin-top: 5px; padding-top: 5px; font-size: 8.3px; color: #1f4e78;">
            <div><b>1. Basamak HPV: %{il_1bas_hpv_oran:.2f}</b> ({top_1bas_hpv_fmt} tarama)</div>
            <div style="font-size: 7.7px; color: #555;">En Yüksek 1. Bas.: <b>{en_iyi_1bas_hpv}</b></div>
        </div>
        """

    uc_tarama_gecen = ilce_grup[ilce_grup['Gecilen Baraj Sayisi'] == 3]['İlçe'].tolist()
    uc_tarama_str = ", ".join(uc_tarama_gecen) if uc_tarama_gecen else "Henüz 3 taramada birden %70 barajını geçen ilçe bulunmamaktadır."

    baraj_bolumu_html = f"""
    <h2>2. %70 Bakanlık Hedef Barajı Özeti</h2>
    <div class="callout-strip">
        <b>3 Taramada Birden %70 Barajını Geçen İlçeler ({len(uc_tarama_gecen)} İlçe):</b> {uc_tarama_str}
    </div>
    <table class="clean-table">
        <tr>
            <th class="left-align" width="14%">Tarama Türü</th>
            <th width="13%">%70 Üstü İlçe</th>
            <th width="13%">%70 Altı İlçe</th>
            <th class="left-align" width="60%">%70 Hedef Barajını Geçen İlçeler ve Oranları</th>
        </tr>
        {baraj_ozet_satirlar}
    </table>
    """

    ust_baslik_html = _build_bilgi_notu_header_html(
        ust_bilgi_b64=ust_bilgi_b64,
        logo_b64=logo_b64,
        baslik_text="İstanbul İl Geneli KAN-TAR Yönetici Özeti Raporu",
        aylar_str=aylar_str,
        ek_bilgi_str=f"<b>Değerlendirilen İlçe:</b> {toplam_ilce_sayisi}",
        hazirlayan_birim=hazirlayan_birim,
        sunulacak_makam=sunulacak_makam,
    )

    chart_items = []
    mamo_b64 = create_istanbul_ilce_ranking_chart_base64(
        ilce_grup, 'Mamografi', baslik_etiket="Mamografi İlçe Sıralaması (%)"
    )
    if mamo_b64:
        chart_items.append(mamo_b64)
    if has_1bas:
        b1_mamo_b64 = create_istanbul_ilce_ranking_chart_base64(
            ilce_grup,
            '1. Basamak Mamografi',
            baslik_etiket="1. Basamak Mamografi İlçe Sıralaması (%)",
            goster_hedef_cizgisi=False,
        )
        if b1_mamo_b64:
            chart_items.append(b1_mamo_b64)

    serv_b64 = create_istanbul_ilce_ranking_chart_base64(
        ilce_grup, 'Serviks', baslik_etiket="Serviks İlçe Sıralaması (%)"
    )
    if serv_b64:
        chart_items.append(serv_b64)
    if has_1bas_hpv:
        b1_hpv_b64 = create_istanbul_ilce_ranking_chart_base64(
            ilce_grup,
            '1. Basamak HPV',
            baslik_etiket="1. Basamak HPV İlçe Sıralaması (%)",
            goster_hedef_cizgisi=False,
        )
        if b1_hpv_b64:
            chart_items.append(b1_hpv_b64)

    kolo_b64 = create_istanbul_ilce_ranking_chart_base64(
        ilce_grup, 'Kolorektal', baslik_etiket="Kolorektal İlçe Sıralaması (%)"
    )
    if kolo_b64:
        chart_items.append(kolo_b64)

    chart_grid_rows = ""
    for i in range(0, len(chart_items), 2):
        left_img = f"<img src='data:image/png;base64,{chart_items[i]}' width='262' />"
        right_img = (
            f"<img src='data:image/png;base64,{chart_items[i + 1]}' width='262' />"
            if i + 1 < len(chart_items) else ""
        )
        chart_grid_rows += f"""
        <tr>
            <td width="50%" style="border: none; text-align: center; vertical-align: top; padding: 3px;">{left_img}</td>
            <td width="50%" style="border: none; text-align: center; vertical-align: top; padding: 3px;">{right_img}</td>
        </tr>
        """

    # Sütun genişlikleri (1. Basamak dosyalarının yüklenme durumuna göre toplam %100 olacak şekilde)
    if has_1bas and has_1bas_hpv:
        w_sira, w_ilce, w_mamo, w_b1m, w_serv, w_b1h, w_kolo, w_ort = (
            "5%", "14%", "14.5%", "12.5%", "14.5%", "12.5%", "14.5%", "12%"
        )
    elif has_1bas:
        w_sira, w_ilce, w_mamo, w_b1m, w_serv, w_b1h, w_kolo, w_ort = (
            "6%", "16%", "16.5%", "14%", "16.5%", "0%", "16.5%", "14.5%"
        )
    elif has_1bas_hpv:
        w_sira, w_ilce, w_mamo, w_b1m, w_serv, w_b1h, w_kolo, w_ort = (
            "6%", "16%", "16.5%", "0%", "16.5%", "14%", "16.5%", "14.5%"
        )
    else:
        w_sira, w_ilce, w_mamo, w_b1m, w_serv, w_b1h, w_kolo, w_ort = (
            "6%", "18%", "19%", "0%", "19%", "0%", "19%", "19%"
        )

    def _compact_rate_cell(oran, sira, sub_text):
        return f"{format_oran_exec(oran)} <span class='rank-tag'>({safe_int(sira)}.)</span><br><span class='sub-val'>{sub_text}</span>"

    tablo_satirlari_html = ""
    for _, r in ilce_grup.iterrows():
        m_ger = f"{safe_int(r['Mamografi Gereken']):,}".replace(",", ".")
        m_yap = f"{safe_int(r['Mamografi Yapılan']):,}".replace(",", ".")
        s_ger = f"{safe_int(r['Serviks Gereken']):,}".replace(",", ".")
        s_yap = f"{safe_int(r['Serviks Yapılan']):,}".replace(",", ".")
        k_ger = f"{safe_int(r['Kolorektal Gereken']):,}".replace(",", ".")
        k_yap = f"{safe_int(r['Kolorektal Yapılan']):,}".replace(",", ".")

        gecilen_sayi = safe_int(r['Gecilen Baraj Sayisi'])
        baraj_rozet_renk = "#1e8449" if gecilen_sayi == 3 else ("#b9770e" if gecilen_sayi >= 1 else "#c0392b")

        b1_mamo_td = ""
        if has_1bas:
            b1_sayi = f"{safe_int(r['1. Basamak Mamografi']):,}".replace(",", ".")
            b1_oran = float(r['1. Basamak Mamografi Oranı'])
            b1_sira = safe_int(r['1. Basamak Mamografi Sıra'])
            b1_mamo_td = (
                f"<td><span style='color: #1f4e78; font-weight: bold;'>%{b1_oran:.2f}</span> "
                f"<span class='rank-tag'>({b1_sira}.)</span><br><span class='sub-val'>{b1_sayi} çekim</span></td>"
            )

        b1_hpv_td = ""
        if has_1bas_hpv:
            b1_hpv_sayi = f"{safe_int(r['1. Basamak HPV']):,}".replace(",", ".")
            b1_hpv_oran = float(r['1. Basamak HPV Oranı'])
            b1_hpv_sira = safe_int(r['1. Basamak HPV Sıra'])
            b1_hpv_td = (
                f"<td><span style='color: #1f4e78; font-weight: bold;'>%{b1_hpv_oran:.2f}</span> "
                f"<span class='rank-tag'>({b1_hpv_sira}.)</span><br><span class='sub-val'>{b1_hpv_sayi} tarama</span></td>"
            )

        tablo_satirlari_html += f"""
        <tr>
            <td style="font-weight: bold; color: #2c3e50;">{safe_int(r['Genel Sıra'])}.</td>
            <td class="left-align"><b>{r['İlçe']}</b></td>
            <td>{_compact_rate_cell(r['Mamografi Oranı'], r['Mamografi Sıra'], f"{m_yap} / {m_ger}")}</td>
            {b1_mamo_td}
            <td>{_compact_rate_cell(r['Serviks Oranı'], r['Serviks Sıra'], f"{s_yap} / {s_ger}")}</td>
            {b1_hpv_td}
            <td>{_compact_rate_cell(r['Kolorektal Oranı'], r['Kolorektal Sıra'], f"{k_yap} / {k_ger}")}</td>
            <td>{format_oran_exec(r['Ortalama Oran'])}<br><span style="color: {baraj_rozet_renk}; font-size: 6.4px; font-weight: bold;">{gecilen_sayi}/3 hedef</span></td>
        </tr>
        """

    b1_mamo_th = (
        f'<th width="{w_b1m}">1. Bas. Mamo<br><span class="th-sub">Oran (Sıra) / Çekim</span></th>'
        if has_1bas else ""
    )
    b1_hpv_th = (
        f'<th width="{w_b1h}">1. Bas. HPV<br><span class="th-sub">Oran (Sıra) / Tarama</span></th>'
        if has_1bas_hpv else ""
    )

    html_content = f"""
    <!DOCTYPE html>
    <html lang="tr">
    <head>
    <meta charset="UTF-8">
    <style>
        {font_face_css}
        @page {{ size: A4; margin: 0.8cm; }}
        body {{ font-family: {font_family}; font-size: 9px; color: #2c3e50; }}
        .antet-banner-box {{ text-align: center; margin-bottom: 6px; }}
        .bilgi-notu-kunye {{ width: 100%; border-collapse: collapse; margin-bottom: 8px; }}
        .bilgi-notu-kunye td {{ border: 1px solid #d5d8dc; padding: 3.5px 7px; font-size: 8.3px; font-family: {font_family}; }}
        .bilgi-notu-kunye .kunye-etiket {{ font-weight: bold; text-align: left; background-color: #f8f9fa; color: #2c3e50; }}
        .bilgi-notu-kunye .kunye-deger {{ text-align: left; color: #222; }}
        .top-header-table {{ width: 100%; border-collapse: collapse; margin-bottom: 10px; }}
        h1 {{ text-align: center; color: #1b2631; font-size: 15.5px; margin-bottom: 4px; font-family: {font_family}; }}
        .header-info {{ text-align: center; font-size: 10px; margin-bottom: 10px; color: #7f8c8d; font-family: {font_family}; }}
        h2 {{ color: #1b2631; font-size: 11.5px; border-bottom: 1.5px solid #2c3e50; padding-bottom: 3px; margin-top: 11px; margin-bottom: 6px; font-family: {font_family}; }}
        table.clean-table {{ border-collapse: collapse; width: 100%; margin-bottom: 8px; }}
        table.clean-table th, table.clean-table td {{ border: 1px solid #dfe6e9; padding: 4px 5px; font-size: 7.8px; font-family: {font_family}; text-align: center; }}
        table.clean-table th {{ background-color: #ecf0f1; font-weight: bold; color: #2c3e50; }}
        .left-align {{ text-align: left !important; padding-left: 4px !important; }}
        .summary-table {{ width: 100%; border-collapse: collapse; margin-bottom: 8px; }}
        .summary-table th {{ background-color: #2c3e50; color: white; font-size: 10px; padding: 5px; border: 1px solid #2c3e50; font-family: {font_family}; }}
        .summary-table td {{ font-size: 9px; padding: 6px 7px; line-height: 1.42; background-color: #f9fbfc; vertical-align: top; border: 1px solid #dfe6e9; font-family: {font_family}; }}
        .callout-strip {{ background-color: #f4f6f7; border-left: 3px solid #2c3e50; padding: 5px 8px; font-size: 8px; margin-bottom: 6px; line-height: 1.38; }}
        .legend-note {{ font-size: 7.5px; color: #555; margin-bottom: 4px; }}
        table.comp-table {{ width: 100%; border-collapse: collapse; table-layout: fixed; }}
        table.comp-table th {{ background-color: #2c3e50; color: #ffffff; font-size: 7.3px; padding: 3.5px 2px; border: 1px solid #2c3e50; text-align: center; font-family: {font_family}; }}
        table.comp-table td {{ border: 1px solid #dfe6e9; padding: 1.6px 2px; font-size: 7.2px; text-align: center; line-height: 1.15; font-family: {font_family}; }}
        table.comp-table tr:nth-child(even) td {{ background-color: #f8f9fa; }}
        .th-sub {{ font-size: 5.9px; font-weight: normal; color: #d5dbdb; }}
        .rank-tag {{ font-size: 6.4px; color: #555; }}
        .sub-val {{ font-size: 6.1px; color: #636e72; }}
    </style>
    </head>
    <body>
        {ust_baslik_html}

        <h2>1. İstanbul İl Geneli Genel Performans Özeti</h2>
        <table class="summary-table">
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
                    {birinci_bas_kart_html}
                </td>
                <td>
                    <div style="font-size: 12px; margin-bottom: 3px;">İl Geneli Oran: {ozet_kartlar['Serviks']['il_oran_html']}</div>
                    <div>Gereken: <b>{ozet_kartlar['Serviks']['top_ger']}</b> | Yapılan: <b>{ozet_kartlar['Serviks']['top_yap']}</b></div>
                    <div>%70 Barajını Geçen: <b>{ozet_kartlar['Serviks']['gecen_sayi']} / {toplam_ilce_sayisi} ilçe</b></div>
                    <div style="margin-top: 3px; font-size: 7.8px; color: #555;">En Yüksek: <b>{ozet_kartlar['Serviks']['en_iyi']}</b><br>En Düşük: <b>{ozet_kartlar['Serviks']['en_dusuk']}</b></div>
                    {birinci_bas_hpv_kart_html}
                </td>
                <td>
                    <div style="font-size: 12px; margin-bottom: 3px;">İl Geneli Oran: {ozet_kartlar['Kolorektal']['il_oran_html']}</div>
                    <div>Gereken: <b>{ozet_kartlar['Kolorektal']['top_ger']}</b> | Yapılan: <b>{ozet_kartlar['Kolorektal']['top_yap']}</b></div>
                    <div>%70 Barajını Geçen: <b>{ozet_kartlar['Kolorektal']['gecen_sayi']} / {toplam_ilce_sayisi} ilçe</b></div>
                    <div style="margin-top: 3px; font-size: 7.8px; color: #555;">En Yüksek: <b>{ozet_kartlar['Kolorektal']['en_iyi']}</b><br>En Düşük: <b>{ozet_kartlar['Kolorektal']['en_dusuk']}</b></div>
                </td>
            </tr>
        </table>

        {baraj_bolumu_html}

        <h2>3. Tarama Türlerine Göre İlçe Sıralaması Grafikleri</h2>
        <table style="width: 100%; border-collapse: collapse;">
            {chart_grid_rows}
        </table>

        <pdf:nextpage />
        <h2 style="margin-top: 0;">4. Tüm İlçelerin Karşılaştırmalı Başarı Oranları ve İl Sıralamaları</h2>
        <div class="legend-note">
            <b>Renk Göstergesi:</b> <span style="color: #1e8449; font-weight: bold;">Yeşil (%70 ve üzeri - Hedef Üstü)</span> |
            <b>Koyu Gri (%50 - %69,99)</b> |
            <span style="color: #c0392b; font-weight: bold;">Kırmızı (%50 altı - Kritik Uyarı)</span>
        </div>
        <table class="comp-table">
            <tr>
                <th width="{w_sira}">Sıra</th>
                <th width="{w_ilce}" class="left-align">İlçe</th>
                <th width="{w_mamo}">Mamografi<br><span class="th-sub">Oran (Sıra) / Yapılan</span></th>
                {b1_mamo_th}
                <th width="{w_serv}">Serviks<br><span class="th-sub">Oran (Sıra) / Yapılan</span></th>
                {b1_hpv_th}
                <th width="{w_kolo}">Kolorektal<br><span class="th-sub">Oran (Sıra) / Yapılan</span></th>
                <th width="{w_ort}">Ort. / Hedef<br><span class="th-sub">3 Tarama / %70</span></th>
            </tr>
            {tablo_satirlari_html}
        </table>
    </body>
    </html>
    """

    pdf_buffer = io.BytesIO()
    pisa.CreatePDF(io.BytesIO(html_content.encode('utf-8')), dest=pdf_buffer, encoding='utf-8')
    return pdf_buffer.getvalue()


@st.cache_data(show_spinner=False)
def get_ilce_rapor_pdf(
    df,
    secilen_ilce,
    secilen_aylar,
    logo_b64=None,
    ust_bilgi_b64=None,
    hazirlayan_birim="Kanser Tarama ve Önleme Programları Birimi",
    sunulacak_makam="İl Sağlık Müdürlüğü Makamına",
    birinci_basamak_map=None,
    birinci_basamak_hpv_map=None,
    period_hints=None,
):
    fonts_loaded, font_face_css = setup_fonts()
    font_family = '"DejaVuSans", sans-serif' if fonts_loaded else "Helvetica, Arial, sans-serif"
    has_1bas = isinstance(birinci_basamak_map, dict)
    has_1bas_hpv = isinstance(birinci_basamak_hpv_map, dict)
    
    aylar_str = _format_aylar_tek_tek(secilen_aylar, period_hints=period_hints)
    
    ilce_grup = df.groupby('İlçe')[['Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']].sum().reset_index()
    for t in ['Mamografi', 'Serviks', 'Kolorektal']:
        ilce_grup[f'{t} Oranı'] = (
            (ilce_grup[f'{t} Yapılan'] / ilce_grup[f'{t} Gereken'] * 100)
            .replace([float('inf'), float('-inf')], 0)
            .fillna(0)
        )
        ilce_grup[f'{t} Sıra'] = ilce_grup[f'{t} Oranı'].rank(ascending=False, method='min').fillna(0).astype(int)

    if has_1bas:
        ilce_grup['1. Basamak Mamografi'] = ilce_grup['İlçe'].map(
            lambda d: safe_int(birinci_basamak_map.get(d, 0))
        )
        ilce_grup['1. Basamak Mamografi Oranı'] = (
            (ilce_grup['1. Basamak Mamografi'] / ilce_grup['Mamografi Gereken'] * 100)
            .replace([float('inf'), float('-inf')], 0)
            .fillna(0)
        )
        ilce_grup['1. Basamak Mamografi Sıra'] = (
            ilce_grup['1. Basamak Mamografi Oranı']
            .rank(ascending=False, method='min')
            .fillna(0)
            .astype(int)
        )

    if has_1bas_hpv:
        ilce_grup['1. Basamak HPV'] = ilce_grup['İlçe'].map(
            lambda d: safe_int(birinci_basamak_hpv_map.get(d, 0))
        )
        ilce_grup['1. Basamak HPV Oranı'] = (
            (ilce_grup['1. Basamak HPV'] / ilce_grup['Serviks Gereken'] * 100)
            .replace([float('inf'), float('-inf')], 0)
            .fillna(0)
        )
        ilce_grup['1. Basamak HPV Sıra'] = (
            ilce_grup['1. Basamak HPV Oranı']
            .rank(ascending=False, method='min')
            .fillna(0)
            .astype(int)
        )
        
    ilce_ozet = ilce_grup[ilce_grup['İlçe'] == secilen_ilce].iloc[0]
    ilce_detay = df[df['İlçe'] == secilen_ilce]

    gecersiz_asm_etiketleri = {
        "",
        "Bilinmeyen/Eksik ASM",
        "Sistemde ilce_asm_ahb.xlsx bulunamadı",
        "Sistemde ASM_AHB_Eslestirme.xlsx bulunamadı",
    }
    gecerli_asmler = [
        a for a in ilce_detay['ASM Adı'].dropna().unique()
        if str(a).strip() not in gecersiz_asm_etiketleri
    ]
    asm_sayisi = len(gecerli_asmler)
    ahb_sayisi = safe_int(ilce_detay['Birim Adı'].nunique())
    kapsam_aciklama = (
        f"İlgili ilçeye bağlı toplam {asm_sayisi} ASM ve {ahb_sayisi} AHB değerlendirilmiştir. "
        "SİNA sistemi üzerinden elde edilen kanser tarama verileri aşağıda sunulmuştur:"
    )
    
    def format_oran(oran):
        if pd.isna(oran) or oran in (float("inf"), float("-inf")):
            oran = 0
        if oran < 50.0:
            return f"<span style='color: red; font-weight: bold;'>%{oran:.2f} (Uyarı)</span>"
        return f"%{oran:.2f}"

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
        <div style='border-top: 1px dashed #bdc3c7; margin-top: 6px; padding-top: 5px;'>
            <div style='font-size: 9.5px; color: #1f4e78;'><b>1. Basamak Tarama:</b> %{b1_oran:.2f}</div>
            <div style='font-size: 8.5px; color: #444; margin-top: 1px;'>1. Basamak Çekim: <b>{b1_sayi_str} / {m_ger_str}</b></div>
            <div style='font-size: 9px; color: #1f4e78; margin-top: 1px;'>1. Basamak İstanbul Sırası: <b>{b1_sira}.</b></div>
        </div>
        """

    birinci_bas_hpv_alt_html = ""
    if has_1bas_hpv:
        b1_hpv_sayi = safe_int(ilce_ozet['1. Basamak HPV'])
        b1_hpv_sayi_str = f"{b1_hpv_sayi:,}".replace(",", ".")
        b1_hpv_oran = float(ilce_ozet['1. Basamak HPV Oranı'])
        b1_hpv_sira = safe_int(ilce_ozet['1. Basamak HPV Sıra'])
        birinci_bas_hpv_alt_html = f"""
        <div style='border-top: 1px dashed #bdc3c7; margin-top: 6px; padding-top: 5px;'>
            <div style='font-size: 9.5px; color: #1f4e78;'><b>1. Basamak HPV Tarama:</b> %{b1_hpv_oran:.2f}</div>
            <div style='font-size: 8.5px; color: #444; margin-top: 1px;'>1. Basamak Tarama: <b>{b1_hpv_sayi_str} / {s_ger_str}</b></div>
            <div style='font-size: 9px; color: #1f4e78; margin-top: 1px;'>1. Basamak İstanbul Sırası: <b>{b1_hpv_sira}.</b></div>
        </div>
        """

    ust_baslik_html = _build_bilgi_notu_header_html(
        ust_bilgi_b64=ust_bilgi_b64,
        logo_b64=logo_b64,
        baslik_text=f"{secilen_ilce} İlçesi KAN-TAR Değerlendirme Raporu",
        aylar_str=aylar_str,
        ek_bilgi_str=f"<b>Değerlendirilen İlçe:</b> {secilen_ilce}",
        hazirlayan_birim=hazirlayan_birim,
        sunulacak_makam=sunulacak_makam,
        kapsam_aciklama=kapsam_aciklama,
    )

    html_content = f"""
    <!DOCTYPE html>
    <html lang="tr">
    <head>
    <meta charset="UTF-8">
    <style>
        {font_face_css}
        @page {{ size: A4; margin: 1cm; }}
        body {{ font-family: {font_family}; font-size: 10px; color: #333; }}
        .antet-banner-box {{ text-align: center; margin-bottom: 6px; }}
        .bilgi-notu-kunye {{ width: 100%; border-collapse: collapse; margin-bottom: 10px; }}
        .bilgi-notu-kunye td {{ border: 1px solid #d5d8dc; padding: 4px 7px; font-size: 8.5px; font-family: {font_family}; }}
        .bilgi-notu-kunye .kunye-etiket {{ font-weight: bold; text-align: left; background-color: #f8f9fa; color: #2c3e50; }}
        .bilgi-notu-kunye .kunye-deger {{ text-align: left; color: #222; }}
        .top-header-table {{ width: 100%; border-collapse: collapse; margin-bottom: 12px; }}
        h1 {{ text-align: center; color: #2c3e50; font-size: 16px; margin-bottom: 5px; font-family: {font_family}; }}
        .header-info {{ text-align: center; font-size: 11px; margin-bottom: 20px; color: #7f8c8d; font-family: {font_family}; }}
        h2 {{ color: #34495e; font-size: 13px; border-bottom: 1px solid #ccc; padding-bottom: 3px; margin-top: 15px; font-family: {font_family}; }}
        h3 {{ color: #16a085; font-size: 11px; margin-top: 10px; margin-bottom: 5px; font-family: {font_family}; }}
        table {{ border-collapse: collapse; width: 100%; margin-bottom: 5px; }}
        th, td {{ border: 1px solid #bdc3c7; padding: 3px; font-size: 8.5px; font-family: {font_family}; }}
        th {{ background-color: #ecf0f1; font-weight: bold; text-align: center; }}
        td {{ text-align: center; }}
        .left-align {{ text-align: left; }}
        .summary-table th {{ background-color: #34495e; color: white; }}
        .summary-table td {{ font-size: 10.5px; padding: 8px; vertical-align: top; }}
        .chart-box {{ text-align: center; margin-top: 8px; margin-bottom: 12px; }}
    </style>
    </head>
    <body>
        {ust_baslik_html}
        
        <h2>1. İlçe Genel Durumu ve İstanbul Sıralaması</h2>
        <table class="summary-table">
            <tr>
                <th>Mamografi Taraması</th>
                <th>Serviks Taraması</th>
                <th>Kolorektal Taraması</th>
            </tr>
            <tr>
                <td>
                    <div><b>Toplam Tarama:</b> {format_oran(ilce_ozet['Mamografi Oranı'])}</div>
                    <div style='font-size: 8.5px; color: #444; margin-top: 2px;'>Yapılan / Gereken: <b>{m_yap_str} / {m_ger_str}</b></div>
                    <div style='font-size: 9px; color: #555; margin-top: 1px;'>İstanbul Sırası: <b>{safe_int(ilce_ozet['Mamografi Sıra'])}.</b></div>
                    {birinci_bas_mamografi_alt_html}
                </td>
                <td>
                    <div><b>Toplam Tarama:</b> {format_oran(ilce_ozet['Serviks Oranı'])}</div>
                    <div style='font-size: 8.5px; color: #444; margin-top: 2px;'>Yapılan / Gereken: <b>{s_yap_str} / {s_ger_str}</b></div>
                    <div style='font-size: 9px; color: #555; margin-top: 1px;'>İstanbul Sırası: <b>{safe_int(ilce_ozet['Serviks Sıra'])}.</b></div>
                    {birinci_bas_hpv_alt_html}
                </td>
                <td>
                    <div><b>Toplam Tarama:</b> {format_oran(ilce_ozet['Kolorektal Oranı'])}</div>
                    <div style='font-size: 8.5px; color: #444; margin-top: 2px;'>Yapılan / Gereken: <b>{k_yap_str} / {k_ger_str}</b></div>
                    <div style='font-size: 9px; color: #555; margin-top: 1px;'>İstanbul Sırası: <b>{safe_int(ilce_ozet['Kolorektal Sıra'])}.</b></div>
                </td>
            </tr>
        </table>
        
        <h2>2. ASM İlçe İçi Sıralaması ve Başarı Oranları Grafikleri</h2>
    """

    for tarama_turu in ['Mamografi', 'Serviks', 'Kolorektal']:
        chart_b64 = create_ilce_asm_chart_base64(ilce_detay, secilen_ilce, tarama_turu)
        if chart_b64:
            html_content += f"""
            <div class="chart-box">
                <img src="data:image/png;base64,{chart_b64}" width="538" />
            </div>
            """

    html_content += """
        <h2>3. ASM ve Birim (AHB) Bazlı Kırılımlar</h2>
    """
    
    asm_grup = ilce_detay.groupby('ASM Adı')[['Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']].sum().reset_index()
    asm_grup = asm_grup.sort_values(by='ASM Adı')
    
    for _, asm_row in asm_grup.iterrows():
        asm_adi = asm_row['ASM Adı']
        asm_m_ger = safe_int(asm_row['Mamografi Gereken'])
        asm_m_yap = safe_int(asm_row['Mamografi Yapılan'])
        asm_s_ger = safe_int(asm_row['Serviks Gereken'])
        asm_s_yap = safe_int(asm_row['Serviks Yapılan'])
        asm_k_ger = safe_int(asm_row['Kolorektal Gereken'])
        asm_k_yap = safe_int(asm_row['Kolorektal Yapılan'])

        m_oran = (asm_row['Mamografi Yapılan'] / asm_row['Mamografi Gereken'] * 100) if asm_row['Mamografi Gereken'] > 0 else 0
        s_oran = (asm_row['Serviks Yapılan'] / asm_row['Serviks Gereken'] * 100) if asm_row['Serviks Gereken'] > 0 else 0
        k_oran = (asm_row['Kolorektal Yapılan'] / asm_row['Kolorektal Gereken'] * 100) if asm_row['Kolorektal Gereken'] > 0 else 0
        
        html_content += f"<h3>[ASM] {asm_adi}</h3>"
        html_content += f"""
        <table style="background-color: #f8f9fa;">
            <tr>
                <td width="33%">
                    <b>ASM Ort. Mamografi:</b> {format_oran(m_oran)}<br>
                    <span style="font-size: 8px; color: #555;">Gereken: <b>{asm_m_ger}</b> | Yapılan: <b>{asm_m_yap}</b></span>
                </td>
                <td width="33%">
                    <b>ASM Ort. Serviks:</b> {format_oran(s_oran)}<br>
                    <span style="font-size: 8px; color: #555;">Gereken: <b>{asm_s_ger}</b> | Yapılan: <b>{asm_s_yap}</b></span>
                </td>
                <td width="33%">
                    <b>ASM Ort. Kolorektal:</b> {format_oran(k_oran)}<br>
                    <span style="font-size: 8px; color: #555;">Gereken: <b>{asm_k_ger}</b> | Yapılan: <b>{asm_k_yap}</b></span>
                </td>
            </tr>
        </table>
        <table>
            <tr>
                <th class="left-align" width="28%">Birim Adı</th>
                <th colspan="3" width="24%">Mamografi</th>
                <th colspan="3" width="24%">Serviks</th>
                <th colspan="3" width="24%">Kolorektal</th>
            </tr>
            <tr>
                <th class="left-align" width="28%"></th>
                <th width="7%">Gereken</th>
                <th width="7%">Yapılan</th>
                <th width="10%">Oran (%)</th>
                <th width="7%">Gereken</th>
                <th width="7%">Yapılan</th>
                <th width="10%">Oran (%)</th>
                <th width="7%">Gereken</th>
                <th width="7%">Yapılan</th>
                <th width="10%">Oran (%)</th>
            </tr>
        """
        
        asm_birimler = ilce_detay[ilce_detay['ASM Adı'] == asm_adi].sort_values(by='Birim Adı')
        for _, birim_row in asm_birimler.iterrows():
            m_ger = safe_int(birim_row['Mamografi Gereken'])
            m_yap = safe_int(birim_row['Mamografi Yapılan'])
            s_ger = safe_int(birim_row['Serviks Gereken'])
            s_yap = safe_int(birim_row['Serviks Yapılan'])
            k_ger = safe_int(birim_row['Kolorektal Gereken'])
            k_yap = safe_int(birim_row['Kolorektal Yapılan'])

            html_content += "<tr>"
            html_content += f"<td class='left-align'>{str(birim_row['Birim Adı'])}</td>"
            html_content += f"<td>{m_ger}</td><td>{m_yap}</td><td>{format_oran(birim_row['Mamografi Oranı'])}</td>"
            html_content += f"<td>{s_ger}</td><td>{s_yap}</td><td>{format_oran(birim_row['Serviks Oranı'])}</td>"
            html_content += f"<td>{k_ger}</td><td>{k_yap}</td><td>{format_oran(birim_row['Kolorektal Oranı'])}</td>"
            html_content += "</tr>"
        html_content += "</table>"
        
    html_content += "</body></html>"
    
    pdf_buffer = io.BytesIO()
    pisa.CreatePDF(io.BytesIO(html_content.encode('utf-8')), dest=pdf_buffer, encoding='utf-8')
    return pdf_buffer.getvalue()


@fragment_decorator
def render_ilce_bazli_rapor_fragment(
    df,
    secilen_ilce,
    secilen_aylar,
    kantar_logo_b64,
    ust_bilgi_b64,
    hazirlayan_birim_input,
    sunulacak_makam_input,
    birinci_basamak_map=None,
    birinci_basamak_hpv_map=None,
    period_hints=None,
):
    sirali_ay_isimleri = sort_month_labels(secilen_aylar, period_hints=period_hints)
    kapsam_dosya_eki = _build_kapsam_filename_suffix(secilen_aylar, period_hints=period_hints)
    kapsam_suffix = f"_{kapsam_dosya_eki}" if kapsam_dosya_eki else ""
    logo_hash = (len(kantar_logo_b64) if kantar_logo_b64 else 0) + (len(ust_bilgi_b64) if ust_bilgi_b64 else 0)
    b1_mamo_sig = (
        sum(birinci_basamak_map.values()) + len(birinci_basamak_map)
        if isinstance(birinci_basamak_map, dict)
        else -1
    )
    b1_hpv_sig = (
        sum(birinci_basamak_hpv_map.values()) + len(birinci_basamak_hpv_map)
        if isinstance(birinci_basamak_hpv_map, dict)
        else -1
    )
    b1_sig = f"{b1_mamo_sig}_{b1_hpv_sig}"

    def render_istanbul_yonetici_ozeti_bolumu(key_prefix="main"):
        st.subheader("🏛️ İstanbul İl Geneli Yönetici Özeti Raporu (PDF)")
        st.markdown(
            f"Seçili **{', '.join(sirali_ay_isimleri)}** dönemleri kapsamında İstanbul genelindeki tüm ilçelerin "
            "**3 tarama türündeki (Mamografi, Serviks, Kolorektal) il geneli sayı ve oranlarını**, **%70 hedef "
            "barajını geçen ilçe özetini** ve **tüm ilçelerin karşılaştırmalı il sıralamalarını** grafikler ve "
            "tablolarla tek bir yönetici özeti PDF dosyası olarak indirebilirsiniz."
        )
        with st.spinner("İstanbul İl Geneli Yönetici Özeti PDF hazırlanıyor..."):
            il_ozet_pdf = get_istanbul_yonetici_ozeti_pdf(
                df,
                secilen_aylar,
                logo_b64=kantar_logo_b64,
                ust_bilgi_b64=ust_bilgi_b64,
                hazirlayan_birim=hazirlayan_birim_input,
                sunulacak_makam=sunulacak_makam_input,
                birinci_basamak_map=birinci_basamak_map,
                birinci_basamak_hpv_map=birinci_basamak_hpv_map,
                period_hints=period_hints,
            )

        st.download_button(
            label="📥 İstanbul İl Geneli Yönetici Özeti İndir (PDF)",
            data=il_ozet_pdf,
            file_name=f"Istanbul_Il_Geneli_KANTAR_Yonetici_Ozeti{kapsam_suffix}.pdf",
            mime="application/pdf",
            key=f"istanbul_yonetici_ozeti_pdf_btn_{key_prefix}"
        )

    if secilen_ilce == "Tüm İlçeler":
        render_istanbul_yonetici_ozeti_bolumu(key_prefix="all")

        st.markdown("---")
        st.subheader("📦 Tüm İlçeler İçin Toplu PDF Raporu (.ZIP)")
        
        mevcut_ilceler = sorted([
            ilce for ilce in df['İlçe'].unique() 
            if ilce != "Diğer/Kurum Tabiplikleri"
        ])
        
        st.markdown(
            f"Sol menüden belirli bir ilçe seçilmediği için seçili **{', '.join(sirali_ay_isimleri)}** dönemleri kapsamında "
            f"veride yer alan **{len(mevcut_ilceler)} ilçenin** tamamına ait ayrı ayrı hazırlanmış Türkçe karakter uyumlu "
            "PDF raporlarını tek bir `.zip` arşiv dosyası olarak oluşturup indirebilirsiniz."
        )

        zip_cache_key = f"toplu_zip_v10_{'_'.join(sirali_ay_isimleri)}_{len(mevcut_ilceler)}_{safe_int(df['Mamografi Yapılan'].sum())}_{logo_hash}_{b1_sig}"

        if st.button("📦 Tüm İlçelerin Raporlarını Toplu İndir (ZIP)", key="toplu_zip_olustur_btn"):
            if not mevcut_ilceler:
                st.warning("Rapor oluşturulacak geçerli ilçe verisi bulunamadı.")
            else:
                progress_bar = st.progress(0)
                status_text = st.empty()
                zip_buffer = io.BytesIO()
                
                with zipfile.ZipFile(zip_buffer, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
                    toplam_ilce = len(mevcut_ilceler)
                    for idx, ilce_adi in enumerate(mevcut_ilceler, start=1):
                        status_text.text(f"PDF hazırlanıyor ({idx}/{toplam_ilce}): {ilce_adi} İlçesi...")
                        ilce_pdf_bytes = get_ilce_rapor_pdf(
                            df,
                            ilce_adi,
                            secilen_aylar,
                            logo_b64=kantar_logo_b64,
                            ust_bilgi_b64=ust_bilgi_b64,
                            hazirlayan_birim=hazirlayan_birim_input,
                            sunulacak_makam=sunulacak_makam_input,
                            birinci_basamak_map=birinci_basamak_map,
                            birinci_basamak_hpv_map=birinci_basamak_hpv_map,
                            period_hints=period_hints,
                        )
                        zf.writestr(f"{ilce_adi}_Ilce_KANTAR_Raporu{kapsam_suffix}.pdf", ilce_pdf_bytes)
                        progress_bar.progress(idx / toplam_ilce)
                
                status_text.empty()
                progress_bar.empty()
                st.session_state[zip_cache_key] = zip_buffer.getvalue()

        if zip_cache_key in st.session_state:
            st.success(f"✅ {len(mevcut_ilceler)} ilçe için PDF raporları arşivlendi ve indirilmeye hazır!")
            st.download_button(
                label="📥 Tüm İlçelerin Raporlarını Toplu İndir (ZIP)",
                data=st.session_state[zip_cache_key],
                file_name=f"Tum_Ilceler_KANTAR_Raporlari{kapsam_suffix}.zip",
                mime="application/zip",
                key="toplu_zip_indir_btn"
            )
    else:
        ek_notlar = []
        if isinstance(birinci_basamak_map, dict):
            ek_notlar.append("1. Basamak Mamografi sayısı, oranı ve il sıralaması")
        if isinstance(birinci_basamak_hpv_map, dict):
            ek_notlar.append("1. Basamak HPV sayısı, oranı ve il sıralaması")
        ek_not_str = f" ({'; '.join(ek_notlar)} dahil)" if ek_notlar else ""

        st.subheader(f"📑 {secilen_ilce} İlçesi Özel Değerlendirme Raporu")
        st.markdown(f"Bu rapor **{', '.join(sirali_ay_isimleri)}** dönemlerini kapsamaktadır.")
        st.markdown("Rapor İçeriği:")
        st.markdown(f"- **1.** İlçenin İstanbul genelindeki başarı sıralaması ve 3 Kanser türündeki özet oranı{ek_not_str}")
        st.markdown("- **2.** 3 tarama türü için ASM'lerin **ilçe içi sırasını** ve **oranlarını** gösteren 3 ayrı grafik")
        st.markdown("- **3.** İlçeye bağlı tüm Aile Sağlığı Merkezlerinin (ASM) ve altındaki AHB birimlerinin **gereken**, **yapılan** tarama sayıları ile **başarı oranları**")
        st.markdown("- **%50'nin altında kalan oranlar için kırmızı uyarı vurgusu** ⚠️")
        
        with st.spinner("PDF Raporu Hazırlanıyor, lütfen bekleyin..."):
            pdf_data = get_ilce_rapor_pdf(
                df,
                secilen_ilce,
                secilen_aylar,
                logo_b64=kantar_logo_b64,
                ust_bilgi_b64=ust_bilgi_b64,
                hazirlayan_birim=hazirlayan_birim_input,
                sunulacak_makam=sunulacak_makam_input,
                birinci_basamak_map=birinci_basamak_map,
                birinci_basamak_hpv_map=birinci_basamak_hpv_map,
                period_hints=period_hints,
            )
        
        st.download_button(
            label=f"📥 {secilen_ilce} Raporunu İndir (PDF)",
            data=pdf_data,
            file_name=f"{secilen_ilce}_Ilce_KANTAR_Raporu{kapsam_suffix}.pdf",
            mime="application/pdf"
        )

        st.markdown("---")
        render_istanbul_yonetici_ozeti_bolumu(key_prefix="single")

        st.markdown("---")
        st.markdown(f"### 📊 {secilen_ilce} İlçesi - ASM İlçe İçi Sıralaması ve Oranları")
        ilce_detay_ui = df[df['İlçe'] == secilen_ilce].copy()

        for ikon, tarama_turu, renk_skalasi in [
            ("🎀", "Mamografi", "Blues"),
            ("🎗️", "Serviks", "Purples"),
            ("🧬", "Kolorektal", "Greens"),
        ]:
            asm_rank_df = build_ilce_asm_ranking_df(ilce_detay_ui, tarama_turu)
            if not asm_rank_df.empty:
                plot_rank_df = asm_rank_df.iloc[::-1]
                max_x_val = max(100, float(plot_rank_df['Oran (%)'].max()) * 1.15)
                fig_ilce_asm = px.bar(
                    plot_rank_df,
                    x='Oran (%)',
                    y='Sıralı ASM Etiketi',
                    orientation='h',
                    text='Oran (%)',
                    title=f"{ikon} {secilen_ilce} İlçesi - {tarama_turu} Taraması ASM İlçe İçi Sıralaması ve Oranları",
                    color='Oran (%)',
                    color_continuous_scale=renk_skalasi,
                    labels={'Sıralı ASM Etiketi': 'İlçe İçi Sıra ve ASM Adı', 'Oran (%)': 'Başarı Oranı (%)'}
                )
                fig_ilce_asm.update_traces(texttemplate='%{text:.2f}%', textposition='outside')
                fig_ilce_asm.update_layout(
                    xaxis_range=[0, max_x_val],
                    height=max(320, len(plot_rank_df) * 34),
                    showlegend=False
                )
                fig_ilce_asm.add_vline(
                    x=70,
                    line_dash="dash",
                    line_color="red",
                    line_width=2,
                    annotation_text="Bakanlık %70 Alt Sınır Hedefi",
                    annotation_position="top right"
                )
                st.plotly_chart(fig_ilce_asm, use_container_width=True)


@fragment_decorator
def render_aylik_trend_fragment(df_filtrelenmis_ay, secilen_ilce, secilen_aylar, ust_bilgi_b64):
    st.subheader("📈 Aylık Trend ve Gelişim Analizi")
    period_hints = build_period_hints_from_df(df_filtrelenmis_ay)
    kapsam_dosya_eki = _build_kapsam_filename_suffix(secilen_aylar, period_hints=period_hints)
    kapsam_suffix = f"_{kapsam_dosya_eki}" if kapsam_dosya_eki else ""
    
    if len(secilen_aylar) < 2:
        st.info("Trend analizi yapabilmek için sol menüden en az 2 farklı ay (dosya) seçmelisiniz.")
        return

    if secilen_ilce == "Tüm İlçeler":
        st.markdown("**Tüm İstanbul Geneli Aylık Trend**")
        trend_df_raw = df_filtrelenmis_ay.copy()
        hedef_isim = "İstanbul Geneli"
    else:
        trend_df_raw = df_filtrelenmis_ay[df_filtrelenmis_ay['İlçe'] == secilen_ilce].copy()
        trend_seviyesi = st.radio("Trend Seviyesi Seçin:", ["İlçe Geneli", "Belirli Bir ASM"])
        
        if trend_seviyesi == "Belirli Bir ASM":
            asm_listesi = sorted(trend_df_raw['ASM Adı'].unique())
            secilen_asm_trend = st.selectbox("Analiz edilecek ASM'yi seçin:", asm_listesi)
            trend_df_raw = trend_df_raw[trend_df_raw['ASM Adı'] == secilen_asm_trend]
            hedef_isim = secilen_asm_trend
        else:
            hedef_isim = f"{secilen_ilce} İlçe Geneli"
    
    trend_grup = trend_df_raw.groupby('Dosya (Ay)')[['Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']].sum().reset_index()
    
    month_order_map_trend = build_month_order_map(trend_grup['Dosya (Ay)'].tolist(), period_hints=period_hints)
    trend_grup['Ay_Sira'] = trend_grup['Dosya (Ay)'].map(month_order_map_trend)
    trend_grup = trend_grup.sort_values('Ay_Sira').drop('Ay_Sira', axis=1).reset_index(drop=True)
    
    for t in ['Mamografi', 'Serviks', 'Kolorektal']:
        trend_grup[f'{t} Oranı (%)'] = (
            (trend_grup[f'{t} Yapılan'] / trend_grup[f'{t} Gereken'] * 100)
            .replace([float('inf'), float('-inf')], 0)
            .fillna(0)
        )
    
    trend_uzun_df = trend_grup.melt(
        id_vars=['Dosya (Ay)'],
        value_vars=['Mamografi Oranı (%)', 'Serviks Oranı (%)', 'Kolorektal Oranı (%)'],
        var_name='Tarama Türü',
        value_name='Başarı Oranı (%)'
    )
    max_y_trend = max(100, float(trend_uzun_df['Başarı Oranı (%)'].max()) * 1.12)

    st.markdown(f"#### 📊 {hedef_isim} - Tarama Oranları Değişimi")
    fig_trend = px.line(
        trend_uzun_df,
        x='Dosya (Ay)',
        y='Başarı Oranı (%)',
        color='Tarama Türü',
        markers=True,
        title=f"{hedef_isim} - Aylık Tarama Oranları Değişimi (Bakanlık %70 Alt Sınır Hedefi)"
    )
    fig_trend.update_layout(yaxis_range=[0, max_y_trend])
    fig_trend.add_hline(
        y=70,
        line_dash="dash",
        line_color="red",
        line_width=2,
        annotation_text="Bakanlık %70 Alt Sınır Hedefi",
        annotation_position="top right"
    )
    st.plotly_chart(fig_trend, use_container_width=True)
    
    st.markdown("#### 💡 Son Durum ve Otomatik İçgörüler")
    
    son_ay = trend_grup.iloc[-1]
    onceki_ay = trend_grup.iloc[-2]
    
    son_ay_isim = str(son_ay['Dosya (Ay)']).replace('.xlsx', '').replace('Birim Bazında', '').strip()
    onceki_ay_isim = str(onceki_ay['Dosya (Ay)']).replace('.xlsx', '').replace('Birim Bazında', '').strip()
    
    st.markdown(f"***{son_ay_isim}*** verileri ile ***{onceki_ay_isim}*** verilerinin karşılaştırması:")
    
    col_m, col_s, col_k = st.columns(3)
    
    def metric_goster(col, baslik, oran_kolon):
        guncel_deger = son_ay[oran_kolon]
        fark = son_ay[oran_kolon] - onceki_ay[oran_kolon]
        col.metric(
            label=baslik, 
            value=f"%{guncel_deger:.2f}", 
            delta=f"{fark:.2f}%"
        )
    
    metric_goster(col_m, "🎀 Mamografi", "Mamografi Oranı (%)")
    metric_goster(col_s, "🎗️ Serviks", "Serviks Oranı (%)")
    metric_goster(col_k, "🧬 Kolorektal", "Kolorektal Oranı (%)")

    st.markdown("---")
    st.markdown("#### 🚀 Ayın Yükselenleri / Düşenleri ve Aylık Performans Matrisi")

    if secilen_ilce == "Tüm İlçeler":
        matris_kirilim = st.radio(
            "Karşılaştırma Düzeyi:",
            ["İlçe Bazlı", "ASM Bazlı"],
            horizontal=True,
            key="trend_matris_kirilim_all"
        )
        matris_base_df = df_filtrelenmis_ay[
            df_filtrelenmis_ay['İlçe'] != "Diğer/Kurum Tabiplikleri"
        ].copy()
    else:
        matris_kirilim = st.radio(
            "Karşılaştırma Düzeyi:",
            ["ASM Bazlı", "Birim (AHB) Bazlı"],
            horizontal=True,
            key="trend_matris_kirilim_ilce"
        )
        matris_base_df = df_filtrelenmis_ay[
            df_filtrelenmis_ay['İlçe'] == secilen_ilce
        ].copy()

    if matris_kirilim == "İlçe Bazlı":
        group_cols = ['İlçe']
        entity_col = 'İlçe'
    elif matris_kirilim == "ASM Bazlı":
        group_cols = ['İlçe', 'ASM Adı']
        entity_col = 'ASM Adı'
    else:
        group_cols = ['İlçe', 'ASM Adı', 'Birim Adı']
        entity_col = 'Birim Adı'

    sirali_dosyalar_matris = sort_month_labels(matris_base_df['Dosya (Ay)'].unique().tolist(), period_hints=period_hints)

    if len(sirali_dosyalar_matris) >= 2 and not matris_base_df.empty:
        temiz_ay_etiketleri = {}
        gorulen_etiketler = set()
        for fn in sirali_dosyalar_matris:
            lbl = str(fn).replace('.xlsx', '').replace('.xls', '').replace('Birim Bazında', '').strip()
            if lbl in gorulen_etiketler:
                lbl = str(fn).strip()
            gorulen_etiketler.add(lbl)
            temiz_ay_etiketleri[fn] = lbl

        mat_grp_base = matris_base_df.groupby(group_cols + ['Dosya (Ay)'], as_index=False)[
            ['Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']
        ].sum()
        mat_grp_base['Ay_Etiket'] = mat_grp_base['Dosya (Ay)'].map(temiz_ay_etiketleri)
        sirali_ay_sutunlari = [temiz_ay_etiketleri[fn] for fn in sirali_dosyalar_matris]

        def _style_matrix_rate_cell(val):
            if pd.isna(val):
                return "color: #999999;"
            if val >= 70.0:
                return "background-color: #d4efdf; color: #145a32; font-weight: bold;"
            if val < 50.0:
                return "background-color: #fadbd8; color: #78281f; font-weight: bold;"
            return ""

        def _style_matrix_diff_cell(val):
            if pd.isna(val):
                return "color: #999999;"
            if val > 0:
                return "color: #1e8449; font-weight: bold;"
            if val < 0:
                return "color: #c0392b; font-weight: bold;"
            return ""

        def render_tarama_matris_ve_degisim(tarama_turu):
            mat_grp = mat_grp_base.copy()
            g_col = f"{tarama_turu} Gereken"
            y_col = f"{tarama_turu} Yapılan"
            mat_grp['Hedef_Oran'] = (mat_grp[y_col] / mat_grp[g_col] * 100).where(mat_grp[g_col] > 0)

            mat_pivot = mat_grp.pivot(
                index=group_cols,
                columns='Ay_Etiket',
                values='Hedef_Oran'
            ).reset_index()

            mevcut_ay_sutunlari = [c for c in sirali_ay_sutunlari if c in mat_pivot.columns]
            mat_pivot = mat_pivot[group_cols + mevcut_ay_sutunlari].copy()

            if len(mevcut_ay_sutunlari) >= 2:
                prev_col = mevcut_ay_sutunlari[-2]
                last_col = mevcut_ay_sutunlari[-1]
                fark_col = "Son 2 Ay Farkı (Puan)"

                mat_pivot[fark_col] = mat_pivot[last_col] - mat_pivot[prev_col]
                mat_pivot = mat_pivot.sort_values(
                    by=[last_col, entity_col],
                    ascending=[False, True],
                    na_position='last'
                ).reset_index(drop=True)
                mat_pivot.index += 1

                karsilastirilabilir = mat_pivot[mat_pivot[fark_col].notna()].copy()
                yukselenler = karsilastirilabilir[karsilastirilabilir[fark_col] > 0].sort_values(
                    by=fark_col, ascending=False
                ).head(5)
                dusenler = karsilastirilabilir[karsilastirilabilir[fark_col] < 0].sort_values(
                    by=fark_col, ascending=True
                ).head(5)

                st.caption(f"**{prev_col}** → **{last_col}** dönemi arası puan değişimi özeti ({tarama_turu}):")
                col_yuksel, col_dus = st.columns(2)

                with col_yuksel:
                    st.markdown("##### 📈 Ayın En Çok Yükselenleri (İlk 5)")
                    if yukselenler.empty:
                        st.info("Son ayda puan artışı gösteren birim bulunamadı.")
                    else:
                        for _, r in yukselenler.iterrows():
                            baslik_etiket = (
                                f"{r[entity_col]} ({r['İlçe']})"
                                if entity_col != 'İlçe'
                                else str(r[entity_col])
                            )
                            st.metric(
                                label=baslik_etiket,
                                value=f"%{r[last_col]:.2f} (Önceki: %{r[prev_col]:.2f})",
                                delta=f"+{r[fark_col]:.2f} puan"
                            )

                with col_dus:
                    st.markdown("##### 📉 Ayın En Çok Düşenleri (İlk 5)")
                    if dusenler.empty:
                        st.info("Son ayda puan düşüşü yaşayan birim bulunamadı.")
                    else:
                        for _, r in dusenler.iterrows():
                            baslik_etiket = (
                                f"{r[entity_col]} ({r['İlçe']})"
                                if entity_col != 'İlçe'
                                else str(r[entity_col])
                            )
                            st.metric(
                                label=baslik_etiket,
                                value=f"%{r[last_col]:.2f} (Önceki: %{r[prev_col]:.2f})",
                                delta=f"{r[fark_col]:.2f} puan"
                            )

                st.markdown(f"##### 📋 Aylık Performans Matrisi ({matris_kirilim} | {tarama_turu})")

                format_dict = {c: "{:.2f}%" for c in mevcut_ay_sutunlari}
                format_dict[fark_col] = "{:+.2f}"

                styler_matris = mat_pivot.style.format(format_dict, na_rep="-")
                if len(mat_pivot) <= 300:
                    for c in mevcut_ay_sutunlari:
                        styler_matris = styler_matris.apply(
                            lambda col: [_style_matrix_rate_cell(v) for v in col], subset=[c]
                        )
                    styler_matris = styler_matris.apply(
                        lambda col: [_style_matrix_diff_cell(v) for v in col], subset=[fark_col]
                    )
                st.dataframe(styler_matris, use_container_width=True)

                matris_pdf_df = mat_pivot.copy()
                for c in mevcut_ay_sutunlari:
                    matris_pdf_df[c] = matris_pdf_df[c].apply(lambda x: f"%{x:.2f}" if pd.notna(x) else "-")
                matris_pdf_df[fark_col] = matris_pdf_df[fark_col].apply(lambda x: f"{x:+.2f}" if pd.notna(x) else "-")

                c_mat_ex, c_mat_pdf = st.columns(2)
                with c_mat_ex:
                    st.download_button(
                        label=f"📥 Excel İndir ({tarama_turu} Matrisi)",
                        data=get_excel(mat_pivot),
                        file_name=f"Aylik_Performans_Matrisi_{tarama_turu}{kapsam_suffix}.xlsx",
                        key=f"trend_matris_excel_btn_{tarama_turu}"
                    )
                with c_mat_pdf:
                    render_on_demand_pdf_button(
                        df_pdf=matris_pdf_df,
                        title=f"{hedef_isim} - Aylık Performans Matrisi ({tarama_turu})",
                        file_name=f"Aylik_Performans_Matrisi_{tarama_turu}{kapsam_suffix}.pdf",
                        button_label=f"📄 PDF İndir ({tarama_turu} Matrisi)",
                        key=f"trend_matris_pdf_btn_{tarama_turu}_{matris_kirilim}",
                        ust_bilgi_b64=ust_bilgi_b64,
                    )

        subtab_tr_m, subtab_tr_s, subtab_tr_k = st.tabs([
            "🎀 Mamografi",
            "🎗️ Serviks",
            "🧬 Kolorektal"
        ])

        with subtab_tr_m:
            render_tarama_matris_ve_degisim("Mamografi")
        with subtab_tr_s:
            render_tarama_matris_ve_degisim("Serviks")
        with subtab_tr_k:
            render_tarama_matris_ve_degisim("Kolorektal")


@fragment_decorator
def render_acil_mudahale_fragment(df_filtrelenmis_ay, secilen_ilce, ust_bilgi_b64):
    st.subheader("🚨 Acil Müdahale Gerektiren Birimler (Tarama Yapılmayan / %0 Birimler)")
    period_hints = build_period_hints_from_df(df_filtrelenmis_ay)
    kapsam_dosya_eki = _build_kapsam_filename_suffix(df_filtrelenmis_ay['Dosya (Ay)'].unique().tolist(), period_hints=period_hints)
    kapsam_suffix = f"_{kapsam_dosya_eki}" if kapsam_dosya_eki else ""
    st.markdown("Bu sekmede, seçilen ilçe ve aylar kapsamında **birim özelinde hangi aylarda sıfır tarama yapıldığı** ve **kaç kez sıfır alındığı** tarama türüne göre ayrı sekmelerde listelenmektedir.")
    
    if secilen_ilce != "Tüm İlçeler":
        acil_df_base = df_filtrelenmis_ay[df_filtrelenmis_ay['İlçe'] == secilen_ilce].copy()
    else:
        acil_df_base = df_filtrelenmis_ay.copy()

    def clean_month_name_acil(filename):
        return str(filename).replace('.xlsx', '').replace('.xls', '').replace('Birim Bazında', '').strip()

    def acil_tarama_tablosu_goster(tarama_turu):
        yapilan_col = f"{tarama_turu} Yapılan"
        gereken_col = f"{tarama_turu} Gereken"

        df_zero = acil_df_base[acil_df_base[yapilan_col] == 0].copy()

        if df_zero.empty:
            st.success(f"🎉 Tebrikler! Seçilen kriterlerde **{tarama_turu}** taraması sıfır olan birim bulunmuyor.")
            return

        month_order_map_acil = build_month_order_map(df_zero['Dosya (Ay)'].tolist(), period_hints=period_hints)
        df_zero['Ay_Sira'] = df_zero['Dosya (Ay)'].map(month_order_map_acil)
        df_zero['Ay_Temiz'] = df_zero['Dosya (Ay)'].apply(clean_month_name_acil)
        df_zero = df_zero.sort_values(['Ay_Sira', 'Dosya (Ay)'])

        df_birim_ozet = df_zero.groupby(['İlçe', 'ASM Adı', 'Birim Adı', 'Birim ID'], as_index=False).agg(
            **{
                'Sıfır Olduğu Ay Sayısı': ('Dosya (Ay)', 'nunique'),
                'Sıfır Olduğu Aylar': ('Ay_Temiz', lambda x: ', '.join(dict.fromkeys(x))),
                'Toplam Gereken Hedef': (gereken_col, 'sum')
            }
        )

        df_birim_ozet = df_birim_ozet.sort_values(
            by=['Sıfır Olduğu Ay Sayısı', 'Toplam Gereken Hedef', 'İlçe', 'ASM Adı', 'Birim Adı'],
            ascending=[False, False, True, True, True]
        ).reset_index(drop=True)
        df_birim_ozet.index += 1

        st.warning(
            f"⚠️ **{tarama_turu}** taramasında toplam **{len(df_birim_ozet)}** birimin "
            f"en az 1 ayda sıfır tarama yaptığı tespit edildi."
        )

        styler_acil = df_birim_ozet.style.format({
            'Sıfır Olduğu Ay Sayısı': "{:.0f}",
            'Toplam Gereken Hedef': "{:.0f}"
        })
        styler_acil = style_gradient_safe(styler_acil, 'Sıfır Olduğu Ay Sayısı', cmap_type='Reds')
        st.dataframe(styler_acil, use_container_width=True)

        col_ex, col_pdf = st.columns(2)
        with col_ex:
            st.download_button(
                f"📥 Excel İndir ({tarama_turu} Sıfır Listesi)",
                data=get_excel(df_birim_ozet),
                file_name=f"{tarama_turu}_Acil_Mudahale_Sifir_Taramalar{kapsam_suffix}.xlsx",
                key=f"acil_excel_btn_{tarama_turu}"
            )
        with col_pdf:
            render_on_demand_pdf_button(
                df_pdf=df_birim_ozet,
                title=f"{tarama_turu} - Acil Müdahale Sıfır Tarama Birimleri",
                file_name=f"{tarama_turu}_Acil_Mudahale_Sifir_Taramalar{kapsam_suffix}.pdf",
                button_label=f"📄 PDF İndir ({tarama_turu} Sıfır Listesi)",
                key=f"acil_pdf_btn_{tarama_turu}_{secilen_ilce}",
                ust_bilgi_b64=ust_bilgi_b64,
            )

    subtab_m, subtab_s, subtab_k = st.tabs([
        "🎀 Mamografi Sıfır Taramalar",
        "🎗️ Serviks Sıfır Taramalar",
        "🧬 Kolorektal Sıfır Taramalar"
    ])

    with subtab_m:
        acil_tarama_tablosu_goster("Mamografi")
    with subtab_s:
        acil_tarama_tablosu_goster("Serviks")
    with subtab_k:
        acil_tarama_tablosu_goster("Kolorektal")


st.title("📊 KAN-TAR Analiz Sistemi")

st.sidebar.header("1. Veri Yükleme")
yuklenen_dosyalar = st.sidebar.file_uploader("KAN-TAR Excel Dosyalarını Yükleyin", type=["xlsx", "xls"], accept_multiple_files=True)
yuklenen_1bas_mamo_dosyalar = st.sidebar.file_uploader(
    "1. Basamak Mamografi Excel Dosyasını Yükleyin",
    type=["xlsx", "xls"],
    accept_multiple_files=True,
    key="birinci_basamak_mamo_uploader",
)

birinci_basamak_map = None
if yuklenen_1bas_mamo_dosyalar:
    try:
        birinci_basamak_map = load_birinci_basamak_mamografi(yuklenen_1bas_mamo_dosyalar)
        toplam_1bas_aktif = sum(birinci_basamak_map.values())
        st.sidebar.success(f"✅ 1. Basamak Mamografi yüklendi (Toplam Aktif İşlem: {toplam_1bas_aktif:,})")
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

yuklenen_1bas_ggk_dosyalar = st.sidebar.file_uploader(
    "1. Basamak GGK Tarama Excel Dosyasını Yükleyin",
    type=["xlsx", "xls"],
    accept_multiple_files=True,
    key="birinci_basamak_ggk_uploader",
)

birinci_basamak_ggk_map = None
if yuklenen_1bas_ggk_dosyalar:
    try:
        birinci_basamak_ggk_map = load_birinci_basamak_ggk(yuklenen_1bas_ggk_dosyalar)
        toplam_1bas_ggk_aktif = sum(birinci_basamak_ggk_map.values())
        st.sidebar.success(f"✅ 1. Basamak GGK Taraması yüklendi (Toplam Tarama: {toplam_1bas_ggk_aktif:,})")
    except Exception as e:
        st.sidebar.error(f"1. Basamak GGK Tarama dosyası okunamadı: {e}")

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
            
            st.subheader("4. Gelişmiş Filtreler")
            min_gereken = st.number_input("Minimum Gereken Tarama Sayısı", min_value=0, value=0, step=50, help="Sadece gereken tarama sayısı bu değerden büyük veya eşit olanları gösterir.")
            en_dusuk_n = st.number_input("En Düşük Oranlı 'N' Kaydı Göster (0 = Devre Dışı)", min_value=0, value=0, step=1, help="Sıralamada sadece en düşük başarı oranına sahip N adet ASM/Birimi gösterir.")

            calistir_butonu = st.form_submit_button(label="Çalıştır 🚀")

        if secilen_aylar:
            df_filtrelenmis_ay = df_ham[df_ham['Dosya (Ay)'].isin(secilen_aylar)]
            kapsam_dosya_eki = _build_kapsam_filename_suffix(secilen_aylar, period_hints=period_hints)
            kapsam_suffix = f"_{kapsam_dosya_eki}" if kapsam_dosya_eki else ""
            
            agg_funcs = {
                'Birim ID': 'first',
                'İlçe': 'first',
                'ASM Adı': 'first',
                'Mamografi Gereken': 'sum', 'Mamografi Yapılan': 'sum',
                'Serviks Gereken': 'sum', 'Serviks Yapılan': 'sum',
                'Kolorektal Gereken': 'sum', 'Kolorektal Yapılan': 'sum',
            }
            df = df_filtrelenmis_ay.groupby('Birim Adı').agg(agg_funcs).reset_index()
            
            for t in ['Mamografi', 'Serviks', 'Kolorektal']:
                df[f'{t} Oranı'] = (
                    (df[f'{t} Yapılan'] / df[f'{t} Gereken'] * 100)
                    .replace([float('inf'), float('-inf')], 0)
                    .fillna(0)
                )

            eslesmeyen_sayisi = (
                safe_int(df_ham[df_ham['ASM Adı'] == "Bilinmeyen/Eksik ASM"]['Birim Adı'].nunique())
                if asm_mapping is not None else 0
            )
            tab7_baslik = (
                f"⚠️ Eşleşmeyen AHB ({eslesmeyen_sayisi})"
                if eslesmeyen_sayisi > 0
                else "🔍 Eşleşmeyen / Yeni AHB"
            )

            tab1, tab2, tab3, tab4, tab5, tab6, tab7 = st.tabs([
                "🎀 Mamografi Taraması", 
                "🎗️ Serviks Taraması", 
                "🧬 Kolorektal Taraması", 
                "📑 İlçe Bazlı Rapor", 
                "📈 Aylık Trend",
                "🚨 Acil Müdahale (Sıfır Tarama)",
                tab7_baslik
            ])

            def tablo_goster(tarama_turu):
                if secilen_ilce != "Tüm İlçeler":
                    filtrelenmis_df = df[df['İlçe'] == secilen_ilce].copy()
                    ilce_baslik = f"{secilen_ilce} İlçesi"
                else:
                    filtrelenmis_df = df.copy()
                    ilce_baslik = "Tüm İstanbul Geneli"

                hedef_kolon = f"{tarama_turu} Oranı"
                gereken_kolon = f"{tarama_turu} Gereken"
                yapilan_kolon = f"{tarama_turu} Yapılan"
                
                # --- ÖZET METRİK KARTLARI ---
                toplam_gereken = filtrelenmis_df[gereken_kolon].sum()
                toplam_yapilan = filtrelenmis_df[yapilan_kolon].sum()
                genel_oran = (toplam_yapilan / toplam_gereken * 100) if toplam_gereken > 0 else 0

                st.markdown(f"#### 📌 {ilce_baslik} - {tarama_turu} Özet Metrikleri")
                m1, m2, m3 = st.columns(3)
                m1.metric("Toplam Gereken", f"{toplam_gereken:,.0f}")
                m2.metric("Toplam Yapılan", f"{toplam_yapilan:,.0f}")
                m3.metric("Genel Başarı Oranı", f"%{genel_oran:.2f}")

                st.markdown("---")
                
                st.subheader(f"📍 İlçe Başarı Sıralaması ({ilce_baslik})")
                ilce_grup = filtrelenmis_df.groupby('İlçe')[[gereken_kolon, yapilan_kolon]].sum().reset_index()
                ilce_grup['Genel Oran (%)'] = (
                    (ilce_grup[yapilan_kolon] / ilce_grup[gereken_kolon] * 100)
                    .replace([float('inf'), float('-inf')], 0)
                    .fillna(0)
                )

                has_1bas_mamo = (tarama_turu == "Mamografi" and isinstance(birinci_basamak_map, dict))
                if has_1bas_mamo:
                    ilce_grup['1. Basamak Mamografi'] = ilce_grup['İlçe'].map(
                        lambda d: safe_int(birinci_basamak_map.get(d, 0))
                    )
                    ilce_grup['1. Basamak Oran (%)'] = (
                        (ilce_grup['1. Basamak Mamografi'] / ilce_grup[gereken_kolon] * 100)
                        .replace([float('inf'), float('-inf')], 0)
                        .fillna(0)
                    )

                has_1bas_hpv = (tarama_turu == "Serviks" and isinstance(birinci_basamak_hpv_map, dict))
                if has_1bas_hpv:
                    ilce_grup['1. Basamak HPV'] = ilce_grup['İlçe'].map(
                        lambda d: safe_int(birinci_basamak_hpv_map.get(d, 0))
                    )
                    ilce_grup['1. Basamak Oran (%)'] = (
                        (ilce_grup['1. Basamak HPV'] / ilce_grup[gereken_kolon] * 100)
                        .replace([float('inf'), float('-inf')], 0)
                        .fillna(0)
                    )

                ilce_grup_sirali = ilce_grup.sort_values(by='Genel Oran (%)', ascending=False).reset_index(drop=True)
                ilce_grup_sirali.index += 1
                
                if secilen_ilce == "Tüm İlçeler" and not ilce_grup_sirali.empty:
                    max_y_ilce = max(100, float(ilce_grup_sirali['Genel Oran (%)'].max()) * 1.12)
                    fig_ilce = px.bar(
                        ilce_grup_sirali, 
                        x='İlçe', 
                        y='Genel Oran (%)', 
                        text='Genel Oran (%)',
                        title=f"İlçelere Göre {tarama_turu} Başarı Oranları (Bakanlık %70 Alt Sınır Hedefi)",
                        color='Genel Oran (%)',
                        color_continuous_scale='Blues'
                    )
                    fig_ilce.update_traces(texttemplate='%{text:.2f}%', textposition='outside')
                    fig_ilce.update_layout(xaxis_tickangle=-45, yaxis_range=[0, max_y_ilce])
                    fig_ilce.add_hline(
                        y=70,
                        line_dash="dash",
                        line_color="red",
                        line_width=2,
                        annotation_text="Bakanlık %70 Alt Sınır Hedefi",
                        annotation_position="top right"
                    )
                    st.plotly_chart(fig_ilce, use_container_width=True)

                ilce_grup_pdf = ilce_grup_sirali.copy()
                ilce_grup_pdf['Genel Oran (%)'] = ilce_grup_pdf['Genel Oran (%)'].apply(lambda x: f"%{x:.2f}")
                if has_1bas_mamo or has_1bas_hpv:
                    ilce_grup_pdf['1. Basamak Oran (%)'] = ilce_grup_pdf['1. Basamak Oran (%)'].apply(lambda x: f"%{x:.2f}")

                ilce_fmt_dict = {'Genel Oran (%)': "{:.2f}%", gereken_kolon: "{:.0f}", yapilan_kolon: "{:.0f}"}
                if has_1bas_mamo:
                    ilce_fmt_dict['1. Basamak Mamografi'] = "{:.0f}"
                    ilce_fmt_dict['1. Basamak Oran (%)'] = "{:.2f}%"
                if has_1bas_hpv:
                    ilce_fmt_dict['1. Basamak HPV'] = "{:.0f}"
                    ilce_fmt_dict['1. Basamak Oran (%)'] = "{:.2f}%"
                
                styler_ilce = ilce_grup_sirali.style.format(ilce_fmt_dict)
                styler_ilce = style_gradient_safe(styler_ilce, 'Genel Oran (%)', cmap_type='Blues')
                st.dataframe(styler_ilce, use_container_width=True)
                
                col1, col2 = st.columns(2)
                with col1:
                    st.download_button("📥 Excel İndir (İlçe)", data=get_excel(ilce_grup_sirali), file_name=f"{tarama_turu}_Ilce_Siralama{kapsam_suffix}.xlsx", key=f"{tarama_turu}_ilce_ex")
                with col2:
                    render_on_demand_pdf_button(
                        df_pdf=ilce_grup_pdf,
                        title=f"{ilce_baslik} - {tarama_turu} İlçe Sıralaması",
                        file_name=f"{tarama_turu}_Ilce_Siralama{kapsam_suffix}.pdf",
                        button_label="📄 PDF İndir (İlçe)",
                        key=f"{tarama_turu}_ilce_pdf_{secilen_ilce}",
                        ust_bilgi_b64=ust_bilgi_b64,
                    )

                if has_1bas_mamo:
                    st.markdown("---")
                    st.subheader(f"🏥 1. Basamak Mamografi İlçe Başarı Sıralaması ({ilce_baslik})")

                    tum_ilce_mamo = df.groupby('İlçe', as_index=False)[['Mamografi Gereken', 'Mamografi Yapılan']].sum()
                    tum_ilce_mamo = tum_ilce_mamo[tum_ilce_mamo['İlçe'] != "Diğer/Kurum Tabiplikleri"].copy()
                    tum_ilce_mamo['1. Basamak Mamografi'] = tum_ilce_mamo['İlçe'].map(
                        lambda d: safe_int(birinci_basamak_map.get(d, 0))
                    )
                    tum_ilce_mamo['1. Basamak Oran (%)'] = (
                        (tum_ilce_mamo['1. Basamak Mamografi'] / tum_ilce_mamo['Mamografi Gereken'] * 100)
                        .replace([float('inf'), float('-inf')], 0)
                        .fillna(0)
                    )
                    tum_ilce_mamo = tum_ilce_mamo.sort_values(
                        by=['1. Basamak Oran (%)', '1. Basamak Mamografi', 'İlçe'],
                        ascending=[False, False, True],
                    ).reset_index(drop=True)
                    tum_ilce_mamo['1. Basamak İstanbul Sırası'] = tum_ilce_mamo.index + 1

                    if secilen_ilce != "Tüm İlçeler":
                        gosterim_1bas = tum_ilce_mamo[tum_ilce_mamo['İlçe'] == secilen_ilce].copy().reset_index(drop=True)
                    else:
                        gosterim_1bas = tum_ilce_mamo.copy()
                    gosterim_1bas.index += 1

                    b1_top_ger = gosterim_1bas['Mamografi Gereken'].sum()
                    b1_top_yap = gosterim_1bas['1. Basamak Mamografi'].sum()
                    b1_genel_oran = (b1_top_yap / b1_top_ger * 100) if b1_top_ger > 0 else 0.0

                    bm1, bm2, bm3 = st.columns(3)
                    bm1.metric("1. Basamak Toplam Çekim", f"{b1_top_yap:,.0f}")
                    bm2.metric("1. Basamak Oran", f"%{b1_genel_oran:.2f}")
                    if secilen_ilce != "Tüm İlçeler" and not gosterim_1bas.empty:
                        bm3.metric("1. Basamak İstanbul Sırası", f"{safe_int(gosterim_1bas.iloc[0]['1. Basamak İstanbul Sırası'])}. İlçe")
                    else:
                        en_yuksek_satir = gosterim_1bas.iloc[0] if not gosterim_1bas.empty else None
                        bm3.metric(
                            "En Yüksek 1. Basamak İlçe",
                            f"{en_yuksek_satir['İlçe']} (%{en_yuksek_satir['1. Basamak Oran (%)']:.2f})" if en_yuksek_satir is not None else "-"
                        )

                    if secilen_ilce == "Tüm İlçeler" and not gosterim_1bas.empty:
                        max_y_1bas = max(35, float(gosterim_1bas['1. Basamak Oran (%)'].max()) * 1.18)
                        fig_1bas_ilce = px.bar(
                            gosterim_1bas,
                            x='İlçe',
                            y='1. Basamak Oran (%)',
                            text='1. Basamak Oran (%)',
                            title="İlçelere Göre 1. Basamak Mamografi Başarı Oranları (%)",
                            color='1. Basamak Oran (%)',
                            color_continuous_scale='Teal'
                        )
                        fig_1bas_ilce.update_traces(texttemplate='%{text:.2f}%', textposition='outside')
                        fig_1bas_ilce.update_layout(xaxis_tickangle=-45, yaxis_range=[0, max_y_1bas])
                        st.plotly_chart(fig_1bas_ilce, use_container_width=True)

                    tablo_1bas_df = gosterim_1bas[[
                        'İlçe', 'Mamografi Gereken', '1. Basamak Mamografi', '1. Basamak Oran (%)', '1. Basamak İstanbul Sırası'
                    ]].copy()
                    tablo_1bas_df.index = gosterim_1bas.index

                    styler_1bas = tablo_1bas_df.style.format({
                        'Mamografi Gereken': "{:.0f}",
                        '1. Basamak Mamografi': "{:.0f}",
                        '1. Basamak Oran (%)': "{:.2f}%",
                        '1. Basamak İstanbul Sırası': "{:.0f}"
                    })
                    styler_1bas = style_gradient_safe(styler_1bas, '1. Basamak Oran (%)', cmap_type='Blues')
                    st.dataframe(styler_1bas, use_container_width=True)

                    tablo_1bas_pdf = tablo_1bas_df.copy()
                    tablo_1bas_pdf['1. Basamak Oran (%)'] = tablo_1bas_pdf['1. Basamak Oran (%)'].apply(lambda x: f"%{x:.2f}")

                    cb1_ex, cb1_pdf = st.columns(2)
                    with cb1_ex:
                        st.download_button(
                            "📥 Excel İndir (1. Basamak İlçe)",
                            data=get_excel(tablo_1bas_df),
                            file_name=f"1_Basamak_Mamografi_Ilce_Siralama{kapsam_suffix}.xlsx",
                            key="mamografi_1bas_ilce_ex"
                        )
                    with cb1_pdf:
                        render_on_demand_pdf_button(
                            df_pdf=tablo_1bas_pdf,
                            title=f"{ilce_baslik} - 1. Basamak Mamografi İlçe Sıralaması",
                            file_name=f"1_Basamak_Mamografi_Ilce_Siralama{kapsam_suffix}.pdf",
                            button_label="📄 PDF İndir (1. Basamak İlçe)",
                            key=f"mamografi_1bas_ilce_pdf_{secilen_ilce}",
                            ust_bilgi_b64=ust_bilgi_b64,
                        )

                if has_1bas_hpv:
                    st.markdown("---")
                    st.subheader(f"🏥 1. Basamak HPV Taraması İlçe Başarı Sıralaması ({ilce_baslik})")

                    tum_ilce_hpv = df.groupby('İlçe', as_index=False)[['Serviks Gereken', 'Serviks Yapılan']].sum()
                    tum_ilce_hpv = tum_ilce_hpv[tum_ilce_hpv['İlçe'] != "Diğer/Kurum Tabiplikleri"].copy()
                    tum_ilce_hpv['1. Basamak HPV'] = tum_ilce_hpv['İlçe'].map(
                        lambda d: safe_int(birinci_basamak_hpv_map.get(d, 0))
                    )
                    tum_ilce_hpv['1. Basamak Oran (%)'] = (
                        (tum_ilce_hpv['1. Basamak HPV'] / tum_ilce_hpv['Serviks Gereken'] * 100)
                        .replace([float('inf'), float('-inf')], 0)
                        .fillna(0)
                    )
                    tum_ilce_hpv = tum_ilce_hpv.sort_values(
                        by=['1. Basamak Oran (%)', '1. Basamak HPV', 'İlçe'],
                        ascending=[False, False, True],
                    ).reset_index(drop=True)
                    tum_ilce_hpv['1. Basamak İstanbul Sırası'] = tum_ilce_hpv.index + 1

                    if secilen_ilce != "Tüm İlçeler":
                        gosterim_1bas_hpv = tum_ilce_hpv[tum_ilce_hpv['İlçe'] == secilen_ilce].copy().reset_index(drop=True)
                    else:
                        gosterim_1bas_hpv = tum_ilce_hpv.copy()
                    gosterim_1bas_hpv.index += 1

                    b1_hpv_top_ger = gosterim_1bas_hpv['Serviks Gereken'].sum()
                    b1_hpv_top_yap = gosterim_1bas_hpv['1. Basamak HPV'].sum()
                    b1_hpv_genel_oran = (b1_hpv_top_yap / b1_hpv_top_ger * 100) if b1_hpv_top_ger > 0 else 0.0

                    bh1, bh2, bh3 = st.columns(3)
                    bh1.metric("1. Basamak Toplam Tarama", f"{b1_hpv_top_yap:,.0f}")
                    bh2.metric("1. Basamak Oran", f"%{b1_hpv_genel_oran:.2f}")
                    if secilen_ilce != "Tüm İlçeler" and not gosterim_1bas_hpv.empty:
                        bh3.metric("1. Basamak İstanbul Sırası", f"{safe_int(gosterim_1bas_hpv.iloc[0]['1. Basamak İstanbul Sırası'])}. İlçe")
                    else:
                        en_yuksek_hpv_satir = gosterim_1bas_hpv.iloc[0] if not gosterim_1bas_hpv.empty else None
                        bh3.metric(
                            "En Yüksek 1. Basamak İlçe",
                            f"{en_yuksek_hpv_satir['İlçe']} (%{en_yuksek_hpv_satir['1. Basamak Oran (%)']:.2f})" if en_yuksek_hpv_satir is not None else "-"
                        )

                    if secilen_ilce == "Tüm İlçeler" and not gosterim_1bas_hpv.empty:
                        max_y_1bas_hpv = max(35, float(gosterim_1bas_hpv['1. Basamak Oran (%)'].max()) * 1.18)
                        fig_1bas_hpv_ilce = px.bar(
                            gosterim_1bas_hpv,
                            x='İlçe',
                            y='1. Basamak Oran (%)',
                            text='1. Basamak Oran (%)',
                            title="İlçelere Göre 1. Basamak HPV Taraması Başarı Oranları (%)",
                            color='1. Basamak Oran (%)',
                            color_continuous_scale='Teal'
                        )
                        fig_1bas_hpv_ilce.update_traces(texttemplate='%{text:.2f}%', textposition='outside')
                        fig_1bas_hpv_ilce.update_layout(xaxis_tickangle=-45, yaxis_range=[0, max_y_1bas_hpv])
                        st.plotly_chart(fig_1bas_hpv_ilce, use_container_width=True)

                    tablo_1bas_hpv_df = gosterim_1bas_hpv[[
                        'İlçe', 'Serviks Gereken', '1. Basamak HPV', '1. Basamak Oran (%)', '1. Basamak İstanbul Sırası'
                    ]].copy()
                    tablo_1bas_hpv_df.index = gosterim_1bas_hpv.index

                    styler_1bas_hpv = tablo_1bas_hpv_df.style.format({
                        'Serviks Gereken': "{:.0f}",
                        '1. Basamak HPV': "{:.0f}",
                        '1. Basamak Oran (%)': "{:.2f}%",
                        '1. Basamak İstanbul Sırası': "{:.0f}"
                    })
                    styler_1bas_hpv = style_gradient_safe(styler_1bas_hpv, '1. Basamak Oran (%)', cmap_type='Blues')
                    st.dataframe(styler_1bas_hpv, use_container_width=True)

                    tablo_1bas_hpv_pdf = tablo_1bas_hpv_df.copy()
                    tablo_1bas_hpv_pdf['1. Basamak Oran (%)'] = tablo_1bas_hpv_pdf['1. Basamak Oran (%)'].apply(lambda x: f"%{x:.2f}")

                    cbh1_ex, cbh1_pdf = st.columns(2)
                    with cbh1_ex:
                        st.download_button(
                            "📥 Excel İndir (1. Basamak HPV İlçe)",
                            data=get_excel(tablo_1bas_hpv_df),
                            file_name=f"1_Basamak_HPV_Ilce_Siralama{kapsam_suffix}.xlsx",
                            key="serviks_1bas_hpv_ilce_ex"
                        )
                    with cbh1_pdf:
                        render_on_demand_pdf_button(
                            df_pdf=tablo_1bas_hpv_pdf,
                            title=f"{ilce_baslik} - 1. Basamak HPV Taraması İlçe Sıralaması",
                            file_name=f"1_Basamak_HPV_Ilce_Siralama{kapsam_suffix}.pdf",
                            button_label="📄 PDF İndir (1. Basamak HPV İlçe)",
                            key=f"serviks_1bas_hpv_ilce_pdf_{secilen_ilce}",
                            ust_bilgi_b64=ust_bilgi_b64,
                        )
                
                st.markdown("---")

                st.subheader(f"🏥 ASM (Aile Sağlığı Merkezi) Başarı Sıralaması ({ilce_baslik} | %{min_oran} - %{max_oran} Arası)")
                asm_grup = filtrelenmis_df.groupby(['İlçe', 'ASM Adı'])[[gereken_kolon, yapilan_kolon]].sum().reset_index()
                asm_grup[hedef_kolon] = (
                    (asm_grup[yapilan_kolon] / asm_grup[gereken_kolon] * 100)
                    .replace([float('inf'), float('-inf')], 0)
                    .fillna(0)
                )
                
                asm_grup_aralikli = asm_grup[(asm_grup[hedef_kolon] >= min_oran) & (asm_grup[hedef_kolon] <= max_oran)]
                
                # Gelişmiş Filtreler: Minimum Gereken ve En Düşük N
                if min_gereken > 0:
                    asm_grup_aralikli = asm_grup_aralikli[asm_grup_aralikli[gereken_kolon] >= min_gereken]
                if en_dusuk_n > 0:
                    asm_grup_aralikli = asm_grup_aralikli.nsmallest(en_dusuk_n, hedef_kolon)
                
                asm_grup_sirali = asm_grup_aralikli.sort_values(by=hedef_kolon, ascending=False).reset_index(drop=True)
                asm_grup_sirali.index += 1

                asm_grup_pdf = asm_grup_sirali.copy()
                asm_grup_pdf[hedef_kolon] = asm_grup_pdf[hedef_kolon].apply(lambda x: f"%{x:.2f}")
                
                styler_asm = asm_grup_sirali.style.format({hedef_kolon: "{:.2f}%", gereken_kolon: "{:.0f}", yapilan_kolon: "{:.0f}"})
                styler_asm = style_gradient_safe(styler_asm, hedef_kolon, cmap_type='Blues')
                st.dataframe(styler_asm, use_container_width=True)
                
                col3, col4 = st.columns(2)
                with col3:
                    st.download_button("📥 Excel İndir (ASM)", data=get_excel(asm_grup_sirali), file_name=f"{tarama_turu}_ASM_Siralama{kapsam_suffix}.xlsx", key=f"{tarama_turu}_asm_ex")
                with col4:
                    render_on_demand_pdf_button(
                        df_pdf=asm_grup_pdf,
                        title=f"{ilce_baslik} - {tarama_turu} ASM Sıralaması",
                        file_name=f"{tarama_turu}_ASM_Siralama{kapsam_suffix}.pdf",
                        button_label="📄 PDF İndir (ASM)",
                        key=f"{tarama_turu}_asm_pdf_{secilen_ilce}_{min_oran}_{max_oran}",
                        ust_bilgi_b64=ust_bilgi_b64,
                    )

                st.markdown("---")

                # --- BİRİM BAZLI DETAYLI TABLO (EXPANDER İÇİNDE) ---
                with st.expander("Birim Bazlı Detaylı Tabloyu Gör"):
                    st.subheader(f"🩺 Birim (AHB) Bazlı Sıralama ({ilce_baslik} | %{min_oran} - %{max_oran} Arası)")
                    birim_df_aralikli = filtrelenmis_df[
                        (filtrelenmis_df[hedef_kolon] >= min_oran) & 
                        (filtrelenmis_df[hedef_kolon] <= max_oran)
                    ]
                    
                    birim_df_sirali = birim_df_aralikli.sort_values(by=hedef_kolon, ascending=False)
                    
                    gosterilecek_df = birim_df_sirali[[
                        'İlçe', 'ASM Adı', 'Birim Adı', 'Birim ID', gereken_kolon, yapilan_kolon, hedef_kolon
                    ]].reset_index(drop=True)
                    gosterilecek_df.index += 1
                    
                    gosterilecek_pdf = gosterilecek_df.copy()
                    gosterilecek_pdf[hedef_kolon] = gosterilecek_pdf[hedef_kolon].apply(lambda x: f"%{x:.2f}")
                    
                    st.dataframe(
                        gosterilecek_df.style.format({hedef_kolon: "{:.2f}%", gereken_kolon: "{:.0f}", yapilan_kolon: "{:.0f}"}), 
                        use_container_width=True
                    )
                    
                    col5, col6 = st.columns(2)
                    with col5:
                        st.download_button("📥 Excel İndir (Birim)", data=get_excel(gosterilecek_df), file_name=f"{tarama_turu}_Birim_Siralama{kapsam_suffix}.xlsx", key=f"{tarama_turu}_birim_ex")
                    with col6:
                        render_on_demand_pdf_button(
                            df_pdf=gosterilecek_pdf,
                            title=f"{ilce_baslik} - {tarama_turu} Birim Bazlı Sıralama",
                            file_name=f"{tarama_turu}_Birim_Siralama{kapsam_suffix}.pdf",
                            button_label="📄 PDF İndir (Birim)",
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
                    secilen_ilce=secilen_ilce,
                    secilen_aylar=secilen_aylar,
                    kantar_logo_b64=kantar_logo_b64,
                    ust_bilgi_b64=ust_bilgi_b64,
                    hazirlayan_birim_input=hazirlayan_birim_input,
                    sunulacak_makam_input=sunulacak_makam_input,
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
                )

            with tab6:
                render_acil_mudahale_fragment(
                    df_filtrelenmis_ay=df_filtrelenmis_ay,
                    secilen_ilce=secilen_ilce,
                    ust_bilgi_b64=ust_bilgi_b64,
                )

            with tab7:
                st.subheader("🔍 Eşleşmeyen / Yeni AHB Birimleri Kontrolü")
                if asm_mapping is None:
                    st.warning("⚠️ Sistemde geçerli bir `ilce_asm_ahb.xlsx` (veya `ASM_AHB_Eslestirme*.xlsx`) dosyası bulunamadığı için ASM eşleştirme kontrolü yapılamadı.")
                else:
                    kayit_sayisi = asm_mapping.get('count', len(asm_mapping)) if isinstance(asm_mapping, dict) else len(asm_mapping)
                    toplam_ahb_veride = safe_int(df_ham['Birim Adı'].nunique())
                    eslesen_ahb_veride = max(0, toplam_ahb_veride - eslesmeyen_sayisi)
                    st.caption(
                        f"Aktif eşleştirme kaynağı: **{aktif_eslestirme_adi}** ({kayit_sayisi:,} kayıtlı AHB | "
                        f"Yüklenen veride {eslesen_ahb_veride:,} eşleşti, {eslesmeyen_sayisi:,} eşleşmedi)"
                    )
                    eslesmeyen_ham = df_ham[df_ham['ASM Adı'] == "Bilinmeyen/Eksik ASM"].copy()
                    if eslesmeyen_ham.empty:
                        st.success(f"🎉 Tebrikler! Yüklenen dosyalardaki tüm AHB birimleri `{aktif_eslestirme_adi}` listesiyle eksiksiz eşleşti.")
                    else:
                        eslesmeyen_ozet = eslesmeyen_ham.groupby(['İlçe', 'Birim Adı', 'Birim ID'], as_index=False).agg(
                            **{
                                'Görüldüğü Aylar': ('Dosya (Ay)', lambda x: ', '.join(sort_month_labels(list(dict.fromkeys(x)), period_hints=period_hints)))
                            }
                        ).sort_values(by=['İlçe', 'Birim Adı']).reset_index(drop=True)
                        eslesmeyen_ozet.index += 1

                        st.warning(
                            f"⚠️ `{aktif_eslestirme_adi}` listesinde ASM karşılığı bulunmayan **{len(eslesmeyen_ozet)}** adet AHB birimi tespit edildi. "
                            "Bu birimler raporlarda **'Bilinmeyen/Eksik ASM'** başlığı altında toplanmıştır."
                        )
                        st.markdown("Eşleştirme tablonuzu güncellemek için aşağıdaki listeyi inceleyebilir veya Excel olarak indirebilirsiniz:")
                        st.dataframe(eslesmeyen_ozet, use_container_width=True)
                        tum_kapsam_eki = _build_kapsam_filename_suffix(
                            df_ham['Dosya (Ay)'].unique().tolist(),
                            period_hints=period_hints
                        )
                        tum_kapsam_suffix = f"_{tum_kapsam_eki}" if tum_kapsam_eki else ""
                        st.download_button(
                            label="📥 Eşleşmeyen AHB Birimlerini İndir (Excel)",
                            data=get_excel(eslesmeyen_ozet),
                            file_name=f"Eslesmeyen_Yeni_AHB_Birimleri{tum_kapsam_suffix}.xlsx",
                            key="eslesmeyen_ahb_excel_btn"
                        )

        else:
            st.warning("Lütfen sol menüden analiz edilecek en az bir ay (dosya) seçin.")

    except ValueError as ve:
        st.error(f"🚨 Dosya Formatı Hatası: {ve}")
        st.stop()
    except Exception as e:
        st.error(f"🚨 Beklenmeyen bir hata oluştu. Lütfen Excel dosyalarınızın yapısını kontrol edin. Detay: {e}")
        st.stop()
else:
    st.info("👈 Lütfen sol menüden analiz edilecek Excel dosyasını (veya dosyalarını) sisteme yükleyin.")
