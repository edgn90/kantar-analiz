import streamlit as st
import pandas as pd
import io
import os
import glob
import base64
import zipfile
import urllib.request
import ssl
import re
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
    return s.translate(tr_map).lower()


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


def _parse_month_components(filename):
    """
    Dosya adından yıl ve ay bilgisini (Türkçe ay isimleri, ASCII karşılıkları veya
    baştaki/yıl sonrasındaki ay numaraları üzerinden) ayrıştırır.
    """
    raw_name = str(filename).strip()
    clean_name = re.sub(r'\.(xlsx|xls)$', '', raw_name, flags=re.IGNORECASE)
    norm = normalize_tr_text(clean_name)

    year_match = re.search(r'(20\d{2})', norm)
    year = int(year_match.group(1)) if year_match else 0

    ay_sozlugu = [
        ('ocak', 1), ('subat', 2), ('mart', 3), ('nisan', 4),
        ('mayis', 5), ('haziran', 6), ('temmuz', 7), ('agustos', 8),
        ('eylul', 9), ('ekim', 10), ('kasim', 11), ('aralik', 12),
    ]

    month_num = None
    for ay_adi, ay_no in ay_sozlugu:
        if re.search(rf'(?:^|[^a-z]){ay_adi}(?:[^a-z]|$)', norm):
            month_num = ay_no
            break

    if month_num is None:
        lead_match = re.match(r'^0?(\d{1,2})(?:[^\d]|$)', norm)
        if lead_match:
            val = int(lead_match.group(1))
            if 1 <= val <= 12:
                month_num = val
        if month_num is None and year > 0:
            ym_match = re.search(r'20\d{2}[_\-\.\s]+0?(\d{1,2})(?:[^\d]|$)', norm)
            if ym_match:
                val = int(ym_match.group(1))
                if 1 <= val <= 12:
                    month_num = val

    if month_num is None:
        fallback_num = re.search(r'^(\d+)', norm)
        month_num = int(fallback_num.group(1)) if fallback_num else 99

    return year, month_num, raw_name


def build_month_order_map(labels):
    """
    Verilen dosya/ay etiketlerini Türkçe ay sırasına (ve birden fazla yıl varsa yıl sırasına)
    göre sıralayıp her etikete kronolojik sıra indeksi atar.
    """
    unique_labels = list(dict.fromkeys(labels))
    parsed = {lbl: _parse_month_components(lbl) for lbl in unique_labels}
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


def sort_month_labels(labels):
    order_map = build_month_order_map(labels)
    return sorted(labels, key=lambda l: order_map.get(l, 999))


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


def _image_bytes_to_png_base64(raw_bytes):
    """
    Görseli xhtml2pdf ile %100 uyumlu PNG formatına dönüştürüp base64 string olarak döndürür.
    """
    try:
        img = Image.open(io.BytesIO(raw_bytes))
        if img.mode in ("RGBA", "LA", "P"):
            img = img.convert("RGBA")
            bg = Image.new("RGBA", img.size, (255, 255, 255, 255))
            img = Image.alpha_composite(bg, img).convert("RGB")
        elif img.mode != "RGB":
            img = img.convert("RGB")
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        return base64.b64encode(buf.getvalue()).decode("utf-8")
    except Exception:
        return None


def get_kantar_logo_base64(uploaded_logo=None):
    """
    Önce kenar çubuğundan yüklenen logoyu, yoksa proje klasöründeki logo dosyasını okur.
    """
    if uploaded_logo is not None:
        try:
            b64 = _image_bytes_to_png_base64(uploaded_logo.getvalue())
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
        if os.path.exists(fname):
            try:
                with open(fname, "rb") as f:
                    b64 = _image_bytes_to_png_base64(f.read())
                if b64:
                    return b64
            except Exception:
                continue
    return None


def _mapping_file_priority(path):
    """
    GitHub deposunda birden fazla ASM_AHB_Eslestirme*.xlsx dosyası varsa
    dosya adındaki yıl ve ay bilgisini (ör. KASIM_2026) önceliklendirerek en güncelini seçer.
    """
    base = os.path.basename(path)
    norm = normalize_tr_text(re.sub(r'\.(xlsx|xls)$', '', base, flags=re.IGNORECASE))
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

    return (year, month_num, mtime, base)


def _parse_mapping_excel_source(source):
    """
    Eşleştirme Excel'indeki tüm sayfaları okur; ASM sütunu boş olan ('Eşleşmeyenler' vb.)
    satırları ayıklayarak yalnızca geçerli ASM ve İlçe eşleştirme sözlüklerini döndürür.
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

    asm_dict = dict(zip(valid_asm[ahb_col].apply(normalize_tr_text), valid_asm[asm_col]))

    ilce_dict = {}
    if ilce_col and ilce_col in df_map.columns:
        valid_ilce = df_map[df_map[ahb_col].notna() & df_map[ilce_col].notna()].copy()
        for _, r in valid_ilce.iterrows():
            d_clean = _tr_title_district(r[ilce_col])
            if d_clean:
                ilce_dict[normalize_tr_text(str(r[ahb_col]).strip())] = d_clean

    return asm_dict, ilce_dict


@st.cache_data
def load_asm_mapping_from_disk(candidate_signature):
    try:
        if not candidate_signature:
            return None, {}, None
        target_path = candidate_signature[0][0]
        asm_dict, ilce_dict = _parse_mapping_excel_source(target_path)
        return asm_dict, ilce_dict, os.path.basename(target_path)
    except Exception:
        return None, {}, None


def get_active_asm_mapping():
    """
    Proje (GitHub) klasöründeki ASM_AHB_Eslestirme*.xlsx dosyalarından
    en güncel olanını otomatik seçip yükler.
    """
    candidates = glob.glob("ASM_AHB_Eslestirme*.xlsx") + glob.glob("ASM_AHB_Eslestirme*.xls")
    candidates = [p for p in candidates if os.path.isfile(p) and not os.path.basename(p).startswith("~$")]
    candidates.sort(key=_mapping_file_priority, reverse=True)
    signature = tuple((p, os.path.getmtime(p)) for p in candidates)
    return load_asm_mapping_from_disk(signature)


@st.cache_data
def load_data(files, asm_mapping, ilce_mapping=None):
    tum_veriler = []
    ilce_mapping = ilce_mapping or {}
    
    for file in files:
        dosya_adi = file.name
        xls = pd.ExcelFile(file)
        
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
                temp_df['Birim ID'] = temp_df['Birim Adı'].astype(str).str.extract(r'(\d+)\s+Nolu').fillna("Bilinmiyor")
                temp_df['Dosya (Ay)'] = dosya_adi
                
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
                
        df_temp = pd.read_excel(file, header=None, nrows=15)
        header_idx = 1 
        for i, row in df_temp.iterrows():
            row_str = " ".join([str(h).lower() for h in row.tolist()])
            if "birim" in row_str and "oran" in row_str:
                header_idx = i
                break
                
        df_old = pd.read_excel(file, header=header_idx)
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
            raise ValueError(f"'{dosya_adi}' dosyası geçerli bir KAN-TAR tablosu formatında değil (Eksik sütunlar: {', '.join(eksik_kolonlar)}).")

        if 'Birim ID' not in df_old.columns:
            df_old['Birim ID'] = df_old['Birim Adı'].astype(str).str.extract(r'(\d+)\s+Nolu').fillna("Bilinmiyor")
        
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
        df_old_final['Dosya (Ay)'] = dosya_adi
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

    norm_birim_keys = combined_df['Birim Adı'].apply(normalize_tr_text)
    
    if asm_mapping:
        combined_df['ASM Adı'] = norm_birim_keys.map(asm_mapping).fillna("Bilinmeyen/Eksik ASM")
    else:
        combined_df['ASM Adı'] = "Sistemde ASM_AHB_Eslestirme.xlsx bulunamadı"

    def get_district(birim_adi):
        norm_key = normalize_tr_text(str(birim_adi).strip())
        if norm_key in ilce_mapping:
            return ilce_mapping[norm_key]
        birim_adi_upper = str(birim_adi).upper().replace('İ', 'I')
        for d in ISTANBUL_39_ILCELER:
            if d.upper().replace('İ', 'I') in birim_adi_upper:
                return d
        if "EYÜP" in birim_adi_upper or "EYUP" in birim_adi_upper:
            return "Eyüpsultan"
        return "Diğer/Kurum Tabiplikleri"

    combined_df['İlçe'] = combined_df['Birim Adı'].apply(get_district)
    return combined_df


@st.cache_data
def get_excel(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Sıralama')
    return output.getvalue()


def get_pdf(df, title):
    fonts_loaded, font_face_css = setup_fonts()
    font_family = '"DejaVuSans", sans-serif' if fonts_loaded else "Helvetica, Arial, sans-serif"
    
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
        <h2>{title}</h2>
        {df.to_html(index=False)}
    </body>
    </html>
    """
    pdf_buffer = io.BytesIO()
    pisa.CreatePDF(io.BytesIO(html_content.encode('utf-8')), dest=pdf_buffer, encoding='utf-8')
    return pdf_buffer.getvalue()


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
    width = 1100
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


def create_ilce_asm_chart_base64(ilce_detay, secilen_ilce, tarama_turu):
    asm_df = build_ilce_asm_ranking_df(ilce_detay, tarama_turu)
    if asm_df.empty:
        return None

    if not HAS_MATPLOTLIB:
        return _create_ilce_asm_chart_pillow_base64(asm_df, secilen_ilce, tarama_turu)

    plot_df = asm_df.iloc[::-1]
    fig_height = min(10.5, max(2.4, len(plot_df) * 0.34))
    fig, ax = plt.subplots(figsize=(8.2, fig_height), dpi=150)

    bar_colors = ['#2980b9' if val >= 70 else ('#f39c12' if val >= 50 else '#c0392b') for val in plot_df['Oran (%)']]
    bars = ax.barh(plot_df['Sıralı ASM Etiketi'], plot_df['Oran (%)'], color=bar_colors, height=0.62)

    ax.axvline(70, color='#d63031', linestyle='--', linewidth=1.4, label='Bakanlık %70 Alt Sınır Hedefi')
    ax.set_xlim(0, max(105, plot_df['Oran (%)'].max() + 14))
    ax.set_xlabel('Başarı Oranı (%)', fontsize=8.5)
    ax.set_title(f"{secilen_ilce} İlçesi - {tarama_turu} Taraması ASM İlçe İçi Sıralaması ve Oranları", fontsize=10, fontweight='bold', pad=8)
    ax.tick_params(axis='both', labelsize=8)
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
            fontsize=8,
            fontweight='bold',
            color='#2c3e50'
        )

    ax.legend(loc='lower right', fontsize=8, frameon=True)
    plt.tight_layout()

    buf = io.BytesIO()
    fig.savefig(buf, format='png', bbox_inches='tight')
    plt.close(fig)
    return base64.b64encode(buf.getvalue()).decode('utf-8')


def get_ilce_yonetici_ozeti_pdf(df, secilen_ilce, secilen_aylar, logo_b64=None):
    fonts_loaded, font_face_css = setup_fonts()
    font_family = '"DejaVuSans", sans-serif' if fonts_loaded else "Helvetica, Arial, sans-serif"

    sirali_aylar = sort_month_labels(secilen_aylar)
    aylar_str = ", ".join(sirali_aylar)

    df_ilceler = df[df['İlçe'] != "Diğer/Kurum Tabiplikleri"].copy()
    ilce_grup = df_ilceler.groupby('İlçe', as_index=False)[
        ['Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']
    ].sum()
    toplam_ilce_sayisi = len(ilce_grup)

    for t in ['Mamografi', 'Serviks', 'Kolorektal']:
        ilce_grup[f'{t} Oran'] = (
            (ilce_grup[f'{t} Yapılan'] / ilce_grup[f'{t} Gereken'] * 100)
            .replace([float('inf'), float('-inf')], 0)
            .fillna(0)
        )

    ilce_verisi = ilce_grup[ilce_grup['İlçe'] == secilen_ilce]
    ozet_satirlar = {}
    for t in ['Mamografi', 'Serviks', 'Kolorektal']:
        il_ger = safe_int(df[f'{t} Gereken'].sum())
        il_yap = safe_int(df[f'{t} Yapılan'].sum())
        il_oran = (il_yap / il_ger * 100) if il_ger > 0 else 0.0

        ilce_ger = safe_int(ilce_verisi[f'{t} Gereken'].values[0]) if not ilce_verisi.empty else 0
        ilce_yap = safe_int(ilce_verisi[f'{t} Yapılan'].values[0]) if not ilce_verisi.empty else 0
        ilce_oran = float(ilce_verisi[f'{t} Oran'].values[0]) if not ilce_verisi.empty else 0.0

        sirali_ilce = ilce_grup.sort_values(by=[f'{t} Oran', 'İlçe'], ascending=[False, True]).reset_index(drop=True)
        il_sira_list = sirali_ilce[sirali_ilce['İlçe'] == secilen_ilce].index.tolist()
        il_sira = f"{il_sira_list[0] + 1} / {toplam_ilce_sayisi}" if il_sira_list else "-"

        ozet_satirlar[t] = {
            'il_oran': il_oran,
            'ilce_oran': ilce_oran,
            'il_sira': il_sira,
            'ilce_ger': f"{ilce_ger:,}".replace(",", "."),
            'ilce_yap': f"{ilce_yap:,}".replace(",", "."),
        }

    ilce_detay = df[df['İlçe'] == secilen_ilce].copy()
    asm_ozet = ilce_detay.groupby('ASM Adı', as_index=False)[
        ['Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']
    ].sum()

    for t in ['Mamografi', 'Serviks', 'Kolorektal']:
        asm_ozet[f'{t} Oranı'] = (
            (asm_ozet[f'{t} Yapılan'] / asm_ozet[f'{t} Gereken'] * 100)
            .replace([float('inf'), float('-inf')], 0)
            .fillna(0)
        )
        asm_ozet = asm_ozet.sort_values(by=[f'{t} Oranı', 'ASM Adı'], ascending=[False, True]).reset_index(drop=True)
        asm_ozet[f'{t} Sıra'] = asm_ozet.index + 1

    asm_ozet = asm_ozet.sort_values(by='ASM Adı', ascending=True).reset_index(drop=True)

    ahb_detay = ilce_detay.copy()
    for t in ['Mamografi', 'Serviks', 'Kolorektal']:
        ahb_detay[f'{t} Oranı'] = (
            (ahb_detay[f'{t} Yapılan'] / ahb_detay[f'{t} Gereken'] * 100)
            .replace([float('inf'), float('-inf')], 0)
            .fillna(0)
        )
        ahb_detay = ahb_detay.sort_values(by=[f'{t} Oranı', 'Birim Adı'], ascending=[False, True]).reset_index(drop=True)
        ahb_detay[f'{t} İlçe Sıra'] = ahb_detay.index + 1

    ahb_detay = ahb_detay.sort_values(by=['ASM Adı', 'Birim Adı'], ascending=[True, True]).reset_index(drop=True)

    def format_oran(oran):
        if pd.isna(oran) or oran in (float("inf"), float("-inf")):
            oran = 0.0
        if oran >= 70.0:
            return f"<span style='color: #1e8449; font-weight: bold;'>%{oran:.2f}</span>"
        if oran < 50.0:
            return f"<span style='color: #c0392b; font-weight: bold;'>%{oran:.2f}</span>"
        return f"%{oran:.2f}"

    asm_tablo_html = ""
    for _, r in asm_ozet.iterrows():
        asm_tablo_html += f"""
        <tr>
            <td class="left-align"><b>{r['ASM Adı']}</b></td>
            <td>{safe_int(r['Mamografi Gereken'])}</td>
            <td>{safe_int(r['Mamografi Yapılan'])}</td>
            <td>{format_oran(r['Mamografi Oranı'])}</td>
            <td><b>{safe_int(r['Mamografi Sıra'])}.</b></td>
            <td>{safe_int(r['Serviks Gereken'])}</td>
            <td>{safe_int(r['Serviks Yapılan'])}</td>
            <td>{format_oran(r['Serviks Oranı'])}</td>
            <td><b>{safe_int(r['Serviks Sıra'])}.</b></td>
            <td>{safe_int(r['Kolorektal Gereken'])}</td>
            <td>{safe_int(r['Kolorektal Yapılan'])}</td>
            <td>{format_oran(r['Kolorektal Oranı'])}</td>
            <td><b>{safe_int(r['Kolorektal Sıra'])}.</b></td>
        </tr>
        """

    ahb_tablo_html = ""
    for _, r in ahb_detay.iterrows():
        ahb_tablo_html += f"""
        <tr>
            <td class="left-align">{r['ASM Adı']}</td>
            <td class="left-align"><b>{r['Birim Adı']}</b></td>
            <td>{safe_int(r['Mamografi Gereken'])}</td>
            <td>{safe_int(r['Mamografi Yapılan'])}</td>
            <td>{format_oran(r['Mamografi Oranı'])}</td>
            <td>{safe_int(r['Mamografi İlçe Sıra'])}.</td>
            <td>{safe_int(r['Serviks Gereken'])}</td>
            <td>{safe_int(r['Serviks Yapılan'])}</td>
            <td>{format_oran(r['Serviks Oranı'])}</td>
            <td>{safe_int(r['Serviks İlçe Sıra'])}.</td>
            <td>{safe_int(r['Kolorektal Gereken'])}</td>
            <td>{safe_int(r['Kolorektal Yapılan'])}</td>
            <td>{format_oran(r['Kolorektal Oranı'])}</td>
            <td>{safe_int(r['Kolorektal İlçe Sıra'])}.</td>
        </tr>
        """

    grafikler_html = ""
    for tarama_turu in ['Mamografi', 'Serviks', 'Kolorektal']:
        chart_b64 = create_ilce_asm_chart_base64(ilce_detay, secilen_ilce, tarama_turu)
        if chart_b64:
            grafikler_html += f"""
            <div class="chart-box">
                <img src="data:image/png;base64,{chart_b64}" width="530" />
            </div>
            """

    if logo_b64:
        ust_baslik_html = f"""
        <table class="top-header-table">
            <tr>
                <td width="18%" style="border: none;"></td>
                <td width="64%" style="border: none; text-align: center; vertical-align: middle;">
                    <h1 style="margin: 0 0 4px 0;">{secilen_ilce} İlçesi KAN-TAR Yönetici Özeti Raporu</h1>
                    <div class="header-info" style="margin: 0;"><b>Kapsanan Aylar:</b> {aylar_str}</div>
                </td>
                <td width="18%" style="border: none; text-align: right; vertical-align: top; padding: 0;">
                    <img src="data:image/png;base64,{logo_b64}" width="105" />
                </td>
            </tr>
        </table>
        """
    else:
        ust_baslik_html = f"""
        <h1>{secilen_ilce} İlçesi KAN-TAR Yönetici Özeti Raporu</h1>
        <div class="header-info"><b>Kapsanan Aylar:</b> {aylar_str}</div>
        """

    html_content = f"""
    <!DOCTYPE html>
    <html lang="tr">
    <head>
    <meta charset="UTF-8">
    <style>
        {font_face_css}
        @page {{ size: A4; margin: 1cm; }}
        body {{ font-family: {font_family}; font-size: 9.5px; color: #333; }}
        .top-header-table {{ width: 100%; border-collapse: collapse; margin-bottom: 10px; }}
        h1 {{ text-align: center; color: #2c3e50; font-size: 16px; margin-bottom: 4px; font-family: {font_family}; }}
        .header-info {{ text-align: center; font-size: 11px; margin-bottom: 14px; color: #7f8c8d; font-family: {font_family}; }}
        h2 {{ color: #2c3e50; font-size: 12.5px; border-bottom: 1.5px solid #34495e; padding-bottom: 3px; margin-top: 16px; margin-bottom: 8px; font-family: {font_family}; }}
        table {{ border-collapse: collapse; width: 100%; margin-bottom: 10px; }}
        th, td {{ border: 1px solid #bdc3c7; padding: 4px 3px; font-size: 8px; font-family: {font_family}; text-align: center; }}
        th {{ background-color: #ecf0f1; font-weight: bold; }}
        .left-align {{ text-align: left; padding-left: 5px; }}
        .summary-table th {{ background-color: #2c3e50; color: white; font-size: 10.5px; padding: 6px; }}
        .summary-table td {{ font-size: 9.5px; padding: 7px; line-height: 1.45; }}
        .chart-box {{ text-align: center; margin-top: 8px; margin-bottom: 12px; }}
        .legend-note {{ font-size: 8px; color: #555; margin-bottom: 6px; }}
    </style>
    </head>
    <body>
        {ust_baslik_html}

        <h2>1. İlçe ve İl Geneli Karşılaştırmalı Performans Özeti</h2>
        <table class="summary-table">
            <tr>
                <th width="33.3%">Mamografi Taraması</th>
                <th width="33.3%">Serviks Taraması</th>
                <th width="33.3%">Kolorektal Taraması</th>
            </tr>
            <tr>
                <td>
                    <b>İlçe Oranı:</b> {format_oran(ozet_satirlar['Mamografi']['ilce_oran'])}<br>
                    <b>İl Geneli Oranı:</b> %{ozet_satirlar['Mamografi']['il_oran']:.2f}<br>
                    <b>İl Sıralaması:</b> {ozet_satirlar['Mamografi']['il_sira']}<br>
                    <b>Gereken:</b> {ozet_satirlar['Mamografi']['ilce_ger']} | <b>Yapılan:</b> {ozet_satirlar['Mamografi']['ilce_yap']}
                </td>
                <td>
                    <b>İlçe Oranı:</b> {format_oran(ozet_satirlar['Serviks']['ilce_oran'])}<br>
                    <b>İl Geneli Oranı:</b> %{ozet_satirlar['Serviks']['il_oran']:.2f}<br>
                    <b>İl Sıralaması:</b> {ozet_satirlar['Serviks']['il_sira']}<br>
                    <b>Gereken:</b> {ozet_satirlar['Serviks']['ilce_ger']} | <b>Yapılan:</b> {ozet_satirlar['Serviks']['ilce_yap']}
                </td>
                <td>
                    <b>İlçe Oranı:</b> {format_oran(ozet_satirlar['Kolorektal']['ilce_oran'])}<br>
                    <b>İl Geneli Oranı:</b> %{ozet_satirlar['Kolorektal']['il_oran']:.2f}<br>
                    <b>İl Sıralaması:</b> {ozet_satirlar['Kolorektal']['il_sira']}<br>
                    <b>Gereken:</b> {ozet_satirlar['Kolorektal']['ilce_ger']} | <b>Yapılan:</b> {ozet_satirlar['Kolorektal']['ilce_yap']}
                </td>
            </tr>
        </table>

        <h2>2. Tarama Türlerine Göre ASM İlçe İçi Sıralaması Grafikleri</h2>
        {grafikler_html}

        <h2>3. ASM Bazında Performans ve İlçe İçi Sıralama Tablosu</h2>
        <div class="legend-note">
            <b>Renk Göstergesi:</b> <span style="color: #1e8449; font-weight: bold;">Yeşil (%70 ve üzeri - Bakanlık Hedefi Üstü)</span> |
            <b>Siyah (%50 - %69,99)</b> |
            <span style="color: #c0392b; font-weight: bold;">Kırmızı (%50 altı - Kritik Uyarı)</span>
        </div>
        <table>
            <tr>
                <th rowspan="2" class="left-align" width="22%">ASM Adı</th>
                <th colspan="4" width="26%">Mamografi</th>
                <th colspan="4" width="26%">Serviks</th>
                <th colspan="4" width="26%">Kolorektal</th>
            </tr>
            <tr>
                <th>Ger.</th><th>Yap.</th><th>Oran</th><th>Sıra</th>
                <th>Ger.</th><th>Yap.</th><th>Oran</th><th>Sıra</th>
                <th>Ger.</th><th>Yap.</th><th>Oran</th><th>Sıra</th>
            </tr>
            {asm_tablo_html}
        </table>

        <h2>4. AHB Birimi Bazında Detaylı Performans Tablosu</h2>
        <table>
            <tr>
                <th rowspan="2" class="left-align" width="16%">ASM Adı</th>
                <th rowspan="2" class="left-align" width="21%">Birim Adı</th>
                <th colspan="4" width="21%">Mamografi</th>
                <th colspan="4" width="21%">Serviks</th>
                <th colspan="4" width="21%">Kolorektal</th>
            </tr>
            <tr>
                <th>Ger.</th><th>Yap.</th><th>Oran</th><th>Sıra</th>
                <th>Ger.</th><th>Yap.</th><th>Oran</th><th>Sıra</th>
                <th>Ger.</th><th>Yap.</th><th>Oran</th><th>Sıra</th>
            </tr>
            {ahb_tablo_html}
        </table>
    </body>
    </html>
    """
    pdf_buffer = io.BytesIO()
    pisa.CreatePDF(io.BytesIO(html_content.encode('utf-8')), dest=pdf_buffer, encoding='utf-8')
    return pdf_buffer.getvalue()


def create_istanbul_ilce_ranking_chart_base64(ilce_ozet_df, tarama_turu):
    """
    Tüm İstanbul ilçelerinin ilgili tarama türündeki il sıralamasını ve oranlarını
    yatay çubuk grafik olarak üretir.
    """
    if ilce_ozet_df.empty:
        return None

    oran_col = f"{tarama_turu} Oranı"
    sira_col = f"{tarama_turu} Sıra"

    sub_df = ilce_ozet_df.sort_values(by=[oran_col, 'İlçe'], ascending=[False, True]).reset_index(drop=True)
    sub_df['Sıralı Etiket'] = sub_df.apply(lambda r: f"{safe_int(r[sira_col])}. {r['İlçe']}", axis=1)

    if not HAS_MATPLOTLIB:
        pillow_df = pd.DataFrame({
            'Sıralı ASM Etiketi': sub_df['Sıralı Etiket'],
            'Oran (%)': sub_df[oran_col]
        })
        return _create_ilce_asm_chart_pillow_base64(pillow_df, "İstanbul Geneli", tarama_turu)

    plot_df = sub_df.iloc[::-1]
    fig_height = min(10.2, max(3.2, len(plot_df) * 0.245))
    fig, ax = plt.subplots(figsize=(8.2, fig_height), dpi=150)

    bar_colors = ['#2980b9' if val >= 70 else ('#f39c12' if val >= 50 else '#c0392b') for val in plot_df[oran_col]]
    bars = ax.barh(plot_df['Sıralı Etiket'], plot_df[oran_col], color=bar_colors, height=0.66)

    ax.axvline(70, color='#d63031', linestyle='--', linewidth=1.4, label='Bakanlık %70 Alt Sınır Hedefi')
    ax.set_xlim(0, max(105, float(plot_df[oran_col].max()) + 14))
    ax.set_xlabel('Başarı Oranı (%)', fontsize=8.5)
    ax.set_title(f"İstanbul İl Geneli - {tarama_turu} Taraması İlçe Sıralaması ve Oranları", fontsize=10, fontweight='bold', pad=8)
    ax.tick_params(axis='both', labelsize=7.6)
    ax.grid(axis='x', linestyle=':', alpha=0.5)
    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)

    for bar, val in zip(bars, plot_df[oran_col]):
        ax.text(
            val + 1.1,
            bar.get_y() + bar.get_height() / 2,
            f"%{val:.2f}",
            va='center',
            ha='left',
            fontsize=7.5,
            fontweight='bold',
            color='#2c3e50'
        )

    ax.legend(loc='lower right', fontsize=8, frameon=True)
    plt.tight_layout()

    buf = io.BytesIO()
    fig.savefig(buf, format='png', bbox_inches='tight')
    plt.close(fig)
    return base64.b64encode(buf.getvalue()).decode('utf-8')


def get_istanbul_yonetici_ozeti_pdf(df, secilen_aylar, df_aylik=None, logo_b64=None):
    """
    Tüm İstanbul ilçelerinin 3 tarama türündeki il geneli sayı/oranlarını, aylık trendde
    son ayda 3 tarama türünde ayrı ayrı en çok yükselen/düşen 5 ilçeyi, il sıralaması
    grafiklerini ve karşılaştırmalı ilçe sıralama tablosunu içeren Yönetici Özeti PDF'i üretir.
    """
    fonts_loaded, font_face_css = setup_fonts()
    font_family = '"DejaVuSans", sans-serif' if fonts_loaded else "Helvetica, Arial, sans-serif"

    sirali_aylar = sort_month_labels(secilen_aylar)
    aylar_str = ", ".join(sirali_aylar)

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
        return f"<b>%{oran:.2f}</b>"

    ozet_kartlar = {}
    for t in ['Mamografi', 'Serviks', 'Kolorektal']:
        top_ger = safe_int(df[f'{t} Gereken'].sum())
        top_yap = safe_int(df[f'{t} Yapılan'].sum())
        il_oran = (top_yap / top_ger * 100) if top_ger > 0 else 0.0

        sirali_t = ilce_grup.sort_values(by=[f'{t} Oranı', 'İlçe'], ascending=[False, True]).reset_index(drop=True)
        en_iyi_ad = sirali_t.iloc[0]['İlçe'] if not sirali_t.empty else "-"
        en_iyi_oran = float(sirali_t.iloc[0][f'{t} Oranı']) if not sirali_t.empty else 0.0
        en_dusuk_ad = sirali_t.iloc[-1]['İlçe'] if not sirali_t.empty else "-"
        en_dusuk_oran = float(sirali_t.iloc[-1][f'{t} Oranı']) if not sirali_t.empty else 0.0

        ozet_kartlar[t] = {
            'top_ger': f"{top_ger:,}".replace(",", "."),
            'top_yap': f"{top_yap:,}".replace(",", "."),
            'il_oran_html': format_oran_exec(il_oran),
            'en_iyi': f"{en_iyi_ad} (%{en_iyi_oran:.2f})",
            'en_dusuk': f"{en_dusuk_ad} (%{en_dusuk_oran:.2f})",
        }

    # --- BÖLÜM 2: AYLIK TRENDDE SON AYDA EN ÇOK YÜKSELEN / DÜŞEN 5 İLÇE ---
    trend_bolumu_html = ""
    if df_aylik is not None and not df_aylik.empty and 'Dosya (Ay)' in df_aylik.columns:
        trend_base = df_aylik[df_aylik['İlçe'] != "Diğer/Kurum Tabiplikleri"].copy()
        if trend_base.empty:
            trend_base = df_aylik.copy()

        sirali_dosyalar_tr = sort_month_labels(trend_base['Dosya (Ay)'].unique().tolist())
        if len(sirali_dosyalar_tr) >= 2:
            temiz_ay_map = {}
            gorulen_lbl = set()
            for fn in sirali_dosyalar_tr:
                lbl = str(fn).replace('.xlsx', '').replace('.xls', '').replace('Birim Bazında', '').strip()
                if lbl in gorulen_lbl:
                    lbl = str(fn).strip()
                gorulen_lbl.add(lbl)
                temiz_ay_map[fn] = lbl

            son_iki_dosya = sirali_dosyalar_tr[-2:]
            prev_dosya, last_dosya = son_iki_dosya[0], son_iki_dosya[1]
            prev_ay_lbl, last_ay_lbl = temiz_ay_map[prev_dosya], temiz_ay_map[last_dosya]

            trend_sub = trend_base[trend_base['Dosya (Ay)'].isin(son_iki_dosya)].groupby(
                ['İlçe', 'Dosya (Ay)'], as_index=False
            )[
                ['Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']
            ].sum()

            trend_bolumu_html += f"""
            <h2>2. Aylık Trend: Son Ayda En Çok Yükselen ve Düşen 5 İlçe ({prev_ay_lbl} &rarr; {last_ay_lbl})</h2>
            <div class="legend-note">
                <b>Karşılaştırma Dönemi:</b> <b>{prev_ay_lbl}</b> ile <b>{last_ay_lbl}</b> arasındaki puan değişimine göre hesaplanmıştır.
            </div>
            """

            for tarama_turu in ['Mamografi', 'Serviks', 'Kolorektal']:
                g_col = f"{tarama_turu} Gereken"
                y_col = f"{tarama_turu} Yapılan"
                t_df = trend_sub[['İlçe', 'Dosya (Ay)', g_col, y_col]].copy()
                t_df['Oran'] = (t_df[y_col] / t_df[g_col] * 100).where(t_df[g_col] > 0)

                piv = t_df.pivot(index='İlçe', columns='Dosya (Ay)', values='Oran').reset_index()
                if prev_dosya in piv.columns and last_dosya in piv.columns:
                    piv['Fark'] = piv[last_dosya] - piv[prev_dosya]
                    valid_piv = piv[piv['Fark'].notna()].copy()

                    yukselen5 = valid_piv[valid_piv['Fark'] > 0].sort_values(
                        by=['Fark', 'İlçe'], ascending=[False, True]
                    ).head(5).reset_index(drop=True)
                    dusen5 = valid_piv[valid_piv['Fark'] < 0].sort_values(
                        by=['Fark', 'İlçe'], ascending=[True, True]
                    ).head(5).reset_index(drop=True)

                    yuksel_rows = ""
                    if yukselen5.empty:
                        yuksel_rows = "<tr><td colspan='5' style='color: #777;'>Puan artışı gösteren ilçe bulunamadı.</td></tr>"
                    else:
                        for i, r in yukselen5.iterrows():
                            yuksel_rows += f"""
                            <tr>
                                <td><b>{i + 1}.</b></td>
                                <td class="left-align"><b>{r['İlçe']}</b></td>
                                <td>%{r[prev_dosya]:.2f}</td>
                                <td>%{r[last_dosya]:.2f}</td>
                                <td style="color: #1e8449; font-weight: bold;">+{r['Fark']:.2f}</td>
                            </tr>
                            """

                    dus_rows = ""
                    if dusen5.empty:
                        dus_rows = "<tr><td colspan='5' style='color: #777;'>Puan düşüşü yaşayan ilçe bulunamadı.</td></tr>"
                    else:
                        for i, r in dusen5.iterrows():
                            dus_rows += f"""
                            <tr>
                                <td><b>{i + 1}.</b></td>
                                <td class="left-align"><b>{r['İlçe']}</b></td>
                                <td>%{r[prev_dosya]:.2f}</td>
                                <td>%{r[last_dosya]:.2f}</td>
                                <td style="color: #c0392b; font-weight: bold;">{r['Fark']:.2f}</td>
                            </tr>
                            """

                    trend_bolumu_html += f"""
                    <h3>{tarama_turu} Taraması - Aylık Değişim Özeti</h3>
                    <table style="width: 100%; border: none; margin-bottom: 6px;">
                        <tr>
                            <td width="49%" style="border: none; vertical-align: top; padding: 0;">
                                <table>
                                    <tr>
                                        <th colspan="5" style="background-color: #d4efdf; color: #145a32;">En Çok Yükselen 5 İlçe</th>
                                    </tr>
                                    <tr>
                                        <th width="10%">Sıra</th>
                                        <th class="left-align" width="34%">İlçe</th>
                                        <th width="18%">Önceki</th>
                                        <th width="18%">Son Ay</th>
                                        <th width="20%">Fark (Puan)</th>
                                    </tr>
                                    {yuksel_rows}
                                </table>
                            </td>
                            <td width="2%" style="border: none;"></td>
                            <td width="49%" style="border: none; vertical-align: top; padding: 0;">
                                <table>
                                    <tr>
                                        <th colspan="5" style="background-color: #fadbd8; color: #78281f;">En Çok Düşen 5 İlçe</th>
                                    </tr>
                                    <tr>
                                        <th width="10%">Sıra</th>
                                        <th class="left-align" width="34%">İlçe</th>
                                        <th width="18%">Önceki</th>
                                        <th width="18%">Son Ay</th>
                                        <th width="20%">Fark (Puan)</th>
                                    </tr>
                                    {dus_rows}
                                </table>
                            </td>
                        </tr>
                    </table>
                    """
        else:
            trend_bolumu_html = """
            <h2>2. Aylık Trend: Son Ayda En Çok Yükselen ve Düşen 5 İlçe</h2>
            <div class="legend-note">Aylık değişim analizi için sol menüden en az 2 ay seçilmelidir.</div>
            """
    else:
        trend_bolumu_html = """
        <h2>2. Aylık Trend: Son Ayda En Çok Yükselen ve Düşen 5 İlçe</h2>
        <div class="legend-note">Aylık değişim analizi için en az 2 aylık veri gereklidir.</div>
        """

    if logo_b64:
        ust_baslik_html = f"""
        <table class="top-header-table">
            <tr>
                <td width="18%" style="border: none;"></td>
                <td width="64%" style="border: none; text-align: center; vertical-align: middle;">
                    <h1 style="margin: 0 0 4px 0;">İstanbul İl Geneli KAN-TAR Yönetici Özeti Raporu</h1>
                    <div class="header-info" style="margin: 0;"><b>Kapsanan Aylar:</b> {aylar_str} | <b>Değerlendirilen İlçe:</b> {toplam_ilce_sayisi}</div>
                </td>
                <td width="18%" style="border: none; text-align: right; vertical-align: top; padding: 0;">
                    <img src="data:image/png;base64,{logo_b64}" width="105" />
                </td>
            </tr>
        </table>
        """
    else:
        ust_baslik_html = f"""
        <h1>İstanbul İl Geneli KAN-TAR Yönetici Özeti Raporu</h1>
        <div class="header-info"><b>Kapsanan Aylar:</b> {aylar_str} | <b>Değerlendirilen İlçe:</b> {toplam_ilce_sayisi}</div>
        """

    ranking_charts_html = ""
    for tarama_turu in ['Mamografi', 'Serviks', 'Kolorektal']:
        r_b64 = create_istanbul_ilce_ranking_chart_base64(ilce_grup, tarama_turu)
        if r_b64:
            ranking_charts_html += f"""
            <div class="chart-box">
                <img src="data:image/png;base64,{r_b64}" width="530" />
            </div>
            """

    tablo_satirlari_html = ""
    for _, r in ilce_grup.iterrows():
        m_ger = f"{safe_int(r['Mamografi Gereken']):,}".replace(",", ".")
        m_yap = f"{safe_int(r['Mamografi Yapılan']):,}".replace(",", ".")
        s_ger = f"{safe_int(r['Serviks Gereken']):,}".replace(",", ".")
        s_yap = f"{safe_int(r['Serviks Yapılan']):,}".replace(",", ".")
        k_ger = f"{safe_int(r['Kolorektal Gereken']):,}".replace(",", ".")
        k_yap = f"{safe_int(r['Kolorektal Yapılan']):,}".replace(",", ".")

        gecilen_sayi = safe_int(r['Gecilen Baraj Sayisi'])
        baraj_rozet_renk = "#1e8449" if gecilen_sayi == 3 else ("#d68910" if gecilen_sayi >= 1 else "#c0392b")

        tablo_satirlari_html += f"""
        <tr>
            <td><b>{safe_int(r['Genel Sıra'])}.</b></td>
            <td class="left-align"><b>{r['İlçe']}</b></td>
            <td>{format_oran_exec(r['Mamografi Oranı'])}</td>
            <td><b>{safe_int(r['Mamografi Sıra'])}.</b></td>
            <td style="font-size: 7.2px; color: #555;">{m_yap} / {m_ger}</td>
            <td>{format_oran_exec(r['Serviks Oranı'])}</td>
            <td><b>{safe_int(r['Serviks Sıra'])}.</b></td>
            <td style="font-size: 7.2px; color: #555;">{s_yap} / {s_ger}</td>
            <td>{format_oran_exec(r['Kolorektal Oranı'])}</td>
            <td><b>{safe_int(r['Kolorektal Sıra'])}.</b></td>
            <td style="font-size: 7.2px; color: #555;">{k_yap} / {k_ger}</td>
            <td>{format_oran_exec(r['Ortalama Oran'])}</td>
            <td style="color: {baraj_rozet_renk}; font-weight: bold;">{gecilen_sayi} / 3</td>
        </tr>
        """

    html_content = f"""
    <!DOCTYPE html>
    <html lang="tr">
    <head>
    <meta charset="UTF-8">
    <style>
        {font_face_css}
        @page {{ size: A4; margin: 0.9cm; }}
        body {{ font-family: {font_family}; font-size: 9.5px; color: #333; }}
        .top-header-table {{ width: 100%; border-collapse: collapse; margin-bottom: 10px; }}
        h1 {{ text-align: center; color: #2c3e50; font-size: 16px; margin-bottom: 4px; font-family: {font_family}; }}
        .header-info {{ text-align: center; font-size: 10.5px; margin-bottom: 14px; color: #7f8c8d; font-family: {font_family}; }}
        h2 {{ color: #2c3e50; font-size: 12.5px; border-bottom: 1.5px solid #34495e; padding-bottom: 3px; margin-top: 14px; margin-bottom: 8px; font-family: {font_family}; }}
        h3 {{ color: #34495e; font-size: 10.5px; margin-top: 8px; margin-bottom: 4px; font-family: {font_family}; }}
        table {{ border-collapse: collapse; width: 100%; margin-bottom: 8px; }}
        th, td {{ border: 1px solid #bdc3c7; padding: 3.5px 3px; font-size: 8px; font-family: {font_family}; text-align: center; }}
        th {{ background-color: #ecf0f1; font-weight: bold; }}
        .left-align {{ text-align: left; padding-left: 5px; }}
        .summary-table th {{ background-color: #2c3e50; color: white; font-size: 10.5px; padding: 6px; }}
        .summary-table td {{ font-size: 9.5px; padding: 7px; line-height: 1.45; background-color: #f9fbfc; }}
        .chart-box {{ text-align: center; margin-top: 6px; margin-bottom: 10px; }}
        .legend-note {{ font-size: 8px; color: #555; margin-bottom: 6px; }}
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
                    <div style="font-size: 12.5px; margin-bottom: 3px;">İl Geneli Oran: {ozet_kartlar['Mamografi']['il_oran_html']}</div>
                    <div>Gereken: <b>{ozet_kartlar['Mamografi']['top_ger']}</b> | Yapılan: <b>{ozet_kartlar['Mamografi']['top_yap']}</b></div>
                    <div style="margin-top: 4px; font-size: 8px; color: #555;">En Yüksek: <b>{ozet_kartlar['Mamografi']['en_iyi']}</b><br>En Düşük: <b>{ozet_kartlar['Mamografi']['en_dusuk']}</b></div>
                </td>
                <td>
                    <div style="font-size: 12.5px; margin-bottom: 3px;">İl Geneli Oran: {ozet_kartlar['Serviks']['il_oran_html']}</div>
                    <div>Gereken: <b>{ozet_kartlar['Serviks']['top_ger']}</b> | Yapılan: <b>{ozet_kartlar['Serviks']['top_yap']}</b></div>
                    <div style="margin-top: 4px; font-size: 8px; color: #555;">En Yüksek: <b>{ozet_kartlar['Serviks']['en_iyi']}</b><br>En Düşük: <b>{ozet_kartlar['Serviks']['en_dusuk']}</b></div>
                </td>
                <td>
                    <div style="font-size: 12.5px; margin-bottom: 3px;">İl Geneli Oran: {ozet_kartlar['Kolorektal']['il_oran_html']}</div>
                    <div>Gereken: <b>{ozet_kartlar['Kolorektal']['top_ger']}</b> | Yapılan: <b>{ozet_kartlar['Kolorektal']['top_yap']}</b></div>
                    <div style="margin-top: 4px; font-size: 8px; color: #555;">En Yüksek: <b>{ozet_kartlar['Kolorektal']['en_iyi']}</b><br>En Düşük: <b>{ozet_kartlar['Kolorektal']['en_dusuk']}</b></div>
                </td>
            </tr>
        </table>

        {trend_bolumu_html}

        <h2>3. Tarama Türlerine Göre Tüm İlçelerin İl Sıralaması Grafikleri</h2>
        {ranking_charts_html}

        <h2>4. Tüm İlçelerin Karşılaştırmalı Başarı Oranları ve İl Sıralamaları</h2>
        <div class="legend-note">
            <b>Renk Göstergesi:</b> <span style="color: #1e8449; font-weight: bold;">Yeşil (%70 ve üzeri - Bakanlık Hedefi Üstü)</span> |
            <b>Siyah (%50 - %69,99)</b> |
            <span style="color: #c0392b; font-weight: bold;">Kırmızı (%50 altı - Kritik Uyarı)</span>
        </div>
        <table>
            <tr>
                <th rowspan="2" width="5%">Genel<br>Sıra</th>
                <th rowspan="2" class="left-align" width="13%">İlçe</th>
                <th colspan="3" width="22%">Mamografi</th>
                <th colspan="3" width="22%">Serviks</th>
                <th colspan="3" width="22%">Kolorektal</th>
                <th rowspan="2" width="8%">3 Tarama<br>Ort. (%)</th>
                <th rowspan="2" width="8%">%70 Geçilen<br>Tarama</th>
            </tr>
            <tr>
                <th width="7%">Oran</th>
                <th width="5%">Sıra</th>
                <th width="10%">Yapılan/Ger.</th>
                <th width="7%">Oran</th>
                <th width="5%">Sıra</th>
                <th width="10%">Yapılan/Ger.</th>
                <th width="7%">Oran</th>
                <th width="5%">Sıra</th>
                <th width="10%">Yapılan/Ger.</th>
            </tr>
            {tablo_satirlari_html}
        </table>
    </body>
    </html>
    """

    pdf_buffer = io.BytesIO()
    pisa.CreatePDF(io.BytesIO(html_content.encode('utf-8')), dest=pdf_buffer, encoding='utf-8')
    return pdf_buffer.getvalue()


# --- ARAYÜZ (SOL MENÜ & ÜST BAŞLIK) ---
st.title("📊 KAN-TAR AHB, ASM ve İlçe Bazlı Performans Analiz Sistemi")

asm_mapping, ilce_mapping, aktif_eslestirme_dosyasi = get_active_asm_mapping()

with st.sidebar:
    st.header("📁 1. Veri Yükleme")
    uploaded_files = st.file_uploader(
        "KAN-TAR Excel Dosyalarını Seçiniz (Çoklu seçim yapılabilir)", 
        type=["xlsx", "xls"], 
        accept_multiple_files=True
    )

    st.divider()
    st.header("🖼️ 2. Rapor Logosu (İsteğe Bağlı)")
    uploaded_logo = st.file_uploader(
        "KAN-TAR Logosu Yükle (PDF Sağ Üst Köşe)",
        type=["png", "jpg", "jpeg"],
        help="Proje klasöründe 'kantar_logo.png' dosyası varsa otomatik kullanılır; farklı bir logo kullanmak isterseniz buradan yükleyebilirsiniz."
    )
    kantar_logo_b64 = get_kantar_logo_base64(uploaded_logo)
    if kantar_logo_b64:
        st.caption("✅ KAN-TAR logosu PDF raporları için hazır.")
    else:
        st.caption("ℹ️ Logo bulunamadı (İsteğe bağlı olarak yukarıdan yükleyebilir veya proje klasörüne 'kantar_logo.png' ekleyebilirsiniz).")

    if aktif_eslestirme_dosyasi:
        st.divider()
        st.caption(f"🗂️ **Aktif ASM Eşleştirme Dosyası:** `{aktif_eslestirme_dosyasi}` ({len(asm_mapping)} AHB birimi)")

if uploaded_files:
    try:
        df_ham = load_data(uploaded_files, asm_mapping, ilce_mapping)
    except Exception as e:
        st.error(f"❌ Dosya okuma hatası: {e}")
        st.stop()
    
    # Sol Menüde Ay Filtresi
    with st.sidebar:
        st.divider()
        st.header("📅 3. Dönem (Ay) Filtresi")
        tum_aylar = sort_month_labels(df_ham['Dosya (Ay)'].unique().tolist())
        secilen_aylar = st.multiselect(
            "Hesaplamaya Dahil Edilecek Aylar:",
            options=tum_aylar,
            default=tum_aylar
        )
        
    if not secilen_aylar:
        st.warning("⚠️ Lütfen sol menüden analiz etmek için en az bir ay seçiniz!")
        st.stop()
        
    # Seçilen aylara göre veriyi filtrele ve birleştir
    df_filtrelenmis_ay = df_ham[df_ham['Dosya (Ay)'].isin(secilen_aylar)]
    
    agg_funcs = {
        'Birim ID': 'first',
        'İlçe': 'first',
        'ASM Adı': 'first',
        'Mamografi Gereken': 'sum',
        'Mamografi Yapılan': 'sum',
        'Serviks Gereken': 'sum',
        'Serviks Yapılan': 'sum',
        'Kolorektal Gereken': 'sum',
        'Kolorektal Yapılan': 'sum'
    }
    
    df = df_filtrelenmis_ay.groupby('Birim Adı').agg(agg_funcs).reset_index()

    # Oranları sıfıra bölünme ve NaN korumasıyla yeniden hesapla
    for t in ['Mamografi', 'Serviks', 'Kolorektal']:
        df[f'{t} Oranı'] = (
            (df[f'{t} Yapılan'] / df[f'{t} Gereken'] * 100)
            .replace([float('inf'), float('-inf')], 0)
            .fillna(0)
        )
    
    # Bilgi Çubuğu
    sirali_ay_isimleri = [
        str(a).replace('.xlsx', '').replace('.xls', '').replace('Birim Bazında', '').strip()
        for a in sort_month_labels(secilen_aylar)
    ]
    st.info(f"📅 **Aktif Analiz Dönemi:** {', '.join(sirali_ay_isimleri)} (Toplam {len(secilen_aylar)} ay birleştirilerek hesaplandı)")
    
    # --- SEKMELER ---
    tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
        "🏆 İl Geneli AHB Sıralamaları", 
        "🏢 ASM Bazlı Performans", 
        "📍 İlçe Bazlı Performans", 
        "🏙️ İlçe Karşılaştırma & Detay Analizi",
        "📈 Aylık Trend (Zaman İçindeki Değişim)",
        "🚨 Kritik Uyarı & İzlem Listesi"
    ])
    
    # ---------------------------------------------------------
    # TAB 1: İL GENELİ AHB SIRALAMALARI
    # ---------------------------------------------------------
    with tab1:
        st.subheader("İstanbul İl Geneli AHB Birimleri Başarı Sıralamaları")
        col1, col2, col3 = st.columns(3)
        taramalar = [
            ("Mamografi", "Mamografi Oranı", "Mamografi Gereken", "Mamografi Yapılan", col1),
            ("Serviks", "Serviks Oranı", "Serviks Gereken", "Serviks Yapılan", col2),
            ("Kolorektal", "Kolorektal Oranı", "Kolorektal Gereken", "Kolorektal Yapılan", col3)
        ]
        
        for isim, oran_col, gereken_col, yapilan_col, col in taramalar:
            with col:
                st.markdown(f"### {isim} Taraması")
                sirali_df = df[['Birim Adı', 'ASM Adı', 'İlçe', gereken_col, yapilan_col, oran_col]].sort_values(by=oran_col, ascending=False).reset_index(drop=True)
                sirali_df.index += 1
                sirali_df.index.name = 'İl Sırası'
                sirali_df = sirali_df.reset_index()
                
                gosterim_df = sirali_df.copy()
                gosterim_df[gereken_col] = gosterim_df[gereken_col].apply(safe_int)
                gosterim_df[yapilan_col] = gosterim_df[yapilan_col].apply(safe_int)
                gosterim_df[oran_col] = gosterim_df[oran_col].apply(lambda x: f"%{x:.2f}")
                
                st.dataframe(gosterim_df[['İl Sırası', 'Birim Adı', 'ASM Adı', 'İlçe', gereken_col, yapilan_col, oran_col]], use_container_width=True, height=450)
                
                c1, c2 = st.columns(2)
                with c1:
                    st.download_button(
                        label="📥 Excel İndir",
                        data=get_excel(gosterim_df),
                        file_name=f"Il_Geneli_{isim}_Siralamasi.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"ex1_{isim}"
                    )
                with c2:
                    st.download_button(
                        label="📄 PDF İndir",
                        data=get_pdf(gosterim_df, f"İstanbul İl Geneli {isim} Taraması AHB Sıralaması"),
                        file_name=f"Il_Geneli_{isim}_Siralamasi.pdf",
                        mime="application/pdf",
                        key=f"pdf1_{isim}"
                    )

    # ---------------------------------------------------------
    # TAB 2: ASM BAZLI PERFORMANS
    # ---------------------------------------------------------
    with tab2:
        st.subheader("Aile Sağlığı Merkezi (ASM) Bazlı Genel Performans")
        if not asm_mapping:
            st.warning("⚠️ Proje klasöründe 'ASM_AHB_Eslestirme.xlsx' dosyası bulunamadığı için ASM gruplandırması yapılamıyor. Lütfen eşleştirme dosyasını GitHub deponuza ekleyin.")
        else:
            asm_grup = df.groupby(['ASM Adı', 'İlçe'], as_index=False)[
                ['Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']
            ].sum()
            
            for t in ['Mamografi', 'Serviks', 'Kolorektal']:
                asm_grup[f'{t} Oranı'] = (
                    (asm_grup[f'{t} Yapılan'] / asm_grup[f'{t} Gereken'] * 100)
                    .replace([float('inf'), float('-inf')], 0)
                    .fillna(0)
                )
            
            col1, col2, col3 = st.columns(3)
            for isim, oran_col, gereken_col, yapilan_col, col in [
                ("Mamografi", "Mamografi Oranı", "Mamografi Gereken", "Mamografi Yapılan", col1),
                ("Serviks", "Serviks Oranı", "Serviks Gereken", "Serviks Yapılan", col2),
                ("Kolorektal", "Kolorektal Oranı", "Kolorektal Gereken", "Kolorektal Yapılan", col3)
            ]:
                with col:
                    st.markdown(f"### {isim} (ASM)")
                    sirali_asm = asm_grup[['ASM Adı', 'İlçe', gereken_col, yapilan_col, oran_col]].sort_values(by=oran_col, ascending=False).reset_index(drop=True)
                    sirali_asm.index += 1
                    sirali_asm.index.name = 'ASM Sırası'
                    sirali_asm = sirali_asm.reset_index()
                    
                    gosterim_asm = sirali_asm.copy()
                    gosterim_asm[gereken_col] = gosterim_asm[gereken_col].apply(safe_int)
                    gosterim_asm[yapilan_col] = gosterim_asm[yapilan_col].apply(safe_int)
                    gosterim_asm[oran_col] = gosterim_asm[oran_col].apply(lambda x: f"%{x:.2f}")
                    
                    st.dataframe(gosterim_asm, use_container_width=True, height=450)
                    
                    c1, c2 = st.columns(2)
                    with c1:
                        st.download_button(
                            label="📥 Excel İndir",
                            data=get_excel(gosterim_asm),
                            file_name=f"ASM_Bazli_{isim}_Siralamasi.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key=f"ex2_{isim}"
                        )
                    with c2:
                        st.download_button(
                            label="📄 PDF İndir",
                            data=get_pdf(gosterim_asm, f"ASM Bazlı {isim} Taraması Sıralaması"),
                            file_name=f"ASM_Bazli_{isim}_Siralamasi.pdf",
                            mime="application/pdf",
                            key=f"pdf2_{isim}"
                        )

    # ---------------------------------------------------------
    # TAB 3: İLÇE BAZLI PERFORMANS
    # ---------------------------------------------------------
    with tab3:
        st.subheader("İstanbul İlçeleri Genel Performans Sıralaması")
        df_ilceler = df[df['İlçe'] != "Diğer/Kurum Tabiplikleri"].copy()
        
        ilce_grup = df_ilceler.groupby('İlçe', as_index=False)[
            ['Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']
        ].sum()
        
        for t in ['Mamografi', 'Serviks', 'Kolorektal']:
            ilce_grup[f'{t} Oranı'] = (
                (ilce_grup[f'{t} Yapılan'] / ilce_grup[f'{t} Gereken'] * 100)
                .replace([float('inf'), float('-inf')], 0)
                .fillna(0)
            )
            
        col1, col2, col3 = st.columns(3)
        for isim, oran_col, gereken_col, yapilan_col, col in [
            ("Mamografi", "Mamografi Oranı", "Mamografi Gereken", "Mamografi Yapılan", col1),
            ("Serviks", "Serviks Oranı", "Serviks Gereken", "Serviks Yapılan", col2),
            ("Kolorektal", "Kolorektal Oranı", "Kolorektal Gereken", "Kolorektal Yapılan", col3)
        ]:
            with col:
                st.markdown(f"### {isim} (İlçe)")
                sirali_ilce = ilce_grup[['İlçe', gereken_col, yapilan_col, oran_col]].sort_values(by=oran_col, ascending=False).reset_index(drop=True)
                sirali_ilce.index += 1
                sirali_ilce.index.name = 'İlçe Sırası'
                sirali_ilce = sirali_ilce.reset_index()
                
                gosterim_ilce = sirali_ilce.copy()
                gosterim_ilce[gereken_col] = gosterim_ilce[gereken_col].apply(safe_int)
                gosterim_ilce[yapilan_col] = gosterim_ilce[yapilan_col].apply(safe_int)
                gosterim_ilce[oran_col] = gosterim_ilce[oran_col].apply(lambda x: f"%{x:.2f}")
                
                st.dataframe(gosterim_ilce, use_container_width=True, height=450)
                
                c1, c2 = st.columns(2)
                with c1:
                    st.download_button(
                        label="📥 Excel İndir",
                        data=get_excel(gosterim_ilce),
                        file_name=f"Ilce_Bazli_{isim}_Siralamasi.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"ex3_{isim}"
                    )
                with c2:
                    st.download_button(
                        label="📄 PDF İndir",
                        data=get_pdf(gosterim_ilce, f"İlçe Bazlı {isim} Taraması Sıralaması"),
                        file_name=f"Ilce_Bazli_{isim}_Siralamasi.pdf",
                        mime="application/pdf",
                        key=f"pdf3_{isim}"
                    )

    # ---------------------------------------------------------
    # TAB 4: İLÇE KARŞILAŞTIRMA & DETAY ANALİZİ
    # ---------------------------------------------------------
    with tab4:
        st.subheader("🏙️ İl Geneli Yönetici Özeti & İlçe Özelinde Performans Karşılaştırması")

        with st.container(border=True):
            st.markdown("### 🏛️ İstanbul İl Geneli KAN-TAR Yönetici Özeti Raporu (Tüm İlçeler)")
            col_il_info, col_il_btn = st.columns([2.2, 1.3])
            with col_il_info:
                st.markdown(
                    f"Seçili **{', '.join(sirali_ay_isimleri)}** dönemleri kapsamında İstanbul genelindeki tüm ilçelerin "
                    "**3 tarama türündeki (Mamografi, Serviks, Kolorektal) il geneli sayı ve oranlarını**, **son ayda en çok "
                    "yükselen ve düşen 5 ilçeyi** ve **tüm ilçelerin karşılaştırmalı il sıralamalarını** grafikler ve "
                    "tablolarla tek bir yönetici özeti PDF dosyası olarak indirebilirsiniz."
                )
            with col_il_btn:
                il_ozet_pdf = get_istanbul_yonetici_ozeti_pdf(
                    df,
                    secilen_aylar,
                    df_aylik=df_filtrelenmis_ay,
                    logo_b64=kantar_logo_b64
                )
                st.download_button(
                    label="📑 İstanbul İl Geneli Yönetici Özeti PDF İndir",
                    data=il_ozet_pdf,
                    file_name="Istanbul_Il_Geneli_KANTAR_Yonetici_Ozeti.pdf",
                    mime="application/pdf",
                    use_container_width=True,
                    type="primary"
                )

        st.divider()

        mevcut_ilceler = sorted([x for x in df['İlçe'].unique() if x != "Diğer/Kurum Tabiplikleri"])
        
        if mevcut_ilceler:
            col_secim, col_rapor = st.columns([2, 1.3])
            with col_secim:
                secilen_ilce = st.selectbox("Analiz Etmek İstediğiniz İlçeyi Seçiniz:", mevcut_ilceler)
            with col_rapor:
                st.markdown("<div style='margin-top: 28px;'></div>", unsafe_allow_html=True)
                ozet_pdf_bytes = get_ilce_yonetici_ozeti_pdf(df, secilen_ilce, secilen_aylar, logo_b64=kantar_logo_b64)
                st.download_button(
                    label=f"📑 {secilen_ilce} Yönetici Özeti PDF İndir",
                    data=ozet_pdf_bytes,
                    file_name=f"{secilen_ilce}_KANTAR_Yonetici_Ozeti.pdf",
                    mime="application/pdf",
                    use_container_width=True,
                    type="primary"
                )
            
            df_ilceler = df[df['İlçe'] != "Diğer/Kurum Tabiplikleri"].copy()
            ilce_grup = df_ilceler.groupby('İlçe', as_index=False)[
                ['Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']
            ].sum()
            toplam_ilce_sayisi = len(ilce_grup)
            
            for t in ['Mamografi', 'Serviks', 'Kolorektal']:
                ilce_grup[f'{t} Oran'] = (
                    (ilce_grup[f'{t} Yapılan'] / ilce_grup[f'{t} Gereken'] * 100)
                    .replace([float('inf'), float('-inf')], 0)
                    .fillna(0)
                )
                
            ilce_verisi = ilce_grup[ilce_grup['İlçe'] == secilen_ilce]
            
            st.markdown(f"### 📊 {secilen_ilce} İlçesi ile İstanbul Geneli Karşılaştırması")
            m1, m2, m3 = st.columns(3)
            
            for idx, (isim, col) in enumerate([("Mamografi", m1), ("Serviks", m2), ("Kolorektal", m3)]):
                il_ger = safe_int(df[f'{isim} Gereken'].sum())
                il_yap = safe_int(df[f'{isim} Yapılan'].sum())
                il_oran = (il_yap / il_ger * 100) if il_ger > 0 else 0
                
                ilce_oran = float(ilce_verisi[f'{isim} Oran'].values[0]) if not ilce_verisi.empty else 0.0
                
                sirali_ilce = ilce_grup.sort_values(by=[f'{isim} Oran', 'İlçe'], ascending=[False, True]).reset_index(drop=True)
                il_sira_list = sirali_ilce[sirali_ilce['İlçe'] == secilen_ilce].index.tolist()
                il_sira = f"{il_sira_list[0] + 1}. / {toplam_ilce_sayisi}" if il_sira_list else "-"
                
                fark = ilce_oran - il_oran
                
                with col:
                    with st.container(border=True):
                        st.markdown(f"#### {isim} Taraması")
                        st.metric(
                            label=f"{secilen_ilce} Başarı Oranı", 
                            value=f"%{ilce_oran:.2f}", 
                            delta=f"İl Ortalamasından %{fark:+.2f} {'yüksek' if fark>=0 else 'düşük'}"
                        )
                        st.write(f"🏛️ **İstanbul Geneli Ortalama:** `%{il_oran:.2f}`")
                        st.write(f"🏅 **İstanbul İl Sıralaması:** `{il_sira}`")
            
            st.divider()
            
            ilce_detay = df[df['İlçe'] == secilen_ilce].copy()
            
            for t in ['Mamografi', 'Serviks', 'Kolorektal']:
                ilce_detay = ilce_detay.sort_values(by=[f'{t} Oranı', 'Birim Adı'], ascending=[False, True]).reset_index(drop=True)
                ilce_detay[f'{t} İlçe Sıra'] = ilce_detay.index + 1

            st.markdown(f"### 📈 {secilen_ilce} İlçesi ASM Bazlı İlçe İçi Sıralama Grafikleri")
            g1, g2, g3 = st.columns(3)
            for isim, g_col in [("Mamografi", g1), ("Serviks", g2), ("Kolorektal", g3)]:
                with g_col:
                    asm_rank_df = build_ilce_asm_ranking_df(ilce_detay, isim)
                    asm_rank_df['Hedef Durumu'] = asm_rank_df['Oran (%)'].apply(
                        lambda x: 'Hedef Üstü (≥ %70)' if x >= 70 else ('Orta (%50 - %69,99)' if x >= 50 else 'Kritik (< %50)')
                    )
                    fig_asm = px.bar(
                        asm_rank_df.iloc[::-1],
                        x='Oran (%)',
                        y='Sıralı ASM Etiketi',
                        orientation='h',
                        color='Hedef Durumu',
                        color_discrete_map={
                            'Hedef Üstü (≥ %70)': '#2980b9',
                            'Orta (%50 - %69,99)': '#f39c12',
                            'Kritik (< %50)': '#c0392b'
                        },
                        text=asm_rank_df.iloc[::-1]['Oran (%)'].apply(lambda x: f"%{x:.2f}"),
                        title=f"{isim} ASM Sıralaması"
                    )
                    fig_asm.add_vline(x=70, line_dash="dash", line_color="#d63031", annotation_text="%70 Hedef")
                    fig_asm.update_traces(textposition='outside')
                    fig_asm.update_layout(
                        xaxis_range=[0, max(108, float(asm_rank_df['Oran (%)'].max()) + 16)],
                        yaxis_title="",
                        xaxis_title="Başarı Oranı (%)",
                        showlegend=False,
                        height=max(320, len(asm_rank_df) * 34),
                        margin=dict(l=10, r=25, t=40, b=20)
                    )
                    st.plotly_chart(fig_asm, use_container_width=True)
            
            st.divider()

            st.markdown(f"### 🏥 {secilen_ilce} İlçesi ASM Bazlı Özet Sıralama Tablosu")
            asm_ozet = ilce_detay.groupby('ASM Adı', as_index=False)[
                ['Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']
            ].sum()
            for t in ['Mamografi', 'Serviks', 'Kolorektal']:
                asm_ozet[f'{t} Oranı'] = (
                    (asm_ozet[f'{t} Yapılan'] / asm_ozet[f'{t} Gereken'] * 100)
                    .replace([float('inf'), float('-inf')], 0)
                    .fillna(0)
                )
                asm_ozet = asm_ozet.sort_values(by=[f'{t} Oranı', 'ASM Adı'], ascending=[False, True]).reset_index(drop=True)
                asm_ozet[f'{t} İlçe Sıra'] = asm_ozet.index + 1

            asm_ozet = asm_ozet.sort_values(by='ASM Adı', ascending=True).reset_index(drop=True)
            asm_gosterim = asm_ozet.copy()
            for t in ['Mamografi', 'Serviks', 'Kolorektal']:
                asm_gosterim[f'{t} Gereken'] = asm_gosterim[f'{t} Gereken'].apply(safe_int)
                asm_gosterim[f'{t} Yapılan'] = asm_gosterim[f'{t} Yapılan'].apply(safe_int)
                asm_gosterim[f'{t} Oranı'] = asm_gosterim[f'{t} Oranı'].apply(lambda x: f"%{x:.2f}")

            st.dataframe(asm_gosterim, use_container_width=True, height=320)

            st.markdown(f"### 📋 {secilen_ilce} İlçesindeki Tüm AHB Birimleri Detay Tablosu")
            
            gosterim_cols = [
                'ASM Adı', 'Birim Adı', 
                'Mamografi Gereken', 'Mamografi Yapılan', 'Mamografi Oranı', 'Mamografi İlçe Sıra',
                'Serviks Gereken', 'Serviks Yapılan', 'Serviks Oranı', 'Serviks İlçe Sıra',
                'Kolorektal Gereken', 'Kolorektal Yapılan', 'Kolorektal Oranı', 'Kolorektal İlçe Sıra'
            ]
            
            ilce_detay_gosterim = ilce_detay[gosterim_cols].sort_values(by=['ASM Adı', 'Birim Adı']).copy()
            
            for t in ['Mamografi', 'Serviks', 'Kolorektal']:
                ilce_detay_gosterim[f'{t} Gereken'] = ilce_detay_gosterim[f'{t} Gereken'].apply(safe_int)
                ilce_detay_gosterim[f'{t} Yapılan'] = ilce_detay_gosterim[f'{t} Yapılan'].apply(safe_int)
                ilce_detay_gosterim[f'{t} Oranı'] = ilce_detay_gosterim[f'{t} Oranı'].apply(lambda x: f"%{x:.2f}")
                
            st.dataframe(ilce_detay_gosterim, use_container_width=True, height=450)
            
            c1, c2 = st.columns(2)
            with c1:
                st.download_button(
                    label=f"📥 {secilen_ilce} Excel İndir",
                    data=get_excel(ilce_detay_gosterim),
                    file_name=f"{secilen_ilce}_Ilcesi_Detayli_Rapor.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="ex_ilce_detay"
                )
            with c2:
                st.download_button(
                    label=f"📄 {secilen_ilce} PDF İndir",
                    data=get_pdf(ilce_detay_gosterim, f"{secilen_ilce} İlçesi Kanser Tarama Detaylı Performans Raporu"),
                    file_name=f"{secilen_ilce}_Ilcesi_Detayli_Rapor.pdf",
                    mime="application/pdf",
                    key="pdf_ilce_detay"
                )

    # ---------------------------------------------------------
    # TAB 5: AYLIK TREND ANALİZİ (ZAMAN İÇİNDEKİ DEĞİŞİM)
    # ---------------------------------------------------------
    with tab5:
        st.subheader("📈 Aylık Performans Trend Analizi")
        
        if len(secilen_aylar) < 2:
            st.warning("⚠️ Aylık trend (zaman içindeki değişim) grafiğini görebilmek için en az 2 farklı ay dosyası yüklemeli ve sol menüden seçmelisiniz.")
        else:
            seviye = st.radio(
                "Trend Analizi Seviyesi Seçiniz:", 
                ["İstanbul İl Geneli", "İlçe Bazında", "ASM Bazında", "AHB Birimi Bazında", "İlçeler Karşılaştırmalı Aylık Matris"], 
                horizontal=True
            )
            
            if seviye == "İlçeler Karşılaştırmalı Aylık Matris":
                st.markdown("#### 🏙️ İstanbul İlçeleri Karşılaştırmalı Aylık Tarama Başarı Matrisi")
                matris_tarama = st.selectbox(
                    "Karşılaştırmak İstediğiniz Tarama Türünü Seçiniz:",
                    ["Mamografi", "Serviks", "Kolorektal"],
                    key="matris_tarama_secimi"
                )

                matris_base_df = df_filtrelenmis_ay[
                    df_filtrelenmis_ay['İlçe'] != "Diğer/Kurum Tabiplikleri"
                ].copy()

                sirali_dosyalar_matris = sort_month_labels(matris_base_df['Dosya (Ay)'].unique().tolist())

                temiz_ay_etiketleri = {}
                gorulen_etiketler = set()
                for fn in sirali_dosyalar_matris:
                    lbl = str(fn).replace('.xlsx', '').replace('.xls', '').replace('Birim Bazında', '').strip()
                    if lbl in gorulen_etiketler:
                        lbl = str(fn).strip()
                    gorulen_etiketler.add(lbl)
                    temiz_ay_etiketleri[fn] = lbl

                matris_base_df['Ay_Etiket'] = matris_base_df['Dosya (Ay)'].map(temiz_ay_etiketleri)
                mevcut_ay_sutunlari = [temiz_ay_etiketleri[fn] for fn in sirali_dosyalar_matris]

                g_col = f"{matris_tarama} Gereken"
                y_col = f"{matris_tarama} Yapılan"

                mat_grp = matris_base_df.groupby(['İlçe', 'Ay_Etiket'], as_index=False)[[g_col, y_col]].sum()
                mat_grp['Hedef_Oran'] = (mat_grp[y_col] / mat_grp[g_col] * 100).where(mat_grp[g_col] > 0)

                mat_pivot = mat_grp.pivot(index='İlçe', columns='Ay_Etiket', values='Hedef_Oran')
                mevcut_ay_sutunlari = [c for c in mevcut_ay_sutunlari if c in mat_pivot.columns]
                mat_pivot = mat_pivot[mevcut_ay_sutunlari].reset_index()

                prev_col = mevcut_ay_sutunlari[-2]
                last_col = mevcut_ay_sutunlari[-1]
                fark_col = "Son 2 Ay Farkı (Puan)"
                mat_pivot[fark_col] = mat_pivot[last_col] - mat_pivot[prev_col]

                mat_pivot = mat_pivot.sort_values(by=last_col, ascending=False, na_position='last').reset_index(drop=True)
                mat_pivot.insert(0, 'Son Ay İl Sırası', mat_pivot.index + 1)

                karsilastirilabilir = mat_pivot[mat_pivot[fark_col].notna()].copy()
                yukselenler = karsilastirilabilir[karsilastirilabilir[fark_col] > 0].sort_values(by=fark_col, ascending=False).head(5)
                dusenler = karsilastirilabilir[karsilastirilabilir[fark_col] < 0].sort_values(by=fark_col, ascending=True).head(5)

                st.markdown(f"##### 🚀 Ayın Yükselenleri / Düşenleri ({prev_col} → {last_col})")
                col_yuksel, col_dus = st.columns(2)
                with col_yuksel:
                    with st.container(border=True):
                        st.markdown("**📈 En Çok Yükselen İlk 5 İlçe**")
                        if yukselenler.empty:
                            st.info("Son ayda puan artışı gösteren ilçe bulunmamaktadır.")
                        else:
                            for idx_y, (_, r_y) in enumerate(yukselenler.iterrows(), start=1):
                                st.write(
                                    f"**{idx_y}. {r_y['İlçe']}:** "
                                    f"`%{r_y[prev_col]:.2f}` → `%{r_y[last_col]:.2f}` "
                                    f"(**:green[+{r_y[fark_col]:.2f} puan]**)"
                                )
                with col_dus:
                    with st.container(border=True):
                        st.markdown("**📉 En Çok Düşen İlk 5 İlçe**")
                        if dusenler.empty:
                            st.info("Son ayda puan düşüşü yaşayan ilçe bulunmamaktadır.")
                        else:
                            for idx_d, (_, r_d) in enumerate(dusenler.iterrows(), start=1):
                                st.write(
                                    f"**{idx_d}. {r_d['İlçe']}:** "
                                    f"`%{r_d[prev_col]:.2f}` → `%{r_d[last_col]:.2f}` "
                                    f"(**:red[{r_d[fark_col]:.2f} puan]**)"
                                )

                st.markdown(f"##### 📊 Tüm İlçeler Aylık {matris_tarama} Başarı Matrisi (%)")
                st.caption("Renk Kodu: 🟢 Yeşil (≥ %70 Bakanlık Hedefi Üstü) | 🟡 Sarı (%50 - %69,99) | 🔴 Kırmızı (< %50 Kritik Uyarı) | ⚪ Gri (Veri Yok)")

                def style_matris_hucre(val):
                    if pd.isna(val):
                        return 'background-color: #f4f6f7; color: #95a5a6;'
                    if val >= 70.0:
                        return 'background-color: #d4efdf; color: #145a32; font-weight: bold;'
                    if val >= 50.0:
                        return 'background-color: #fcf3cf; color: #7d6608;'
                    return 'background-color: #fadbd8; color: #78281f; font-weight: bold;'

                def style_fark_hucre(val):
                    if pd.isna(val):
                        return 'background-color: #f4f6f7; color: #95a5a6;'
                    if val > 0:
                        return 'color: #1e8449; font-weight: bold;'
                    if val < 0:
                        return 'color: #c0392b; font-weight: bold;'
                    return 'color: #555555;'

                format_dict = {ay_c: (lambda x: "-" if pd.isna(x) else f"%{x:.2f}") for ay_c in mevcut_ay_sutunlari}
                format_dict[fark_col] = lambda x: "-" if pd.isna(x) else f"{x:+.2f}"

                styled_matris = (
                    mat_pivot.style
                    .applymap(style_matris_hucre, subset=mevcut_ay_sutunlari)
                    .applymap(style_fark_hucre, subset=[fark_col])
                    .format(format_dict)
                )

                st.dataframe(styled_matris, use_container_width=True, height=620)

                export_matris_df = mat_pivot.copy()
                for ay_c in mevcut_ay_sutunlari:
                    export_matris_df[ay_c] = export_matris_df[ay_c].apply(lambda x: "-" if pd.isna(x) else f"%{x:.2f}")
                export_matris_df[fark_col] = export_matris_df[fark_col].apply(lambda x: "-" if pd.isna(x) else f"{x:+.2f}")

                c_mat1, c_mat2 = st.columns(2)
                with c_mat1:
                    st.download_button(
                        label=f"📥 {matris_tarama} İlçe Matrisi Excel İndir",
                        data=get_excel(export_matris_df),
                        file_name=f"Ilceler_Aylik_{matris_tarama}_Matrisi.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"ex_matris_{matris_tarama}"
                    )
                with c_mat2:
                    st.download_button(
                        label=f"📄 {matris_tarama} İlçe Matrisi PDF İndir",
                        data=get_pdf(export_matris_df, f"İstanbul İlçeleri Aylık {matris_tarama} Başarı Matrisi"),
                        file_name=f"Ilceler_Aylik_{matris_tarama}_Matrisi.pdf",
                        mime="application/pdf",
                        key=f"pdf_matris_{matris_tarama}"
                    )

            else:
                trend_df = df_filtrelenmis_ay.copy()
                baslik_ek = "İstanbul İl Geneli"
                
                if seviye == "İlçe Bazında":
                    secilen_t_ilce = st.selectbox("İlçe Seçiniz:", sorted([x for x in trend_df['İlçe'].unique() if x != "Diğer/Kurum Tabiplikleri"]), key="t_ilce")
                    trend_df = trend_df[trend_df['İlçe'] == secilen_t_ilce]
                    baslik_ek = f"{secilen_t_ilce} İlçesi"
                elif seviye == "ASM Bazında":
                    secilen_t_asm = st.selectbox("ASM Seçiniz:", sorted(trend_df['ASM Adı'].unique()), key="t_asm")
                    trend_df = trend_df[trend_df['ASM Adı'] == secilen_t_asm]
                    baslik_ek = f"{secilen_t_asm}"
                elif seviye == "AHB Birimi Bazında":
                    secilen_t_ahb = st.selectbox("AHB Birimi Seçiniz:", sorted(trend_df['Birim Adı'].unique()), key="t_ahb")
                    trend_df = trend_df[trend_df['Birim Adı'] == secilen_t_ahb]
                    baslik_ek = f"{secilen_t_ahb}"
                    
                aylik_ozet = trend_df.groupby('Dosya (Ay)', as_index=False)[
                    ['Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']
                ].sum()
                
                for t in ['Mamografi', 'Serviks', 'Kolorektal']:
                    aylik_ozet[f'{t} Oranı (%)'] = (
                        (aylik_ozet[f'{t} Yapılan'] / aylik_ozet[f'{t} Gereken'] * 100)
                        .replace([float('inf'), float('-inf')], 0)
                        .fillna(0)
                    )
                    
                ay_sira_haritasi = build_month_order_map(aylik_ozet['Dosya (Ay)'].tolist())
                aylik_ozet['_ay_sira'] = aylik_ozet['Dosya (Ay)'].map(ay_sira_haritasi)
                aylik_ozet = aylik_ozet.sort_values(by='_ay_sira').drop(columns=['_ay_sira']).reset_index(drop=True)
                aylik_ozet['Ay Etiketi'] = aylik_ozet['Dosya (Ay)'].str.replace('.xlsx', '', regex=False).str.replace('.xls', '', regex=False).str.replace('Birim Bazında', '', regex=False).str.strip()
                
                grafik_veri = aylik_ozet.melt(
                    id_vars=['Ay Etiketi'], 
                    value_vars=['Mamografi Oranı (%)', 'Serviks Oranı (%)', 'Kolorektal Oranı (%)'],
                    var_name='Tarama Türü', 
                    value_name='Başarı Oranı (%)'
                )
                
                fig = px.line(
                    grafik_veri, 
                    x='Ay Etiketi', 
                    y='Başarı Oranı (%)', 
                    color='Tarama Türü', 
                    markers=True,
                    title=f"{baslik_ek} - Aylara Göre Tarama Başarı Oranı Değişimi",
                    text=grafik_veri['Başarı Oranı (%)'].apply(lambda x: f"%{x:.1f}")
                )
                fig.update_traces(textposition="top center", line=dict(width=3), marker=dict(size=9))
                fig.update_layout(yaxis_range=[0, max(105, grafik_veri['Başarı Oranı (%)'].max() + 10)], xaxis_title="Dönem (Ay)")
                st.plotly_chart(fig, use_container_width=True)
                
                st.markdown("#### Aylık Detaylı Sayısal Tablo")
                aylik_gosterim = aylik_ozet[['Ay Etiketi', 'Mamografi Gereken', 'Mamografi Yapılan', 'Mamografi Oranı (%)', 'Serviks Gereken', 'Serviks Yapılan', 'Serviks Oranı (%)', 'Kolorektal Gereken', 'Kolorektal Yapılan', 'Kolorektal Oranı (%)']].copy()
                for t in ['Mamografi', 'Serviks', 'Kolorektal']:
                    aylik_gosterim[f'{t} Gereken'] = aylik_gosterim[f'{t} Gereken'].apply(safe_int)
                    aylik_gosterim[f'{t} Yapılan'] = aylik_gosterim[f'{t} Yapılan'].apply(safe_int)
                    aylik_gosterim[f'{t} Oranı (%)'] = aylik_gosterim[f'{t} Oranı (%)'].apply(lambda x: f"%{x:.2f}")
                st.dataframe(aylik_gosterim, use_container_width=True)

    # ---------------------------------------------------------
    # TAB 6: KRİTİK UYARI VE İZLEM LİSTESİ
    # ---------------------------------------------------------
    with tab6:
        st.subheader("🚨 Performans İzlem & Kritik Uyarı Sistemi")
        
        col_ayar1, col_ayar2, col_ayar3 = st.columns([1.2, 1.2, 1])
        with col_ayar1:
            kritik_seviye = st.radio(
                "İzlem Birimi Düzeyi:",
                ["AHB Birimi Bazında", "ASM Bazında", "İlçe Bazında"],
                horizontal=True,
                key="kritik_seviye_secimi"
            )
        with col_ayar2:
            kritik_tarama = st.selectbox("İzlemek İstediğiniz Tarama Türünü Seçiniz:", ["Mamografi", "Serviks", "Kolorektal"])
        with col_ayar3:
            esik_deger = st.slider("Alt Sınır Eşik Değeri (%):", min_value=10, max_value=100, value=50, step=5)
            
        oran_sutunu = f"{kritik_tarama} Oranı"
        gereken_sutunu = f"{kritik_tarama} Gereken"
        yapilan_sutunu = f"{kritik_tarama} Yapılan"

        if kritik_seviye == "AHB Birimi Bazında":
            analiz_df = df.copy()
            birim_etiketi = "AHB Birimi"
            sira_kolonu = "İl Sırası"
            analiz_df = analiz_df.sort_values(by=[oran_sutunu, 'Birim Adı'], ascending=[False, True]).reset_index(drop=True)
            analiz_df[sira_kolonu] = analiz_df.index + 1

            kritik_df = analiz_df[analiz_df[oran_sutunu] < esik_deger].copy()
            kritik_df['Eksik Kalan Tarama'] = (kritik_df[gereken_sutunu] - kritik_df[yapilan_sutunu]).clip(lower=0)
            kritik_df = kritik_df.sort_values(by=[oran_sutunu, 'Birim Adı'], ascending=[True, True]).reset_index(drop=True)
            gosterilecek_kolonlar = [sira_kolonu, 'Birim Adı', 'ASM Adı', 'İlçe', gereken_sutunu, yapilan_sutunu, 'Eksik Kalan Tarama', oran_sutunu]

        elif kritik_seviye == "ASM Bazında":
            analiz_df = df.groupby(['ASM Adı', 'İlçe'], as_index=False)[
                ['Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']
            ].sum()
            analiz_df[oran_sutunu] = (
                (analiz_df[yapilan_sutunu] / analiz_df[gereken_sutunu] * 100)
                .replace([float('inf'), float('-inf')], 0)
                .fillna(0)
            )
            birim_etiketi = "ASM"
            sira_kolonu = "ASM İl Sırası"
            analiz_df = analiz_df.sort_values(by=[oran_sutunu, 'ASM Adı'], ascending=[False, True]).reset_index(drop=True)
            analiz_df[sira_kolonu] = analiz_df.index + 1

            kritik_df = analiz_df[analiz_df[oran_sutunu] < esik_deger].copy()
            kritik_df['Eksik Kalan Tarama'] = (kritik_df[gereken_sutunu] - kritik_df[yapilan_sutunu]).clip(lower=0)
            kritik_df = kritik_df.sort_values(by=[oran_sutunu, 'ASM Adı'], ascending=[True, True]).reset_index(drop=True)
            gosterilecek_kolonlar = [sira_kolonu, 'ASM Adı', 'İlçe', gereken_sutunu, yapilan_sutunu, 'Eksik Kalan Tarama', oran_sutunu]

        else:  # İlçe Bazında
            analiz_df = df[df['İlçe'] != "Diğer/Kurum Tabiplikleri"].groupby('İlçe', as_index=False)[
                ['Mamografi Gereken', 'Mamografi Yapılan', 'Serviks Gereken', 'Serviks Yapılan', 'Kolorektal Gereken', 'Kolorektal Yapılan']
            ].sum()
            analiz_df[oran_sutunu] = (
                (analiz_df[yapilan_sutunu] / analiz_df[gereken_sutunu] * 100)
                .replace([float('inf'), float('-inf')], 0)
                .fillna(0)
            )
            birim_etiketi = "İlçe"
            sira_kolonu = "İlçe İl Sırası"
            analiz_df = analiz_df.sort_values(by=[oran_sutunu, 'İlçe'], ascending=[False, True]).reset_index(drop=True)
            analiz_df[sira_kolonu] = analiz_df.index + 1

            kritik_df = analiz_df[analiz_df[oran_sutunu] < esik_deger].copy()
            kritik_df['Eksik Kalan Tarama'] = (kritik_df[gereken_sutunu] - kritik_df[yapilan_sutunu]).clip(lower=0)
            kritik_df = kritik_df.sort_values(by=[oran_sutunu, 'İlçe'], ascending=[True, True]).reset_index(drop=True)
            gosterilecek_kolonlar = [sira_kolonu, 'İlçe', gereken_sutunu, yapilan_sutunu, 'Eksik Kalan Tarama', oran_sutunu]
        
        st.error(
            f"⚠️ **{kritik_tarama}** taramasında **%{esik_deger}** başarı oranının altında kalan "
            f"toplam **{len(kritik_df)} {birim_etiketi}** tespit edilmiştir."
        )
        
        if not kritik_df.empty:
            kritik_gosterim = kritik_df[gosterilecek_kolonlar].copy()
            kritik_gosterim[gereken_sutunu] = kritik_gosterim[gereken_sutunu].apply(safe_int)
            kritik_gosterim[yapilan_sutunu] = kritik_gosterim[yapilan_sutunu].apply(safe_int)
            kritik_gosterim['Eksik Kalan Tarama'] = kritik_gosterim['Eksik Kalan Tarama'].apply(safe_int)
            kritik_gosterim[oran_sutunu] = kritik_gosterim[oran_sutunu].apply(lambda x: f"%{x:.2f}")
            
            st.dataframe(kritik_gosterim, use_container_width=True, height=450)
            
            seviye_dosya_etiketi = (
                "AHB" if kritik_seviye == "AHB Birimi Bazında"
                else ("ASM" if kritik_seviye == "ASM Bazında" else "Ilce")
            )
            c1, c2 = st.columns(2)
            with c1:
                st.download_button(
                    label=f"📥 {birim_etiketi} İzlem Listesini Excel İndir",
                    data=get_excel(kritik_gosterim),
                    file_name=f"Kritik_Izlem_{seviye_dosya_etiketi}_{kritik_tarama}_Yuzde{esik_deger}Alti.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"ex_kritik_{seviye_dosya_etiketi}"
                )
            with c2:
                st.download_button(
                    label=f"📄 {birim_etiketi} İzlem Listesini PDF İndir",
                    data=get_pdf(kritik_gosterim, f"{kritik_tarama} Taraması %{esik_deger} Altı {birim_etiketi} İzlem Listesi"),
                    file_name=f"Kritik_Izlem_{seviye_dosya_etiketi}_{kritik_tarama}_Yuzde{esik_deger}Alti.pdf",
                    mime="application/pdf",
                    key=f"pdf_kritik_{seviye_dosya_etiketi}"
                )
            
            if kritik_seviye != "İlçe Bazında":
                st.markdown(f"#### İlçe Bazında Eşik Altı ({birim_etiketi}) Yoğunluğu")
                ilce_yogunluk = kritik_df[kritik_df['İlçe'] != "Diğer/Kurum Tabiplikleri"]['İlçe'].value_counts().reset_index()
                ilce_yogunluk.columns = ['İlçe', f'%{esik_deger} Altındaki {birim_etiketi} Sayısı']
                
                col_yog1, col_yog2 = st.columns([1.2, 2])
                with col_yog1:
                    st.dataframe(
                        style_gradient_safe(ilce_yogunluk.style, f'%{esik_deger} Altındaki {birim_etiketi} Sayısı', cmap_type="Reds"),
                        use_container_width=True
                    )
                with col_yog2:
                    if not ilce_yogunluk.empty:
                        fig_yog = px.bar(
                            ilce_yogunluk.head(15).iloc[::-1],
                            x=f'%{esik_deger} Altındaki {birim_etiketi} Sayısı',
                            y='İlçe',
                            orientation='h',
                            text=f'%{esik_deger} Altındaki {birim_etiketi} Sayısı',
                            color=f'%{esik_deger} Altındaki {birim_etiketi} Sayısı',
                            color_continuous_scale='Reds',
                            title=f"En Fazla Eşik Altı {birim_etiketi} Bulunan İlk 15 İlçe"
                        )
                        fig_yog.update_traces(textposition='outside')
                        fig_yog.update_layout(coloraxis_showscale=False, yaxis_title="", height=max(320, min(15, len(ilce_yogunluk)) * 28))
                        st.plotly_chart(fig_yog, use_container_width=True)

else:
    st.info("👈 Analize başlamak için lütfen sol menüden bir veya birden fazla KAN-TAR Excel dosyası yükleyin.")
