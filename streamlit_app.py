import calendar
import random
import re
import string
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from PIL import Image, ImageDraw, ImageFont, ImageOps
from pylibdmtx.pylibdmtx import encode as dm_encode

try:
    import arabic_reshaper
    from bidi.algorithm import get_display
except Exception:
    arabic_reshaper = None
    get_display = None


APP_DIR = Path(__file__).resolve().parent
DATA_PATH = APP_DIR / "data" / "master_FINAL_READY.xlsx"
FNC1_CHAR = "\xE8"
GS_CHAR = "\x1D"
LABEL_DPI = 300
LABEL_SIZES = {
    "60 x 40 mm": (60, 40),
    "40 x 22 mm": (40, 22),
    "38 x 28 mm": (38, 28),
    "7.8 x 3.4 cm": (78, 34),
}

GS1_PATTERN_LABELS = {
    "17_10_gs_21": "(01)(17)(10)<GS>(21) - Auto",
    "21_gs_17_10": "(01)(21)<GS>(17)(10)",
    "21_17_10": "(01)(21)(17)(10)",
    "17_10_21": "(01)(17)(10)(21)",
}

CODE128_PATTERNS = [
    "212222", "222122", "222221", "121223", "121322", "131222", "122213", "122312", "132212", "221213",
    "221312", "231212", "112232", "122132", "122231", "113222", "123122", "123221", "223211", "221132",
    "221231", "213212", "223112", "312131", "311222", "321122", "321221", "312212", "322112", "322211",
    "212123", "212321", "232121", "111323", "131123", "131321", "112313", "132113", "132311", "211313",
    "231113", "231311", "112133", "112331", "132131", "113123", "113321", "133121", "313121", "211331",
    "231131", "213113", "213311", "213131", "311123", "311321", "331121", "312113", "312311", "332111",
    "314111", "221411", "431111", "111224", "111422", "121124", "121421", "141122", "141221", "112214",
    "112412", "122114", "122411", "142112", "142211", "241211", "221114", "413111", "241112", "134111",
    "111242", "121142", "121241", "114212", "124112", "124211", "411212", "421112", "421211", "212141",
    "214121", "412121", "111143", "111341", "131141", "114113", "114311", "411113", "411311", "113141",
    "114131", "311141", "411131", "211412", "211214", "211232", "2331112",
]


def clean_code(value):
    if value is None:
        return ""
    text = str(value).strip()
    if text.lower() in ("nan", "none"):
        return ""
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]
    return re.sub(r"\s+", "", text)


def digits_only(value):
    return re.sub(r"\D", "", clean_code(value))


def medicine_gtin(value):
    digits = digits_only(value)
    if len(digits) == 13:
        return "0" + digits
    if len(digits) == 14:
        return digits
    if digits and len(digits) < 14:
        return digits.zfill(14)
    return clean_code(value)


def valid_expiry(value):
    text = clean_code(value)
    return bool(re.fullmatch(r"\d{6}", text))


def make_serial(length=12):
    alphabet = string.ascii_uppercase + string.digits
    return "".join(random.choice(alphabet) for _ in range(length))


def default_template():
    return [
        {"type": "field", "ai": "01", "name": "gtin"},
        {"type": "field", "ai": "17", "name": "expiry"},
        {"type": "field", "ai": "10", "name": "batch"},
        {"type": "gs"},
        {"type": "field", "ai": "21", "name": "serial"},
    ]


def normalize_sample(sample):
    text = str(sample or "").replace("<GS>", GS_CHAR).replace("\\x1d", GS_CHAR)
    text = re.sub(r"[ \t\r\n]+", "", text)
    if text.startswith("]d2"):
        text = text[3:]
    if text.startswith(FNC1_CHAR):
        text = text[1:]
    return text


def find_next_ai_position(content, current_ai):
    fixed_candidates = []
    for match in re.finditer(r"17\d{6}", content):
        if match.start() > 0:
            fixed_candidates.append(match.start())
    if fixed_candidates:
        return min(fixed_candidates)

    if current_ai == "21":
        return -1

    candidates = []
    for ai in ("10", "21"):
        if ai == current_ai:
            continue
        pos = content.find(ai, 1)
        if pos > 0:
            candidates.append(pos)
    return min(candidates) if candidates else -1


def parse_gs1_sample(sample):
    text = normalize_sample(sample)
    if not text.startswith("01") or len(text) < 18:
        return None

    values = {"gtin": text[2:16]}
    template = [{"type": "field", "ai": "01", "name": "gtin"}]
    rest = text[16:]

    while rest:
        if rest.startswith(GS_CHAR):
            template.append({"type": "gs"})
            rest = rest[1:]
            continue

        ai = rest[:2]
        if ai == "17":
            value = rest[2:8]
            if not re.fullmatch(r"\d{6}", value):
                return None
            values["expiry"] = value
            template.append({"type": "field", "ai": "17", "name": "expiry"})
            rest = rest[8:]
            continue

        if ai in ("10", "21"):
            name = "batch" if ai == "10" else "serial"
            content = rest[2:]
            gs_pos = content.find(GS_CHAR)
            if gs_pos >= 0:
                value = content[:gs_pos]
                rest = content[gs_pos:]
            else:
                next_pos = find_next_ai_position(content, ai)
                if next_pos >= 0:
                    value = content[:next_pos]
                    rest = content[next_pos:]
                else:
                    value = content
                    rest = ""
            if not value:
                return None
            values[name] = value
            template.append({"type": "field", "ai": ai, "name": name})
            continue

        return None

    if not {"gtin", "expiry", "batch", "serial"}.issubset(values):
        return None
    return {"template": template, "values": values}


def template_label(template):
    parts = []
    for token in template:
        if token["type"] == "gs":
            parts.append("<GS>")
        else:
            parts.append(f"({token['ai']})")
    return "".join(parts)


def make_serial_like(sample_serial):
    sample_serial = clean_code(sample_serial)
    if not sample_serial:
        return make_serial()
    out = []
    for ch in sample_serial:
        if ch.isdigit():
            out.append(random.choice(string.digits))
        elif "A" <= ch <= "Z":
            out.append(random.choice(string.ascii_uppercase))
        elif "a" <= ch <= "z":
            out.append(random.choice(string.ascii_lowercase))
        else:
            out.append(ch)
    return "".join(out)


def serial_style_label(sample_serial):
    sample_serial = clean_code(sample_serial)
    if not sample_serial:
        return "default alphanumeric length 12"
    if sample_serial.isdigit():
        return f"numeric length {len(sample_serial)}"
    if sample_serial.isalpha():
        return f"letters length {len(sample_serial)}"
    if re.fullmatch(r"[A-Z0-9]+", sample_serial):
        return f"uppercase alphanumeric length {len(sample_serial)}"
    return f"custom shape length {len(sample_serial)}"


def build_raw_from_template(gtin, expiry, batch, serial, template):
    values = {
        "gtin": gtin,
        "expiry": expiry,
        "batch": batch,
        "serial": serial,
    }
    out = []
    for token in template:
        if token["type"] == "gs":
            out.append(GS_CHAR)
        else:
            out.append(token["ai"] + values[token["name"]])
    return "".join(out)


def human_from_template(gtin, expiry, batch, serial, template):
    values = {
        "gtin": gtin,
        "expiry": expiry,
        "batch": batch,
        "serial": serial,
    }
    out = []
    for token in template:
        if token["type"] == "gs":
            out.append("<GS>")
        else:
            out.append(f"({token['ai']}){values[token['name']]}")
    return "".join(out)


def detect_gs1_pattern(sample):
    text = str(sample or "").replace("<GS>", GS_CHAR).replace("\\x1d", GS_CHAR)
    text = re.sub(r"[ \t\r\n]+", "", text)
    if text.startswith("]d2"):
        text = text[3:]
    if text.startswith(FNC1_CHAR):
        text = text[1:]
    if not text.startswith("01") or len(text) < 18:
        return None

    rest = text[16:]
    if rest.startswith("17") and len(rest) >= 10:
        after_17 = rest[8:]
        if after_17.startswith("10"):
            after_10 = after_17[2:]
            if GS_CHAR in after_10 and after_10.split(GS_CHAR, 1)[1].startswith("21"):
                return "17_10_gs_21"
            if "21" in after_10:
                return "17_10_21"
            return "17_10_gs_21"

    if rest.startswith("21"):
        if GS_CHAR in rest:
            after_gs = rest.split(GS_CHAR, 1)[1]
            if after_gs.startswith("17") and len(after_gs) >= 10 and after_gs[8:].startswith("10"):
                return "21_gs_17_10"
        if re.search(r"17\d{6}10", rest):
            return "21_17_10"

    return None


def gs1_body(gtin, expiry, batch, serial, pattern):
    if pattern == "21_gs_17_10":
        return f"01{gtin}21{serial}{GS_CHAR}17{expiry}10{batch}"
    if pattern == "21_17_10":
        return f"01{gtin}21{serial}17{expiry}10{batch}"
    if pattern == "17_10_21":
        return f"01{gtin}17{expiry}10{batch}21{serial}"
    return f"01{gtin}17{expiry}10{batch}{GS_CHAR}21{serial}"


def human_text(gtin, expiry, batch, serial, pattern):
    if pattern == "21_gs_17_10":
        return f"(01){gtin}(21){serial}<GS>(17){expiry}(10){batch}"
    if pattern == "21_17_10":
        return f"(01){gtin}(21){serial}(17){expiry}(10){batch}"
    if pattern == "17_10_21":
        return f"(01){gtin}(17){expiry}(10){batch}(21){serial}"
    return f"(01){gtin}(17){expiry}(10){batch}<GS>(21){serial}"


def make_datamatrix_image(data, size=340, quiet_zone=18):
    encoded = dm_encode((FNC1_CHAR + data).encode("latin-1", errors="replace"))
    img = Image.frombytes("RGB", (encoded.width, encoded.height), encoded.pixels).convert("RGB")
    img = ImageOps.expand(img, border=quiet_zone, fill="white")
    return img.resize((size, size), Image.Resampling.NEAREST)


def make_code128_image(data, display_width=620, quiet_zone=24):
    text = clean_code(data)
    if not text:
        raise ValueError("لا توجد قيمة باركود.")
    if any(ord(ch) < 32 or ord(ch) > 126 for ch in text):
        raise ValueError("Code128 يقبل الحروف والأرقام والرموز الإنجليزية القابلة للطباعة فقط.")

    codes = [104] + [ord(ch) - 32 for ch in text]
    checksum = codes[0]
    for i, code in enumerate(codes[1:], start=1):
        checksum += code * i
    codes += [checksum % 103, 106]

    modules = []
    for code in codes:
        modules.extend(int(n) for n in CODE128_PATTERNS[code])

    module_count = sum(modules)
    scale = max(1, int((display_width - 2 * quiet_zone) / module_count))
    bar_height = 150
    label_height = 34
    width = module_count * scale + 2 * quiet_zone
    height = bar_height + label_height + 2 * quiet_zone
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    x = quiet_zone
    black = True
    y0 = quiet_zone
    y1 = y0 + bar_height
    for module_width in modules:
        w = module_width * scale
        if black:
            draw.rectangle([x, y0, x + w - 1, y1], fill="black")
        x += w
        black = not black
    draw.text((quiet_zone, y1 + 8), text, fill="black")
    return img


def load_font(size, bold=False):
    candidates = [
        r"C:\Windows\Fonts\arialbd.ttf" if bold else r"C:\Windows\Fonts\arial.ttf",
        r"C:\Windows\Fonts\seguisb.ttf" if bold else r"C:\Windows\Fonts\segoeui.ttf",
        r"C:\Windows\Fonts\tahomabd.ttf" if bold else r"C:\Windows\Fonts\tahoma.ttf",
        r"C:\Windows\Fonts\trado.ttf",
        r"C:\Windows\Fonts\tahoma.ttf",
    ]
    for path in candidates:
        if Path(path).exists():
            return ImageFont.truetype(path, size=size)
    return ImageFont.load_default()


def shape_arabic_text(text):
    text = str(text or "").strip()
    if not text:
        return ""
    if arabic_reshaper and get_display:
        try:
            return get_display(arabic_reshaper.reshape(text))
        except Exception:
            return text
    return text


def fit_text(draw, text, font, max_width):
    text = str(text or "").strip()
    if not text:
        return ""
    if draw.textlength(text, font=font) <= max_width:
        return text
    ellipsis = "..."
    out = text
    while out and draw.textlength(out + ellipsis, font=font) > max_width:
        out = out[:-1]
    return (out + ellipsis) if out else ellipsis


def draw_text_maybe_rtl(draw, xy, text, font, fill="black", anchor=None):
    text = shape_arabic_text(text)
    kwargs = {"font": font, "fill": fill}
    if anchor:
        kwargs["anchor"] = anchor
    try:
        draw.text(xy, text, direction="rtl", **kwargs)
    except Exception:
        draw.text(xy, text, **kwargs)


def make_non_medicine_label(row, label_size_key, arabic_name_override="", show_arabic=True, expiry_text=""):
    width_mm, height_mm = LABEL_SIZES.get(label_size_key, LABEL_SIZES["60 x 40 mm"])
    width = int(width_mm / 25.4 * LABEL_DPI)
    height = int(height_mm / 25.4 * LABEL_DPI)
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)

    scale = min(width / 708, height / 472)
    margin = max(12, int(28 * scale))
    title_font = load_font(max(13, int(31 * scale)), bold=True)
    arabic_font = load_font(max(12, int(29 * scale)), bold=False)
    meta_font = load_font(max(11, int(25 * scale)), bold=True)

    barcode = clean_code(row["barcode"])
    item_code = clean_code(row["item_code"])
    english_name = str(row["english_name"]).strip()
    arabic_name = str(arabic_name_override or row["arabic_name"]).strip()

    max_text_width = width - (2 * margin)
    y = max(8, int(22 * scale))
    english_line = fit_text(draw, english_name, title_font, max_text_width)
    draw.text((margin, y), english_line, font=title_font, fill="black")
    y += max(18, int(42 * scale))

    if show_arabic and arabic_name:
        shaped_arabic = shape_arabic_text(arabic_name)
        arabic_line = fit_text(draw, shaped_arabic, arabic_font, max_text_width)
        draw.text((width - margin, y), arabic_line, font=arabic_font, fill="black", anchor="ra")
        y += max(16, int(38 * scale))

    code128 = make_code128_image(barcode, display_width=width - (2 * margin), quiet_zone=max(6, int(12 * scale)))
    remaining = height - y - max(66, int(78 * scale))
    barcode_h = max(85, min(int(205 * scale), remaining))
    code128 = code128.resize((width - (2 * margin), barcode_h), Image.Resampling.NEAREST)
    img.paste(code128, (margin, y))
    y += barcode_h + max(4, int(8 * scale))

    draw.text((margin, y), f"Barcode: {barcode}", font=meta_font, fill="black")
    y += max(14, int(32 * scale))
    draw.text((margin, y), f"Item Code: {item_code}", font=meta_font, fill="black")
    if clean_code(expiry_text):
        y += max(12, int(30 * scale))
        draw.text((margin, y), f"Expiry: {clean_code(expiry_text)}", font=meta_font, fill="black")

    draw.rectangle([1, 1, width - 2, height - 2], outline="#222222", width=2)
    return img


def image_bytes(img, fmt):
    output = BytesIO()
    img.convert("RGB").save(output, format=fmt)
    return output.getvalue()


def image_data_url(img):
    import base64

    return "data:image/png;base64," + base64.b64encode(image_bytes(img, "PNG")).decode("ascii")


def print_label_button(img, width_mm=None, height_mm=None):
    size_css = ""
    if width_mm and height_mm:
        size_css = f"@page {{ size: {width_mm}mm {height_mm}mm; margin: 0; }}"
    components.html(
        f"""
        <button onclick="printLabel()" style="
            width:100%; padding:0.55rem 0.75rem; border:1px solid #ccd4dd;
            border-radius:0.35rem; background:#fff; cursor:pointer; font-weight:600;">
            Print Label
        </button>
        <script>
        function printLabel() {{
            const w = window.open('', '_blank');
            w.document.write(`
                <html>
                <head>
                    <style>
                    {size_css}
                    html, body {{ margin: 0; padding: 0; }}
                    img {{ width: 100%; height: auto; display: block; }}
                    </style>
                </head>
                <body>
                    <img src="{image_data_url(img)}" />
                    <script>
                    window.onload = function() {{ window.print(); }};
                    <\/script>
                </body>
                </html>
            `);
            w.document.close();
        }}
        </script>
        """,
        height=45,
    )


@st.cache_data(show_spinner=False)
def load_data():
    df = pd.read_excel(DATA_PATH, sheet_name="Sheet2", dtype=str).fillna("")
    df = df.rename(
        columns={
            df.columns[0]: "barcode",
            df.columns[1]: "item_code",
            df.columns[2]: "english_name",
            df.columns[3]: "arabic_name",
        }
    )
    for col in ("barcode", "item_code", "english_name", "arabic_name"):
        df[col] = df[col].astype(str).fillna("")
    return df[["barcode", "item_code", "english_name", "arabic_name"]]


def select_item(row_index):
    st.session_state.selected_index = int(row_index)
    st.session_state.generated = None


st.set_page_config(page_title="Shams Code Generator", page_icon="▦", layout="wide")
st.markdown(
    """
    <style>
    .block-container {padding-top: 1.4rem; max-width: 1280px;}
    .result-card {
        border: 1px solid #d7e0e7; border-radius: 8px; padding: 12px 14px;
        background: #ffffff; margin-bottom: 8px;
    }
    .selected-card {
        border: 1px solid #92b6d5; border-radius: 8px; padding: 14px 16px;
        background: #f5fbff; margin-bottom: 12px;
    }
    .muted {color: #65717c; font-size: 0.92rem;}
    div.stButton > button {min-height: 2.55rem;}
    @media (max-width: 768px) {
        .block-container {padding: 0.75rem 0.75rem 1.2rem 0.75rem; max-width: 100%;}
        h1 {font-size: 1.55rem !important;}
        h2, h3 {font-size: 1.15rem !important;}
        .result-card, .selected-card {padding: 10px 11px; font-size: 0.92rem;}
        .muted {font-size: 0.84rem;}
        div[data-testid="column"] {width: 100% !important; flex: 1 1 100% !important;}
        img {max-width: 100%; height: auto;}
        textarea, input {font-size: 16px !important;}
    }
    </style>
    """,
    unsafe_allow_html=True,
)

df = load_data()
st.title("Shams Code Generator")
st.caption("Developed by Adel Arafa")

if "selected_index" not in st.session_state:
    st.session_state.selected_index = None
if "generated" not in st.session_state:
    st.session_state.generated = None
if "search_query" not in st.session_state:
    st.session_state.search_query = ""

left, right = st.columns([0.92, 1.08], gap="large")

with left:
    st.subheader("Search")
    search_col, search_btn_col = st.columns([4, 1])
    with search_col:
        query_input = st.text_input(
            "ابحث بالباركود / رقم الصنف / الاسم الإنجليزي / الاسم العربي",
            value=st.session_state.search_query,
            placeholder="مثال: ADOL أو 10100006 أو أسيتيل",
        )
    with search_btn_col:
        st.write("")
        st.write("")
        if st.button("Search", use_container_width=True):
            st.session_state.search_query = query_input.strip()
            st.session_state.selected_index = None
            st.session_state.generated = None

    if st.session_state.selected_index is None:
        q = st.session_state.search_query.strip().lower()
        if q:
            mask = (
                df["barcode"].str.lower().str.contains(q, regex=False)
                | df["item_code"].str.lower().str.contains(q, regex=False)
                | df["english_name"].str.lower().str.contains(q, regex=False)
                | df["arabic_name"].str.lower().str.contains(q, regex=False)
            )
            results = df[mask].head(20)
        else:
            results = df.head(10)

        st.caption(f"Results: {len(results)}")
        for idx, row in results.iterrows():
            st.markdown(
                f"""
                <div class="result-card">
                    <b>{row['english_name']}</b><br>
                    <span class="muted">{row['arabic_name']}</span><br>
                    GTIN/Barcode: <b>{clean_code(row['barcode'])}</b> &nbsp; | &nbsp;
                    Item Code: <b>{clean_code(row['item_code'])}</b>
                </div>
                """,
                unsafe_allow_html=True,
            )
            st.button("اختيار هذا الصنف", key=f"pick_{idx}", on_click=select_item, args=(idx,), use_container_width=True)
    else:
        row = df.loc[st.session_state.selected_index]
        st.markdown(
            f"""
            <div class="selected-card">
                <b>الصنف المحدد</b><br>
                {row['english_name']}<br>
                <span class="muted">{row['arabic_name']}</span><br>
                GTIN/Barcode: <b>{clean_code(row['barcode'])}</b><br>
                Item Code: <b>{clean_code(row['item_code'])}</b>
            </div>
            """,
            unsafe_allow_html=True,
        )
        if st.button("تغيير الصنف", use_container_width=True):
            st.session_state.selected_index = None
            st.session_state.generated = None
            st.rerun()

with right:
    st.subheader("Generate")
    item_type = st.radio("Item type", ["Medicine", "Non-medicine"], horizontal=True)

    detected_info = None
    batch = ""
    expiry = ""
    label_size_key = "60 x 40 mm"
    edited_arabic_name = ""
    show_arabic_name = True
    if item_type == "Medicine":
        sample_col, sample_btn_col = st.columns([4, 1])
        with sample_col:
            sample = st.text_area(
                "QR/DataMatrix sample from the same company",
                placeholder="Scan here. The template and serial style will be detected automatically.",
                height=84,
            )
        with sample_btn_col:
            st.write("")
            st.write("")
            st.button("Detect", use_container_width=True)
        detected_info = parse_gs1_sample(sample)
        if sample.strip() and detected_info:
            st.success(f"Detected template: {template_label(detected_info['template'])}")
            st.caption(f"Serial style: {serial_style_label(detected_info['values'].get('serial', ''))}")
        elif sample.strip():
            st.warning("Template was not detected. Auto will be used.")

        batch_col, batch_btn_col = st.columns([4, 1])
        with batch_col:
            batch = st.text_input("Batch Number", placeholder="Example: PT262")
        with batch_btn_col:
            st.write("")
            st.write("")
            st.button("Apply", key="apply_batch", use_container_width=True)

        expiry_col, expiry_btn_col = st.columns([4, 1])
        with expiry_col:
            expiry = st.text_input("Expiry Date", placeholder="Example: 280228 only as YYMMDD")
        with expiry_btn_col:
            st.write("")
            st.write("")
            st.button("Apply", key="apply_expiry_medicine", use_container_width=True)
        st.caption("Expiry must be 6 digits only: YYMMDD, for example 280228")
    else:
        label_size_key = st.selectbox("Label size", list(LABEL_SIZES.keys()), index=0)
        show_arabic_name = st.checkbox("Show Arabic name on label", value=True)
        label_expiry_col, label_expiry_btn_col = st.columns([4, 1])
        with label_expiry_col:
            expiry = st.text_input("Expiry Date on label (optional)", placeholder="Example: 12/2027 or 271231")
        with label_expiry_btn_col:
            st.write("")
            st.write("")
            st.button("Apply", key="apply_expiry_label", use_container_width=True)
        default_arabic = ""
        if st.session_state.selected_index is not None:
            default_arabic = str(df.loc[st.session_state.selected_index]["arabic_name"]).strip()
        arabic_col, arabic_btn_col = st.columns([4, 1])
        with arabic_col:
            edited_arabic_name = st.text_input(
                "Arabic name on label",
                value=default_arabic,
                disabled=not show_arabic_name,
                key=f"arabic_edit_{st.session_state.selected_index}",
            )
        with arabic_btn_col:
            st.write("")
            st.write("")
            st.button("Apply", key="apply_arabic", disabled=not show_arabic_name, use_container_width=True)

    can_generate = st.session_state.selected_index is not None
    if st.button("Generate", type="primary", disabled=not can_generate, use_container_width=True):
        row = df.loc[st.session_state.selected_index]
        raw_code = clean_code(row["barcode"])
        try:
            if item_type == "Medicine":
                if not valid_expiry(expiry):
                    raise ValueError("تاريخ الصلاحية يجب أن يكون 6 أرقام فقط مثل 280228.")
                if not clean_code(batch):
                    raise ValueError("أدخل Batch Number.")
                gtin = medicine_gtin(raw_code)
                template = detected_info["template"] if detected_info else default_template()
                sample_serial = detected_info["values"].get("serial", "") if detected_info else ""
                serial = make_serial_like(sample_serial)
                body = build_raw_from_template(gtin, clean_code(expiry), clean_code(batch), serial, template)
                img = make_datamatrix_image(body)
                visible = body.replace(GS_CHAR, "<GS>")
                human = human_from_template(gtin, clean_code(expiry), clean_code(batch), serial, template)
                st.session_state.generated = {
                    "img": img,
                    "title": "GS1 DataMatrix",
                    "raw_text": body,
                    "raw_visible": visible,
                    "human": human,
                    "pattern": template_label(template),
                    "serial": serial,
                }
            else:
                img = make_non_medicine_label(
                    row,
                    label_size_key=label_size_key,
                    arabic_name_override=edited_arabic_name,
                    show_arabic=show_arabic_name,
                    expiry_text=expiry,
                )
                width_mm, height_mm = LABEL_SIZES[label_size_key]
                st.session_state.generated = {
                    "img": img,
                    "title": f"Non-medicine {label_size_key} Label",
                    "raw_text": raw_code,
                    "raw_visible": raw_code,
                    "human": f"Barcode: {raw_code}\nItem Code: {clean_code(row['item_code'])}\nEnglish: {row['english_name']}\nArabic: {edited_arabic_name if show_arabic_name else ''}\nExpiry: {clean_code(expiry)}",
                    "pattern": "غير دواء - بدون إضافة أصفار",
                    "serial": "",
                    "label_size": (width_mm, height_mm),
                }
        except Exception as exc:
            st.error(str(exc))
            st.session_state.generated = None

    generated = st.session_state.generated
    if generated:
        st.markdown(f"### {generated['title']}")
        st.image(generated["img"], use_container_width=True)
        st.text_area("Scanner Raw Text - انسخ هذا النص كما هو", value=generated["raw_text"], height=86)
        st.caption("Raw visible preview:")
        st.code(generated["raw_visible"])
        st.caption("Human review text:")
        st.code(generated["human"])
        st.caption(f"Template: {generated['pattern']}")
        if generated["serial"]:
            st.caption(f"Auto Serial: {generated['serial']}")

        png = image_bytes(generated["img"], "PNG")
        pdf = image_bytes(generated["img"], "PDF")
        txt = generated["raw_text"].encode("utf-8")
        c1, c2, c3, c4 = st.columns(4)
        c1.download_button("Download PNG", png, file_name="generated_label.png", mime="image/png", use_container_width=True)
        c2.download_button("Download PDF", pdf, file_name="generated_label.pdf", mime="application/pdf", use_container_width=True)
        c3.download_button("Download Raw TXT", txt, file_name="scanner_raw_text.txt", mime="text/plain", use_container_width=True)
        size = generated.get("label_size")
        with c4:
            print_label_button(generated["img"], *(size or (None, None)))
    elif can_generate:
        st.info("اختر البيانات ثم اضغط Generate.")
    else:
        st.info("ابحث عن صنف واضغط اختيار هذا الصنف أولاً.")
