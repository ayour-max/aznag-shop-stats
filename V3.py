# -*- coding: utf-8 -*-
"""AⵣNAG SHOP Streamlit — WhatsApp orders to Excel"""
from __future__ import annotations
import io
from pathlib import Path
from datetime import datetime
import pandas as pd
import streamlit as st
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

# -*- coding: utf-8 -*-
"""
AⵣNAG SHOP — WhatsApp Order to Excel
Version: Streamlit 1.0

واجهة بسيطة لمعالجة دفعات طلبيات واتساب وتحويلها إلى Excel وفق قالب المتجر.
المتطلبات: Python 3.10+ و openpyxl
التثبيت: pip install -r requirements.txt
التشغيل: streamlit run app.py
"""


import re
from pathlib import Path
from datetime import datetime

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
    from openpyxl.utils import get_column_letter
except ImportError:
    openpyxl = None

APP_TITLE = "AⵣNAG SHOP | WhatsApp → Excel"
HEADERS = ["DESTINATAIRE", "VILLE", "TELEPHONE", "ADRESSE", "PRIX", "EQUIPE", "COMMENTAIRE", "MARCHANDISE"]

# أثمنة مرجعية تستعمل فقط عندما لا يذكر الزبون الثمن.
# يمكنك تعديلها من هنا. البرنامج يضيف +1 درهم تلقائياً لكل طلبية.
DEFAULT_PRICES = {
    "JUPE": 199,
    "JUBE": 199,
    "JUPE YARA": 199,
    "MASILYA": 249,
    "MASELIA": 249,
    "ASSEL": 299,
    "ASSRL": 299,
    "ATENA": 299,
    "ATEENA": 299,
    "ATINA": 299,
    "SAMAR": 299,
    "TEELA": 299,
}

CITY_MAP = {
    "الدار البيضاء": "Casablanca", "كازابلانكا": "Casablanca", "casablanca": "Casablanca",
    "أكادير": "Agadir", "اكادير": "Agadir", "agadir": "Agadir",
    "مراكش": "Marrakech", "marrakech": "Marrakech",
    "طنجة": "Tanger", "tanger": "Tanger", "تطوان": "Tétouan", "tetouan": "Tétouan",
    "الرباط": "Rabat", "rabat": "Rabat", "سلا": "Salé", "salé": "Salé", "sela": "Salé",
    "فاس": "Fès", "fes": "Fès", "مكناس": "Meknès", "meknes": "Meknès",
    "القنيطرة": "Kénitra", "قنيطرة": "Kénitra", "knitra": "Kénitra",
    "وجدة": "Oujda", "oujda": "Oujda", "الناظور": "Nador", "nador": "Nador",
    "بركان": "Berkane", "berkane": "Berkane", "الحسيمة": "Al Hoceïma",
    "الصويرة": "Essaouira", "essaouira": "Essaouira", "شفشاون": "Chefchaouen",
    "الشاون": "Chefchaouen", "chefchaouen": "Chefchaouen",
    "بني ملال": "Béni Mellal", "beni mellal": "Béni Mellal",
    "الجديدة": "El Jadida", "el jadida": "El Jadida", "تمارة": "Témara", "temara": "Témara",
    "طانطان": "Tan-Tan", "tan tan": "Tan-Tan", "الدريوش": "Driouch",
    "قلعة السراغنة": "Kelaat Sraghna", "وارزازات": "Ouarzazate", "ورزازات": "Ouarzazate",
    "ouarzazate": "Ouarzazate", "أيت ملول": "Aït Melloul", "ايت ملول": "Aït Melloul",
    "تارودانت": "Taroudant", "taroudant": "Taroudant", "تازة": "Taza", "taza": "Taza",
    "برشيد": "Berrechid", "berrechid": "Berrechid", "سطات": "Settat", "settat": "Settat",
    "المحمدية": "Mohammedia", "mohammedia": "Mohammedia", "العيون": "Laâyoune",
    "الداخلة": "Dakhla", "dakhla": "Dakhla", "الرشيدية": "Errachidia",
    "ميدلت": "Midelt", "خنيفرة": "Khénifra", "بوزنيقة": "Bouznika",
}

TEAM_ALIASES = [
    "kha insta", "min insta", "kw insta", "mlk2", "min2", "kw2",
    "kha", "kw", "min", "as", "mlk", "rx", "as", "kha2",
]
SOURCE_RE = re.compile(r"^(?:" + "|".join(re.escape(x) for x in sorted(TEAM_ALIASES, key=len, reverse=True)) + r")$", re.I)

def clean(s: str) -> str:
    s = (s or "").replace("\u200f", "").replace("\u200e", "").replace("\u2066", "").replace("\u2067", "")
    s = s.replace("ـ", "")
    return re.sub(r"\s+", " ", s).strip(" \t•-–—:،")

def norm_key(s: str) -> str:
    return clean(s).casefold()

def parse_price(text: str):
    # catches 249, 249.00, 249 درهم, Arabic-Indic digits
    text = text.translate(str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789"))
    m = re.search(r"(\d{2,5})(?:[.,]\d+)?", text)
    return int(m.group(1)) if m else None

def find_team(lines):
    # prefer a WhatsApp header source, then a standalone source line
    for line in lines[:8]:
        cleaned = clean(line)
        m = re.search(r"\]\s*[^:]{1,80}:\s*(.+)$", cleaned)
        candidate = clean(m.group(1)) if m else cleaned
        candidate = candidate.replace("AⵣNAG SHOP ®️", "").strip()
        if SOURCE_RE.fullmatch(candidate):
            return candidate
    for line in lines[:12]:
        candidate = clean(line)
        if SOURCE_RE.fullmatch(candidate):
            return candidate
    return ""

def split_orders(text: str):
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    records, current = [], []

    def has_product(chunk):
        return any(re.search(r"(اسم\s*المنتوج|اسم\s*المنتج|المنتوج\s*:|المنتج\s*:)", x, re.I) for x in chunk)

    for line in lines:
        # WhatsApp export timestamp/header is the strongest message boundary.
        is_timestamp_header = bool(re.match(r"^\s*\[.*?\]\s*[^:]{1,100}:\s*.*$", line))
        # In copied chat text without timestamps, a standalone source label marks a new message.
        is_standalone_source = SOURCE_RE.fullmatch(clean(line)) is not None
        if current and has_product(current) and (is_timestamp_header or is_standalone_source):
            records.append(current)
            current = []
        # Fallback for plain pasted batches where message headers were omitted.
        if current and has_product(current) and re.search(r"(اسم\s*المنتوج|اسم\s*المنتج|المنتوج\s*:|المنتج\s*:)", line, re.I):
            records.append(current)
            current = []
        current.append(line)

    if current and has_product(current):
        records.append(current)
    return records

def extract_value(lines, patterns):
    for line in lines:
        c = clean(line)
        for pattern in patterns:
            m = re.search(pattern, c, re.I)
            if m:
                return clean(m.group(1))
    return ""

def parse_order(lines, index):
    block = "\n".join(lines)
    team = find_team(lines)

    product = extract_value(lines, [
        r"(?:اسم\s*المنتوج|اسم\s*المنتج|المنتوج|المنتج)\s*:\s*(.*)",
    ])
    product = clean(product)
    quantity_text = extract_value(lines, [r"(?:عدد\s*المنتوجات|عدد\s*المنتجات)\s*:\s*(.*)"])
    quantity = parse_price(quantity_text) or 1

    color = extract_value(lines, [r"(?:اللون|اللوان|الألوان|الوان)\s*:\s*(.*)"])
    size = extract_value(lines, [r"(?:المقاس|القياس)\s*:\s*(.*)"])
    name = extract_value(lines, [r"(?:الاسم|اسم\s*الزبون|الاسم الكامل|اسم)\s*:\s*(.*)"])
    phone_line = extract_value(lines, [r"(?:رقم\s*الهاتف|الهاتف|Téléphone|Phone)\s*:\s*(.*)"])
    phone2_line = extract_value(lines, [r"(?:رقم\s*2|رقم\sالثاني|الهاتف\s*2)\s*:\s*(.*)"])
    city = extract_value(lines, [r"(?:المدينة|مدينة|Ville|City)\s*:\s*(.*)"])
    address = extract_value(lines, [r"(?:العنوان|عنوان|Adresse|Address)\s*:\s*(.*)"])
    price_text = extract_value(lines, [r"(?:ثمن\s*الطلبية|الثمن|السعر|Prix)\s*:\s*(.*)"])
    price = parse_price(price_text)

    # Pull phone numbers even if label formatting is unusual.
    phone_digits = re.findall(r"(?<!\d)(?:\+?212|0)?[567]\d{8}(?!\d)", phone_line)
    phone = phone_digits[0] if phone_digits else re.sub(r"\D", "", phone_line)
    phone2_digits = re.findall(r"(?<!\d)(?:\+?212|0)?[567]\d{8}(?!\d)", phone2_line)
    phone2 = phone2_digits[0] if phone2_digits else re.sub(r"\D", "", phone2_line)

    # If phone 2 label is empty, don't put it in comments.
    phone2 = phone2 if len(phone2) >= 9 else ""
    phone = phone if len(phone) >= 9 else ""

    # Translate common city names to French; preserve unknown city text rather than guessing.
    city_clean = clean(city)
    city_out = CITY_MAP.get(city_clean.casefold(), CITY_MAP.get(city_clean, city_clean))

    # Source label from message header / source line.
    team = team or ""

    # Price default only when no price was provided, based on product name.
    if price is None:
        pkey = product.upper()
        base = next((v for k, v in DEFAULT_PRICES.items() if k in pkey), None)
        price = base if base is not None else 0
        price_note = "ثمن غير مذكور؛ استعمل الثمن المرجعي" if base is not None else "ثمن غير مذكور"
    else:
        price_note = ""

    # +1 MAD rule. Keep quantity as stated; order price is total for the order.
    final_price = price + 1
    comments = []
    if phone2:
        comments.append(phone2)
    # Preserve explicit delivery instructions and special notes in the text.
    for line in lines:
        c = clean(line)
        if any(k in c for k in ("اتوصلو معها", "التوصيل", "نهار", "بعد", "ملاحظة", "مستعجل")):
            if c and not re.search(r"(رقم\s*2|ثمن\s*الطلبية|عفاك|فيريف|المعلومات)", c, re.I):
                if c not in comments:
                    comments.append(c)
    if price_note:
        comments.append(price_note)

    merchandise = " - ".join(x for x in [product, color, size, str(quantity)] if x)
    warnings = []
    for field, value in [("الاسم", name), ("المدينة", city_out), ("الهاتف", phone), ("العنوان", address), ("المنتوج", product), ("المصدر", team)]:
        if not value:
            warnings.append("ناقص " + field)
    if price == 0:
        warnings.append("الثمن غير معروف")

    return {
        "DESTINATAIRE": name,
        "VILLE": city_out,
        "TELEPHONE": phone,
        "ADRESSE": address,
        "PRIX": final_price,
        "EQUIPE": team,
        "COMMENTAIRE": " | ".join(comments),
        "MARCHANDISE": merchandise,
        "_warnings": warnings,
        "_source_price": price,
    }

def read_template(path: Path):
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    headers = [clean(str(ws.cell(1, c).value or "")).upper() for c in range(1, ws.max_column + 1)]
    if headers[:8] != HEADERS:
        raise ValueError("قالب Excel ما فيهش الأعمدة المطلوبة أو ترتيبها مختلف. خاص يكون فيه: " + ", ".join(HEADERS))
    return wb, ws

def write_excel(template_path: Path, output_path: Path, orders):
    wb, ws = read_template(template_path)
    # Clear all sample/old order rows while retaining header and template formatting.
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)

    # Keep template row-2 style when possible; apply it to every output row.
    for row_idx, order in enumerate(orders, start=2):
        for col_idx, key in enumerate(HEADERS, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=order.get(key, ""))
            if row_idx > 2:
                source = ws.cell(row=2, column=col_idx)
                # template styles were removed by delete_rows, so use defaults below
            if key == "TELEPHONE" or key == "COMMENTAIRE":
                cell.number_format = "@"
            if key == "PRIX":
                cell.number_format = "0"
        ws.row_dimensions[row_idx].height = 24

    # Professional readable formatting, consistent with the template structure.
    header_fill = PatternFill("solid", fgColor="17365D")
    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    thin_gray = Side(style="thin", color="D9E2F3")
    for c in range(1, len(HEADERS) + 1):
        cell = ws.cell(1, c)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=Side(style="medium", color="4472C4"))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:H{max(1, len(orders)+1)}"
    ws.sheet_view.showGridLines = False
    ws.row_dimensions[1].height = 28
    widths = [24, 18, 16, 38, 12, 16, 30, 42]
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=8):
        for cell in row:
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            cell.border = Border(bottom=thin_gray)
            if cell.column == 5:
                cell.font = Font(name="Arial", bold=True, color="17365D")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


st.set_page_config(page_title="AⵣNAG SHOP | Order to Excel", page_icon="📦", layout="wide")
st.markdown("<div dir='rtl' style='text-align:right'><h1>AⵣNAG SHOP</h1><p>تحويل طلبيات واتساب إلى Excel — لصق دفعة كاملة ومعاينتها قبل التحميل</p></div>", unsafe_allow_html=True)

with st.sidebar:
    st.header("إعدادات")
    st.caption("اختار قالب Excel ديالك. خاص تكون فيه نفس الأعمدة وبنفس الترتيب.")
    template_upload = st.file_uploader("قالب Excel (Ana nadm.xlsx)", type=["xlsx"])
    plus_one = st.number_input("الزيادة على كل طلبية (درهم)", min_value=0, max_value=100, value=1, step=1)
    st.markdown("**قواعد المعالجة**")
    st.write("• المدن الشائعة بالفرنسية")
    st.write("• رقم الهاتف الثاني في COMMENTAIRE")
    st.write("• المصدر في EQUIPE")
    st.write("• كميات وألوان ومقاسات المنتوج محفوظة")

if template_upload is None:
    default_template = Path(__file__).with_name("Ana nadm.xlsx")
    if default_template.exists():
        template_bytes = default_template.read_bytes()
        st.success("استعملنا قالب Ana nadm.xlsx الموجود مع التطبيق.")
    else:
        template_bytes = None
        st.info("حمّل قالب Ana nadm.xlsx من الشريط الجانبي باش تبدا.")
else:
    template_bytes = template_upload.getvalue()

st.info("تقدر تلصق دفعة كاملة ديال الطلبات مرة وحدة. ما خاصكش تدخل الطلبية بوحدها. إذا كان اللصق من الهاتف كيتقطع، حمّل نص المحادثة TXT من واتساب واستعمل الرفع أدناه.")
text_file = st.file_uploader("اختياري: رفع ملف نصي TXT فيه دفعة واتساب كاملة", type=["txt"])
file_text = ""
if text_file is not None:
    try:
        file_text = text_file.getvalue().decode("utf-8-sig")
    except UnicodeDecodeError:
        file_text = text_file.getvalue().decode("utf-8", errors="replace")
raw = st.text_area("لصق جميع رسائل الطلبيات هنا دفعة وحدة", height=420, max_chars=None, key="aznag_batch_text", placeholder="ألصق هنا المحادثة كاملة: 10، 20، 40 أو 50 طلبية…")
if file_text:
    st.success(f"ملف TXT تقرأ بنجاح ({len(file_text):,} حرف). سيتم استعمال نص الملف مع النص الملصوق.")
    raw = (raw + "\n" + file_text).strip() if raw.strip() else file_text

col1, col2 = st.columns([1, 1])
with col1:
    run = st.button("🔎 معاينة وفحص الطلبيات", type="primary", use_container_width=True)
with col2:
    st.caption("مهم: راجع المعاينة والتنبيهات قبل تحميل Excel.")

if run:
    if not raw.strip():
        st.error("لصق دفعة الطلبات فالمربع أو رفع ملف TXT أولاً.")
        st.stop()
    blocks = split_orders(raw)
    # Ignore blank/non-order fragments and keep only blocks containing a product label.
    blocks = [block for block in blocks if any(re.search(r"(?:اسم\s*المنتوج|اسم\s*المنتج|المنتوج\s*:|المنتج\s*:)", line, re.I) for line in block)]
    orders = [parse_order(block, i+1) for i, block in enumerate(blocks)]
    for o in orders:
        o["PRIX"] = int(o["_source_price"] + plus_one)
    st.session_state["az_orders"] = orders
    st.session_state["az_template"] = template_bytes
    st.session_state["az_raw_chars"] = len(raw)
    st.session_state["az_raw_product_markers"] = len(re.findall(r"(?:اسم\s*المنتوج|اسم\s*المنتج|المنتوج\s*:|المنتج\s*:)", raw, re.I))

orders = st.session_state.get("az_orders", [])
if orders:
    total = sum(int(o["PRIX"]) for o in orders)
    a,b,c = st.columns(3)
    a.metric("عدد الطلبيات المكتشفة", len(orders))
    b.metric("المجموع", f"{total:,} درهم")
    c.metric("طلبيات فيها تنبيه", sum(bool(o["_warnings"]) for o in orders))
    marker_count = st.session_state.get("az_raw_product_markers", len(orders))
    if marker_count > len(orders):
        st.warning(f"لقينا {marker_count} علامة منتوج ولكن تقسمو غير {len(orders)} طلبية. راجع صيغة الرسائل؛ ممكن بعض الطلبات متجمعة أو ناقصة.")
    elif marker_count and marker_count == len(orders):
        st.caption(f"تم اكتشاف {marker_count} بداية منتوج فالنص؛ راجع الجدول قبل التحميل.")
    view = [{k:o.get(k,"") for k in HEADERS} for o in orders]
    st.dataframe(pd.DataFrame(view), use_container_width=True, hide_index=True)
    warnings = []
    for i,o in enumerate(orders,1):
        if o["_warnings"]:
            warnings.append(f"طلبية {i}: " + "، ".join(o["_warnings"]))
    if warnings:
        with st.expander("⚠️ تنبيهات تحتاج المراجعة", expanded=True):
            for w in warnings:
                st.warning(w)
    else:
        st.success("المعلومات الأساسية موجودة في جميع الطلبيات.")
    saved_template = st.session_state.get("az_template")
    if saved_template:
        try:
            template_path = Path("/tmp/aznag_template_streamlit.xlsx")
            template_path.write_bytes(saved_template)
            output_path = Path("/tmp/AZNAG-Orders-" + datetime.now().strftime("%Y%m%d-%H%M%S") + ".xlsx")
            write_excel(template_path, output_path, orders)
            data = output_path.read_bytes()
            st.download_button("⬇️ تحميل ملف Excel", data=data, file_name="AZNAG-Orders-"+datetime.now().strftime("%Y-%m-%d_%H%M")+".xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", use_container_width=True)
        except Exception as e:
            st.error(f"تعذر إنشاء الملف: {e}")
    else:
        st.warning("خاصك تختار قالب Excel قبل تحميل الملف.")
elif run:
    st.error("ما تعرفتش على حتى طلبية. تأكد أن كل طلب فيه سطر اسم المنتوج.")

st.markdown("<hr><div dir='rtl' style='text-align:right;color:#777'>AⵣNAG SHOP · تأكد من الثمن والمدينة والهاتف قبل اعتماد الملف.</div>", unsafe_allow_html=True)
