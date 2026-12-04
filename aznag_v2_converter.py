import re
from io import BytesIO
from datetime import datetime

import streamlit as st
import openpyxl
from copy import copy

st.set_page_config(page_title="AⵣNAG SHOP - تحويل الطلبات", page_icon="📦", layout="centered")

HEADERS = ["DESTINATAIRE", "VILLE", "TELEPHONE", "ADRESSE", "PRIX", "EQUIPE", "COMMENTAIRE", "MARCHANDISE"]
SOURCE_NAMES = r"min2?|min insta|Kha insta|Kha|Kw2?|Rx"

CITY_MAP = {
    "الدريوش": "Driouch", "دريوش": "Driouch", "الدار البيضاء": "Casablanca", "كازابلانكا": "Casablanca",
    "الرباط": "Rabat", "سلا": "Salé", "مراكش": "Marrakech", "أكادير": "Agadir", "فاس": "Fès",
    "مكناس": "Meknès", "طنجة": "Tanger", "تطوان": "Tétouan", "وجدة": "Oujda", "الناظور": "Nador",
    "بركان": "Berkane", "الحسيمة": "Al Hoceïma", "القنيطرة": "Kénitra", "سطات": "Settat",
    "المحمدية": "Mohammedia", "بني ملال": "Béni Mellal", "خريبكة": "Khouribga", "ورزازات": "Ouarzazate",
    "العيون": "Laâyoune", "الداخلة": "Dakhla", "تارودانت": "Taroudant", "إنزكان": "Inezgane",
    "آيت ملول": "Aït Melloul", "أيت ملول": "Aït Melloul", "بلفاع": "Belfaa", "تنديت": "Tandit",
    "بو أحمد": "Bou Ahmed", "زغنغان": "Zaghnan", "بوعرفة": "Bouarfa", "سيدي المختار": "Sidi Mokhtar",
    "جرسيف": "Guercif", "طانطان": "Tantan", "عين عودة": "Aïn Aouda", "القصر الكبير": "Ksar El Kébir",
    "شفشاون": "Chefchaouen", "الصويرة": "Essaouira", "الجديدة": "El Jadida", "آسفي": "Safi",
    "تازة": "Taza", "تاوريرت": "Taourirt", "الفقيه بن صالح": "Fquih Ben Salah", "الرشيدية": "Errachidia",
}

FIELD_LABELS = {
    "product": ["اسم المنتوج", "اسم المنتج", "المنتوج", "المنتج", "Produit"],
    "quantity": ["عدد المنتوجات", "عدد المنتجات", "الكمية", "Quantité", "Qte"],
    "color": ["اللون", "Couleur"],
    "size": ["المقاس", "القياس", "Taille"],
    "name": ["الاسم", "اسم الزبون", "Nom"],
    "city": ["المدينة", "Ville"],
    "phone": ["رقم الهاتف", "الهاتف", "Téléphone", "Telephone"],
    "phone2": ["رقم 2", "رقم الهاتف 2", "الهاتف الثاني", "Deuxième téléphone"],
    "address": ["العنوان", "Adresse"],
    "price": ["ثمن الطلبية", "ثمن الطلب", "السعر", "Prix"],
}


def normalize(text):
    text = (text or "").replace("\u200b", "").replace("\u2060", "").replace("\ufeff", "")
    return re.sub(r"\s+", " ", text).strip()


def strip_bullets(line):
    line = normalize(line)
    line = re.sub(r"^[\s\-–—•🔶]+", "", line)
    return line.strip()


def source_from_line(line):
    cleaned = strip_bullets(line)
    m = re.fullmatch(rf"(?i)({SOURCE_NAMES})\s*", cleaned)
    return m.group(1) if m else None


def split_orders(raw):
    """Split a batch by standalone source labels (min/Rx/Kha/Kw...) or product-field starts."""
    lines = (raw or "").replace("\r", "").split("\n")
    starts = []
    for i, line in enumerate(lines):
        source = source_from_line(line)
        if source:
            starts.append((i, source))

    if starts:
        chunks = []
        for idx, (start, source) in enumerate(starts):
            end = starts[idx + 1][0] if idx + 1 < len(starts) else len(lines)
            chunk = "\n".join(lines[start:end]).strip()
            chunks.append((source, chunk))
        return chunks

    # Fallback: if the batch omitted source labels, split whenever a product-name field repeats.
    product_re = re.compile(r"(?i)^\s*[-•\s]*(?:اسم المنتوج|اسم المنتج|المنتوج|المنتج|Produit)\s*[:：]")
    product_starts = [i for i, line in enumerate(lines) if product_re.search(line)]
    if len(product_starts) > 1:
        chunks = []
        for idx, start in enumerate(product_starts):
            end = product_starts[idx + 1] if idx + 1 < len(product_starts) else len(lines)
            chunks.append(("WhatsApp", "\n".join(lines[start:end]).strip()))
        return chunks
    return [("WhatsApp", (raw or "").strip())] if (raw or "").strip() else []


def extract_field(chunk, labels):
    # Match a field at the start of any line; tolerate bullets, spaces and Arabic/Latin colon.
    label_alt = "|".join(re.escape(label) for label in sorted(labels, key=len, reverse=True))
    pattern = re.compile(rf"(?im)^\s*[-•\s]*\s*(?:{label_alt})\s*[:：]\s*(.*?)\s*$")
    for match in pattern.finditer(chunk):
        value = normalize(match.group(1))
        # Ignore an empty field and continue in case a duplicate label has a value later.
        if value:
            return value
    return ""


def parse_orders(raw):
    parsed = []
    for source, chunk in split_orders(raw):
        data = {key: extract_field(chunk, labels) for key, labels in FIELD_LABELS.items()}

        # Price: extract digits even when written as 299درهم / 299 درهم.
        price_match = re.search(r"(?i)(?:ثمن\s*الطلبية|ثمن\s*الطلب|السعر|prix)\s*[:：]?\s*([0-9]+(?:[.,][0-9]+)?)", chunk)
        price = ""
        if price_match:
            try:
                numeric = float(price_match.group(1).replace(",", ".")) + 1
                price = int(numeric) if numeric.is_integer() else numeric
            except ValueError:
                price = ""

        qty_match = re.search(r"\d+", data["quantity"])
        quantity = int(qty_match.group()) if qty_match else 1
        city = data["city"]
        city = CITY_MAP.get(city, city)

        # Match the model's merchandise style: PRODUCT - COLOR - SIZE - QTY.
        merchandise_parts = [data["product"], data["color"], data["size"], str(quantity)]
        merchandise = " - ".join(part for part in merchandise_parts if part)

        parsed.append({
            "DESTINATAIRE": data["name"],
            "VILLE": city,
            "TELEPHONE": data["phone"],
            "ADRESSE": data["address"],
            "PRIX": price,
            "EQUIPE": source,
            "COMMENTAIRE": data["phone2"],
            "MARCHANDISE": merchandise,
        })
    return parsed


def create_excel(orders, template_bytes):
    wb = openpyxl.load_workbook(BytesIO(template_bytes))
    ws = wb["Commandes"] if "Commandes" in wb.sheetnames else wb.active

    # Preserve the original template's header and row-2 formatting before clearing old sample rows.
    header = [normalize(cell.value) for cell in ws[1]]
    if header[:8] != HEADERS:
        raise ValueError("نموذج Excel ما فيهش الأعمدة الثمانية المطلوبة بالترتيب الصحيح.")
    style_source = {}
    if ws.max_row >= 2:
        for col in range(1, 9):
            cell = ws.cell(2, col)
            style_source[col] = {
                "style": copy(cell._style),
                "number_format": cell.number_format,
                "alignment": copy(cell.alignment),
                "font": copy(cell.font),
                "fill": copy(cell.fill),
                "border": copy(cell.border),
            }

    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)

    for order in orders:
        values = [order.get(name, "") for name in HEADERS]
        ws.append(values)
        row_num = ws.max_row
        for col, styles in style_source.items():
            cell = ws.cell(row_num, col)
            if styles["style"] is not None:
                cell._style = copy(styles["style"])
            cell.number_format = styles["number_format"]
            cell.alignment = copy(styles["alignment"])
            cell.font = copy(styles["font"])
            cell.fill = copy(styles["fill"])
            cell.border = copy(styles["border"])
        # Keep phone numbers as text so leading zero remains intact.
        ws.cell(row_num, 3).number_format = "@"
        ws.cell(row_num, 7).number_format = "@"

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:H{ws.max_row}"
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


st.title("📦 AⵣNAG SHOP")
st.header("تحويل الطلبات إلى Excel")
st.write("لسق دفعة الطلبات كاملة (حتى 40 أو 50 طلبية وأكثر)، ورفع نموذج Amex.xlsx. كل طلبية غادي تدخل فسطـر مستقل داخل ملف واحد.")

template_file = st.file_uploader("1) رفع نموذج Excel الأصلي Amex.xlsx", type=["xlsx"])
orders_text = st.text_area(
    "2) لسق جميع الطلبات هنا",
    height=360,
    placeholder="min\n- اسم المنتوج : كسوة ATENA\n- عدد المنتوجات : 1\n- اللون : بوردو\nالمقاس : L\nالاسم: Latifa\nالمدينة: الدريوش\nرقم الهاتف: 0664498042\nرقم 2:\nالعنوان: الدريوش\nثمن الطلبية: 299درهم\n----------------\nmin\n...",
)

if st.button("تحويل جميع الطلبات إلى ملف Excel واحد", type="primary", use_container_width=True):
    if not template_file:
        st.error("خاصك ترفع نموذج Amex.xlsx باش يخرج الملف بنفس النموذج والتنسيق.")
    elif not orders_text.strip():
        st.error("لسق الطلبات أولا.")
    else:
        try:
            orders = parse_orders(orders_text)
            if not orders:
                st.error("ما لقيتش طلبات قابلة للتحويل. تأكد أن النص فيه الطلبات.")
            else:
                missing = [i + 1 for i, order in enumerate(orders) if not order["DESTINATAIRE"] or not order["TELEPHONE"] or order["PRIX"] == ""]
                result = create_excel(orders, template_file.getvalue())
                st.success(f"وجدت {len(orders)} طلبية، وجمعتهم كاملين فملف Excel واحد.")
                if missing:
                    st.warning("راجع الطلبات رقم: " + ", ".join(map(str, missing)) + " — بعض المعلومات ناقصة (الاسم أو الهاتف أو الثمن).")
                st.dataframe(orders, use_container_width=True, hide_index=True)
                filename = f"AZNAG_commandes_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
                st.download_button(
                    "⬇️ تحميل ملف Excel كامل",
                    data=result,
                    file_name=filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
        except Exception as exc:
            st.error(f"وقع خطأ أثناء إنشاء Excel: {exc}")

st.caption("الثمن كيزاد فيه 1 درهم حسب القاعدة المعتمدة. المدينة كتتحول للفرنسية حسب قاموس المدن داخل البرنامج.")
