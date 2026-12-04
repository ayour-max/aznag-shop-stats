import re
from io import BytesIO
from datetime import datetime

import streamlit as st
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

st.set_page_config(page_title="AⵣNAG SHOP - تحويل الطلبات", page_icon="📦", layout="centered")

HEADERS = [
    "DESTINATAIRE", "VILLE", "TELEPHONE", "ADRESSE",
    "PRIX", "EQUIPE", "COMMENTAIRE", "MARCHANDISE"
]

# أضف هنا أسماء المدن وترجمتها الفرنسية عند الحاجة
CITY_MAP = {
    "الدريوش": "Driouch",
    "دريوش": "Driouch",
    "الدار البيضاء": "Casablanca",
    "كازابلانكا": "Casablanca",
    "الرباط": "Rabat",
    "سلا": "Salé",
    "مراكش": "Marrakech",
    "أكادير": "Agadir",
    "فاس": "Fès",
    "مكناس": "Meknès",
    "طنجة": "Tanger",
    "تطوان": "Tétouan",
    "وجدة": "Oujda",
    "الناظور": "Nador",
    "بركان": "Berkane",
    "الحسيمة": "Al Hoceïma",
    "القنيطرة": "Kénitra",
    "سطات": "Settat",
    "المحمدية": "Mohammedia",
    "بني ملال": "Béni Mellal",
    "خريبكة": "Khouribga",
    "ورزازات": "Ouarzazate",
    "العيون": "Laâyoune",
    "الداخلة": "Dakhla",
    "تارودانت": "Taroudant",
    "إنزكان": "Inezgane",
    "آيت ملول": "Aït Melloul",
    "أيت ملول": "Aït Melloul",
    "بلفاع": "Belfaa",
    "تنديت": "Tandit",
    "بو أحمد": "Bou Ahmed",
    "زغنغان": "Zaghnan",
    "بوعرفة": "Bouarfa",
    "سيدي المختار": "Sidi Mokhtar",
    "جرسيف": "Guercif",
    "طانطان": "Tantan",
    "عين عودة": "Aïn Aouda",
}

def clean(value):
    return re.sub(r"\s+", " ", value or "").strip(" \t\r\n:-")

def find_value(text, labels):
    # يأخذ النص بعد اسم الحقل حتى السطر التالي
    pattern = r"(?im)^\s*[-•🔶]*\s*(?:" + "|".join(labels) + r")\s*[:：]\s*(.*?)\s*$"
    m = re.search(pattern, text)
    return clean(m.group(1)) if m else ""

def parse_orders(raw):
    # فصل الطلبات عند كل سطر يبدأ بمصدر مثل min / Rx / Kha
    starts = list(re.finditer(r"(?im)^\s*(min2?|min insta|Kha insta|Kha|Kw2?|Rx)\s*$", raw))
    if not starts:
        # إذا ما كانش سطر المصدر، نعتبر النص طلب واحد
        chunks = [raw.strip()] if raw.strip() else []
    else:
        chunks = []
        for i, match in enumerate(starts):
            end = starts[i + 1].start() if i + 1 < len(starts) else len(raw)
            chunks.append(raw[match.start():end].strip())

    orders = []
    for chunk in chunks:
        source_match = re.search(r"(?im)^\s*(min2?|min insta|Kha insta|Kha|Kw2?|Rx)\s*$", chunk)
        source = clean(source_match.group(1)) if source_match else "WhatsApp"
        product = find_value(chunk, [r"اسم المنتوج", r"المنتوج", r"المنتج", r"Produit"])
        quantity = find_value(chunk, [r"عدد المنتوجات", r"الكمية", r"Quantité", r"Qte"])
        color = find_value(chunk, [r"اللون", r"Couleur"])
        size = find_value(chunk, [r"المقاس", r"القياس", r"Taille"])
        name = find_value(chunk, [r"الاسم", r"اسم الزبون", r"Nom"])
        city = find_value(chunk, [r"المدينة", r"Ville"])
        phone = find_value(chunk, [r"رقم الهاتف", r"الهاتف", r"Téléphone", r"Telephone"])
        phone2 = find_value(chunk, [r"رقم 2", r"رقم الهاتف 2", r"الهاتف الثاني", r"Deuxième téléphone"])
        address = find_value(chunk, [r"العنوان", r"Adresse"])
        price_text = find_value(chunk, [r"ثمن الطلبية", r"ثمن الطلب", r"السعر", r"Prix"])

        # التقاط السعر حتى لو مكتوب "299درهم"
        price_match = re.search(r"(?i)(?:ثمن الطلبية|ثمن الطلب|السعر|prix)\s*[:：]\s*([0-9]+(?:[.,][0-9]+)?)", chunk)
        if price_match:
            try:
                price = float(price_match.group(1).replace(",", "."))
                price = int(price) if price.is_integer() else price
                price += 1
                price = int(price) if isinstance(price, float) and price.is_integer() else price
            except ValueError:
                price = ""
        else:
            price = ""

        try:
            quantity = int(re.search(r"\d+", quantity).group()) if quantity else 1
        except Exception:
            quantity = 1

        city = CITY_MAP.get(city, city)
        merchandise_parts = [x for x in [product, color, size, str(quantity)] if x]
        merchandise = " - ".join(merchandise_parts)

        orders.append({
            "DESTINATAIRE": name,
            "VILLE": city,
            "TELEPHONE": phone,
            "ADRESSE": address,
            "PRIX": price,
            "EQUIPE": source,
            "COMMENTAIRE": phone2,
            "MARCHANDISE": merchandise,
        })
    return orders

def make_excel(orders, template_bytes=None):
    if template_bytes:
        wb = openpyxl.load_workbook(BytesIO(template_bytes))
        ws = wb["Commandes"] if "Commandes" in wb.sheetnames else wb.active
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Commandes"
        ws.append(HEADERS)

    # التحقق من وجود الأعمدة المطلوبة؛ يحافظ على ترتيب نموذج Amex
    existing = [clean(c.value) for c in ws[1]]
    if existing[:8] != HEADERS:
        ws.delete_rows(1, ws.max_row)
        ws.append(HEADERS)

    # حفظ تنسيق صف النموذج قبل مسح البيانات القديمة
    saved_styles = []
    if ws.max_row >= 2:
        for col in range(1, 9):
            cell = ws.cell(2, col)
            saved_styles.append({
                "style": cell._style,
                "number_format": cell.number_format,
                "alignment": cell.alignment,
            })

    # حذف بيانات الطلبات القديمة
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)

    for order in orders:
        row = [order.get(header, "") for header in HEADERS]
        ws.append(row)
        current_row = ws.max_row
        # تطبيق تنسيق صف النموذج على كل صف جديد
        if saved_styles:
            for col in range(1, 9):
                target_cell = ws.cell(current_row, col)
                saved = saved_styles[col - 1]
                if saved["style"]:
                    target_cell._style = saved["style"]
                target_cell.number_format = saved["number_format"]
                target_cell.alignment = saved["alignment"]

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:H{ws.max_row}"
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output

st.title("📦 AⵣNAG SHOP")
st.header("تحويل طلبات WhatsApp إلى Excel")
st.write("لسق الطلبات كما كتوصلك، والبرنامج يحولها إلى ملف Excel حسب نموذج Amex.")

template_file = st.file_uploader("اختار نموذج Excel ديالك (Amex.xlsx)", type=["xlsx"])
orders_text = st.text_area(
    "لسق الطلبات هنا",
    height=320,
    placeholder="min\n- اسم المنتوج : كسوة ATENA\n- عدد المنتوجات : 1\n- اللون : بوردو\nالمقاس : L\nالاسم: Latifa\nالمدينة: الدريوش\nرقم الهاتف: 0664498042\nرقم 2:\nالعنوان: الدريوش\nثمن الطلبية: 299درهم"
)

if st.button("تحويل الطلبات إلى Excel", type="primary", use_container_width=True):
    if not orders_text.strip():
        st.error("لسق الطلبات أولا.")
    elif not template_file:
        st.error("رفع نموذج Amex.xlsx أولا باش نحافظ على نفس الأعمدة والتنسيق.")
    else:
        parsed = parse_orders(orders_text)
        if not parsed:
            st.error("ما لقيتش طلبات قابلة للتحويل. تأكد من النص.")
        else:
            result = make_excel(parsed, template_file.getvalue())
            filename = f"AZNAG_commandes_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
            st.success(f"تم تحويل {len(parsed)} طلب(ات).")
            st.dataframe(parsed, use_container_width=True)
            st.download_button(
                "⬇️ تحميل ملف Excel",
                data=result,
                file_name=filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

st.caption("ملاحظة: المدينة كتتحول للفرنسية حسب قاموس المدن داخل الكود. تقدر تزيد مدن أخرى فـ CITY_MAP.")
