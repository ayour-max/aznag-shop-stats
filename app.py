# -*- coding: utf-8 -*-
"""
AZNAG SHOP - معالجة دفعة الطلبيات (Streamlit)
تشغيل:   streamlit run app.py
المتطلبات: pip install streamlit pandas openpyxl

الخطوات اللي كيديرها التطبيق على كل دفعة:
  1) زيادة درهم (أو المبلغ لي تختار) على PRIX
  2) نقل رقم الهاتف 2 إلى خانة COMMENTAIRE
  3) تحويل VILLE (المدن) و EQUIPE (المصدر) إلى الفرنسية
  4) تنزيل ملف Excel جاهز بنفس تنسيق الملف الأصلي
"""
import io
import re
import unicodedata

import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

# ----------------------------------------------------------------------------
# قواميس التحويل  (زيد فيها أي مدينة/مصدر جديد، أو عدّلها من الواجهة)
# ----------------------------------------------------------------------------
CITIES_AR_TO_FR = {
    "الدار البيضاء": "Casablanca", "دار البيضاء": "Casablanca", "الدارالبيضاء": "Casablanca",
    "مراكش": "Marrakech", "الرباط": "Rabat", "سلا": "Salé", "طنجة": "Tanger",
    "فاس": "Fès", "مكناس": "Meknès", "أكادير": "Agadir", "اكادير": "Agadir",
    "وجدة": "Oujda", "القنيطرة": "Kénitra", "تطوان": "Tétouan", "تطؤان": "Tétouan",
    "آسفي": "Safi", "اسفي": "Safi", "الجديدة": "El Jadida", "الصويرة": "Essaouira",
    "بني ملال": "Béni Mellal", "خريبكة": "Khouribga", "الناظور": "Nador",
    "تازة": "Taza", "العيون": "Laâyoune", "الداخلة": "Dakhla", "ورزازات": "Ouarzazate",
    "زاكورة": "Zagora", "أرفود": "Erfoud", "ارفود": "Erfoud", "الرشيدية": "Errachidia",
    "المحمدية": "Mohammedia", "سطات": "Settat", "برشيد": "Berrechid",
    "الحسيمة": "Al Hoceïma", "تمارة": "Témara", "العرائش": "Larache",
    "بركان": "Berkane", "تارودانت": "Taroudant", "قلعة السراغنة": "Kelâat Sraghna",
    "الفقيه بن صالح": "Fquih Ben Salah", "خنيفرة": "Khénifra", "ازرو": "Azrou",
    "أزرو": "Azrou", "إفران": "Ifrane", "الخميسات": "Khémisset", "سيدي قاسم": "Sidi Kacem",
    "سيدي سليمان": "Sidi Slimane", "وزان": "Ouezzane", "شفشاون": "Chefchaouen",
    "تنغير": "Tinghir", "طاطا": "Tata", "كلميم": "Guelmim", "سيدي إفني": "Sidi Ifni",
    "عين تاوجطات": "Aïn Taoujdate", "زغنغان": "Zegangan",
}
# تصحيح كتابات لاتينية شائعة (مفتاح بحروف صغيرة بدون تشكيل)
CITIES_FR_FIX = {
    "casa": "Casablanca", "casablanca": "Casablanca", "marrakech": "Marrakech",
    "marrakesh": "Marrakech", "tanger": "Tanger", "tangier": "Tanger", "fes": "Fès",
    "fez": "Fès", "meknes": "Meknès", "sale": "Salé", "kenitra": "Kénitra",
    "tetouan": "Tétouan", "el jadida": "El Jadida", "eljadida": "El Jadida",
    "ain taoujdate": "Aïn Taoujdate", "beni mellal": "Béni Mellal",
    "zegangan": "Zegangan", "agadir": "Agadir",
    "oujda": "Oujda", "safi": "Safi", "erfoud": "Erfoud", "zagora": "Zagora",
    "rabat": "Rabat",
}
# المصدر (عمود EQUIPE). المفتاح بحروف صغيرة.
SOURCES_FIX = {   # كيحوّل غير الكلمات العربية. الرموز اللاتينية (Kw, Kha, min insta...) كتبقى كيف هي
    "خديجة": "Kha", "مريم": "Min", "انستا": "Insta", "إنستا": "Insta",
    "انستغرام": "Instagram", "فيسبوك": "Facebook", "واتساب": "WhatsApp",
    "تيكتوك": "TikTok",
}
# بادئة نوع المنتوج (اسم المنتوج بحروف كبيرة -> الكلمة العربية اللي كتتكتب قبلو)
PRODUCT_PREFIX = {"MASILYA": "أونصومبل", "YARA": "أونصومبل"}

REQUIRED = ["DESTINATAIRE", "VILLE", "TELEPHONE", "ADRESSE", "PRIX",
            "EQUIPE", "COMMENTAIRE", "MARCHANDISE"]


# ----------------------------------------------------------------------------
# دوال مساعدة
# ----------------------------------------------------------------------------
def _norm(s: str) -> str:
    s = unicodedata.normalize("NFKD", str(s))
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s).strip().lower()


def _is_empty(v) -> bool:
    return v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip() in ("", "nan", "None")


def clean_phone(v) -> str:
    """يرجع رقم مغربي نظيف (10 أرقام تبدأ بـ 0) أو النص كما هو."""
    if _is_empty(v):
        return ""
    d = re.sub(r"\D", "", str(v))
    if d.startswith("212") and len(d) == 12:
        d = "0" + d[3:]
    elif len(d) == 9 and d[0] in "567":
        d = "0" + d
    return d


def extract_phones(v) -> list:
    """كيجمع كل الأرقام الموجودة في خلية وحدة (مفصولة بـ / - , مسافة...)."""
    if _is_empty(v):
        return []
    txt = str(v)
    found = re.findall(r"(?:\+?212|0)?[\s.\-]?[5-7](?:[\s.\-]?\d){8}", txt)
    out = []
    for f in found:
        p = clean_phone(f)
        if p and p not in out:
            out.append(p)
    return out


def city_to_fr(v, extra: dict) -> str:
    if _is_empty(v):
        return ""
    s = str(v).strip()
    key_ar = re.sub(r"\s+", " ", s)
    if key_ar in extra:
        return extra[key_ar]
    if key_ar in CITIES_AR_TO_FR:
        return CITIES_AR_TO_FR[key_ar]
    k = _norm(s)
    for src in (extra, CITIES_FR_FIX):
        for kk, vv in src.items():
            if _norm(kk) == k:
                return vv
    return s.title() if s.isascii() else s


def source_to_fr(v, extra: dict) -> str:
    if _is_empty(v):
        return ""
    s = str(v).strip()
    k = _norm(s)
    for src in (extra, SOURCES_FIX):
        for kk, vv in src.items():
            if _norm(kk) == k:
                return vv
    return s


def process(df: pd.DataFrame, add_price: float, extra_cities: dict,
            extra_sources: dict, comment_prefix: str, phone2_col: str | None):
    df = df.copy()
    df.columns = [str(c).strip().upper() for c in df.columns]
    missing = [c for c in REQUIRED if c not in df.columns]
    if missing:
        raise ValueError(f"أعمدة ناقصة في الملف: {', '.join(missing)}")

    # 1) الثمن + الزيادة
    df["PRIX"] = pd.to_numeric(df["PRIX"], errors="coerce").fillna(0) + add_price
    df["PRIX"] = df["PRIX"].apply(lambda x: int(x) if float(x).is_integer() else x)

    # 2) الهاتف 1 يبقى فـ TELEPHONE، الهاتف 2 يتحط فـ COMMENTAIRE
    tel1, comments = [], []
    for _, row in df.iterrows():
        phones = extract_phones(row["TELEPHONE"])
        com_raw = "" if _is_empty(row["COMMENTAIRE"]) else str(row["COMMENTAIRE"]).strip()
        p2 = ""
        if phone2_col and phone2_col in df.columns and not _is_empty(row[phone2_col]):
            p2 = clean_phone(row[phone2_col])
        if not p2 and len(phones) > 1:
            p2 = phones[1]
        first = phones[0] if phones else clean_phone(row["TELEPHONE"])
        parts = []
        if p2 and p2 not in com_raw:
            parts.append(f"{comment_prefix}{p2}")
        if com_raw:
            parts.append(com_raw)
        tel1.append(first)
        comments.append(" | ".join(parts))
    df["TELEPHONE"] = tel1
    df["COMMENTAIRE"] = comments

    # 3) الفرنسية
    df["VILLE"] = df["VILLE"].apply(lambda v: city_to_fr(v, extra_cities))
    df["EQUIPE"] = df["EQUIPE"].apply(lambda v: source_to_fr(v, extra_sources))
    return df[REQUIRED]


def to_excel_bytes(df: pd.DataFrame, template_bytes: bytes | None) -> bytes:
    """كيكتب النتيجة. إلا كان الملف الأصلي موجود كيحافظ على تنسيقو."""
    if template_bytes:
        wb = load_workbook(io.BytesIO(template_bytes))
        ws = wb.worksheets[0]
        header = {str(c.value).strip().upper(): c.column for c in ws[1] if c.value}
        style_row = {col: ws.cell(row=2, column=idx) for col, idx in header.items()}
        ws.delete_rows(2, ws.max_row)
        for r, rec in enumerate(df.to_dict("records"), start=2):
            for col, val in rec.items():
                if col not in header:
                    continue
                cell = ws.cell(row=r, column=header[col], value=val)
                src = style_row.get(col)
                if src is not None and src.has_style:
                    cell._style = src._style
        # ملاحظة: delete_rows كيمسح تنسيق السطر 2 — نعاود نطبقو
        out = io.BytesIO()
        wb.save(out)
        return out.getvalue()

    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        df.to_excel(xw, index=False, sheet_name="Commandes")
        ws = xw.sheets["Commandes"]
        for c in ws[1]:
            c.font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="2E5395")
            c.alignment = Alignment(horizontal="center")
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.font = Font(name="Arial", size=11)
                c.alignment = Alignment(horizontal="center", wrap_text=True)
        for col, w in zip("ABCDEFGH", [18, 16, 14, 28, 10, 10, 14, 32]):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A2"
    return out.getvalue()


# ----------------------------------------------------------------------------
# قراءة الطلبيات الملصوقة من واتساب
# ----------------------------------------------------------------------------
_INVIS = dict.fromkeys(map(ord, "\u2060\u200b\u200c\u200d\u200e\u200f\ufeff\u202a\u202b\u202c\u202d\u202e"), None)
_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")


def _field(key: str):
    k = re.sub(r"[^\w\s]", "", key).strip()
    k = re.sub(r"\s+", " ", k)
    if "ثمن" in k: return "price"
    if "المنتوج" in k and "اسم" in k: return "product"
    if "عدد" in k: return "qty"
    if "اللون" in k: return "color"
    if "المقاس" in k: return "size"
    if k.startswith("رقم") and re.search(r"2|ثاني", k): return "phone2"
    if "هاتف" in k: return "phone"
    if "المدينة" in k: return "city"
    if "العنوان" in k: return "address"
    if k in ("الاسم", "اسم"): return "name"
    return None


_WA_PREFIX = re.compile(r"^\[[^\]]{3,40}\]\s*[^:\[\]]{1,40}:\s*")   # [12:30, 05/12/2026] Nom:
_TAG = re.compile(r"^[A-Za-z][A-Za-z0-9 ]{0,14}$")                      # Kw, Kha, Min, As, Mlk, kha insta


def parse_orders(text: str) -> pd.DataFrame:
    """كيقرا عدد كبير من الطلبيات ملصوقة مرة وحدة.
    بداية طلبية جديدة كتعرف من: سطر المصدر (Kw/Kha/Min/As/Mlk...)، أو سطر AⵣNAG SHOP،
    أو تكرار نفس الخانة (مثلا اسم المنتوج) — حتى إلى ما كانش الفاصل."""
    recs, rec, last = [], {"team": ""}, None

    def flush():
        nonlocal rec, last
        if len(rec) > 1:
            recs.append(rec)
        rec, last = {"team": ""}, None

    for raw in text.replace("\r", "").split("\n"):
        line = _WA_PREFIX.sub("", raw.translate(_INVIS))
        line = re.sub(r"^[\W_]+", "", line).strip()
        if not line:
            continue
        up = line.upper()
        if "SHOP" in up or "AZNAG" in up.replace("ⵣ", "Z"):
            flush()
            continue
        if ":" not in line and "：" not in line:
            has_fields = len(rec) > 1
            if _TAG.match(line):
                if has_fields:
                    flush()                      # سطر مصدر بعد المعلومات = طلبية جديدة
                rec["team"] = line
            elif not has_fields:
                if len(line) <= 25:
                    rec["team"] = line           # مصدر بالعربية
            elif last:
                rec[last] += " " + line          # تكملة العنوان فسطر ثاني
            continue
        key, val = re.split(r"[:：]", line, maxsplit=1)
        f = _field(key)
        if not f:
            continue
        if f in rec:
            flush()                              # نفس الخانة تعاودات = طلبية جديدة
        rec[f] = val.translate(_DIGITS).strip()
        last = f
    flush()

    rows = []
    for rec in recs:
        m = re.search(r"\d+(?:[.,]\d+)?", rec.get("price", ""))
        price = float(m.group().replace(",", ".")) if m else 0
        q = re.search(r"\d+", rec.get("qty", "1"))
        qty = int(q.group()) if q else 1
        prod = rec.get("product", "").strip()
        pre = PRODUCT_PREFIX.get(prod.upper(), "")
        march = " ".join(x for x in [pre, prod] if x)
        if rec.get("size"):
            march += f" ({rec['size'].strip()})"
        if rec.get("color"):
            march += f" {rec['color'].strip()}"
        if qty > 1:
            march += f" (عدد {qty})"
        rows.append({
            "DESTINATAIRE": rec.get("name", ""), "VILLE": rec.get("city", ""),
            "TELEPHONE": clean_phone(rec.get("phone", "")), "ADRESSE": rec.get("address", ""),
            "PRIX": price, "EQUIPE": rec.get("team", ""), "COMMENTAIRE": "",
            "MARCHANDISE": march.strip(), "TELEPHONE2": clean_phone(rec.get("phone2", "")),
        })
    return pd.DataFrame(rows)


# ----------------------------------------------------------------------------
# الواجهة
# ----------------------------------------------------------------------------
st.set_page_config(page_title="AZNAG SHOP - معالجة الدفعة", page_icon="📦", layout="wide")
st.title("📦 AZNAG SHOP — معالجة دفعة الطلبيات")

with st.sidebar:
    st.header("⚙️ الإعدادات")
    add_price = st.number_input("الزيادة على الثمن (درهم)", value=1.0, step=1.0)
    comment_prefix = st.text_input("بادئة قبل الهاتف 2 في التعليق (اختياري)", value="")
    phone2_col = st.text_input("اسم عمود الهاتف 2 (إلى كان موجود)", value="TELEPHONE2")
    st.caption("إلى ما كاينش هاد العمود، التطبيق كيجيب الرقم الثاني من خانة TELEPHONE أو COMMENTAIRE.")
    st.subheader("قواميس إضافية")
    st.caption("سطر لكل تحويل بهاد الشكل:  الكلمة=الترجمة")
    cities_txt = st.text_area("مدن", placeholder="سيدي بنور=Sidi Bennour", height=100)
    sources_txt = st.text_area("مصدر", placeholder="انستا=Insta", height=100)


def parse_map(txt: str) -> dict:
    d = {}
    for line in txt.splitlines():
        if "=" in line:
            a, b = line.split("=", 1)
            if a.strip() and b.strip():
                d[a.strip()] = b.strip()
    return d


ar = re.compile(r"[\u0600-\u06FF]")


def show_result(df_out, base, template=None):
    st.subheader("النتيجة")
    st.dataframe(df_out, use_container_width=True)
    bad_c = sorted({v for v in df_out["VILLE"] if ar.search(str(v))})
    bad_s = sorted({v for v in df_out["EQUIPE"] if ar.search(str(v))})
    if bad_c:
        st.warning("مدن باقة بالعربية، زيدها فالقاموس: " + " ، ".join(bad_c))
    if bad_s:
        st.warning("مصادر باقة بالعربية، زيدها فالقاموس: " + " ، ".join(bad_s))
    c1, c2, c3 = st.columns(3)
    c1.metric("عدد الطلبيات", len(df_out))
    c2.metric("مجموع الثمن", f"{int(df_out['PRIX'].sum())} DH")
    c3.metric("طلبيات بهاتف 2", int((df_out["COMMENTAIRE"].str.len() > 0).sum()))
    st.download_button(
        "⬇️ تنزيل الملف الجاهز", data=to_excel_bytes(df_out, template),
        file_name=f"{base}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )


tab1, tab2 = st.tabs(["📋 لصق الطلبيات", "📁 رفع ملف Excel"])

with tab1:
    txt = st.text_area("Colle ici toutes les commandes — لصق جميع الطلبيات هنا", height=350)
    fname = st.text_input("سمية الملف", value="Commandes")
    if txt.strip():
        parsed = parse_orders(txt)
        if parsed.empty:
            st.error("ما لقيت حتى طلبية فالنص الملصوق.")
        else:
            by_team = parsed["EQUIPE"].replace("", "(بلا مصدر)").value_counts()
            st.success(f"✅ {len(parsed)} طلبية — " + " | ".join(f"{k}: {v}" for k, v in by_team.items()))
            miss = parsed[(parsed["TELEPHONE"] == "") | (parsed["PRIX"] == 0) | (parsed["DESTINATAIRE"] == "")]
            if len(miss):
                st.warning(f"{len(miss)} طلبية ناقصة (هاتف/ثمن/اسم): " + " ، ".join(
                    str(i + 1) for i in miss.index))
            try:
                out = process(parsed, add_price, parse_map(cities_txt), parse_map(sources_txt),
                              comment_prefix, "TELEPHONE2")
                show_result(out, fname.strip() or "Commandes")
            except Exception as e:
                st.error(str(e))

with tab2:
    up = st.file_uploader("ارفع ملف الدفعة (Excel)", type=["xlsx", "xls"])
    if up:
        raw = up.getvalue()
        try:
            out = process(pd.read_excel(io.BytesIO(raw), dtype={"TELEPHONE": str}),
                          add_price, parse_map(cities_txt), parse_map(sources_txt),
                          comment_prefix, phone2_col.strip().upper() or None)
            show_result(out, up.name.rsplit(".", 1)[0] + "_traite",
                        raw if up.name.lower().endswith("xlsx") else None)
        except Exception as e:
            st.error(str(e))
    else:
        st.info("الأعمدة المطلوبة: " + " | ".join(REQUIRED))
