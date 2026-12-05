# -*- coding: utf-8 -*-
"""
AZNAG SHOP — مولّد ملف الطلبيات لشركة الشحن (Streamlit)

التشغيل:
    pip install streamlit pandas openpyxl
    streamlit run app.py

الفكرة: كتنسخ جميع طلبيات واتساب (100 أو أكثر) وكتلصقها مرة وحدة، والتطبيق:
  1) كيقرا كل طلبية ويفرّقها (المصدر Kw/Kha/Min/As/Mlk...، المنتوج، الهاتف، المدينة...)
  2) كيزيد درهم على الثمن، كيحط رقم 2 فـ COMMENTAIRE، كيترجم المدن والمصدر للفرنسية
  3) كيفحص الأخطاء (هاتف ناقص/غالط، رقم مكرر، ثمن 0...) وكيخليك تعدّل مباشرة
  4) كيخرج ملف Excel بنفس تنسيق نموذج شركة الشحن بالضبط
"""
from __future__ import annotations

import hashlib
import io
import json
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

# =============================================================================
# 1) الثوابت
# =============================================================================
COLUMNS = ["DESTINATAIRE", "VILLE", "TELEPHONE", "ADRESSE", "PRIX",
           "EQUIPE", "COMMENTAIRE", "MARCHANDISE"]
EXTRA_COL = "TELEPHONE2"            # عمود مؤقت للهاتف 2 (ما كيتصدّرش)
CONFIG_PATH = Path(__file__).with_name("aznag_config.json")
PHONE_OK = re.compile(r"^0[5-7]\d{8}$")
KNOWN_TEAMS = {"kw", "kha", "min", "as", "mlk"}

# مواصفات ملف شركة الشحن (مأخوذة من النموذج الأصلي)
SHEET_NAME = "Commandes"
HEADER_FILL = "FF2E5395"
COL_WIDTHS = {"A": 18, "B": 16, "C": 14, "D": 28, "E": 10, "G": 14, "H": 32}
HEADER_HEIGHT = 26.85

DEFAULT_CITIES = {
    "الدار البيضاء": "Casablanca", "دار البيضاء": "Casablanca", "الرباط": "Rabat",
    "سلا": "Salé", "تمارة": "Témara", "الصخيرات": "Skhirat", "مراكش": "Marrakech",
    "فاس": "Fès", "مكناس": "Meknès", "طنجة": "Tanger", "تطوان": "Tétouan",
    "أكادير": "Agadir", "وجدة": "Oujda", "القنيطرة": "Kénitra", "آسفي": "Safi",
    "الجديدة": "El Jadida", "المحمدية": "Mohammedia", "بني ملال": "Béni Mellal",
    "الناظور": "Nador", "تازة": "Taza", "سطات": "Settat", "برشيد": "Berrechid",
    "خريبكة": "Khouribga", "العيون": "Laâyoune", "الداخلة": "Dakhla",
    "ورزازات": "Ouarzazate", "زاكورة": "Zagora", "الرشيدية": "Errachidia",
    "أرفود": "Erfoud", "تنغير": "Tinghir", "بركان": "Berkane", "الحسيمة": "Al Hoceïma",
    "العرائش": "Larache", "القصر الكبير": "Ksar El Kébir", "شفشاون": "Chefchaouen",
    "وزان": "Ouezzane", "سيدي قاسم": "Sidi Kacem", "سيدي سليمان": "Sidi Slimane",
    "الخميسات": "Khémisset", "تيفلت": "Tiflet", "الصويرة": "Essaouira",
    "تارودانت": "Taroudant", "إنزكان": "Inezgane", "انزكان": "Inezgane",
    "آيت ملول": "Aït Melloul", "ايت ملول": "Aït Melloul", "القليعة": "El Qliaa",
    "تيزنيت": "Tiznit", "كلميم": "Guelmim", "سيدي إفني": "Sidi Ifni",
    "طانطان": "Tan-Tan", "طاطا": "Tata", "أزرو": "Azrou", "إفران": "Ifrane",
    "خنيفرة": "Khénifra", "الفقيه بن صالح": "Fquih Ben Salah",
    "قلعة السراغنة": "El Kelaâ des Sraghna", "اليوسفية": "Youssoufia",
    "سيدي بنور": "Sidi Bennour", "الزمامرة": "Zemamra", "أزمور": "Azemmour",
    "بوزنيقة": "Bouznika", "بنسليمان": "Benslimane", "النواصر": "Nouaceur",
    "مديونة": "Médiouna", "بوسكورة": "Bouskoura", "وادي زم": "Oued Zem",
    "بوجدور": "Boujdour", "السمارة": "Smara", "تاونات": "Taounate",
    "فكيك": "Figuig", "جرادة": "Jerada", "العروي": "El Aroui", "زايو": "Zaio",
    "دريوش": "Driouch", "الحاجب": "El Hajeb", "صفرو": "Sefrou", "ميدلت": "Midelt",
    "تاوريرت": "Taourirt", "أحفير": "Ahfir", "السعيدية": "Saïdia", "الفنيدق": "Fnideq",
    "المضيق": "M'diq", "مرتيل": "Martil", "أصيلة": "Asilah", "قصبة تادلة": "Kasba Tadla",
    "أزيلال": "Azilal", "دمنات": "Demnate", "سيدي رحال": "Sidi Rahal",
    "عين تاوجطات": "Aïn Taoujdate", "زغنغان": "Zegangan", "بوعرفة": "Bouarfa",
    "سيدي سليمان": "Sidi Slimane", "تيط مليل": "Tit Mellil", "الدروة": "Deroua",
}
CITY_ALIASES = {"casa": "Casablanca", "marrakesh": "Marrakech", "fez": "Fès",
                "tangier": "Tanger", "sale": "Salé", "ain taoujdate": "Aïn Taoujdate"}
DEFAULT_SOURCES = {"انستا": "Insta", "إنستا": "Insta", "انستغرام": "Instagram",
                   "فيسبوك": "Facebook", "واتساب": "WhatsApp", "تيكتوك": "TikTok"}
DEFAULT_PREFIXES = {"MASILYA": "أونصومبل", "YARA": "أونصومبل"}


# =============================================================================
# 2) الإعدادات (كتتحفظ فـ aznag_config.json حدا الملف)
# =============================================================================
@dataclass
class Config:
    price_increment: float = 1.0
    cities: dict = field(default_factory=dict)      # إضافات/تصحيحات ديالك
    sources: dict = field(default_factory=dict)
    prefixes: dict = field(default_factory=dict)    # اسم المنتوج -> بادئة (أونصومبل...)

    @classmethod
    def load(cls) -> "Config":
        try:
            data = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
            return cls(float(data.get("price_increment", 1.0)), data.get("cities", {}),
                       data.get("sources", {}), data.get("prefixes", {}))
        except (OSError, ValueError):
            return cls()

    def save(self) -> bool:
        try:
            CONFIG_PATH.write_text(json.dumps(self.__dict__, ensure_ascii=False, indent=2),
                                   encoding="utf-8")
            return True
        except OSError:
            return False


def dict_to_text(d: dict) -> str:
    return "\n".join(f"{k}={v}" for k, v in d.items())


def text_to_dict(txt: str) -> dict:
    out = {}
    for line in txt.splitlines():
        if "=" in line:
            k, v = line.split("=", 1)
            if k.strip() and v.strip():
                out[k.strip()] = v.strip()
    return out


# =============================================================================
# 3) أدوات النصوص والهواتف
# =============================================================================
_INVISIBLE = dict.fromkeys(map(ord, "\u2060\u200b\u200c\u200d\u200e\u200f\ufeff"
                                     "\u202a\u202b\u202c\u202d\u202e"), None)
_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")
_AR_MARKS = re.compile(r"[\u064B-\u0652\u0640]")
_AR_FOLD = str.maketrans("أإآٱىة", "اااايه")
HAS_ARABIC = re.compile(r"[\u0600-\u06FF]").search


def clean_text(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).translate(_INVISIBLE).replace("\u00a0", " ").translate(_DIGITS)
    s = re.sub(r"\s+", " ", s).strip()
    return "" if s.lower() in ("nan", "none") else s


def norm_ar(s: str) -> str:
    s = _AR_MARKS.sub("", clean_text(s)).translate(_AR_FOLD).lower()
    return re.sub(r"^ال(?=\S)", "", s)


def norm_latin(s: str) -> str:
    s = unicodedata.normalize("NFKD", clean_text(s))
    s = "".join(c for c in s if not unicodedata.combining(c)).lower()
    return re.sub(r"[\s\-']+", " ", s).strip()


_PHONE_RE = re.compile(r"(?:\+?212|0)?[\s.\-]?[5-7](?:[\s.\-]?\d){8}")


def clean_phone(v) -> str:
    d = re.sub(r"\D", "", clean_text(v))
    if d.startswith("212") and len(d) == 12:
        d = "0" + d[3:]
    elif len(d) == 9 and d[0] in "567":
        d = "0" + d
    return d


def extract_phones(v) -> list:
    out = []
    for m in _PHONE_RE.findall(clean_text(v)):
        p = clean_phone(m)
        if p and p not in out:
            out.append(p)
    return out


def parse_price(v):
    if isinstance(v, (int, float)) and not pd.isna(v):
        return float(v)
    m = re.search(r"\d+(?:[.,]\d+)?", clean_text(v).replace(" ", ""))
    return float(m.group().replace(",", ".")) if m else None


# =============================================================================
# 4) الترجمة للفرنسية (المدن والمصدر)
# =============================================================================
def build_lookup(defaults: dict, custom: dict, aliases: dict | None = None) -> dict:
    look = {}
    for src in (defaults, custom):                    # ديالك كيغلب الافتراضي
        for k, v in src.items():
            look[norm_ar(k)] = v
            look[norm_latin(k)] = v
            if not HAS_ARABIC(v):
                look[norm_latin(v)] = v
    for k, v in (aliases or {}).items():
        look.setdefault(norm_latin(k), v)
    return look


def translate(raw, look: dict, titlecase: bool = False) -> str:
    s = clean_text(raw)
    if not s:
        return ""
    for key in (norm_ar(s), norm_latin(s)):
        if key in look:
            return look[key]
    if titlecase and not HAS_ARABIC(s) and (s.islower() or s.isupper()):
        return s.title()
    return s


# =============================================================================
# 5) قراءة الطلبيات الملصوقة
# =============================================================================
_WA_PREFIX = re.compile(r"^\[[^\]]{3,40}\]\s*[^:\[\]]{1,40}:\s*")   # [12:30, 05/12/2026] Nom:
_TAG = re.compile(r"^[A-Za-z][A-Za-z0-9 ]{0,14}$")                  # Kw, Kha2, kha insta


def _field(key: str):
    k = re.sub(r"\s+", " ", re.sub(r"[^\w\s]", "", key)).strip()
    if "ثمن" in k or "السعر" in k: return "price"
    if ("المنتوج" in k or "المنتج" in k) and "اسم" in k: return "product"
    if "عدد" in k or "الكمية" in k: return "qty"
    if "اللون" in k: return "color"
    if "المقاس" in k: return "size"
    if k.startswith("رقم") and re.search(r"2|ثاني", k): return "phone2"
    if "هاتف" in k or k.startswith("رقم"): return "phone"
    if "المدينة" in k: return "city"
    if "العنوان" in k: return "address"
    if k == "اسم" or k.startswith("الاسم"): return "name"
    return None


def _team_like(line: str) -> bool:
    first = re.sub(r"\d+$", "", line.split()[0].lower())
    return first in KNOWN_TEAMS


def split_orders(text: str) -> list:
    """كيفرّق النص لطلبيات. بداية طلبية جديدة كتعرف من: سطر المصدر، سطر AⵣNAG SHOP،
    أو تكرار نفس الخانة — حتى إلى ما كان حتى فاصل بين الطلبيات."""
    recs, rec, last = [], {"team": ""}, None

    def flush():
        nonlocal rec, last
        if len(rec) > 1:
            recs.append(rec)
        rec, last = {"team": ""}, None

    for raw in text.replace("\r", "").split("\n"):
        line = _WA_PREFIX.sub("", raw.translate(_INVISIBLE))
        line = re.sub(r"^[\W_]+", "", line).strip()
        if not line:
            continue
        if "SHOP" in line.upper() or "AZNAG" in line.upper().replace("ⵣ", "Z"):
            flush()
            continue
        if ":" not in line and "：" not in line:
            has_fields = len(rec) > 1
            if _TAG.match(line) and (last in (None, "price") or _team_like(line)):
                if has_fields:
                    flush()
                rec["team"] = line
            elif not has_fields:
                if len(line) <= 25:
                    rec["team"] = line                # مصدر بالعربية
            elif last:
                rec[last] += " " + line               # تكملة العنوان فسطر ثاني
            continue
        key, val = re.split(r"[:：]", line, maxsplit=1)
        f = _field(key)
        if not f:
            continue
        if f in rec:
            flush()
        rec[f] = clean_text(val)
        last = f
    flush()
    return recs


def parse_orders(text: str, cfg: Config) -> pd.DataFrame:
    prefixes = {k.upper(): v for k, v in {**DEFAULT_PREFIXES, **cfg.prefixes}.items()}
    rows = []
    for r in split_orders(text):
        prod = r.get("product", "")
        goods = " ".join(x for x in (prefixes.get(prod.upper(), ""), prod) if x)
        if r.get("size"):
            goods += f" ({r['size']})"
        if r.get("color"):
            goods += f" {r['color']}"
        qty = re.search(r"\d+", r.get("qty", "1"))
        if qty and int(qty.group()) > 1:
            goods += f" (عدد {int(qty.group())})"
        rows.append({
            "DESTINATAIRE": r.get("name", ""), "VILLE": r.get("city", ""),
            "TELEPHONE": r.get("phone", ""), "ADRESSE": r.get("address", ""),
            "PRIX": parse_price(r.get("price", "")), "EQUIPE": r.get("team", ""),
            "COMMENTAIRE": "", "MARCHANDISE": goods.strip(), EXTRA_COL: r.get("phone2", ""),
        })
    return pd.DataFrame(rows, columns=COLUMNS + [EXTRA_COL])


# =============================================================================
# 6) التحويل النهائي + الفحص + التصدير
# =============================================================================
def finalize(df: pd.DataFrame, cfg: Config) -> pd.DataFrame:
    """كيطبّق: +درهم، الهاتف 2 فـ COMMENTAIRE، المدن والمصدر بالفرنسية."""
    d = df.copy()
    d.columns = [str(c).strip().upper() for c in d.columns]
    for c in COLUMNS + [EXTRA_COL]:
        if c not in d.columns:
            d[c] = ""
    cities = build_lookup(DEFAULT_CITIES, cfg.cities, CITY_ALIASES)
    sources = build_lookup(DEFAULT_SOURCES, cfg.sources)
    out = []
    for _, r in d.iterrows():
        phones = extract_phones(r["TELEPHONE"])
        phone1 = phones[0] if phones else clean_phone(r["TELEPHONE"])
        phone2 = clean_phone(r[EXTRA_COL]) or (phones[1] if len(phones) > 1 else "")
        comment = clean_text(r["COMMENTAIRE"])
        if phone2 and phone2 not in comment:
            comment = " | ".join(x for x in (phone2, comment) if x)
        price = parse_price(r["PRIX"])
        price = 0 if not price else price + cfg.price_increment
        out.append({
            "DESTINATAIRE": clean_text(r["DESTINATAIRE"]),
            "VILLE": translate(r["VILLE"], cities, titlecase=True),
            "TELEPHONE": phone1, "ADRESSE": clean_text(r["ADRESSE"]),
            "PRIX": int(price) if float(price).is_integer() else price,
            "EQUIPE": translate(r["EQUIPE"], sources),
            "COMMENTAIRE": comment, "MARCHANDISE": clean_text(r["MARCHANDISE"]),
        })
    return pd.DataFrame(out, columns=COLUMNS)


def validate(df: pd.DataFrame) -> pd.DataFrame:
    """كيرجع جدول بالملاحظات قبل ما ترفع الملف لشركة الشحن."""
    df = df.reset_index(drop=True)
    phones = df["TELEPHONE"].map(clean_phone)
    dups = set(phones[phones.duplicated(keep=False) & (phones != "")])
    issues = []
    for i, r in df.iterrows():
        def add(col, msg):
            issues.append({"#": i + 1, "DESTINATAIRE": clean_text(r["DESTINATAIRE"]),
                           "الحقل": col, "المشكل": msg})
        if not clean_text(r["DESTINATAIRE"]): add("DESTINATAIRE", "الاسم خاوي")
        if not phones[i]: add("TELEPHONE", "الهاتف خاوي")
        elif not PHONE_OK.match(phones[i]): add("TELEPHONE", f"رقم غير عادي: {phones[i]}")
        if phones[i] in dups: add("TELEPHONE", "رقم مكرر — طلبية مكررة؟")
        if not parse_price(r["PRIX"]): add("PRIX", "الثمن 0 أو خاوي")
        city = clean_text(r["VILLE"])
        if not city: add("VILLE", "المدينة خاوية")
        elif HAS_ARABIC(city): add("VILLE", "المدينة باقة بالعربية")
        if not clean_text(r["ADRESSE"]): add("ADRESSE", "العنوان خاوي")
        if not clean_text(r["EQUIPE"]): add("EQUIPE", "المصدر خاوي")
        elif HAS_ARABIC(clean_text(r["EQUIPE"])): add("EQUIPE", "المصدر بالعربية")
        if not clean_text(r["MARCHANDISE"]): add("MARCHANDISE", "المنتوج خاوي")
    return pd.DataFrame(issues, columns=["#", "DESTINATAIRE", "الحقل", "المشكل"])


def build_xlsx(df: pd.DataFrame) -> bytes:
    """كيصاوب ملف Excel بنفس مواصفات نموذج شركة الشحن (الأعمدة، الخط، الألوان، العرض...)."""
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_NAME
    centered = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.append(COLUMNS)
    for c in ws[1]:
        c.font = Font(name="Arial", size=11, bold=True, color="FFFFFFFF")
        c.fill = PatternFill("solid", fgColor=HEADER_FILL)
        c.alignment = centered
    ws.row_dimensions[1].height = HEADER_HEIGHT

    for rec in df.reindex(columns=COLUMNS).to_dict("records"):
        price = parse_price(rec["PRIX"]) or 0
        row = [clean_text(rec[c]) or None for c in COLUMNS]
        row[2] = clean_phone(rec["TELEPHONE"]) or None
        row[4] = int(price) if float(price).is_integer() else price
        ws.append(row)
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for c in row:
            c.font = Font(name="Arial", size=11)
            c.alignment = centered
        row[2].number_format = "@"                  # الهاتف نص (باش يبقى الصفر)
    for col, w in COL_WIDTHS.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:H{max(ws.max_row, 2)}"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# =============================================================================
# 7) الواجهة
# =============================================================================
def render_batch(raw: pd.DataFrame, cfg: Config, file_stem: str, key: str) -> None:
    final = finalize(raw, cfg)
    final.index = range(1, len(final) + 1)

    by_team = final["EQUIPE"].replace("", "(بلا مصدر)").value_counts()
    st.success(f"✅ {len(final)} طلبية — " + " | ".join(f"{k}: {v}" for k, v in by_team.items()))

    unmapped = sorted({c for c in final["VILLE"] if HAS_ARABIC(c)})
    if unmapped:
        with st.form(f"cities_{key}"):
            st.warning("مدن ما عندناش ترجمتها — كتب الاسم بالفرنسية وغادي تتحفظ للمرات الجاية:")
            answers = {c: st.text_input(c) for c in unmapped}
            if st.form_submit_button("💾 حفظ الترجمة"):
                new = {c: v.strip() for c, v in answers.items() if v.strip()}
                if new:
                    saved = Config.load()
                    saved.cities.update(new)
                    saved.save()
                    st.rerun()

    st.subheader("✏️ راجع الجدول (تقدر تعدّل أي خانة)")
    edited = st.data_editor(final, num_rows="dynamic", use_container_width=True,
                            key=f"editor_{key}",
                            column_config={"PRIX": st.column_config.NumberColumn("PRIX", step=1)})
    edited = edited.reset_index(drop=True)

    issues = validate(edited)
    c1, c2, c3 = st.columns(3)
    c1.metric("عدد الطلبيات", len(edited))
    c2.metric("مجموع الثمن", f"{int(pd.to_numeric(edited['PRIX'], errors='coerce').fillna(0).sum())} DH")
    c3.metric("ملاحظات", len(issues))
    if len(issues):
        st.warning("عندك ملاحظات خاص تراجعها قبل ما ترفع الملف:")
        st.dataframe(issues, use_container_width=True, hide_index=True)
    else:
        st.success("كلشي مزيان ✔️ الملف جاهز لشركة الشحن")

    st.download_button("⬇️ تنزيل ملف Excel", data=build_xlsx(edited),
                       file_name=f"{file_stem or 'Commandes'}.xlsx", type="primary",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def main() -> None:
    st.set_page_config(page_title="AZNAG SHOP — Commandes", page_icon="📦", layout="wide")
    st.title("📦 AZNAG SHOP — ملف الطلبيات لشركة الشحن")
    saved = Config.load()

    with st.sidebar:
        st.header("⚙️ الإعدادات")
        inc = st.number_input("الزيادة على الثمن (درهم)", value=float(saved.price_increment), step=1.0)
        with st.expander("📚 القواميس (سطر لكل ترجمة: كلمة=ترجمة)"):
            cities = st.text_area("مدن", dict_to_text(saved.cities), height=120,
                                  placeholder="سيدي بنور=Sidi Bennour")
            sources = st.text_area("مصدر", dict_to_text(saved.sources), height=80,
                                   placeholder="انستا=Insta")
            prefixes = st.text_area("بادئة المنتوج", dict_to_text(saved.prefixes), height=80,
                                    placeholder="ASSEL=أونصومبل")
        cfg = Config(inc, text_to_dict(cities), text_to_dict(sources), text_to_dict(prefixes))
        if st.button("💾 حفظ الإعدادات"):
            st.success("تحفظات") if cfg.save() else st.error("ما قدرتش نحفظ الملف")

    tab_paste, tab_upload = st.tabs(["📋 لصق الطلبيات", "📁 رفع ملف Excel"])

    with tab_paste:
        text = st.text_area("انسخ جميع الطلبيات والصقها هنا دفعة واحدة", height=380)
        stem = st.text_input("سمية الملف", value=f"Commandes-{date.today():%d-%m-%Y}")
        if text.strip():
            raw = parse_orders(text, cfg)
            if raw.empty:
                st.error("ما لقيت حتى طلبية فالنص الملصوق.")
            else:
                digest = hashlib.md5((text + str(cfg.__dict__)).encode()).hexdigest()[:10]
                render_batch(raw, cfg, stem, f"paste_{digest}")

    with tab_upload:
        up = st.file_uploader("ملف دفعة بنفس الأعمدة", type=["xlsx", "xls"])
        if up:
            df = pd.read_excel(up, dtype=str)
            df.columns = [str(c).strip().upper() for c in df.columns]
            missing = [c for c in COLUMNS if c not in df.columns]
            if missing:
                st.error("أعمدة ناقصة: " + ", ".join(missing))
            else:
                digest = hashlib.md5(up.getvalue() + str(cfg.__dict__).encode()).hexdigest()[:10]
                render_batch(df, cfg, up.name.rsplit(".", 1)[0] + "_traite", f"file_{digest}")


if __name__ == "__main__":
    main()
