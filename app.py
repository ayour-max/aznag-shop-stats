import streamlit as st
import pandas as pd
from io import BytesIO

st.set_page_config(
    page_title="AZNAG SHOP | Statistiques",
    page_icon="📊",
    layout="wide",
)

st.markdown("""
<style>
.block-container {padding-top: 1.2rem; max-width: 1100px;}
h1, h2, h3 {text-align: right;}
div[data-testid="stMetric"] {direction: rtl; text-align: right;}
</style>
""", unsafe_allow_html=True)

st.title("📊 AZNAG SHOP")
st.subheader("إحصائيات الطلبات والمبيعات")
st.write("رفع ملف Excel ديال الطلبات باش تحسب المبيعات وتخرج تقرير.")

file = st.file_uploader("اختار ملف Excel", type=["xlsx", "xls"])

def find_column(columns, candidates):
    normalized = {str(c).strip().lower(): c for c in columns}
    for candidate in candidates:
        if candidate.lower() in normalized:
            return normalized[candidate.lower()]
    return None

if file:
    try:
        df = pd.read_excel(file)
        if df.empty:
            st.warning("الملف خاوي أو ما فيه حتى طلب.")
            st.stop()

        columns = list(df.columns)
        st.success(f"تم تحميل الملف: {file.name} — {len(df)} سطر")

        st.markdown("### اختيار الأعمدة")
        c1, c2 = st.columns(2)

        price_guess = find_column(columns, ["PRIX", "PRICE", "الثمن", "السعر", "TOTAL"])
        qty_guess = find_column(columns, ["QUANTITE", "QUANTITY", "QTE", "الكمية"])
        city_guess = find_column(columns, ["VILLE", "CITY", "المدينة"])
        product_guess = find_column(columns, ["PRODUIT", "PRODUCT", "المنتوج", "المنتج"])
        source_guess = find_column(columns, ["EQUIPE", "SOURCE", "المصدر"])

        price_col = c1.selectbox(
            "عمود الثمن",
            columns,
            index=columns.index(price_guess) if price_guess in columns else 0
        )
        qty_options = ["كل سطر = طلب واحد"] + columns
        qty_col = c2.selectbox(
            "عمود الكمية (اختياري)",
            qty_options,
            index=qty_options.index(qty_guess) if qty_guess in columns else 0
        )

        c3, c4, c5 = st.columns(3)
        city_col = c3.selectbox(
            "المدينة (اختياري)",
            ["بدون"] + columns,
            index=columns.index(city_guess) + 1 if city_guess in columns else 0
        )
        product_col = c4.selectbox(
            "المنتوج (اختياري)",
            ["بدون"] + columns,
            index=columns.index(product_guess) + 1 if product_guess in columns else 0
        )
        source_col = c5.selectbox(
            "المصدر / EQUIPE (اختياري)",
            ["بدون"] + columns,
            index=columns.index(source_guess) + 1 if source_guess in columns else 0
        )

        # Convert prices robustly, including values like "250 DH" or "250,00"
        prices = (
            df[price_col].astype(str)
            .str.replace("DH", "", regex=False)
            .str.replace("dh", "", regex=False)
            .str.replace(" ", "", regex=False)
            .str.replace(",", ".", regex=False)
        )
        df["_PRICE_NUM"] = pd.to_numeric(prices, errors="coerce").fillna(0)

        if qty_col == "كل سطر = طلب واحد":
            df["_QTY_NUM"] = 1
        else:
            df["_QTY_NUM"] = pd.to_numeric(df[qty_col], errors="coerce").fillna(1)

        df["_TOTAL_CALC"] = df["_PRICE_NUM"] * df["_QTY_NUM"]

        # If selected price column is already a total, choose quantity mode accordingly.
        total_sales = float(df["_TOTAL_CALC"].sum())
        order_count = int(len(df))
        total_units = float(df["_QTY_NUM"].sum())
        average_order = total_sales / order_count if order_count else 0

        st.markdown("### الملخص")
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("عدد الطلبات / الأسطر", f"{order_count:,}")
        m2.metric("مجموع الكميات", f"{total_units:,.0f}")
        m3.metric("مجموع المبيعات", f"{total_sales:,.2f} DH")
        m4.metric("متوسط الطلب", f"{average_order:,.2f} DH")

        st.markdown("### تفاصيل الإحصائيات")
        tab1, tab2, tab3, tab4 = st.tabs(["البيانات", "حسب المدينة", "حسب المنتوج", "حسب المصدر"])

        with tab1:
            st.dataframe(df.drop(columns=["_PRICE_NUM", "_QTY_NUM", "_TOTAL_CALC"]), use_container_width=True)

        def group_sales(column):
            result = df.groupby(column, dropna=False)["_TOTAL_CALC"].sum().sort_values(ascending=False)
            result.index = result.index.astype(str)
            return result.rename("المبيعات (DH)").reset_index(names=column)

        with tab2:
            if city_col != "بدون":
                result = group_sales(city_col)
                st.dataframe(result, use_container_width=True)
                st.bar_chart(result.set_index(city_col)["المبيعات (DH)"])
            else:
                st.info("اختار عمود المدينة باش تظهر الإحصائيات.")

        with tab3:
            if product_col != "بدون":
                result = group_sales(product_col)
                st.dataframe(result, use_container_width=True)
                st.bar_chart(result.set_index(product_col)["المبيعات (DH)"])
            else:
                st.info("اختار عمود المنتوج باش تظهر الإحصائيات.")

        with tab4:
            if source_col != "بدون":
                result = group_sales(source_col)
                st.dataframe(result, use_container_width=True)
                st.bar_chart(result.set_index(source_col)["المبيعات (DH)"])
            else:
                st.info("اختار عمود المصدر / EQUIPE باش تظهر الإحصائيات.")

        # Export complete analyzed workbook
        export_df = df.copy()
        export_df["PRIX_CALCULE"] = export_df["_PRICE_NUM"]
        export_df["QUANTITE_CALCULEE"] = export_df["_QTY_NUM"]
        export_df["TOTAL_CALCULE"] = export_df["_TOTAL_CALC"]
        export_df = export_df.drop(columns=["_PRICE_NUM", "_QTY_NUM", "_TOTAL_CALC"])

        summary = pd.DataFrame({
            "Indicateur": ["Nombre de lignes/commandes", "Quantité totale", "Total ventes (DH)", "Panier moyen (DH)"],
            "Valeur": [order_count, total_units, total_sales, average_order],
        })

        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            summary.to_excel(writer, sheet_name="Résumé", index=False)
            export_df.to_excel(writer, sheet_name="Commandes", index=False)
            if city_col != "بدون":
                group_sales(city_col).to_excel(writer, sheet_name="Par ville", index=False)
            if product_col != "بدون":
                group_sales(product_col).to_excel(writer, sheet_name="Par produit", index=False)
            if source_col != "بدون":
                group_sales(source_col).to_excel(writer, sheet_name="Par source", index=False)

        st.download_button(
            "📥 تحميل تقرير Excel",
            data=output.getvalue(),
            file_name="AZNAG_SHOP_STATISTIQUES.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    except Exception as e:
        st.error("وقع خطأ فقراءة الملف. تأكد أنه Excel صحيح وأنه ماشي محمي بكلمة سر.")
        st.caption(f"تفاصيل تقنية: {e}")
else:
    st.info("بدا برفع ملف Excel ديال الطلبات من هنا.")
    st.markdown("""
    **التطبيق كيحسب:**
    - عدد الطلبات والأسطر
    - مجموع الكميات
    - مجموع المبيعات ومتوسط الطلب
    - المبيعات حسب المدينة والمنتوج والمصدر
    - تقرير Excel قابل للتحميل
    """)
