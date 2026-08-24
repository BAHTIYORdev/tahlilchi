"""
Interaktiv dashboard — faylni drag-drop, qidiruv, filtrlash, vizualizatsiya
"""

import streamlit as st
import pandas as pd
import matplotlib.pyplot as plt
from io import BytesIO
from data_loader import load_all, is_individual, valid_chassis, analyze_retention
from build_report import create_export_excel

st.set_page_config(page_title="OSGO Tahlil Dashboard", layout="wide", page_icon="🔍")

# ============================================================
# CUSTOM CSS — dizayn
# ============================================================
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700;800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Inter', sans-serif;
    }

    .stApp {
        background: radial-gradient(circle at top left, #0f1b2d 0%, #0a121f 55%, #060b12 100%);
    }

    .osgo-hero {
        padding: 28px 32px;
        border-radius: 18px;
        background: linear-gradient(135deg, #1a2f4d 0%, #12213a 100%);
        border: 1px solid rgba(93, 156, 255, 0.25);
        box-shadow: 0 8px 30px rgba(0,0,0,0.35);
        margin-bottom: 24px;
    }
    .osgo-hero h1 {
        font-size: 30px;
        font-weight: 800;
        color: #eaf2ff;
        margin: 0;
        letter-spacing: -0.5px;
    }
    .osgo-hero p {
        color: #8fa5c4;
        margin: 6px 0 0 0;
        font-size: 14px;
    }

    .osgo-upload-label {
        color: #cfe0ff;
        font-weight: 600;
        font-size: 15px;
        margin-bottom: 4px;
    }

    div[data-testid="stFileUploader"] {
        border: 1.5px dashed rgba(93, 156, 255, 0.35);
        border-radius: 14px;
        padding: 6px;
        background: rgba(30, 48, 77, 0.35);
    }

    div[data-testid="stMetric"] {
        background: linear-gradient(160deg, #16263f 0%, #101c30 100%);
        border: 1px solid rgba(93, 156, 255, 0.18);
        border-radius: 14px;
        padding: 16px 18px;
        box-shadow: 0 4px 18px rgba(0,0,0,0.25);
    }
    div[data-testid="stMetricLabel"] {
        color: #7fa0d0 !important;
        font-weight: 600 !important;
    }
    div[data-testid="stMetricValue"] {
        color: #f2f7ff !important;
        font-weight: 800 !important;
    }
    div[data-testid="stMetricDelta"] {
        font-weight: 600 !important;
    }

    button[data-baseweb="tab"] {
        background: rgba(20, 33, 54, 0.6);
        border-radius: 10px 10px 0 0;
        color: #8fa5c4;
        font-weight: 600;
        padding: 10px 18px !important;
    }
    button[data-baseweb="tab"][aria-selected="true"] {
        background: linear-gradient(135deg, #2861c9, #1c4a9c);
        color: #ffffff !important;
    }

    div[data-testid="stAlert"] {
        border-radius: 12px;
        border: none;
    }

    div[data-testid="stDataFrame"] {
        border-radius: 12px;
        overflow: hidden;
        border: 1px solid rgba(93, 156, 255, 0.15);
    }

    .stButton > button, .stDownloadButton > button {
        border-radius: 10px;
        font-weight: 700;
        border: none;
        background: linear-gradient(135deg, #2861c9 0%, #1c4a9c 100%);
        color: white;
        padding: 10px 20px;
        transition: all 0.2s ease;
    }
    .stButton > button:hover, .stDownloadButton > button:hover {
        box-shadow: 0 6px 18px rgba(40, 97, 201, 0.45);
        transform: translateY(-1px);
    }

    div[data-testid="stTextInput"] input {
        border-radius: 10px;
        background: rgba(20, 33, 54, 0.6);
        border: 1px solid rgba(93, 156, 255, 0.2);
        color: #eaf2ff;
    }

    .osgo-section {
        color: #eaf2ff;
        font-weight: 700;
        font-size: 20px;
        margin: 8px 0 14px 0;
        padding-left: 10px;
        border-left: 4px solid #2861c9;
    }

    hr {
        border-color: rgba(93, 156, 255, 0.15) !important;
    }
</style>
""", unsafe_allow_html=True)

# ============================================================
# HERO / SARLAVHA
# ============================================================
st.markdown("""
<div class="osgo-hero">
    <h1>🔍 OSGO 2025/2026 — Qayta Mijozlar Tahlili</h1>
    <p>Filial kesimida mijoz va avtomobil retention tahlili — rahbariyat uchun hisobot</p>
</div>
""", unsafe_allow_html=True)

# === FILE UPLOADER ===
st.markdown('<div class="osgo-upload-label">📤 Excel faylni drag-drop qilib tashla yoki tanlang</div>', unsafe_allow_html=True)
uploaded_file = st.file_uploader("ОСГО_2025_2026_7_oylik*.xlsx", type="xlsx", label_visibility="collapsed")

if uploaded_file is None:
    st.warning("⚠️ Iltimos, Excel faylni yuklang")
    st.stop()

# ============================================================
# CACHED DATA FUNKSIYALARI
# Har biri file_bytes bo'yicha keshlanadi — qidiruv qutisiga
# harf kiritilganda ham qayta hisoblanmaydi, faqat birinchi
# marta ishlagach natija saqlanib qoladi.
# ============================================================

@st.cache_data(show_spinner=False)
def get_data(file_bytes):
    excel_file = BytesIO(file_bytes)
    return load_all(excel_file=excel_file, use_cache=False)


@st.cache_data(show_spinner=False)
def get_retention(file_bytes):
    df25, df26 = get_data(file_bytes)
    return analyze_retention(df25, df26)


@st.cache_data(show_spinner=False)
def get_individual_analysis(file_bytes):
    """Jismoniy shaxslar (14-xonali PINFL) bo'yicha barcha kerakli hisob-kitob — bir marta."""
    df25, df26 = get_data(file_bytes)

    ind25_df = df25[is_individual(df25["pinfl"])]
    ind26_df = df26[is_individual(df26["pinfl"])]

    ind25 = ind25_df["pinfl"].unique()
    ind26 = ind26_df["pinfl"].unique()
    repeat = sorted(set(ind25) & set(ind26))

    if repeat:
        c25_counts = ind25_df["pinfl"].value_counts()
        c26_counts = ind26_df["pinfl"].value_counts()
        names25 = ind25_df.groupby("pinfl")["client"].first()

        top20 = pd.DataFrame({
            "PINFL": repeat,
            "Client": [names25.get(p, "-") for p in repeat],
            "2025": c25_counts.reindex(repeat, fill_value=0).astype(int).values,
            "2026": c26_counts.reindex(repeat, fill_value=0).astype(int).values,
        }).nlargest(20, "2026")
    else:
        top20 = pd.DataFrame(columns=["PINFL", "Client", "2025", "2026"])

    return {
        "ind25_df": ind25_df, "ind26_df": ind26_df,
        "ind25": ind25, "ind26": ind26,
        "repeat": repeat, "top20": top20,
    }


@st.cache_data(show_spinner=False)
def get_vehicle_analysis(file_bytes):
    """Avtomobil (kuzov) bo'yicha barcha kerakli hisob-kitob — bir marta."""
    df25, df26 = get_data(file_bytes)

    v25 = valid_chassis(df25)
    v26 = valid_chassis(df26)

    aut25 = v25["chassis"].unique()
    aut26 = v26["chassis"].unique()
    repeat_aut = sorted(set(aut25) & set(aut26))

    owners25 = v25.groupby("chassis")["pinfl"].first()
    owners26 = v26.groupby("chassis")["pinfl"].first()

    if repeat_aut:
        v25_counts = v25["chassis"].value_counts()
        v26_counts = v26["chassis"].value_counts()
        plates25 = v25.groupby("chassis")["plate"].first()
        engines25 = v25.groupby("chassis")["engine"].first()

        top20 = pd.DataFrame({
            "Kuzov": repeat_aut,
            "Plate_2025": [plates25.get(c, "-") for c in repeat_aut],
            "Engine": [engines25.get(c, "-") for c in repeat_aut],
            "Egasi_Almashgan": [
                "Ha" if owners25.get(c) != owners26.get(c) else "Yo'q"
                for c in repeat_aut
            ],
            "2025": v25_counts.reindex(repeat_aut, fill_value=0).astype(int).values,
            "2026": v26_counts.reindex(repeat_aut, fill_value=0).astype(int).values,
        }).nlargest(20, "2026")
    else:
        top20 = pd.DataFrame(columns=["Kuzov", "Plate_2025", "Engine", "Egasi_Almashgan", "2025", "2026"])

    return {
        "v25": v25, "v26": v26,
        "aut25": aut25, "aut26": aut26,
        "repeat_aut": repeat_aut, "top20": top20,
        "owners25": owners25, "owners26": owners26,
    }


# ============================================================
# FAYLNI YUKLASH
# ============================================================
try:
    file_bytes = uploaded_file.read()
    with st.spinner("Fayl o'qilmoqda... (katta hajm bo'lgani uchun biroz vaqt oladi)"):
        df25, df26 = get_data(file_bytes)
    st.success(f"✓ Fayl yuklandi! 2025: {len(df25):,} | 2026: {len(df26):,} polis")
except Exception as e:
    st.error(f"❌ Faylni o'qishda xatolik: {e}")
    st.exception(e)
    st.stop()

# === TABLAR ===
tab1, tab2, tab3, tab4 = st.tabs(["📊 Filiallar", "👤 Jismoniy Shaxslar", "🚗 Avtomobillar", "📈 Retention Tahlili"])

# ------------------------------------------------------------
# TAB 1 — FILIALLAR
# ------------------------------------------------------------
with tab1:
    try:
        st.markdown('<div class="osgo-section">Filial bo\'yicha Polis Soni</div>', unsafe_allow_html=True)

        filial_2025 = df25["branch"].value_counts().sort_index()
        filial_2026 = df26["branch"].value_counts().sort_index()

        branches_sorted = sorted(set(filial_2025.index) | set(filial_2026.index))
        data = []
        for b in branches_sorted:
            c25 = filial_2025.get(b, 0)
            c26 = filial_2026.get(b, 0)
            d = c26 - c25
            p = (d / c25 * 100) if c25 > 0 else (0 if c26 == 0 else 999)
            data.append({"Филиал": b, "2025": c25, "2026": c26, "Farq": d, "%": round(p, 1)})

        df_stat = pd.DataFrame(data)
        st.dataframe(df_stat, use_container_width=True, height=400)

        fig, ax = plt.subplots(figsize=(14, 6))
        fig.patch.set_facecolor('#0a121f')
        ax.set_facecolor('#0f1b2d')
        x = range(len(df_stat))
        ax.bar([i - 0.2 for i in x], df_stat["2025"], width=0.4, label="2025", alpha=0.9, color="#5d9cff")
        ax.bar([i + 0.2 for i in x], df_stat["2026"], width=0.4, label="2026", alpha=0.9, color="#ff9f43")
        ax.set_ylabel("Polis soni", fontsize=12, color="#cfe0ff")
        ax.set_title("Filial bo'yicha taqqoslash (2025 vs 2026)", fontsize=14, fontweight="bold", color="#eaf2ff")
        ax.set_xticks(x)
        ax.set_xticklabels(df_stat["Филиал"], rotation=45, ha="right", fontsize=9, color="#8fa5c4")
        ax.tick_params(colors="#8fa5c4")
        ax.legend(fontsize=11, facecolor="#16263f", labelcolor="#eaf2ff")
        ax.grid(axis="y", alpha=0.15, color="#8fa5c4")
        for spine in ax.spines.values():
            spine.set_color("#2a3f5f")
        plt.tight_layout()
        st.pyplot(fig)
        plt.close(fig)
    except Exception as e:
        st.error(f"❌ Filiallar tahlilida xatolik: {e}")
        st.exception(e)

# ------------------------------------------------------------
# TAB 2 — JISMONIY SHAXSLAR
# ------------------------------------------------------------
with tab2:
    try:
        st.markdown('<div class="osgo-section">Jismoniy Shaxs (14-xonali PINFL) bo\'yicha Qayta Mijozlar</div>', unsafe_allow_html=True)

        with st.spinner("Hisoblanmoqda..."):
            ia = get_individual_analysis(file_bytes)

        col1, col2, col3 = st.columns(3)
        col1.metric("Qayta shaxslar", len(ia["repeat"]))
        col2.metric("2025 jismoniy", len(ia["ind25"]))
        col3.metric("2026 jismoniy", len(ia["ind26"]))

        search_pinfl = st.text_input("PINFL orqali qidirish:", placeholder="Masalan: 30704714180089")

        if search_pinfl:
            if search_pinfl in ia["repeat"]:
                rows25 = ia["ind25_df"][ia["ind25_df"]["pinfl"] == search_pinfl]
                rows26 = ia["ind26_df"][ia["ind26_df"]["pinfl"] == search_pinfl]

                st.write(f"### ✅ Topildi! ({len(rows25)} + {len(rows26)} polis)")

                st.write(f"**2025-yil:** {len(rows25)} ta polis")
                st.dataframe(rows25[["branch", "client", "plate", "premium", "date"]].head(10), use_container_width=True)

                st.write(f"**2026-yil:** {len(rows26)} ta polis")
                st.dataframe(rows26[["branch", "client", "plate", "premium", "date"]].head(10), use_container_width=True)
            else:
                st.error("❌ Bu PINFL qayta sug'urta qilinmadi")

        st.write("---")
        st.write("**Top 20 qayta mijozlar (2026-yil polis soni bo'yicha):**")
        st.dataframe(ia["top20"], use_container_width=True)
    except Exception as e:
        st.error(f"❌ Jismoniy shaxslar tahlilida xatolik: {e}")
        st.exception(e)

# ------------------------------------------------------------
# TAB 3 — AVTOMOBILLAR
# ------------------------------------------------------------
with tab3:
    try:
        st.markdown('<div class="osgo-section">Avtomobil (Kuzov raqami) bo\'yicha Qayta Insurants</div>', unsafe_allow_html=True)

        with st.spinner("Hisoblanmoqda..."):
            va = get_vehicle_analysis(file_bytes)

        col1, col2, col3 = st.columns(3)
        col1.metric("Qayta avtomobillar", len(va["repeat_aut"]))
        col2.metric("2025 avtomobillar", len(va["aut25"]))
        col3.metric("2026 avtomobillar", len(va["aut26"]))

        search_chassis = st.text_input("Kuzov raqami orqali qidirish:", placeholder="Masalan: XWBSA695ERA066553")

        if search_chassis:
            if search_chassis in va["repeat_aut"]:
                rows25 = va["v25"][va["v25"]["chassis"] == search_chassis]
                rows26 = va["v26"][va["v26"]["chassis"] == search_chassis]

                st.write(f"### ✅ Topildi! ({len(rows25)} + {len(rows26)} sug'urta)")

                owner25 = va["owners25"].get(search_chassis, "-")
                owner26 = va["owners26"].get(search_chassis, "-")
                if owner25 != owner26:
                    st.warning(f"⚠️ Egasi almashgan! 2025: {owner25} → 2026: {owner26}")
                else:
                    st.info("✓ Egasi o'zgarmagan")

                st.write(f"**2025-yil:** {len(rows25)} ta sug'urta")
                st.dataframe(rows25[["branch", "client", "plate", "engine", "premium", "date"]].head(10), use_container_width=True)

                st.write(f"**2026-yil:** {len(rows26)} ta sug'urta")
                st.dataframe(rows26[["branch", "client", "plate", "engine", "premium", "date"]].head(10), use_container_width=True)
            else:
                st.error("❌ Bu avtomobil qayta sug'urta qilinmadi")

        st.write("---")
        st.write("**Top 20 eng ko'p qayta avtomobillar:**")
        st.dataframe(va["top20"], use_container_width=True)
    except Exception as e:
        st.error(f"❌ Avtomobillar tahlilida xatolik: {e}")
        st.exception(e)

# ------------------------------------------------------------
# TAB 4 — RETENTION TAHLILI
# ------------------------------------------------------------
with tab4:
    st.markdown('<div class="osgo-section">📈 Filial bo\'yicha Retention (Qayta Kelish) Tahlili</div>', unsafe_allow_html=True)

    try:
        with st.spinner("Retention tahlili hisoblanmoqda..."):
            retention = get_retention(file_bytes)
    except Exception as e:
        st.error(f"❌ Retention tahlilida xatolik: {e}")
        st.exception(e)
        st.stop()

    try:
        s = retention["summary"]

        col1, col2, col3, col4 = st.columns(4)
        col1.metric("Mijoz Retention", f"{s['mijoz_retention_%']}%", f"{s['qayta_mijoz']:,} / {s['mijoz_2025']:,}")
        col2.metric("Avto Retention", f"{s['avto_retention_%']}%", f"{s['qayta_avto']:,} / {s['avto_2025']:,}")
        col3.metric("Avto - o'zi egasida qoldi", f"{s['avto_ozi_egasida']:,}")
        col4.metric("Avto - egasi almashgan", f"{s['avto_egasi_almashgan']:,}")

        st.write("---")
        st.write("**Filial bo'yicha Mijoz (PINFL/INN) Retention:**")
        st.dataframe(retention["branch_client"], use_container_width=True, height=400)

        bc = retention["branch_client"]
        if len(bc) > 0:
            fig1, ax1 = plt.subplots(figsize=(14, 5))
            fig1.patch.set_facecolor('#0a121f')
            ax1.set_facecolor('#0f1b2d')
            x1 = range(len(bc))
            ax1.bar(x1, bc["Retention_%"], color="#2ecc71", alpha=0.9)
            ax1.set_ylabel("Retention %", color="#cfe0ff")
            ax1.set_title("Filial bo'yicha Mijoz Retention foizi", color="#eaf2ff", fontweight="bold")
            ax1.set_xticks(x1)
            ax1.set_xticklabels(bc["Филиал"], rotation=45, ha="right", fontsize=9, color="#8fa5c4")
            ax1.tick_params(colors="#8fa5c4")
            ax1.grid(axis="y", alpha=0.15, color="#8fa5c4")
            for spine in ax1.spines.values():
                spine.set_color("#2a3f5f")
            plt.tight_layout()
            st.pyplot(fig1)
            plt.close(fig1)

        st.write("---")
        st.write("**Filial bo'yicha Avtomobil (Kuzov) Retention:**")
        st.dataframe(retention["branch_vehicle"], use_container_width=True, height=400)

        bv = retention["branch_vehicle"]
        if len(bv) > 0:
            fig2, ax2 = plt.subplots(figsize=(14, 5))
            fig2.patch.set_facecolor('#0a121f')
            ax2.set_facecolor('#0f1b2d')
            x2 = range(len(bv))
            ax2.bar(x2, bv["Retention_%"], color="#ff9f43", alpha=0.9)
            ax2.set_ylabel("Retention %", color="#cfe0ff")
            ax2.set_title("Filial bo'yicha Avtomobil Retention foizi", color="#eaf2ff", fontweight="bold")
            ax2.set_xticks(x2)
            ax2.set_xticklabels(bv["Филиал"], rotation=45, ha="right", fontsize=9, color="#8fa5c4")
            ax2.tick_params(colors="#8fa5c4")
            ax2.grid(axis="y", alpha=0.15, color="#8fa5c4")
            for spine in ax2.spines.values():
                spine.set_color("#2a3f5f")
            plt.tight_layout()
            st.pyplot(fig2)
            plt.close(fig2)

        st.write("---")
        st.write("**Qayta sug'urtalangan avtomobillar: egasi o'zgarganmi?**")
        values = [s["avto_ozi_egasida"], s["avto_egasi_almashgan"]]
        if sum(values) > 0:
            fig3, ax3 = plt.subplots(figsize=(5, 5))
            fig3.patch.set_facecolor('#0a121f')
            labels = ["O'zi egasida qoldi", "Egasi almashgan"]
            ax3.pie(
                values, labels=labels, autopct="%1.1f%%",
                colors=["#5d9cff", "#e74c3c"],
                textprops={"color": "#eaf2ff", "fontweight": "bold"}
            )
            ax3.set_title("Qayta avtomobillar orasida egalik holati", color="#eaf2ff", fontweight="bold")
            st.pyplot(fig3)
            plt.close(fig3)
        else:
            st.info("Qayta sug'urtalangan avtomobil topilmadi")
    except Exception as e:
        st.error(f"❌ Retention grafiklarida xatolik: {e}")
        st.exception(e)

# === FOOTER ===
st.write("---")
st.markdown('<div class="osgo-section">Umumiy Ko\'rsatkichlar</div>', unsafe_allow_html=True)
col1, col2, col3, col4 = st.columns(4)
with col1:
    st.metric("2025 jami", f"{len(df25):,}")
with col2:
    st.metric("2026 jami", f"{len(df26):,}")
with col3:
    st.metric("Farq", f"{len(df26)-len(df25):,}")
with col4:
    st.metric("O'sish %", f"{(len(df26)/len(df25)-1)*100:.1f}%" if len(df25) > 0 else "0%")

# === EXCEL EXPORT ===
st.markdown("---")
st.markdown('<div class="osgo-section">📥 Tahlilni Excel faylga yuklab olish</div>', unsafe_allow_html=True)


@st.cache_data(show_spinner=False)
def build_excel_cached(file_bytes):
    df25, df26 = get_data(file_bytes)
    ia = get_individual_analysis(file_bytes)
    va = get_vehicle_analysis(file_bytes)
    retention_data = get_retention(file_bytes)

    excel_file = create_export_excel(
        df25, df26,
        ia["repeat"], va["repeat_aut"],
        retention_data
    )
    return excel_file.getvalue()


if st.button("📊 Excel faylni tayyorlash", use_container_width=True):
    try:
        with st.spinner("Excel tayyorlanmoqda... (katta hajm bo'lgani uchun biroz vaqt oladi)"):
            excel_bytes = build_excel_cached(file_bytes)
        st.session_state["excel_ready"] = excel_bytes
        st.success("✓ Excel tayyor! Pastdagi tugmani bosing.")
    except Exception as e:
        st.error(f"❌ Excel yaratishda xatolik: {e}")
        st.exception(e)

if "excel_ready" in st.session_state:
    st.download_button(
        label="💾 Excel faylni yuklab olish",
        data=st.session_state["excel_ready"],
        file_name="OSGO_Tahlil_2025_2026.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
        key="download_excel"
    )