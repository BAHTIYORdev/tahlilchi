import sys
import traceback
import logging
from io import BytesIO
from datetime import datetime

import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go

# ========== LOGGING SOZLAMASI ==========
logging.basicConfig(
    filename="app_debug.log",
    level=logging.DEBUG,
    format="%(asctime)s [%(levelname)s] %(message)s",
    encoding="utf-8",
)
logger = logging.getLogger(__name__)

def log_uncaught_exceptions(exctype, value, tb):
    tb_text = "".join(traceback.format_exception(exctype, value, tb))
    logger.error(f"UNCAUGHT EXCEPTION:\n{tb_text}")

sys.excepthook = log_uncaught_exceptions

try:
    st.set_page_config(
        page_title="Sug'urta Tahlilchi Pro",
        page_icon="📊",
        layout="wide",
        initial_sidebar_state="expanded"
    )

    # ========== CSS STILLAR ==========
    st.markdown("""
    <style>
        :root {
            --paper: #EFF2EA;
            --paper-raised: #FFFFFF;
            --ink: #16241F;
            --teal: #2F6E63;
            --accent: #E1992E;
        }
        html, body, .stApp { background-color: var(--paper) !important; color: var(--ink) !important; }
        h1, h2, h3 { color: var(--ink) !important; }
        .metric-card {
            background: var(--paper-raised);
            padding: 1.5rem;
            border-radius: 8px;
            border-left: 3px solid var(--teal);
            text-align: center;
            box-shadow: 0 1px 3px rgba(0,0,0,0.1);
        }
        .metric-card h2 { color: var(--teal); font-size: 1.8rem; margin: 0.5rem 0; }
        .metric-card p { color: #57655D; font-size: 0.85rem; text-transform: uppercase; margin: 0; }
    </style>
    """, unsafe_allow_html=True)

    # ========== SESSION STATE ==========
    if 'file1_data' not in st.session_state:
        st.session_state.file1_data = None
    if 'file2_data' not in st.session_state:
        st.session_state.file2_data = None
    if 'results' not in st.session_state:
        st.session_state.results = {}

    # ========== HELPER FUNKSIYALAR ==========
    def load_file(uploaded_file):
        """Faylni o'qiydi (Excel yoki CSV)"""
        if uploaded_file.name.endswith('.csv'):
            for sep in [';', ',', '\t']:
                for enc in ['utf-8', 'cp1251', 'windows-1250', 'latin1']:
                    try:
                        uploaded_file.seek(0)
                        return pd.read_csv(uploaded_file, sep=sep, encoding=enc)
                    except:
                        continue
        else:
            uploaded_file.seek(0)
            return pd.read_excel(uploaded_file, engine='openpyxl')
        return None

    def get_branch_key(row):
        """Filial kalitini yaratadi: Перейти;Филиал;Подразделение"""
        cols = ['Перейти', 'Филиал', 'Подразделение']
        values = []
        for col in cols:
            if col in row.index:
                values.append(str(row[col]).strip())
            else:
                values.append("")
        return "|".join(values)

    # ========== MAIN SAHIFA ==========
    st.markdown("# 📊 Sug'urta Tahlilchi Pro (Advanced)")
    st.markdown("---")

    # ========== SIDEBAR - FILE UPLOAD ==========
    with st.sidebar:
        st.subheader("📂 Fayllar yuklash")

        file1 = st.file_uploader("1-fayl (2025 yil)", type=['xlsx', 'xls', 'csv'], key="file1")
        file2 = st.file_uploader("2-fayl (2026 yil)", type=['xlsx', 'xls', 'csv'], key="file2")

        if file1 is not None and st.session_state.file1_data is None:
            with st.spinner("1-fayl o'qilmoqda..."):
                st.session_state.file1_data = load_file(file1)
                st.success("✅ 1-fayl yuklandi")

        if file2 is not None and st.session_state.file2_data is None:
            with st.spinner("2-fayl o'qilmoqda..."):
                st.session_state.file2_data = load_file(file2)
                st.success("✅ 2-fayl yuklandi")

        if st.button("🗑️ Tozalash", use_container_width=True):
            st.session_state.file1_data = None
            st.session_state.file2_data = None
            st.session_state.results = {}
            st.rerun()

    # ========== TAHLIL BOSHLASH ==========
    if st.session_state.file1_data is not None and st.session_state.file2_data is not None:
        df1 = st.session_state.file1_data
        df2 = st.session_state.file2_data

        if st.button("🔄 Tahlilni boshlash", use_container_width=True, key="analyze_btn"):
            with st.spinner("Tahlil olib borilmoqda..."):
                # ===== TOPSHIRIQ 1: UMUMIY FILIALLAR =====
                df1['branch_key'] = df1.apply(get_branch_key, axis=1)
                df2['branch_key'] = df2.apply(get_branch_key, axis=1)

                branches_1 = set(df1['branch_key'].unique())
                branches_2 = set(df2['branch_key'].unique())
                common_branches = branches_1 & branches_2

                st.session_state.results['common_branches'] = list(common_branches)
                st.session_state.results['branches_1'] = branches_1
                st.session_state.results['branches_2'] = branches_2

                # ===== TOPSHIRIQ 2 & 3: SUGURTA SONI VA MUKOFOT =====
                comparison_data = []

                for branch in common_branches:
                    df1_branch = df1[df1['branch_key'] == branch]
                    df2_branch = df2[df2['branch_key'] == branch]

                    # Sug'urta soni
                    count_2025 = len(df1_branch)
                    count_2026 = len(df2_branch)

                    # Mukofot (summa)
                    mukofot_col = None
                    for col in df1.columns:
                        if 'мукофот' in col.lower() or 'сумм' in col.lower():
                            mukofot_col = col
                            break

                    mukofot_2025 = 0
                    mukofot_2026 = 0
                    if mukofot_col:
                        try:
                            mukofot_2025 = pd.to_numeric(df1_branch[mukofot_col], errors='coerce').sum()
                            mukofot_2026 = pd.to_numeric(df2_branch[mukofot_col], errors='coerce').sum()
                        except:
                            pass

                    comparison_data.append({
                        'Перейти;Филиал;Подразделение': branch,
                        'Sug\'urta_2025': count_2025,
                        'Sug\'urta_2026': count_2026,
                        'O\'zgarishi': count_2026 - count_2025,
                        'Mukofot_2025': mukofot_2025,
                        'Mukofot_2026': mukofot_2026,
                        'Mukofot_O\'zgarishi': mukofot_2026 - mukofot_2025
                    })

                comparison_df = pd.DataFrame(comparison_data)
                st.session_state.results['comparison_df'] = comparison_df

                st.success("✅ Tahlil yakunlandi!")

        # ========== NATIJALARNI KO'RSATISH ==========
        if st.session_state.results:
            results = st.session_state.results

            # TAB 1: UMUMIY MA'LUMOT
            tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
                "1️⃣ Umumiy filiallar",
                "2️⃣ Sug'urta solishtirmasi",
                "3️⃣ Mukofot solishtirmasi",
                "4️⃣ 2026 Yilda umumiy",
                "5️⃣ Qayta rasmiyalashtirish",
                "6️⃣ Excel va Grafiklar"
            ])

            # TAB 1
            with tab1:
                st.subheader("🔗 1-chi va 2-chi faylda umumiy Филиал")

                col1, col2, col3 = st.columns(3)
                with col1:
                    st.markdown(f"""
                    <div class="metric-card">
                        <h2>{len(results['branches_1'])}</h2>
                        <p>2025 - noyob filiallar</p>
                    </div>
                    """, unsafe_allow_html=True)
                with col2:
                    st.markdown(f"""
                    <div class="metric-card">
                        <h2>{len(results['branches_2'])}</h2>
                        <p>2026 - noyob filiallar</p>
                    </div>
                    """, unsafe_allow_html=True)
                with col3:
                    st.markdown(f"""
                    <div class="metric-card">
                        <h2>{len(results['common_branches'])}</h2>
                        <p>Ikkalasida ham bor</p>
                    </div>
                    """, unsafe_allow_html=True)

                st.write("### Umumiy filiallar ro'yxati:")
                branches_list_df = pd.DataFrame({
                    'Перейти;Филиал;Подразделение': sorted(results['common_branches'])
                })
                st.dataframe(branches_list_df, use_container_width=True, hide_index=True)

            # TAB 2
            with tab2:
                st.subheader("📊 2. Sug'urta soni: 2025 vs 2026")
                if 'comparison_df' in results:
                    comp_df = results['comparison_df'].copy()
                    st.dataframe(comp_df[['Перейти;Филиал;Подразделение', 'Sug\'urta_2025', 'Sug\'urta_2026', 'O\'zgarishi']],
                                use_container_width=True, hide_index=True)

                    # Grafik
                    fig = px.bar(comp_df.head(20),
                               x='Перейти;Филиал;Подразделение',
                               y=['Sug\'urta_2025', 'Sug\'urta_2026'],
                               barmode='group',
                               title="Top 20 - Sug'urta soni solishtirmasi")
                    st.plotly_chart(fig, use_container_width=True)

            # TAB 3
            with tab3:
                st.subheader("💰 3. Sug'urta mukofoti: 2025 vs 2026")
                if 'comparison_df' in results:
                    comp_df = results['comparison_df'].copy()
                    st.dataframe(comp_df[['Перейти;Филиал;Подразделение', 'Mukofot_2025', 'Mukofot_2026', 'Mukofot_O\'zgarishi']],
                                use_container_width=True, hide_index=True)

                    # Grafik
                    fig = px.bar(comp_df.head(20),
                               x='Перейти;Филиал;Подразделение',
                               y=['Mukofot_2025', 'Mukofot_2026'],
                               barmode='group',
                               title="Top 20 - Mukofot solishtirmasi")
                    st.plotly_chart(fig, use_container_width=True)

            # TAB 4
            with tab4:
                st.subheader("📈 4. 2026 Yildagi umumiy ko'rsatkichlar")
                if 'comparison_df' in results:
                    comp_df = results['comparison_df'].copy()

                    col1, col2, col3, col4 = st.columns(4)
                    total_2026 = comp_df['Sug\'urta_2026'].sum()
                    total_mukofot = comp_df['Mukofot_2026'].sum()

                    with col1:
                        st.markdown(f"""
                        <div class="metric-card">
                            <h2>{int(total_2026)}</h2>
                            <p>Jami sug'urta</p>
                        </div>
                        """, unsafe_allow_html=True)
                    with col2:
                        st.markdown(f"""
                        <div class="metric-card">
                            <h2>{total_mukofot:,.0f}</h2>
                            <p>Jami mukofot</p>
                        </div>
                        """, unsafe_allow_html=True)
                    with col3:
                        avg_mukofot = total_mukofot / total_2026 if total_2026 > 0 else 0
                        st.markdown(f"""
                        <div class="metric-card">
                            <h2>{avg_mukofot:,.0f}</h2>
                            <p>O'rtacha mukofot</p>
                        </div>
                        """, unsafe_allow_html=True)
                    with col4:
                        new_branches_2026 = len(results['branches_2'] - results['branches_1'])
                        st.markdown(f"""
                        <div class="metric-card">
                            <h2>{new_branches_2026}</h2>
                            <p>Yangi filiallar</p>
                        </div>
                        """, unsafe_allow_html=True)

                    # Pie chart
                    fig_pie = px.pie(comp_df.head(15), values='Sug\'urta_2026',
                                    names='Перейти;Филиал;Подразделение',
                                    title="2026 - Sug'urta taqsimi (Top 15)")
                    st.plotly_chart(fig_pie, use_container_width=True)

            # TAB 5
            with tab5:
                st.subheader("🔄 5. Qayta rasmiyalashtirish soni")
                if 'comparison_df' in results:
                    # ПИНФЛ/ИНН va Объект tekshiriladi
                    # Buni hisoblash uchun 1-fayl va 2-fayl ichidagi ПИНФЛ/ИНН va Объект kerakli
                    st.info("💡 Ushbu bo'lim ПИНФЛ/ИНН va Объект ustunlari asosida qayta rasmiyalashtirish sonini ko'rsatadi.")

                    # Boshlang'ich ma'lumot
                    if 'ПИНФЛ/ИНН' in df1.columns and 'Объект' in df1.columns:
                        reregistration_count = 0
                        reregistration_list = []

                        for idx, row in df1.iterrows():
                            key = f"{row.get('ПИНФЛ/ИНН', '')}{row.get('Объект', '')}"
                            matching_in_2 = df2[(df2.get('ПИНФЛ/ИНН', '') == row.get('ПИНФЛ/ИНН', '')) &
                                              (df2.get('Объект', '') == row.get('Объект', ''))]
                            if len(matching_in_2) > 0:
                                reregistration_count += 1
                                reregistration_list.append(key)

                        st.write(f"**Qayta rasmiyalashtirish soni:** {reregistration_count}")
                    else:
                        st.warning("⚠️ ПИНФЛ/ИНН yoki Объект ustunlari topilmadi")

            # TAB 6
            with tab6:
                st.subheader("📋 6. Bitta Excel Svodka (Jadvalli)")
                if 'comparison_df' in results:
                    comp_df = results['comparison_df'].copy()

                    # ===== SVODKA JADVALI YARATISH =====
                    # Barchasi bitta yerdagi jadval

                    svodka_data = []

                    # 1. Umumiy ma'lumot
                    svodka_data.append({
                        'Raqam': 1,
                        'Tur': 'JAMI SUGURTA',
                        'Filial': 'UMUMIY',
                        '2025 Soni': comp_df['Sug\'urta_2025'].sum(),
                        '2026 Soni': comp_df['Sug\'urta_2026'].sum(),
                        'O\'zgarishi': comp_df['O\'zgarishi'].sum(),
                        '2025 Mukofot': comp_df['Mukofot_2025'].sum(),
                        '2026 Mukofot': comp_df['Mukofot_2026'].sum(),
                        'Mukofot O\'zgarishi': comp_df['Mukofot_O\'zgarishi'].sum(),
                        'Taq': '---'
                    })

                    # 2. Har bir filial uchun detail
                    for idx, row in comp_df.iterrows():
                        svodka_data.append({
                            'Raqam': idx + 2,
                            'Tur': 'FILIAL DETAIL',
                            'Filial': row['Перейти;Филиал;Подразделение'],
                            '2025 Soni': row['Sug\'urta_2025'],
                            '2026 Soni': row['Sug\'urta_2026'],
                            'O\'zgarishi': row['O\'zgarishi'],
                            '2025 Mukofot': row['Mukofot_2025'],
                            '2026 Mukofot': row['Mukofot_2026'],
                            'Mukofot O\'zgarishi': row['Mukofot_O\'zgarishi'],
                            'Taq': 'OK' if row['Sug\'urta_2026'] > 0 else 'YANGI'
                        })

                    svodka_df = pd.DataFrame(svodka_data)

                    # Excel'ga export - hammasi bitta jadval
                    excel_buffer = BytesIO()
                    with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
                        # Asosiy svodka
                        svodka_df.to_excel(writer, index=False, sheet_name="SVODKA")

                        # Grafiklar uchun ma'lumot
                        chart_data = pd.DataFrame({
                            'Filial': comp_df['Перейти;Филиал;Подразделение'].head(10),
                            '2025': comp_df['Sug\'urta_2025'].head(10),
                            '2026': comp_df['Sug\'urta_2026'].head(10),
                        })
                        chart_data.to_excel(writer, index=False, sheet_name="Chart Data")

                    excel_buffer.seek(0)

                    st.success("✅ Svodka tayyorandi")

                    st.dataframe(svodka_df, use_container_width=True, hide_index=True)

                    st.download_button(
                        label="💾 SVODKA EXCEL (Hammasi bitta jadval)",
                        data=excel_buffer,
                        file_name="SVODKA_sugurta.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )

                    st.markdown("---")
                    st.write("### 📊 Grafiklar (SVODKA asosida)")

                    col1, col2 = st.columns(2)
                    with col1:
                        fig1 = px.bar(comp_df.head(10),
                                     x='Перейти;Филиал;Подразделение',
                                     y=['Sug\'urta_2025', 'Sug\'urta_2026'],
                                     barmode='group',
                                     title="Sug'urta soni solishtirmasi (2025 vs 2026)")
                        st.plotly_chart(fig1, use_container_width=True)

                    with col2:
                        fig2 = px.bar(comp_df.head(10),
                                     x='Перейти;Филиал;Подразделение',
                                     y=['Mukofot_2025', 'Mukofot_2026'],
                                     barmode='group',
                                     title="Mukofot solishtirmasi (2025 vs 2026)")
                        st.plotly_chart(fig2, use_container_width=True)

                    # Pie chart - 2026
                    fig3 = px.pie(comp_df.head(15),
                                 values='Sug\'urta_2026',
                                 names='Перейти;Филиал;Подразделение',
                                 title="2026 - Sug'urta taqsimi (Top 15)")
                    st.plotly_chart(fig3, use_container_width=True)

    else:
        st.info("👈 Tahlilni boshlash uchun chap paneldan ikkala faylni ham yuklang.")

    logger.debug("Skript muvaffaqiyatli bajarildi")

except Exception as e:
    logger.exception("Xato yuz berdi")
    st.error(f"❌ Xato: {e}")
    st.code(traceback.format_exc())
