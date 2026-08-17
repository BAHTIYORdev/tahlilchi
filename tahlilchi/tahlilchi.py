import sys
import traceback
import logging
from io import BytesIO
from datetime import datetime

import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
from collections import Counter
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.chart import BarChart, PieChart, Reference, LineChart

logging.basicConfig(
    filename="app_debug.log",
    level=logging.DEBUG,
    format="%(asctime)s [%(levelname)s] %(message)s",
    encoding="utf-8",
)
logger = logging.getLogger(__name__)

try:
    st.set_page_config(
        page_title="Sug'urta Tahlilchi Pro",
        page_icon="📊",
        layout="wide",
        initial_sidebar_state="expanded"
    )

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

    if 'file1_data' not in st.session_state:
        st.session_state.file1_data = None
    if 'file2_data' not in st.session_state:
        st.session_state.file2_data = None
    if 'results' not in st.session_state:
        st.session_state.results = {}

    def load_file(uploaded_file):
        """Faylni o'qiydi (Excel yoki CSV)"""
        if uploaded_file.name.endswith('.csv'):
            for sep in [';', ',', '\t']:
                for enc in ['utf-8', 'cp1251', 'windows-1250', 'latin1']:
                    try:
                        uploaded_file.seek(0)
                        df = pd.read_csv(uploaded_file, sep=sep, encoding=enc)
                        if df.shape[1] > 1:
                            return df
                    except:
                        continue
        else:
            uploaded_file.seek(0)
            return pd.read_excel(uploaded_file, engine='openpyxl')
        return None

    def get_branch_key(row):
        """Filial kalitini yaratadi"""
        cols = ['Перейти', 'Филиал', 'Подразделение']
        values = []
        for col in cols:
            if col in row.index:
                values.append(str(row[col]).strip())
            else:
                values.append("")
        return "|".join(values)

    def get_reregistration_key(row):
        """Qayta rasmiyalashtirish kalitini yaratadi"""
        pin_val = str(row.get('ПИНФЛ/ИНН', '')).strip()
        obj_val = str(row.get('Объект', '')).strip()
        return f"{pin_val}|||{obj_val}"

    with st.sidebar:
        st.markdown("### 📊 Sug'urta Tahlilchi Pro")
        st.markdown("---")

        st.subheader("📂 Fayllar yuklash")
        st.write("**2025 va 2026 yil hisobotlarini taqqoslab ko'ring**")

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

        st.markdown("---")

        if st.button("🗑️ Tozalash", use_container_width=True):
            st.session_state.file1_data = None
            st.session_state.file2_data = None
            st.session_state.results = {}
            st.rerun()

    st.markdown("# 📊 Sug'urta Solishtirmasi va Tahlili")
    st.markdown("---")

    if st.session_state.file1_data is not None and st.session_state.file2_data is not None:
        df1 = st.session_state.file1_data.copy()
        df2 = st.session_state.file2_data.copy()

        if st.button("🔄 Tahlilni boshlash", use_container_width=True, key="analyze_btn"):
            with st.spinner("Tahlil olib borilmoqda..."):
                df1['branch_key'] = df1.apply(get_branch_key, axis=1)
                df2['branch_key'] = df2.apply(get_branch_key, axis=1)

                df1['rereg_key'] = df1.apply(get_reregistration_key, axis=1)
                df2['rereg_key'] = df2.apply(get_reregistration_key, axis=1)

                branches_1 = set(df1['branch_key'].unique())
                branches_2 = set(df2['branch_key'].unique())
                common_branches = sorted(branches_1 & branches_2)

                st.session_state.results['common_branches'] = common_branches
                st.session_state.results['branches_1'] = branches_1
                st.session_state.results['branches_2'] = branches_2

                comparison_data = []
                mukofot_col = None

                # Mukofot ustunini topish
                for col in df1.columns:
                    if 'премия' in col.lower() or 'пол' in col.lower():
                        mukofot_col = col
                        break

                for branch in common_branches:
                    df1_branch = df1[df1['branch_key'] == branch].copy()
                    df2_branch = df2[df2['branch_key'] == branch].copy()

                    count_2025 = len(df1_branch)
                    count_2026 = len(df2_branch)

                    mukofot_2025 = 0.0
                    mukofot_2026 = 0.0

                    if mukofot_col and mukofot_col in df1_branch.columns:
                        try:
                            mukofot_2025 = float(pd.to_numeric(df1_branch[mukofot_col], errors='coerce').fillna(0).sum())
                        except:
                            mukofot_2025 = 0.0

                    if mukofot_col and mukofot_col in df2_branch.columns:
                        try:
                            mukofot_2026 = float(pd.to_numeric(df2_branch[mukofot_col], errors='coerce').fillna(0).sum())
                        except:
                            mukofot_2026 = 0.0

                    rereg_keys_1 = set(df1_branch['rereg_key'].unique())
                    rereg_keys_2 = set(df2_branch['rereg_key'].unique())
                    common_rereg = len(rereg_keys_1 & rereg_keys_2)
                    new_rereg = len(rereg_keys_2 - rereg_keys_1)

                    comparison_data.append({
                        'Филиал': branch,
                        'Sug\'urta_2025': count_2025,
                        'Sug\'urta_2026': count_2026,
                        'Sug\'urta_O\'zgarishi': count_2026 - count_2025,
                        'Mukofot_2025': mukofot_2025,
                        'Mukofot_2026': mukofot_2026,
                        'Mukofot_O\'zgarishi': mukofot_2026 - mukofot_2025,
                        'Qayta_Rasmiyalashtirish_Umumiy': common_rereg,
                        'Qayta_Rasmiyalashtirish_Yangi': new_rereg,
                        'Qayta_Rasmiyalashtirish_Jami': common_rereg + new_rereg
                    })

                comparison_df = pd.DataFrame(comparison_data)
                st.session_state.results['comparison_df'] = comparison_df
                st.session_state.results['mukofot_col'] = mukofot_col

                global_stats = {
                    'Sug\'urta_2025': df1.shape[0],
                    'Sug\'urta_2026': df2.shape[0],
                    'Mukofot_2025': float(pd.to_numeric(df1[mukofot_col] if mukofot_col else [], errors='coerce').fillna(0).sum()),
                    'Mukofot_2026': float(pd.to_numeric(df2[mukofot_col] if mukofot_col else [], errors='coerce').fillna(0).sum()),
                    'Qayta_Rasmiyalashtirish': len(set(df2['rereg_key'].unique()))
                }

                st.session_state.results['global_stats'] = global_stats

                st.success("✅ Tahlil yakunlandi!")

        if st.session_state.results and 'comparison_df' in st.session_state.results:
            st.markdown("---")
            st.subheader("🏢 Filial tanlang (ixtiyoriy)")

            results = st.session_state.results
            comparison_df = results['comparison_df']
            all_branches = ['BARCHASI (GLOBAL)'] + list(comparison_df['Филиал'].values)

            selected_branch = st.selectbox("Filial", all_branches, index=0)

            if selected_branch == 'BARCHASI (GLOBAL)':
                display_data = {
                    'Филиал': 'GLOBAL',
                    'Sug\'urta_2025': results['global_stats']['Sug\'urta_2025'],
                    'Sug\'urta_2026': results['global_stats']['Sug\'urta_2026'],
                    'Mukofot_2025': results['global_stats']['Mukofot_2025'],
                    'Mukofot_2026': results['global_stats']['Mukofot_2026'],
                    'Qayta_Rasmiyalashtirish': results['global_stats']['Qayta_Rasmiyalashtirish']
                }
            else:
                display_data = comparison_df[comparison_df['Филиал'] == selected_branch].to_dict('records')[0]

            st.markdown("---")
            st.subheader("📊 Tanlangan filialning ma'lumotlari")

            col1, col2, col3, col4 = st.columns(4)

            with col1:
                st.markdown(f"""
                <div class="metric-card">
                    <h2>{int(display_data['Sug\'urta_2025'])}</h2>
                    <p>Sug'urta 2025</p>
                </div>
                """, unsafe_allow_html=True)

            with col2:
                st.markdown(f"""
                <div class="metric-card">
                    <h2>{int(display_data['Sug\'urta_2026'])}</h2>
                    <p>Sug'urta 2026</p>
                </div>
                """, unsafe_allow_html=True)

            with col3:
                st.markdown(f"""
                <div class="metric-card">
                    <h2>{display_data['Mukofot_2026']:,.0f}</h2>
                    <p>Mukofot 2026</p>
                </div>
                """, unsafe_allow_html=True)

            with col4:
                st.markdown(f"""
                <div class="metric-card">
                    <h2>{int(display_data.get('Qayta_Rasmiyalashtirish_Jami', display_data.get('Qayta_Rasmiyalashtirish', 0)))}</h2>
                    <p>Qayta Rasmiyalashtirish</p>
                </div>
                """, unsafe_allow_html=True)

            st.markdown("---")

            if selected_branch == 'BARCHASI (GLOBAL)':
                display_df = comparison_df.copy()
            else:
                display_df = comparison_df[comparison_df['Филиал'] == selected_branch].copy()

            st.subheader("📋 Batafsil ma'lumotlar")
            st.dataframe(display_df, use_container_width=True, hide_index=True)

            st.markdown("---")
            st.subheader("📈 Grafiklar")

            col1, col2 = st.columns(2)

            with col1:
                if selected_branch == 'BARCHASI (GLOBAL)':
                    chart_df = comparison_df.head(15)
                else:
                    chart_df = comparison_df[comparison_df['Филиал'] == selected_branch]

                fig1 = px.bar(chart_df,
                             x='Филиал',
                             y=['Sug\'urta_2025', 'Sug\'urta_2026'],
                             barmode='group',
                             title="Sug'urta soni solishtirmasi (2025 vs 2026)")
                st.plotly_chart(fig1, use_container_width=True)

            with col2:
                if selected_branch == 'BARCHASI (GLOBAL)':
                    chart_df = comparison_df.head(15)
                    fig2 = px.pie(chart_df,
                                 values='Qayta_Rasmiyalashtirish_Jami',
                                 names='Филиал',
                                 title="Qayta rasmiyalashtirish taqsimi (Top 15)")
                else:
                    rereg_data = pd.DataFrame({
                        'Tur': ['Umumiy', 'Yangi'],
                        'Soni': [chart_df.iloc[0]['Qayta_Rasmiyalashtirish_Umumiy'],
                                chart_df.iloc[0]['Qayta_Rasmiyalashtirish_Yangi']]
                    })
                    fig2 = px.bar(rereg_data, x='Tur', y='Soni',
                                 title="Qayta rasmiyalashtirish (Umumiy vs Yangi)")

                st.plotly_chart(fig2, use_container_width=True)

            st.markdown("---")
            st.subheader("💾 Excel'ga eksport (SVODKA + GRAFIKLAR)")

            svodka_data = []

            svodka_data.append({
                'Filial': 'GLOBAL JAMI',
                '2025 Sug\'urta': results['global_stats']['Sug\'urta_2025'],
                '2026 Sug\'urta': results['global_stats']['Sug\'urta_2026'],
                'Sug\'urta O\'zgarishi': results['global_stats']['Sug\'urta_2026'] - results['global_stats']['Sug\'urta_2025'],
                '2025 Mukofot': results['global_stats']['Mukofot_2025'],
                '2026 Mukofot': results['global_stats']['Mukofot_2026'],
                'Mukofot O\'zgarishi': results['global_stats']['Mukofot_2026'] - results['global_stats']['Mukofot_2025'],
                'Qayta Rasmiyalashtirish Jami': comparison_df['Qayta_Rasmiyalashtirish_Jami'].sum(),
            })

            for idx, row in comparison_df.iterrows():
                svodka_data.append({
                    'Filial': row['Филиал'],
                    '2025 Sug\'urta': row['Sug\'urta_2025'],
                    '2026 Sug\'urta': row['Sug\'urta_2026'],
                    'Sug\'urta O\'zgarishi': row['Sug\'urta_O\'zgarishi'],
                    '2025 Mukofot': row['Mukofot_2025'],
                    '2026 Mukofot': row['Mukofot_2026'],
                    'Mukofot O\'zgarishi': row['Mukofot_O\'zgarishi'],
                    'Qayta Rasmiyalashtirish Jami': row['Qayta_Rasmiyalashtirish_Jami'],
                })

            svodka_df = pd.DataFrame(svodka_data)

            st.dataframe(svodka_df, use_container_width=True, hide_index=True)

            # Excel yaratish GRAFIKLAR bilan
            excel_buffer = BytesIO()
            wb = Workbook()

            header_fill = PatternFill(start_color="2F6E63", end_color="2F6E63", fill_type="solid")
            header_font = Font(bold=True, color="FFFFFF", size=12)
            total_fill = PatternFill(start_color="E1992E", end_color="E1992E", fill_type="solid")
            total_font = Font(bold=True, color="FFFFFF", size=11)
            border = Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
            number_format = '#,##0.00'

            # SHEET 1: SVODKA
            ws_svodka = wb.active
            ws_svodka.title = "SVODKA"

            headers = list(svodka_df.columns)
            for col_num, header in enumerate(headers, 1):
                cell = ws_svodka.cell(row=1, column=col_num)
                cell.value = header
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                cell.border = border

            for row_num, row in enumerate(dataframe_to_rows(svodka_df, index=False, header=False), 2):
                for col_num, value in enumerate(row, 1):
                    cell = ws_svodka.cell(row=row_num, column=col_num)
                    cell.value = value
                    if row_num == 2:
                        cell.fill = total_fill
                        cell.font = total_font
                    cell.border = border
                    cell.alignment = Alignment(horizontal='right', vertical='center')
                    if col_num > 1:
                        cell.number_format = number_format

            ws_svodka.column_dimensions['A'].width = 30
            for col in range(2, len(headers) + 1):
                ws_svodka.column_dimensions[chr(64 + col)].width = 18

            # GRAFIKLAR QOSHISH
            chart1 = BarChart()
            chart1.type = "col"
            chart1.style = 10
            chart1.title = "Sug'urta soni: 2025 vs 2026"
            chart1.y_axis.title = 'Soni'
            chart1.x_axis.title = 'Filial'
            chart1.height = 10
            chart1.width = 20

            data1 = Reference(ws_svodka, min_col=2, min_row=1, max_row=len(svodka_df) + 1, max_col=3)
            cats1 = Reference(ws_svodka, min_col=1, min_row=2, max_row=len(svodka_df) + 1)
            chart1.add_data(data1, titles_from_data=True)
            chart1.set_categories(cats1)
            ws_svodka.add_chart(chart1, "K2")

            chart2 = BarChart()
            chart2.type = "col"
            chart2.style = 11
            chart2.title = "Mukofot: 2025 vs 2026"
            chart2.y_axis.title = 'Summa'
            chart2.x_axis.title = 'Filial'
            chart2.height = 10
            chart2.width = 20

            data2 = Reference(ws_svodka, min_col=5, min_row=1, max_row=len(svodka_df) + 1, max_col=6)
            cats2 = Reference(ws_svodka, min_col=1, min_row=2, max_row=len(svodka_df) + 1)
            chart2.add_data(data2, titles_from_data=True)
            chart2.set_categories(cats2)
            ws_svodka.add_chart(chart2, "K20")

            # PIE CHART - Qayta rasmiyalashtirish
            chart3 = PieChart()
            chart3.title = "Qayta rasmiyalashtirish taqsimi (2026)"
            chart3.height = 10
            chart3.width = 15

            data3 = Reference(ws_svodka, min_col=8, min_row=1, max_row=len(svodka_df) + 1)
            cats3 = Reference(ws_svodka, min_col=1, min_row=2, max_row=len(svodka_df) + 1)
            chart3.add_data(data3, titles_from_data=True)
            chart3.set_categories(cats3)
            ws_svodka.add_chart(chart3, "K38")

            # SHEET 2: BATAFSIL
            ws_detail = wb.create_sheet("Filiallar Batafsil")

            headers_detail = list(comparison_df.columns)
            for col_num, header in enumerate(headers_detail, 1):
                cell = ws_detail.cell(row=1, column=col_num)
                cell.value = header
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                cell.border = border

            for row_num, row in enumerate(dataframe_to_rows(comparison_df, index=False, header=False), 2):
                for col_num, value in enumerate(row, 1):
                    cell = ws_detail.cell(row=row_num, column=col_num)
                    cell.value = value
                    cell.border = border
                    cell.alignment = Alignment(horizontal='right', vertical='center')
                    if col_num > 1:
                        cell.number_format = number_format

            ws_detail.column_dimensions['A'].width = 30
            for col in range(2, len(headers_detail) + 1):
                ws_detail.column_dimensions[chr(64 + col)].width = 18

            # SHEET 3: GRAFIKLAR (ALOHIDA VAROQ)
            ws_charts = wb.create_sheet("Grafiklar va Tahlil")

            # Title
            ws_charts['A1'] = "GRAFIKLAR VA VIZUALIZATSIYA"
            ws_charts['A1'].font = Font(bold=True, size=16, color="FFFFFF")
            ws_charts['A1'].fill = header_fill
            ws_charts.merge_cells('A1:H1')
            ws_charts['A1'].alignment = Alignment(horizontal='center', vertical='center')

            # Yangi grafiklar - Professional
            from openpyxl.chart import LineChart, ScatterChart

            # 1. SUGURTA SONI - Line Chart (Trend ko'rish uchun)
            chart_trend = LineChart()
            chart_trend.title = "Sug'urta soni trendi"
            chart_trend.style = 12
            chart_trend.y_axis.title = 'Sug\'urta soni'
            chart_trend.x_axis.title = 'Filiallar'
            chart_trend.height = 12
            chart_trend.width = 25
            chart_trend.legend.position = 'r'

            data_trend = Reference(ws_svodka, min_col=2, min_row=1, max_row=len(svodka_df) + 1, max_col=3)
            cats_trend = Reference(ws_svodka, min_col=1, min_row=2, max_row=len(svodka_df) + 1)
            chart_trend.add_data(data_trend, titles_from_data=True)
            chart_trend.set_categories(cats_trend)

            ws_charts.add_chart(chart_trend, "A3")

            # 2. MUKOFOT - Professional Bar Chart
            chart_mukofot_pro = BarChart()
            chart_mukofot_pro.type = "col"
            chart_mukofot_pro.style = 12
            chart_mukofot_pro.title = "Mukofot solishtirmasi (2025 vs 2026)"
            chart_mukofot_pro.y_axis.title = 'Summa (so\'m)'
            chart_mukofot_pro.x_axis.title = 'Filiallar'
            chart_mukofot_pro.height = 12
            chart_mukofot_pro.width = 25
            chart_mukofot_pro.legend.position = 'r'

            data_mukofot_pro = Reference(ws_svodka, min_col=5, min_row=1, max_row=len(svodka_df) + 1, max_col=6)
            cats_mukofot_pro = Reference(ws_svodka, min_col=1, min_row=2, max_row=len(svodka_df) + 1)
            chart_mukofot_pro.add_data(data_mukofot_pro, titles_from_data=True)
            chart_mukofot_pro.set_categories(cats_mukofot_pro)

            ws_charts.add_chart(chart_mukofot_pro, "A20")

            # 3. QAYTA RASMIYALASHTIRISH - Doira shaklida (Pie)
            chart_pie_pro = PieChart()
            chart_pie_pro.title = "Qayta rasmiyalashtirish - Filiallar bo'yicha taqsimi"
            chart_pie_pro.height = 12
            chart_pie_pro.width = 20

            data_pie_pro = Reference(ws_svodka, min_col=8, min_row=1, max_row=len(svodka_df) + 1)
            cats_pie_pro = Reference(ws_svodka, min_col=1, min_row=2, max_row=len(svodka_df) + 1)
            chart_pie_pro.add_data(data_pie_pro, titles_from_data=True)
            chart_pie_pro.set_categories(cats_pie_pro)

            ws_charts.add_chart(chart_pie_pro, "M3")

            # 4. O'ZGARISH TAHLILI - O'zgarish qiymatlarini ko'rish
            chart_change = BarChart()
            chart_change.type = "col"
            chart_change.style = 13
            chart_change.title = "Sug'urta o'zgarishi 2025 → 2026"
            chart_change.y_axis.title = 'O\'zgarishi (soni)'
            chart_change.x_axis.title = 'Filiallar'
            chart_change.height = 12
            chart_change.width = 25
            chart_change.legend.position = 'r'

            data_change = Reference(ws_svodka, min_col=4, min_row=1, max_row=len(svodka_df) + 1)
            cats_change = Reference(ws_svodka, min_col=1, min_row=2, max_row=len(svodka_df) + 1)
            chart_change.add_data(data_change, titles_from_data=True)
            chart_change.set_categories(cats_change)

            ws_charts.add_chart(chart_change, "A37")

            # 5. QAYTA RASMIYALASHTIRISH - Stacked Bar Chart (Umumiy vs Yangi)
            chart_rereg = BarChart()
            chart_rereg.type = "col"
            chart_rereg.style = 14
            chart_rereg.title = "Qayta rasmiyalashtirish - Umumiy vs Yangi"
            chart_rereg.y_axis.title = 'Soni'
            chart_rereg.x_axis.title = 'Filiallar'
            chart_rereg.height = 12
            chart_rereg.width = 25
            chart_rereg.grouping = "percentStacked"
            chart_rereg.legend.position = 'r'

            data_rereg = Reference(ws_svodka, min_col=9, min_row=1, max_row=len(svodka_df) + 1, max_col=10)
            cats_rereg = Reference(ws_svodka, min_col=1, min_row=2, max_row=len(svodka_df) + 1)
            chart_rereg.add_data(data_rereg, titles_from_data=True)
            chart_rereg.set_categories(cats_rereg)

            ws_charts.add_chart(chart_rereg, "M20")

            # STATISTIKA QO'SHISH
            ws_charts['A54'] = "STATISTIKA VA XULOSA"
            ws_charts['A54'].font = Font(bold=True, size=14, color="FFFFFF")
            ws_charts['A54'].fill = header_fill
            ws_charts.merge_cells('A54:D54')

            stats_info = [
                ['', 'Ko\'rsatkich', '2025', '2026', 'O\'zgarishi'],
                ['', 'Jami sug\'urta', results['global_stats']['Sug\'urta_2025'], results['global_stats']['Sug\'urta_2026'],
                 results['global_stats']['Sug\'urta_2026'] - results['global_stats']['Sug\'urta_2025']],
                ['', 'Jami mukofot', results['global_stats']['Mukofot_2025'], results['global_stats']['Mukofot_2026'],
                 results['global_stats']['Mukofot_2026'] - results['global_stats']['Mukofot_2025']],
                ['', 'O\'rtacha mukofot',
                 results['global_stats']['Mukofot_2025'] / max(results['global_stats']['Sug\'urta_2025'], 1),
                 results['global_stats']['Mukofot_2026'] / max(results['global_stats']['Sug\'urta_2026'], 1), ''],
                ['', 'Qayta rasmiyalashtirish', '', results['global_stats']['Qayta_Rasmiyalashtirish'], '']
            ]

            for row_num, row_data in enumerate(stats_info, 55):
                for col_num, value in enumerate(row_data, 1):
                    cell = ws_charts.cell(row=row_num, column=col_num)
                    cell.value = value
                    cell.border = border
                    if row_num == 55:
                        cell.fill = PatternFill(start_color="2F6E63", end_color="2F6E63", fill_type="solid")
                        cell.font = Font(bold=True, color="FFFFFF")
                    elif col_num == 1:
                        pass
                    else:
                        cell.number_format = number_format
                    cell.alignment = Alignment(horizontal='right', vertical='center')

            ws_charts.column_dimensions['A'].width = 2
            ws_charts.column_dimensions['B'].width = 22
            ws_charts.column_dimensions['C'].width = 15
            ws_charts.column_dimensions['D'].width = 15
            ws_charts.column_dimensions['E'].width = 15

            wb.save(excel_buffer)
            excel_buffer.seek(0)

            st.download_button(
                label="💾 SVODKA EXCEL (Barchasi bitta jadval + GRAFIKLAR)",
                data=excel_buffer,
                file_name="SVODKA_sugurta_2025_2026.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

    else:
        st.info("👈 Tahlilni boshlash uchun chap paneldan ikkala faylni ham yuklang.")

    logger.debug("Skript muvaffaqiyatli bajarildi")

except Exception as e:
    logger.exception("Xato yuz berdi")
    st.error(f"❌ Xato: {e}")
    st.code(traceback.format_exc())
