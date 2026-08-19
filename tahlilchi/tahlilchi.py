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
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.chart import BarChart, PieChart, Reference, LineChart
from openpyxl.worksheet.table import Table, TableStyleInfo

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
        cols = ['Перейти', 'Филиал', 'Подразделение']
        values = []
        for col in cols:
            if col in row.index:
                values.append(str(row[col]).strip())
            else:
                values.append("")
        return "|".join(values)

    def get_reregistration_key(row):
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

                # Mukofot ustunini topish - "Премия (Пол)"
                for col in df1.columns:
                    if 'премия' in col.lower() and 'пол' in col.lower():
                        mukofot_col = col
                        break

                for branch in common_branches:
                    df1_branch = df1[df1['branch_key'] == branch].copy()
                    df2_branch = df2[df2['branch_key'] == branch].copy()

                    count_2025 = len(df1_branch)
                    count_2026 = len(df2_branch)

                    mukofot_2025 = 0.0
                    mukofot_2026 = 0.0

                    if mukofot_col:
                        if mukofot_col in df1_branch.columns:
                            try:
                                mukofot_2025 = float(pd.to_numeric(df1_branch[mukofot_col], errors='coerce').fillna(0).sum())
                            except:
                                mukofot_2025 = 0.0

                        if mukofot_col in df2_branch.columns:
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
                        'Qayta_Rasmiylashtirilgan_Umumiy': common_rereg,
                        'Qayta_Rasmiylashtirilgan_Yangi': new_rereg,
                        'Qayta_Rasmiylashtirilgan_Jami': common_rereg + new_rereg
                    })

                comparison_df = pd.DataFrame(comparison_data)
                st.session_state.results['comparison_df'] = comparison_df
                st.session_state.results['mukofot_col'] = mukofot_col

                global_stats = {
                    'Sug\'urta_2025': df1.shape[0],
                    'Sug\'urta_2026': df2.shape[0],
                    'Mukofot_2025': float(pd.to_numeric(df1[mukofot_col] if mukofot_col else [], errors='coerce').fillna(0).sum()) if mukofot_col else 0.0,
                    'Mukofot_2026': float(pd.to_numeric(df2[mukofot_col] if mukofot_col else [], errors='coerce').fillna(0).sum()) if mukofot_col else 0.0,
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
                    <h2>{int(display_data.get('Qayta_Rasmiylashtirilgan_Jami', display_data.get('Qayta_Rasmiyalashtirish', 0)))}</h2>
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
                                 values='Qayta_Rasmiylashtirilgan_Jami',
                                 names='Филиал',
                                 title="Qayta rasmiyalashtirish taqsimi (Top 15)")
                else:
                    rereg_data = pd.DataFrame({
                        'Tur': ['Umumiy', 'Yangi'],
                        'Soni': [chart_df.iloc[0]['Qayta_Rasmiylashtirilgan_Umumiy'],
                                chart_df.iloc[0]['Qayta_Rasmiylashtirilgan_Yangi']]
                    })
                    fig2 = px.bar(rereg_data, x='Tur', y='Soni',
                                 title="Qayta rasmiyalashtirish (Umumiy vs Yangi)")

                st.plotly_chart(fig2, use_container_width=True)

            st.markdown("---")
            st.subheader("💾 Excel'ga eksport (PROFESSIONAL SVODKA)")

            svodka_data = []

            svodka_data.append({
                'Filial': 'GLOBAL JAMI',
                '2025 Sug\'urta': results['global_stats']['Sug\'urta_2025'],
                '2026 Sug\'urta': results['global_stats']['Sug\'urta_2026'],
                'Sug\'urta O\'zgarishi': results['global_stats']['Sug\'urta_2026'] - results['global_stats']['Sug\'urta_2025'],
                '2025 Mukofot': results['global_stats']['Mukofot_2025'],
                '2026 Mukofot': results['global_stats']['Mukofot_2026'],
                'Mukofot O\'zgarishi': results['global_stats']['Mukofot_2026'] - results['global_stats']['Mukofot_2025'],
                'Qayta Rasmiylashtirilgan Jami': comparison_df['Qayta_Rasmiylashtirilgan_Jami'].sum(),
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
                    'Qayta Rasmiylashtirilgan Jami': row['Qayta_Rasmiylashtirilgan_Jami'],
                })

            svodka_df = pd.DataFrame(svodka_data)

            st.dataframe(svodka_df, use_container_width=True, hide_index=True)

            # PROFESSIONAL EXCEL YARATISH
            excel_buffer = BytesIO()
            wb = Workbook()

            # FORMATLAR
            header_fill = PatternFill(start_color="1F4C44", end_color="1F4C44", fill_type="solid")
            header_font = Font(bold=True, color="FFFFFF", size=11)
            total_fill = PatternFill(start_color="E1992E", end_color="E1992E", fill_type="solid")
            total_font = Font(bold=True, color="FFFFFF", size=11)
            subheader_fill = PatternFill(start_color="2F6E63", end_color="2F6E63", fill_type="solid")
            subheader_font = Font(bold=True, color="FFFFFF", size=10)

            border = Border(
                left=Side(style='thin', color="CCCCCC"),
                right=Side(style='thin', color="CCCCCC"),
                top=Side(style='thin', color="CCCCCC"),
                bottom=Side(style='thin', color="CCCCCC")
            )

            # SHEET 1: SVODKA
            ws = wb.active
            ws.title = "SVODKA"

            # Title
            ws['A1'] = "SUG'URTA SOLISHTIRMASI SVODKASI - 2025 vs 2026"
            ws.merge_cells('A1:H1')
            title_cell = ws['A1']
            title_cell.font = Font(bold=True, size=14, color="FFFFFF")
            title_cell.fill = header_fill
            title_cell.alignment = Alignment(horizontal='center', vertical='center')
            ws.row_dimensions[1].height = 30

            # Subheader
            ws['A2'] = "Mukofot ustuni: Премия (Пол)"
            ws.merge_cells('A2:H2')
            ws['A2'].font = Font(italic=True, size=10, color="666666")
            ws['A2'].alignment = Alignment(horizontal='left', vertical='center')

            # Headers (3-qator)
            headers = list(svodka_df.columns)
            for col_num, header in enumerate(headers, 1):
                cell = ws.cell(row=3, column=col_num)
                cell.value = header
                cell.fill = subheader_fill
                cell.font = subheader_font
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                cell.border = border
            ws.row_dimensions[3].height = 25

            # Ma'lumotlar
            for row_num, row in enumerate(dataframe_to_rows(svodka_df, index=False, header=False), 4):
                for col_num, value in enumerate(row, 1):
                    cell = ws.cell(row=row_num, column=col_num)
                    cell.value = value

                    if row_num == 4:  # Global qator
                        cell.fill = total_fill
                        cell.font = total_font
                    elif row_num % 2 == 0:  # Alternating colors
                        cell.fill = PatternFill(start_color="F5F5F5", end_color="F5F5F5", fill_type="solid")

                    cell.border = border
                    cell.alignment = Alignment(horizontal='right', vertical='center')

                    # Raqamli formatting
                    if col_num >= 2:
                        if col_num in [5, 6, 7]:  # Mukofot
                            cell.number_format = '#,##0.00'
                        else:
                            cell.number_format = '#,##0'

                ws.row_dimensions[row_num].height = 18

            # Ustun kengliklari
            ws.column_dimensions['A'].width = 25
            for col in range(2, 9):
                ws.column_dimensions[chr(64 + col)].width = 16

            # SHEET 2: FILIALLAR BATAFSIL
            ws2 = wb.create_sheet("Filiallar Batafsil")
            ws2['A1'] = "FILIALLAR BO'YICHA BATAFSIL TAHLIL"
            ws2.merge_cells('A1:J1')
            ws2['A1'].font = Font(bold=True, size=12, color="FFFFFF")
            ws2['A1'].fill = header_fill
            ws2['A1'].alignment = Alignment(horizontal='center', vertical='center')
            ws2.row_dimensions[1].height = 25

            headers2 = list(comparison_df.columns)
            for col_num, header in enumerate(headers2, 1):
                cell = ws2.cell(row=2, column=col_num)
                cell.value = header
                cell.fill = subheader_fill
                cell.font = subheader_font
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                cell.border = border
            ws2.row_dimensions[2].height = 25

            for row_num, row in enumerate(dataframe_to_rows(comparison_df, index=False, header=False), 3):
                for col_num, value in enumerate(row, 1):
                    cell = ws2.cell(row=row_num, column=col_num)
                    cell.value = value

                    if row_num % 2 == 0:
                        cell.fill = PatternFill(start_color="F5F5F5", end_color="F5F5F5", fill_type="solid")

                    cell.border = border
                    cell.alignment = Alignment(horizontal='right', vertical='center')

                    if col_num > 1:
                        if col_num in [5, 6, 7]:
                            cell.number_format = '#,##0.00'
                        else:
                            cell.number_format = '#,##0'

                ws2.row_dimensions[row_num].height = 18

            ws2.column_dimensions['A'].width = 25
            for col in range(2, len(headers2) + 1):
                ws2.column_dimensions[chr(64 + col)].width = 14

            wb.save(excel_buffer)
            excel_buffer.seek(0)

            # SHEET 3: GRAFIKLAR - PROFESSIONAL
            ws3 = wb.create_sheet("Grafiklar va Tahlil")
            ws3['A1'] = "GRAFIKLAR VA VIZUALIZATSIYA"
            ws3.merge_cells('A1:J1')
            ws3['A1'].font = Font(bold=True, size=14, color="FFFFFF")
            ws3['A1'].fill = header_fill
            ws3['A1'].alignment = Alignment(horizontal='center', vertical='center')
            ws3.row_dimensions[1].height = 30

            # 1. SUGURTA SONI - PIE CHART (TORT SHAKLI)
            pie_chart = PieChart()
            pie_chart.title = "Sug'urta Taqsimi 2026 - Filiallar bo'yicha"
            pie_chart.height = 12
            pie_chart.width = 18

            pie_data = Reference(ws, min_col=3, min_row=3, max_row=len(svodka_df) + 3)
            pie_cats = Reference(ws, min_col=1, min_row=4, max_row=len(svodka_df) + 3)
            pie_chart.add_data(pie_data, titles_from_data=True)
            pie_chart.set_categories(pie_cats)
            pie_chart.legend.position = 'r'

            ws3.add_chart(pie_chart, "A3")

            # 2. SUGURTA SONI - BAR CHART (USTUN SHAKLI)
            bar_chart1 = BarChart()
            bar_chart1.type = "col"
            bar_chart1.style = 10
            bar_chart1.title = "Sug'urta soni: 2025 vs 2026"
            bar_chart1.y_axis.title = 'Soni (ta)'
            bar_chart1.x_axis.title = 'Filiallar'
            bar_chart1.height = 12
            bar_chart1.width = 20
            bar_chart1.legend.position = 'r'

            bar_data1 = Reference(ws, min_col=2, min_row=3, max_row=len(svodka_df) + 3, max_col=3)
            bar_cats1 = Reference(ws, min_col=1, min_row=4, max_row=len(svodka_df) + 3)
            bar_chart1.add_data(bar_data1, titles_from_data=True)
            bar_chart1.set_categories(bar_cats1)

            ws3.add_chart(bar_chart1, "L3")

            # 3. MUKOFOT - BAR CHART
            bar_chart2 = BarChart()
            bar_chart2.type = "col"
            bar_chart2.style = 11
            bar_chart2.title = "Mukofot (Премия Пол): 2025 vs 2026"
            bar_chart2.y_axis.title = 'Summa (so\'m)'
            bar_chart2.x_axis.title = 'Filiallar'
            bar_chart2.height = 12
            bar_chart2.width = 20
            bar_chart2.legend.position = 'r'

            bar_data2 = Reference(ws, min_col=5, min_row=3, max_row=len(svodka_df) + 3, max_col=6)
            bar_cats2 = Reference(ws, min_col=1, min_row=4, max_row=len(svodka_df) + 3)
            bar_chart2.add_data(bar_data2, titles_from_data=True)
            bar_chart2.set_categories(bar_cats2)

            ws3.add_chart(bar_chart2, "A20")

            # 4. O'ZGARISHI - BAR CHART
            bar_chart3 = BarChart()
            bar_chart3.type = "col"
            bar_chart3.style = 12
            bar_chart3.title = "Sug'urta o'zgarishi (2025 → 2026)"
            bar_chart3.y_axis.title = 'O\'zgarishi (soni)'
            bar_chart3.x_axis.title = 'Filiallar'
            bar_chart3.height = 12
            bar_chart3.width = 20
            bar_chart3.legend.position = 'r'

            bar_data3 = Reference(ws, min_col=4, min_row=3, max_row=len(svodka_df) + 3)
            bar_cats3 = Reference(ws, min_col=1, min_row=4, max_row=len(svodka_df) + 3)
            bar_chart3.add_data(bar_data3, titles_from_data=True)
            bar_chart3.set_categories(bar_cats3)

            ws3.add_chart(bar_chart3, "L20")

            # 5. QAYTA RASMIYALASHTIRISH - PIE CHART (TORT SHAKLI)
            pie_chart2 = PieChart()
            pie_chart2.title = "Qayta Rasmiyalashtirish - Filiallar bo'yicha"
            pie_chart2.height = 12
            pie_chart2.width = 18

            pie_data2 = Reference(ws, min_col=8, min_row=3, max_row=len(svodka_df) + 3)
            pie_cats2 = Reference(ws, min_col=1, min_row=4, max_row=len(svodka_df) + 3)
            pie_chart2.add_data(pie_data2, titles_from_data=True)
            pie_chart2.set_categories(pie_cats2)
            pie_chart2.legend.position = 'r'

            ws3.add_chart(pie_chart2, "A37")

            # STATISTIKA - XULOSA
            ws3['A54'] = "STATISTIKA VA XULOSA"
            ws3['A54'].font = Font(bold=True, size=12, color="FFFFFF")
            ws3['A54'].fill = subheader_fill
            ws3['A54'].alignment = Alignment(horizontal='left', vertical='center')

            stats_row = 55
            stats_info = [
                ['Ko\'rsatkich', '2025', '2026', 'O\'zgarishi', '%'],
                ['Jami sug\'urta',
                 results['global_stats']['Sug\'urta_2025'],
                 results['global_stats']['Sug\'urta_2026'],
                 results['global_stats']['Sug\'urta_2026'] - results['global_stats']['Sug\'urta_2025'],
                 (results['global_stats']['Sug\'urta_2026'] - results['global_stats']['Sug\'urta_2025']) / max(results['global_stats']['Sug\'urta_2025'], 1) * 100],
                ['Jami mukofot',
                 results['global_stats']['Mukofot_2025'],
                 results['global_stats']['Mukofot_2026'],
                 results['global_stats']['Mukofot_2026'] - results['global_stats']['Mukofot_2025'],
                 (results['global_stats']['Mukofot_2026'] - results['global_stats']['Mukofot_2025']) / max(results['global_stats']['Mukofot_2025'], 1) * 100 if results['global_stats']['Mukofot_2025'] > 0 else 0],
                ['O\'rtacha mukofot / ta',
                 results['global_stats']['Mukofot_2025'] / max(results['global_stats']['Sug\'urta_2025'], 1),
                 results['global_stats']['Mukofot_2026'] / max(results['global_stats']['Sug\'urta_2026'], 1),
                 '',
                 ''],
            ]

            for row_idx, row_data in enumerate(stats_info, stats_row):
                for col_idx, value in enumerate(row_data, 1):
                    cell = ws3.cell(row=row_idx, column=col_idx)
                    cell.value = value

                    if row_idx == stats_row:
                        cell.fill = subheader_fill
                        cell.font = subheader_font
                    else:
                        if col_idx == 1:
                            cell.font = Font(bold=True)
                        cell.border = border

                    cell.alignment = Alignment(horizontal='right', vertical='center')

                    if col_idx > 1 and row_idx > stats_row:
                        if col_idx in [2, 3, 4]:
                            cell.number_format = '#,##0.00'
                        elif col_idx == 5:
                            cell.number_format = '0.00"%"'

            ws3.column_dimensions['A'].width = 22
            for col in range(2, 6):
                ws3.column_dimensions[chr(64 + col)].width = 16

            wb.save(excel_buffer)
            excel_buffer.seek(0)

            st.download_button(
                label="💾 PROFESSIONAL SVODKA EXCEL (Mukofot: Премия Пол)",
                data=excel_buffer,
                file_name="SVODKA_sugurta_2025_2026_professional.xlsx",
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
