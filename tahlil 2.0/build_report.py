"""
Excel export funktsiyasi - tahlil natijalarini Excel faylga aylantirib yuklab olish
+ Grafik va formatlar bilan
"""

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from io import BytesIO
from data_loader import is_individual, valid_chassis, analyze_retention


def _add_retention_charts(ws, count_min_col, count_max_col, pct_col, cat_col=1):
    """Filial retention sheetlariga ikkita bar chart qo'shadi: miqdor va foiz."""
    max_row = ws.max_row
    if max_row < 2:
        return

    cats = Reference(ws, min_col=cat_col, max_col=cat_col, min_row=2, max_row=max_row)

    chart1 = BarChart()
    chart1.type = "col"
    chart1.title = "2025 vs 2026 (miqdor)"
    chart1.y_axis.title = "Soni"
    chart1.x_axis.title = "Filial"
    data1 = Reference(ws, min_col=count_min_col, max_col=count_max_col, min_row=1, max_row=max_row)
    chart1.add_data(data1, titles_from_data=True)
    chart1.set_categories(cats)
    chart1.height, chart1.width = 10, 24
    ws.add_chart(chart1, "J2")

    chart2 = BarChart()
    chart2.type = "col"
    chart2.title = "Retention % (filial bo'yicha)"
    chart2.y_axis.title = "%"
    chart2.x_axis.title = "Filial"
    data2 = Reference(ws, min_col=pct_col, max_col=pct_col, min_row=1, max_row=max_row)
    chart2.add_data(data2, titles_from_data=True)
    chart2.set_categories(cats)
    chart2.height, chart2.width = 10, 24
    ws.add_chart(chart2, "J22")


def create_export_excel(df25, df26, repeat_individuals=None, repeat_cars=None, retention=None):
    """
    Tahlilning barcha natijalarini bitta Excel faylga aylantirib qaytaradi.

    Sheets:
    1. Filiallar statistikasi (2025 vs 2026)
    2. Mijoz Retention (filial bo'yicha, PINFL/INN)
    3. Avto Retention (filial bo'yicha, kuzov + egasi almashgani)
    4. Qayta mijozlar (jismoniy shaxslar)
    5. Qayta avtomobillar (kuzov raqamlari)
    6. 2025 jismoniy shaxslar
    7. 2026 jismoniy shaxslar
    8. 2025 avtomobillar
    9. 2026 avtomobillar
    10. Umumiy statistika
    """

    if retention is None:
        retention = analyze_retention(df25, df26)

    excel_buffer = BytesIO()

    with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:

        # === SHEET 1: FILIALLAR STATISTIKASI ===
        filial_2025 = df25["branch"].value_counts().sort_index()
        filial_2026 = df26["branch"].value_counts().sort_index()

        branches_sorted = sorted(set(filial_2025.index) | set(filial_2026.index))
        data = []
        for b in branches_sorted:
            c25 = filial_2025.get(b, 0)
            c26 = filial_2026.get(b, 0)
            d = c26 - c25
            p = (d / c25 * 100) if c25 > 0 else 0 if c26 == 0 else 999
            data.append({
                "Филиал": b,
                "2025": c25,
                "2026": c26,
                "Farq": d,
                "%": round(p, 1)
            })

        df_branches = pd.DataFrame(data)
        df_branches.to_excel(writer, sheet_name="Filiallar", index=False)

        # === SHEET 2: MIJOZ RETENTION (filial bo'yicha) ===
        retention["branch_client"].to_excel(writer, sheet_name="Mijoz Retention", index=False)

        # === SHEET 3: AVTO RETENTION (filial bo'yicha) ===
        retention["branch_vehicle"].to_excel(writer, sheet_name="Avto Retention", index=False)

        # === SHEET 4: QAYTA MIJOZLAR ===
        if repeat_individuals:
            repeat_stats = []
            for pinfl in repeat_individuals:
                c25 = len(df25[df25["pinfl"] == pinfl])
                c26 = len(df26[df26["pinfl"] == pinfl])
                rows25 = df25[df25["pinfl"] == pinfl]
                client_name = rows25["client"].iloc[0] if len(rows25) > 0 else "-"
                branch25 = rows25["branch"].iloc[0] if len(rows25) > 0 else "-"
                branch26 = df26[df26["pinfl"] == pinfl]["branch"].iloc[0] if len(df26[df26["pinfl"] == pinfl]) > 0 else "-"

                repeat_stats.append({
                    "PINFL": pinfl,
                    "Nomi": client_name,
                    "Filial_2025": branch25,
                    "Filial_2026": branch26,
                    "Polislar_2025": c25,
                    "Polislar_2026": c26,
                    "Jami": c25 + c26
                })

            df_repeat = pd.DataFrame(repeat_stats).sort_values("Polislar_2026", ascending=False)
            df_repeat.to_excel(writer, sheet_name="Qayta Mijozlar", index=False)

        # === SHEET 5: QAYTA AVTOMOBILLAR ===
        if repeat_cars:
            car_stats = []
            for chassis in repeat_cars:
                r25 = df25[df25["chassis"] == chassis]
                r26 = df26[df26["chassis"] == chassis]
                plate25 = r25["plate"].iloc[0] if len(r25) > 0 else "-"
                plate26 = r26["plate"].iloc[0] if len(r26) > 0 else "-"
                engine25 = r25["engine"].iloc[0] if len(r25) > 0 else "-"
                engine26 = r26["engine"].iloc[0] if len(r26) > 0 else "-"
                branch25 = r25["branch"].iloc[0] if len(r25) > 0 else "-"
                branch26 = r26["branch"].iloc[0] if len(r26) > 0 else "-"
                pinfl25 = r25["pinfl"].iloc[0] if len(r25) > 0 else "-"
                pinfl26 = r26["pinfl"].iloc[0] if len(r26) > 0 else "-"
                owner_changed = "Ha" if pinfl25 != pinfl26 else "Yo'q"

                car_stats.append({
                    "Kuzov": chassis,
                    "Plate_2025": plate25,
                    "Plate_2026": plate26,
                    "Engine_2025": engine25,
                    "Engine_2026": engine26,
                    "Filial_2025": branch25,
                    "Filial_2026": branch26,
                    "Egasi_Almashgan": owner_changed,
                    "Polislar_2025": len(r25),
                    "Polislar_2026": len(r26),
                    "Jami": len(r25) + len(r26)
                })

            df_cars = pd.DataFrame(car_stats).sort_values("Polislar_2026", ascending=False)
            df_cars.to_excel(writer, sheet_name="Qayta Avtomobillar", index=False)

        # === SHEET 6: 2025 JISMONIY SHAXSLAR ===
        ind25 = df25[is_individual(df25["pinfl"])]
        ind25_grouped = ind25.groupby("pinfl").agg({
            "client": "first",
            "branch": "first",
            "premium": "sum",
            "pinfl": "count"
        }).rename(columns={"pinfl": "Polislar"}).reset_index()
        ind25_grouped.columns = ["PINFL", "Nomi", "Filial", "Jami_Premium", "Polislar"]
        ind25_grouped = ind25_grouped.sort_values("Polislar", ascending=False)
        ind25_grouped.to_excel(writer, sheet_name="2025_Jismoniy", index=False)

        # === SHEET 7: 2026 JISMONIY SHAXSLAR ===
        ind26 = df26[is_individual(df26["pinfl"])]
        ind26_grouped = ind26.groupby("pinfl").agg({
            "client": "first",
            "branch": "first",
            "premium": "sum",
            "pinfl": "count"
        }).rename(columns={"pinfl": "Polislar"}).reset_index()
        ind26_grouped.columns = ["PINFL", "Nomi", "Filial", "Jami_Premium", "Polislar"]
        ind26_grouped = ind26_grouped.sort_values("Polislar", ascending=False)
        ind26_grouped.to_excel(writer, sheet_name="2026_Jismoniy", index=False)

        # === SHEET 8: 2025 AVTOMOBILLAR ===
        aut25 = valid_chassis(df25)
        aut25_grouped = aut25.groupby("chassis").agg({
            "plate": "first",
            "engine": "first",
            "branch": "first",
            "premium": "sum",
            "chassis": "count"
        }).rename(columns={"chassis": "Polislar"}).reset_index()
        aut25_grouped.columns = ["Kuzov", "Plate", "Engine", "Filial", "Jami_Premium", "Polislar"]
        aut25_grouped = aut25_grouped.sort_values("Polislar", ascending=False)
        aut25_grouped.to_excel(writer, sheet_name="2025_Avtomobillar", index=False)

        # === SHEET 9: 2026 AVTOMOBILLAR ===
        aut26 = valid_chassis(df26)
        aut26_grouped = aut26.groupby("chassis").agg({
            "plate": "first",
            "engine": "first",
            "branch": "first",
            "premium": "sum",
            "chassis": "count"
        }).rename(columns={"chassis": "Polislar"}).reset_index()
        aut26_grouped.columns = ["Kuzov", "Plate", "Engine", "Filial", "Jami_Premium", "Polislar"]
        aut26_grouped = aut26_grouped.sort_values("Polislar", ascending=False)
        aut26_grouped.to_excel(writer, sheet_name="2026_Avtomobillar", index=False)

        # === SHEET 10: UMUMIY STATISTIKA ===
        s = retention["summary"]
        stats_data = {
            "Ko'rsatkich": [
                "2025 Jami Polislar",
                "2026 Jami Polislar",
                "Farq (2026 - 2025)",
                "O'sish foizi (%)",
                "2025 Filiallar soni",
                "2026 Filiallar soni",
                "--- MIJOZ RETENTION ---",
                "Mijoz (PINFL/INN) 2025",
                "Mijoz (PINFL/INN) 2026",
                "Qayta Mijoz",
                "Mijoz Retention %",
                "--- AVTO RETENTION ---",
                "Avtomobil 2025",
                "Avtomobil 2026",
                "Qayta Avtomobil",
                "Avto Retention %",
                "Avto - o'zi egasida qoldi",
                "Avto - egasi almashgan (qayta sug'urtalangan)",
            ],
            "Qiymati": [
                len(df25),
                len(df26),
                len(df26) - len(df25),
                f"{(len(df26)/len(df25)-1)*100:.1f}%" if len(df25) > 0 else "0%",
                df25["branch"].nunique(),
                df26["branch"].nunique(),
                "",
                s["mijoz_2025"],
                s["mijoz_2026"],
                s["qayta_mijoz"],
                f"{s['mijoz_retention_%']}%",
                "",
                s["avto_2025"],
                s["avto_2026"],
                s["qayta_avto"],
                f"{s['avto_retention_%']}%",
                s["avto_ozi_egasida"],
                s["avto_egasi_almashgan"],
            ]
        }
        df_stats = pd.DataFrame(stats_data)
        df_stats.to_excel(writer, sheet_name="Statistika", index=False)

    # === FORMATNI QISQA SOZLASH ===
    excel_buffer.seek(0)
    wb = load_workbook(excel_buffer)

    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for column_cells in ws.columns:
            col_letter = column_cells[0].column_letter
            max_len = max(
                (len(str(c.value)) for c in column_cells[:200] if c.value is not None),
                default=10
            )
            ws.column_dimensions[col_letter].width = min(max_len + 2, 50)
        ws.freeze_panes = "A2"

    # Retention sheetlariga grafik qo'shish
    # Mijoz Retention: B,C = Mijoz_2025, Mijoz_2026; E = Retention_%
    _add_retention_charts(wb["Mijoz Retention"], count_min_col=2, count_max_col=3, pct_col=5)
    # Avto Retention: B,C = Avto_2025, Avto_2026; E = Retention_%
    _add_retention_charts(wb["Avto Retention"], count_min_col=2, count_max_col=3, pct_col=5)

    wb.save(excel_buffer)
    excel_buffer.seek(0)
    return excel_buffer


def create_report(output_file="OSGO_ANALYSIS.xlsx"):
    """Lokal file o'rnatish uchun (agar Python skripti ishga tushirilsa)"""
    from data_loader import load_all

    print("Data yuklanmoqda...")
    df25, df26 = load_all()

    ind25 = df25[is_individual(df25["pinfl"])]["pinfl"].unique()
    ind26 = df26[is_individual(df26["pinfl"])]["pinfl"].unique()
    repeat_ind = sorted(set(ind25) & set(ind26))

    aut25 = valid_chassis(df25)["chassis"].unique()
    aut26 = valid_chassis(df26)["chassis"].unique()
    repeat_aut = sorted(set(aut25) & set(aut26))

    retention = analyze_retention(df25, df26)

    excel_file = create_export_excel(df25, df26, repeat_ind, repeat_aut, retention)

    with open(output_file, 'wb') as f:
        f.write(excel_file.getvalue())

    s = retention["summary"]
    print(f"✓ Report tayyorlandi: {output_file}")
    print(f"  Filiallar: {len(set(df25['branch'] | df26['branch']))}")
    print(f"  2025 polis: {len(df25)}, 2026 polis: {len(df26)}")
    print(f"  Mijoz retention: {s['mijoz_retention_%']}% ({s['qayta_mijoz']}/{s['mijoz_2025']})")
    print(f"  Avto retention: {s['avto_retention_%']}% ({s['qayta_avto']}/{s['avto_2025']})")
    print(f"  Avto - egasi almashgan: {s['avto_egasi_almashgan']}")


if __name__ == "__main__":
    create_report()