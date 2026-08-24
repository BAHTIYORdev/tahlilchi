"""
ОСГО 2025/2026 fayllarini o'qish va tozalash moduli.
BytesIO (file uploader) va fayl yo'li ikkalasini qo'llab-quvvatlaydi.
"""

import os
import openpyxl
import pandas as pd
import glob
from io import BytesIO

CACHE_DIR = "cache"

SHEET_2025 = "ОСГО 2025 7 ойлик"
SHEET_2026 = "ОСГО 2026 7 ойлик"

COLMAP = {
    "Филиал": "branch",
    "Подразделение": "department",
    "Страхователь": "client",
    "ПИНФЛ/ИНН": "pinfl",
    "Премия (Пол)": "premium",
    "Дата выдачи": "date",
    "Создал": "agent",
    "Гос. номер": "plate",
    "Двигатель": "engine",
    "Кузов": "chassis",
    "Страхователь резидент": "resident",
    "Тех. паспорт сер и ном.": "tech_passport",
}

PLACEHOLDERS = {"РАКАМСИЗ", "RAQAMSIZ", "RAKAMSIZ", "-", "САМОСВАЛ", "NONE", "NAN", ""}

# PINFL/INN ustunidagi "bo'sh" qiymatlarni bildiruvchi belgilar
PINFL_NA_VALUES = {"<NA>", "nan", "None", "NaN", ""}


def _find_excel():
    """Loyiha papkasida Excel faylni avtomatik topish."""
    patterns = ["*.xlsx", "ОСГО*.xlsx", "OSGO*.xlsx"]
    for pattern in patterns:
        files = glob.glob(pattern)
        if files:
            return files[0]
    return None


def _clean_header(h):
    return h.strip() if isinstance(h, str) else h


def _load_sheet(file_source, sheet_name: str, year: int) -> pd.DataFrame:
    """
    Sarlavhadan keyin qancha bo'sh qator bo'lishidan qat'iy nazar,
    haqiqiy ma'lumot qatorlarini topib o'qiydi.
    file_source: str (path) yoki BytesIO object bo'lishi mumkin
    """
    print(f"  {sheet_name} o'qilmoqda ({year})...")
    wb = openpyxl.load_workbook(file_source, read_only=True, data_only=True)
    ws = wb[sheet_name]
    it = ws.iter_rows(values_only=True)

    header = [_clean_header(h) for h in next(it)]
    cols = [COLMAP.get(h, h) for h in header]
    keep_idx = [i for i, c in enumerate(cols) if c is not None]
    cols = [cols[i] for i in keep_idx]

    rows = []
    for row in it:
        if all(v is None for v in row):
            continue
        rows.append([row[i] for i in keep_idx])

    df = pd.DataFrame(rows, columns=cols)
    df["year"] = year

    text_cols = ["branch", "department", "client", "agent", "plate", "engine", "chassis", "tech_passport"]
    for c in text_cols:
        if c in df.columns:
            df[c] = df[c].astype(str).str.strip()

    if "pinfl" in df.columns:
        df["pinfl"] = pd.to_numeric(df["pinfl"], errors="coerce").astype("Int64").astype(str)

    if "date" in df.columns:
        df["date"] = pd.to_datetime(df["date"], errors="coerce")

    if "premium" in df.columns:
        df["premium"] = pd.to_numeric(df["premium"], errors="coerce")

    wb.close()
    return df


def load_all(excel_file=None, use_cache: bool = True):
    """
    2025 va 2026 varoqlarini DataFrame sifatida qaytaradi.
    excel_file: str (path), BytesIO object, yoki None (avtomatik topish)
    """

    if excel_file is None:
        excel_file = _find_excel()
        if excel_file is None:
            raise FileNotFoundError(
                "Excel fayl topilmadi! Drag-drop qilib faylni yuklang yoki loyiha papkasiga qo'ying."
            )
        print(f"✓ Fayl topildi: {excel_file}")

    os.makedirs(CACHE_DIR, exist_ok=True)
    cache_25 = os.path.join(CACHE_DIR, "df_2025.parquet")
    cache_26 = os.path.join(CACHE_DIR, "df_2026.parquet")

    is_file_obj = isinstance(excel_file, BytesIO)

    if use_cache and not is_file_obj and os.path.exists(cache_25) and os.path.exists(cache_26):
        print("✓ Kesh'dan yuklanmoqda...")
        df25 = pd.read_parquet(cache_25)
        df26 = pd.read_parquet(cache_26)
        return df25, df26

    print("Excel'dan o'qilmoqda...")
    df25 = _load_sheet(excel_file, SHEET_2025, 2025)
    df26 = _load_sheet(excel_file, SHEET_2026, 2026)

    if not is_file_obj:
        print("Kesh'ga saqlanmoqda...")
        df25.to_parquet(cache_25)
        df26.to_parquet(cache_26)

    return df25, df26


def is_individual(pinfl_series: pd.Series) -> pd.Series:
    """14 xonali = jismoniy shaxs ПИНФЛ."""
    return pinfl_series.str.len() == 14


def valid_chassis(df: pd.DataFrame) -> pd.DataFrame:
    """Кузov ustunida haqiqiy qiymati bor qatorlarni qaytaradi."""
    return df[~df["chassis"].str.upper().isin(PLACEHOLDERS)]


def analyze_retention(df25: pd.DataFrame, df26: pd.DataFrame) -> dict:
    """
    Filial darajasida mijoz (PINFL/INN) va avtomobil (kuzov) retention tahlili.

    - Mijoz retention PINFL/INN bo'yicha hisoblanadi: arenda/avto-arenda
      biznesida bitta INN ko'p marta uchrashi mumkin — bu normal holat,
      kamaytirilmaydi, hammasi hisobga olinadi.
    - Avto retention kuzov raqami bo'yicha hisoblanadi: PINFL/INN va kuzov
      raqami hech qachon almashmaydi. Mashina sotilib egasi o'zgargan bo'lsa
      ham, mashinaning o'zi qaytib sug'urtalangani alohida hisoblanadi
      ("egasi almashgan" holat sifatida — bu ham qayta kelgan biznes).

    Qaytaradi (dict):
      branch_client  — filial bo'yicha mijoz retention DataFrame
      branch_vehicle — filial bo'yicha avto retention DataFrame
      summary        — umumiy ko'rsatkichlar (dict)
      repeat_pinfl   — qayta kelgan PINFL/INN lar to'plami
      repeat_chassis — qayta kelgan kuzov raqamlari to'plami
    """
    # ---------- MIJOZLAR (PINFL/INN) ----------
    m25 = df25[~df25["pinfl"].isin(PINFL_NA_VALUES)]
    m26 = df26[~df26["pinfl"].isin(PINFL_NA_VALUES)]

    pinfl_2025_all = set(m25["pinfl"].unique())
    pinfl_2026_all = set(m26["pinfl"].unique())
    repeat_pinfl = pinfl_2025_all & pinfl_2026_all

    branch_25_by_pinfl = m25.groupby("pinfl")["branch"].first().to_dict()
    branch_26_by_pinfl = m26.groupby("pinfl")["branch"].first().to_dict()

    branches_all = sorted(set(m25["branch"].unique()) | set(m26["branch"].unique()))

    branch_rows = []
    for b in branches_all:
        pinfl_b_25 = {p for p, br in branch_25_by_pinfl.items() if br == b}
        clients_2025 = len(pinfl_b_25)
        repeat_b = pinfl_b_25 & pinfl_2026_all
        repeat_count = len(repeat_b)
        same_branch = sum(1 for p in repeat_b if branch_26_by_pinfl.get(p) == b)
        moved_branch = repeat_count - same_branch

        pinfl_b_26 = {p for p, br in branch_26_by_pinfl.items() if br == b}
        clients_2026 = len(pinfl_b_26)
        new_clients = len(pinfl_b_26 - pinfl_2025_all)

        retention_pct = round(repeat_count / clients_2025 * 100, 1) if clients_2025 > 0 else 0.0

        branch_rows.append({
            "Филиал": b,
            "Mijoz_2025": clients_2025,
            "Mijoz_2026": clients_2026,
            "Qayta_Mijoz": repeat_count,
            "Retention_%": retention_pct,
            "Ozida_Qoldi": same_branch,
            "Boshqa_Filialga_Otdi": moved_branch,
            "Yangi_Mijoz_2026": new_clients,
        })

    branch_client_df = pd.DataFrame(branch_rows).sort_values("Retention_%", ascending=False).reset_index(drop=True)

    # ---------- AVTOMOBILLAR (Kuzov) ----------
    v25 = valid_chassis(df25)
    v26 = valid_chassis(df26)

    chassis_2025_all = set(v25["chassis"].unique())
    chassis_2026_all = set(v26["chassis"].unique())
    repeat_chassis = chassis_2025_all & chassis_2026_all

    branch_25_by_chassis = v25.groupby("chassis")["branch"].first().to_dict()
    branch_26_by_chassis = v26.groupby("chassis")["branch"].first().to_dict()
    owner_25_by_chassis = v25.groupby("chassis")["pinfl"].first().to_dict()
    owner_26_by_chassis = v26.groupby("chassis")["pinfl"].first().to_dict()

    branches_v_all = sorted(set(v25["branch"].unique()) | set(v26["branch"].unique()))

    veh_rows = []
    for b in branches_v_all:
        chassis_b_25 = {c for c, br in branch_25_by_chassis.items() if br == b}
        vehicles_2025 = len(chassis_b_25)
        repeat_b = chassis_b_25 & chassis_2026_all
        repeat_count = len(repeat_b)

        same_owner = sum(
            1 for c in repeat_b
            if owner_25_by_chassis.get(c) == owner_26_by_chassis.get(c)
        )
        owner_changed = repeat_count - same_owner

        chassis_b_26 = {c for c, br in branch_26_by_chassis.items() if br == b}
        vehicles_2026 = len(chassis_b_26)
        new_vehicles = len(chassis_b_26 - chassis_2025_all)

        retention_pct = round(repeat_count / vehicles_2025 * 100, 1) if vehicles_2025 > 0 else 0.0

        veh_rows.append({
            "Филиал": b,
            "Avto_2025": vehicles_2025,
            "Avto_2026": vehicles_2026,
            "Qayta_Avto": repeat_count,
            "Retention_%": retention_pct,
            "Ozi_Egasida_Qoldi": same_owner,
            "Egasi_Almashgan": owner_changed,
            "Yangi_Avto_2026": new_vehicles,
        })

    branch_vehicle_df = pd.DataFrame(veh_rows).sort_values("Retention_%", ascending=False).reset_index(drop=True)

    total_owner_changed = sum(
        1 for c in repeat_chassis
        if owner_25_by_chassis.get(c) != owner_26_by_chassis.get(c)
    )
    total_same_owner = len(repeat_chassis) - total_owner_changed

    summary = {
        "mijoz_2025": len(pinfl_2025_all),
        "mijoz_2026": len(pinfl_2026_all),
        "qayta_mijoz": len(repeat_pinfl),
        "mijoz_retention_%": round(len(repeat_pinfl) / len(pinfl_2025_all) * 100, 1) if pinfl_2025_all else 0.0,
        "avto_2025": len(chassis_2025_all),
        "avto_2026": len(chassis_2026_all),
        "qayta_avto": len(repeat_chassis),
        "avto_retention_%": round(len(repeat_chassis) / len(chassis_2025_all) * 100, 1) if chassis_2025_all else 0.0,
        "avto_ozi_egasida": total_same_owner,
        "avto_egasi_almashgan": total_owner_changed,
    }

    return {
        "branch_client": branch_client_df,
        "branch_vehicle": branch_vehicle_df,
        "summary": summary,
        "repeat_pinfl": repeat_pinfl,
        "repeat_chassis": repeat_chassis,
    }


if __name__ == "__main__":
    df25, df26 = load_all()
    print(f"✓ 2025: {df25.shape[0]} qator | 2026: {df26.shape[0]} qator")