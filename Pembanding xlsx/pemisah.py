#!/usr/bin/env python3
import argparse
import os
import sys
import pandas as pd

# ---------- Helper IO ----------
def read_table(path: str, sheet: str | int | None):
    ext = os.path.splitext(path)[1].lower()
    try:
        if ext in [".xlsx", ".xls"]:
            return pd.read_excel(path, sheet_name=sheet if sheet is not None else 0, engine="openpyxl")
        elif ext == ".csv":
            return pd.read_csv(path, dtype=str, keep_default_na=False)
        else:
            raise ValueError(f"Ekstensi tidak didukung: {ext}. Pakai .xlsx/.xls/.csv")
    except Exception as e:
        print(f"Gagal membaca '{path}': {e}")
        sys.exit(1)

def write_table(df: pd.DataFrame, path: str, sheet: str | None):
    ext = os.path.splitext(path)[1].lower()
    try:
        if ext in [".xlsx", ".xls"]:
            # Tulis 1 sheet bernama sheet jika ada, selain itu default "Sheet1"
            sheet_name = sheet if isinstance(sheet, str) and sheet.strip() else "Sheet1"
            df.to_excel(path, index=False, sheet_name=sheet_name, engine="openpyxl")
        elif ext == ".csv":
            df.to_csv(path, index=False)
        else:
            raise ValueError(f"Ekstensi tidak didukung untuk tulis: {ext}")
    except Exception as e:
        print(f"Gagal menulis '{path}': {e}")
        sys.exit(1)

# ---------- Column detection ----------
def normalize_name(s: str) -> str:
    return "".join(ch for ch in s.lower() if not ch.isspace() and ch not in "_-")

def find_column(df: pd.DataFrame, want: str, candidates_extra: list[str] | None = None) -> str:
    """
    Temukan kolom berdasarkan nama target (mis. 'dataId') dengan toleransi spasi/underscore/kasus.
    """
    want_norm = normalize_name(want)
    name_map = {col: normalize_name(str(col)) for col in df.columns}
    # Langsung cocok
    for col, norm in name_map.items():
        if norm == want_norm:
            return col
    # Coba kandidat tambahan (mis. 'data id', 'data_id', 'iddata')
    candidates = [want, "data id", "data_id", "id data", "iddata", "dataid"] + (candidates_extra or [])
    cand_norms = {normalize_name(c): c for c in candidates}
    for col, norm in name_map.items():
        if norm in cand_norms:
            return col
    # Gagal
    raise KeyError(f"Tidak menemukan kolom '{want}'. Kolom tersedia: {list(df.columns)}")

def normalize_series(s: pd.Series) -> pd.Series:
    # Jadikan string dan strip spasi
    return s.astype(str).str.strip()

# ---------- Core ----------
def make_output_path(b_path: str, inplace: bool) -> str:
    if inplace:
        return b_path
    base, ext = os.path.splitext(b_path)
    return f"{base}_filtered{ext}"

def main():
    ap = argparse.ArgumentParser(
        description="Filter file B (data baru) dengan master A: hapus baris B yang dataId-nya sudah ada di A."
    )
    ap.add_argument("--a", required=True, help="Path file master (A) [.xlsx/.csv]")
    ap.add_argument("--b", required=True, help="Path file data baru (B) [.xlsx/.csv]")
    ap.add_argument("--sheet-a", default=None, help="Nama/indeks sheet A jika Excel (default sheet pertama)")
    ap.add_argument("--sheet-b", default=None, help="Nama/indeks sheet B jika Excel (default sheet pertama)")
    ap.add_argument("--col-a", default="dataId", help="Nama kolom dataId di A (default: dataId)")
    ap.add_argument("--col-b", default="dataId", help="Nama kolom dataId di B (default: dataId)")
    ap.add_argument("--in-place", action="store_true", help="Tulis hasil menimpa file B (in-place)")
    args = ap.parse_args()

    # Baca A dan B
    print("[*] Membaca file A (master)...")
    df_a = read_table(args.a, args.sheet_a)
    print(f"    - baris A: {len(df_a)}")

    print("[*] Membaca file B (data baru)...")
    df_b = read_table(args.b, args.sheet_b)
    print(f"    - baris B: {len(df_b)}")

    # Deteksi kolom dataId
    try:
        colA = find_column(df_a, args.col_a)
        colB = find_column(df_b, args.col_b)
    except KeyError as e:
        print(e)
        sys.exit(2)

    # Kumpulan dataId di A (master)
    a_ids = set(normalize_series(df_a[colA]).dropna())
    if "" in a_ids:
        # Buang string kosong dari set master agar dataId kosong di B tidak dianggap duplikat
        a_ids.discard("")

    # Filter B: keep hanya yang dataId-nya TIDAK ada di A
    b_ids_norm = normalize_series(df_b[colB])
    mask_keep = ~b_ids_norm.isin(a_ids)
    df_b_filtered = df_b[mask_keep].copy()

    removed = len(df_b) - len(df_b_filtered)
    print(f"[*] Dihapus dari B (karena ada di A): {removed} baris")
    print(f"[*] Sisa baris B: {len(df_b_filtered)}")

    # Tulis hasil
    out_path = make_output_path(args.b, args.in_place)
    write_table(df_b_filtered, out_path, args.sheet_b if isinstance(args.sheet_b, str) else None)
    print(f"[OK] Tersimpan: {out_path}")

if __name__ == "__main__":
    main()
