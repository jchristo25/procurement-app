# -*- coding: utf-8 -*-
"""
PROCUREMENT ANALYSIS - data pembelian 2024-2025 (hasil konversi / matching barang)

Input  : file 'pembelian_terkonversi' (xlsx / csv) di folder PATH
         sheet utama: PEMBELIAN (+ opsional RINGKASAN_MATCH, PERLU_REVIEW, BARANG_LEGACY)
         file kurs  : kurs_historis_idr.csv (kolom TANGGAL, CURR_ISO, KURS_IDR_PER_UNIT)
Output : folder PATH/procurement_analysis/IDR/
         - workbook dan grafik; seluruh nominal dikonversi ke IDR (kurs rata-rata tahunan)

Jalankan di Jupyter: cukup panggil main() setelah mengatur konfigurasi di bawah.
"""
import os
import re
import glob
import warnings

import numpy as np
import pandas as pd

warnings.filterwarnings("ignore")

# =============================================================================
# 0. KONFIGURASI
# =============================================================================
from config_path import HASIL as _HASIL   # [UBAH] base path terpusat (dulu: folder kerja saat ini / "hasil")
PATH = os.environ.get("PROCUREMENT_PATH", str(_HASIL))

FILE_NAME = "pembelian_terkonversi"          # nama file tanpa ekstensi
SHEET_PEMBELIAN = "PEMBELIAN"
OUT_DIR = os.path.join(PATH, "procurement_analysis")

# Status match yang dianggap andal untuk analisis harga antar-transaksi.
RELIABLE_STATUS = {"COCOK_KODE", "COCOK_KODE_NORMAL", "COCOK_PART_NUMBER",
                   "COCOK_NAMA_TINGGI", "COCOK_REVIEW_MANUAL"}

ABC_A, ABC_B = 0.80, 0.95      # batas kumulatif spend untuk kelas A dan B
MIN_TX_PRICE = 3               # minimal jumlah transaksi per barang agar dianalisis harganya
BENCHMARK_Q = 0.25             # harga benchmark = kuantil ke-25 harga satuan per barang
IQR_K = 1.5                    # pengali IQR untuk deteksi outlier harga
MIN_LINES_SUPPLIER_INDEX = 20  # minimal baris agar supplier masuk price index
TOP_N = 20

# --- Validasi harga (dijalankan di clean(), sebelum semua analisis) ---
# Harga satuan > RASIO_EKSTREM_KATEGORI x median kategori+satuan -> dikeluarkan.
RASIO_EKSTREM_KATEGORI = 1000
# Minimal baris dalam kelompok kategori+satuan agar median kategori dianggap layak.
MIN_BARIS_KATEGORI = 10
# Baris mata uang asing yang harganya (setelah konversi) > RASIO_CURR_CURIGA x median
# harga rupiah barang yang sama -> dicurigai salah label mata uang.
RASIO_CURR_CURIGA = 50
# True = baris TOTAL != Qty x Harga dikoreksi memakai Qty x Harga (bukan dikeluarkan).
KOREKSI_TOTAL_MISMATCH = True

# Ambang PO kecil (semua nilai sudah dalam IDR)
SMALL_PO_LIMIT_BY_CURR = {"IDR": 1_000_000}

# PENTING: pada data sumber PT XYZ, HARGASATUAN dan TOTAL SUDAH dalam rupiah;
# kolom CURR hanya label mata uang asli PO. True = jangan dikalikan kurs lagi.
# Ubah ke False hanya jika nominal sumber benar-benar dalam mata uang asing.
NOMINAL_SUMBER_SUDAH_IDR = True

# File kurs: kurs rata-rata TAHUNAN per mata uang dipakai untuk semua transaksi di tahun itu.
# FX_RATE_FILE = os.path.join(PATH, "kurs_historis_idr.csv")
FX_SEP = None   # None = deteksi otomatis (; atau , atau tab). Isi ";" jika ingin dipaksa.

# Nama mata uang yang ada di data sumber -> kode ISO pada file kurs.
SOURCE_TO_ISO = {
    "RP": "IDR",
    "IDR": "IDR",
    "USD": "USD",
    "EUR": "EUR",
    "GBP": "GBP",
    "JPY": "JPY",
    "SGD": "SGD",
    "RM": "MYR",
    "MYR": "MYR",
    "YUAN": "CNY",
    "CNY": "CNY",
    # Baris tanpa kode mata uang dianggap rupiah. Hapus baris ini jika tidak ingin diasumsikan.
    "TIDAK_DIISI": "IDR",
}


def log(msg):
    print(f"[PROCUREMENT] {msg}")


def fmt_money(x, currency):
    return f"{currency} {x:,.0f}".replace(",", ".")


def pick(d, cols):
    """Ambil hanya kolom yang tersedia."""
    return d[[c for c in cols if c in d.columns]]


# =============================================================================
# 1. LOAD DATA
# =============================================================================
def find_input():
    for ext in (".xlsx", ".xlsm", ".xls", ".csv"):
        p = os.path.join(PATH, FILE_NAME + ext)
        if os.path.exists(p):
            return p
    hits = glob.glob(os.path.join(PATH, FILE_NAME + "*"))
    if hits:
        return hits[0]
    raise FileNotFoundError(f"File '{FILE_NAME}' tidak ditemukan di {PATH}")


def load_data(source=None):
    """
    source = None            -> cari file di PATH (perilaku lama)
           = DataFrame       -> dipakai langsung (hasil konversi di dashboard)
           = path / file-like (hasil upload Streamlit) berekstensi xlsx/xls/xlsm/csv
    Return: (df_pembelian, extra) ; extra = dict sheet pendukung (bila ada).
    """
    extra = {}
    if isinstance(source, pd.DataFrame):
        return source.copy(), extra

    if source is None:
        source = find_input()
    nama = str(getattr(source, "name", source)).lower()
    if hasattr(source, "seek"):
        source.seek(0)          # file upload bisa dibaca ulang
    log(f"Membaca: {nama}")

    if nama.endswith((".xlsx", ".xlsm", ".xls")):
        # Catatan: file 238 ribu baris bisa butuh beberapa menit untuk dibaca.
        xl = pd.ExcelFile(source)
        sheet = SHEET_PEMBELIAN if SHEET_PEMBELIAN in xl.sheet_names else xl.sheet_names[0]
        df = xl.parse(sheet)
        for sh in ("RINGKASAN_MATCH", "PERLU_REVIEW", "BARANG_LEGACY"):
            if sh in xl.sheet_names:
                extra[sh] = xl.parse(sh)
    else:
        df = pd.read_csv(source, sep=None, engine="python", dtype=str, encoding="utf-8-sig")
    return df, extra


# =============================================================================
# 2. PEMBERSIHAN & STANDARDISASI
# =============================================================================
def to_number(s):
    """Ubah kolom ke numerik; mengerti format Indonesia (1.234,56) maupun 1234.56."""
    if pd.api.types.is_numeric_dtype(s):
        return s.astype(float)
    x = s.astype(str).str.strip().str.replace(r"(?i)rp|\s", "", regex=True)
    x = x.replace({"": np.nan, "nan": np.nan, "None": np.nan})

    has_dot = x.str.contains(r"\.", na=False)
    has_com = x.str.contains(",", na=False)
    both = has_dot & has_com
    only_com = has_com & ~has_dot
    thousand_dot = has_dot & ~has_com & x.str.match(r"^-?\d{1,3}(\.\d{3})+$", na=False)

    x = x.where(~both, x.str.replace(".", "", regex=False).str.replace(",", ".", regex=False))
    x = x.where(~only_com, x.str.replace(",", ".", regex=False))
    x = x.where(~thousand_dot, x.str.replace(".", "", regex=False))
    return pd.to_numeric(x, errors="coerce")


# def load_fx_annual():
#     """Baca file kurs dan hitung rata-rata kurs per (CURR_ISO, TAHUN)."""
#     if not os.path.exists(FX_RATE_FILE):
#         raise FileNotFoundError(
#             f"File kurs tidak ditemukan: {FX_RATE_FILE}. "
#             "Buat kurs_historis_idr.csv dengan kolom TANGGAL, CURR_ISO, KURS_IDR_PER_UNIT."
#         )
#     fx = pd.read_csv(FX_RATE_FILE, sep=FX_SEP, engine="python", dtype=str)
#     fx.columns = [str(c).strip().upper() for c in fx.columns]

#     required = {"TANGGAL", "CURR_ISO", "KURS_IDR_PER_UNIT"}
#     missing_cols = required - set(fx.columns)
#     if missing_cols:
#         raise ValueError("Kolom wajib pada file kurs tidak ada: " + ", ".join(sorted(missing_cols)))

#     fx["TANGGAL"] = pd.to_datetime(fx["TANGGAL"], dayfirst=True, errors="coerce").dt.normalize()
#     fx["CURR_ISO"] = fx["CURR_ISO"].astype(str).str.strip().str.upper()
#     fx["KURS_IDR_PER_UNIT"] = to_number(fx["KURS_IDR_PER_UNIT"])
#     fx = fx.dropna(subset=["TANGGAL", "CURR_ISO", "KURS_IDR_PER_UNIT"])
#     fx = fx[fx["KURS_IDR_PER_UNIT"] > 0]
#     if fx.empty:
#         raise ValueError("File kurs tidak memiliki kurs valid.")

#     fx["TAHUN"] = fx["TANGGAL"].dt.year.astype(int)
#     return (fx.groupby(["CURR_ISO", "TAHUN"], as_index=False)
#               .agg(KURS_IDR_PER_UNIT=("KURS_IDR_PER_UNIT", "mean")))


def apply_idr_conversion(df):
    """
    Pertahankan nilai dan kode mata uang sumber, lalu tambahkan nilai IDR.
    Kurs = rata-rata tahunan per mata uang (tanpa batas umur kurs).
    Jika tahun transaksi tidak ada di file kurs, dipakai kurs tahun terdekat
    dan ditandai pada kolom KURS_SUMBER.
    """
    df = df.copy()

    df["CURR_ASLI"] = df["CURR"].fillna("TIDAK_DIISI").astype("string").str.strip().str.upper()
    df["TOTAL_ASLI"] = df["TOTAL"].copy()
    df["HARGASATUAN_ASLI"] = df["HARGASATUAN"].copy()

    n_blank = int((df["CURR_ASLI"] == "TIDAK_DIISI").sum())
    if n_blank:
        log(f"PERHATIAN: {n_blank:,} baris tanpa kode mata uang; diperlakukan sesuai SOURCE_TO_ISO['TIDAK_DIISI'].")

    df["CURR_ISO"] = df["CURR_ASLI"].map(SOURCE_TO_ISO)

    unknown = sorted(df.loc[df["CURR_ISO"].isna(), "CURR_ASLI"].dropna().unique().tolist())
    if unknown:
        raise ValueError(
            "Kode mata uang sumber belum dipetakan di SOURCE_TO_ISO: " + ", ".join(map(str, unknown))
        )

    if NOMINAL_SUMBER_SUDAH_IDR:
        # Nominal sudah rupiah: kurs = 1, CURR_ASLI tetap disimpan sebagai label PO asli.
        log("Nominal sumber dianggap SUDAH dalam IDR; tidak ada perkalian kurs.")
        df["KURS_IDR_PER_UNIT"] = 1.0
        df["KURS_SUMBER"] = "SUDAH_IDR_DI_SUMBER"
        df["TOTAL_IDR"] = df["TOTAL_ASLI"]
        df["HARGASATUAN_IDR"] = df["HARGASATUAN_ASLI"]
        df["TOTAL"] = df["TOTAL_IDR"]
        df["HARGASATUAN"] = df["HARGASATUAN_IDR"]
        df["CURR"] = "IDR"
        return df

    raise NotImplementedError(
        "Konversi kurs asing dinonaktifkan (load_fx_annual dikomentari). "
        "Pertahankan NOMINAL_SUMBER_SUDAH_IDR = True atau aktifkan kembali load_fx_annual."
    )
    is_idr = (df["CURR_ISO"] == "IDR").to_numpy(dtype=bool)
    foreign_iso = sorted(set(df["CURR_ISO"].dropna().astype(str)) - {"IDR"})

    rates = np.full(len(df), np.nan, dtype=float)
    sources = np.full(len(df), "", dtype=object)
    rates[is_idr] = 1.0
    sources[is_idr] = "IDR"

    if foreign_iso:
        # fx_annual = load_fx_annual()
        fx_annual = fx_annual[fx_annual["CURR_ISO"].isin(foreign_iso)]

        avail = fx_annual.groupby("CURR_ISO")["TAHUN"].apply(list).to_dict()
        rate_map = {(r.CURR_ISO, int(r.TAHUN)): float(r.KURS_IDR_PER_UNIT)
                    for r in fx_annual.itertuples(index=False)}

        years = df["TGL"].dt.year
        need = (pd.DataFrame({"CURR_ISO": df["CURR_ISO"].astype(object).to_numpy(),
                              "TAHUN": years.to_numpy(dtype=float)})
                .loc[~is_idr].dropna().drop_duplicates())

        rows = []
        for iso, yr in need.itertuples(index=False):
            yr = int(yr)
            ys = avail.get(iso)
            # if not ys:
            #     raise ValueError(
            #         f"Mata uang {iso} tidak ada sama sekali di file kurs ({FX_RATE_FILE}). "
            #         "Tambahkan kurs untuk mata uang tersebut."
            #     )
            # use = yr if yr in ys else min(ys, key=lambda y: (abs(y - yr), y))
            rows.append({
                "CURR_ISO": iso,
                "TAHUN": float(yr),
                "KURS_IDR_PER_UNIT": rate_map[(iso, int(use))],
                "KURS_SUMBER": "TAHUN_SAMA" if use == yr else f"TAHUN_TERDEKAT_{int(use)}",
            })
        lookup = pd.DataFrame(rows, columns=["CURR_ISO", "TAHUN", "KURS_IDR_PER_UNIT", "KURS_SUMBER"])

        fallback = lookup[lookup["KURS_SUMBER"] != "TAHUN_SAMA"]
        for r in fallback.itertuples(index=False):
            log(f"PERHATIAN: kurs {r.CURR_ISO} tahun {int(r.TAHUN)} tidak ada di file kurs; "
                f"dipakai {r.KURS_SUMBER} ({r.KURS_IDR_PER_UNIT:,.2f}).")

        tmp = pd.DataFrame({
            "CURR_ISO": df["CURR_ISO"].astype(object).to_numpy(),
            "TAHUN": years.to_numpy(dtype=float),
        }).merge(lookup, on=["CURR_ISO", "TAHUN"], how="left")

        mapped_rates = tmp["KURS_IDR_PER_UNIT"].to_numpy(dtype=float, copy=True)
        mapped_src = tmp["KURS_SUMBER"].astype(object).to_numpy(copy=True)
        mapped_rates[is_idr] = 1.0
        mapped_src[is_idr] = "IDR"
        rates, sources = mapped_rates, mapped_src

        missing_rate = np.isnan(rates)
        if missing_rate.any():
            contoh = (df.loc[missing_rate, ["TGL", "CURR_ASLI", "CURR_ISO"]].head(10))
            raise ValueError(
                "Kurs tidak dapat ditentukan untuk sebagian transaksi (kemungkinan tanggal "
                "transaksi tidak terbaca). Contoh:\n" + contoh.to_string(index=False)
            )

    df["KURS_IDR_PER_UNIT"] = rates
    df["KURS_SUMBER"] = sources

    df["TOTAL_IDR"] = df["TOTAL_ASLI"] * df["KURS_IDR_PER_UNIT"]
    df["HARGASATUAN_IDR"] = df["HARGASATUAN_ASLI"] * df["KURS_IDR_PER_UNIT"]

    # Semua fungsi analisis membaca kolom ini.
    df["TOTAL"] = df["TOTAL_IDR"]
    df["HARGASATUAN"] = df["HARGASATUAN_IDR"]
    df["CURR"] = "IDR"
    return df


def clean(df):
    log("Membersihkan & menstandarkan data ...")
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    df = df.drop(columns=[c for c in df.columns if c.startswith("Unnamed")], errors="ignore")
    df = df.rename(columns={"ID Supplier": "ID_SUPPLIER"})

    for c in ["JML_DITERIMA", "HARGASATUAN", "TOTAL"]:
        df[c] = to_number(df[c])

    # tanggal format dd/mm/yyyy
    if not pd.api.types.is_datetime64_any_dtype(df["BP_CREATED_ON"]):
        df["BP_CREATED_ON"] = pd.to_datetime(df["BP_CREATED_ON"], dayfirst=True, errors="coerce")
    df["TGL"] = df["BP_CREATED_ON"]
    df["TAHUN"] = df["TGL"].dt.year
    df["BULAN"] = df["TGL"].dt.to_period("M").dt.to_timestamp()

    if "kategori_baru" not in df.columns and "KATEGORI_BARU" not in df.columns:
        raise ValueError(
            "Kolom kategori_baru belum ada pada data BP. Jalankan ulang bagian merge db to BP "
            "di full_step.ipynb setelah menambahkan pemetaan kategori baru."
        )
    if "kategori_baru" not in df.columns:
        df["kategori_baru"] = df["KATEGORI_BARU"]

    for c in ["ID_SUPPLIER", "ID_Barang", "ID_KANDIDAT", "VESSELCODE", "STATUS_MATCH", "SATUAN", "CURR",
              "NAMAKATEGORI", "kategori_baru", "NAMAKODEAKUN_BARANG", "JENIS_BP", "TUJUAN",
              "NAMABRG", "PO_NO", "BP_NO"]:
        if c in df.columns:
            df[c] = df[c].astype("string").str.strip().replace({"nan": pd.NA, "None": pd.NA, "": pd.NA})
            if c in ("NAMABRG", "SATUAN", "NAMAKATEGORI", "kategori_baru", "NAMAKODEAKUN_BARANG",
                     "STATUS_MATCH", "CURR"):
                df[c] = df[c].str.upper()

    df["CURR"] = df["CURR"].fillna("TIDAK_DIISI")
    df = apply_idr_conversion(df)
    df["VESSELCODE"] = df["VESSELCODE"].fillna("TANPA_KAPAL")
    df["NAMAKATEGORI"] = df["NAMAKATEGORI"].fillna("TANPA_KATEGORI")
    df["KATEGORI_BARU"] = df["kategori_baru"].fillna("BELUM_TERKATEGORI")
    df["STATUS_MATCH"] = df["STATUS_MATCH"].fillna("TIDAK_ADA_STATUS")

    # Kunci internal untuk transaksi dan PO.
    df["_ANALYSIS_ROW"] = np.arange(len(df))

    # Nomor PO dapat berulang pada supplier berbeda.
    # PO tanpa nomor dibuat unik per baris agar tidak tergabung tanpa sengaja.
    po_no = df["PO_NO"].fillna("").astype(str).str.strip()
    supplier_id = df["ID_SUPPLIER"].fillna("TANPA_SUPPLIER").astype(str).str.strip()
    df["PO_KEY"] = np.where(
        po_no.ne(""),
        df["CURR"].astype(str) + "::" + supplier_id + "::" + po_no,
        "TANPA_PO::" + df["_ANALYSIS_ROW"].astype(str),
    )

    # Baris tanpa ID pasti dan PERLU_REVIEW tidak dikelompokkan sebagai item terkonfirmasi.
    df["ITEM_KEY"] = "ID::" + df["ID_Barang"].fillna("")
    no_id = df["ID_Barang"].isna() | df["STATUS_MATCH"].eq("PERLU_REVIEW")
    df.loc[no_id, "ITEM_KEY"] = "UNCONFIRMED_ROW::" + df.loc[no_id, "_ANALYSIS_ROW"].astype(str)
    df["NAMA_ITEM"] = df["NAMA_BARU"].fillna(df["NAMABRG"])

    df["HARGA_RELIABLE"] = (
        df["STATUS_MATCH"].isin(RELIABLE_STATUS) & df["ID_Barang"].notna()
        & (df["HARGASATUAN"] > 0) & (df["JML_DITERIMA"] > 0)
    )
    df = validate_price(df)
    return df


# =============================================================================
# 2b. VALIDASI HARGA (sebelum analisis)
# =============================================================================
def validate_price(df):
    """
    Menandai (flag) baris bermasalah dan menentukan baris yang dipakai untuk analisis.

    Kolom yang ditambahkan:
      TOTAL_SEBELUM_VALIDASI  : TOTAL (IDR) sebelum koreksi
      FLAG_TOTAL_MISMATCH     : TOTAL != Qty x Harga (toleransi 1%) -> dikoreksi, tetap dipakai
      FLAG_DUPLIKAT           : baris identik kedua dst. -> dikeluarkan
      FLAG_HARGA_EKSTREM      : harga satuan > RASIO_EKSTREM_KATEGORI x median kategori+satuan -> dikeluarkan
      FLAG_CURR_CURIGA        : harga mata uang asing jauh di atas harga rupiah barang sama -> dikeluarkan
      RASIO_KATEGORI, RASIO_VS_HARGA_IDR : angka pendukung untuk audit
      ALASAN_FLAG             : ringkasan alasan (teks)
      VALID_SPEND             : True = dipakai pada analisis mode "data tervalidasi"
    """
    log("Validasi harga (koreksi total, duplikat, harga ekstrem, mata uang) ...")
    df = df.copy()
    df["TOTAL_SEBELUM_VALIDASI"] = df["TOTAL"]
    calc = df["JML_DITERIMA"] * df["HARGASATUAN"]

    # 1. TOTAL vs Qty x Harga
    df["FLAG_TOTAL_MISMATCH"] = ((df["TOTAL"] - calc).abs() > (0.01 * df["TOTAL"].abs() + 1)).fillna(False)
    if KOREKSI_TOTAL_MISMATCH:
        fix = df["FLAG_TOTAL_MISMATCH"] & calc.gt(0)
        df.loc[fix, "TOTAL"] = calc[fix]

    # 2. Duplikat (baris pertama tetap dipakai). Memakai nilai sumber agar tidak terpengaruh koreksi.
    dup_cols = [c for c in ["BP_NO", "PO_NO", "ID_SUPPLIER", "KODE_BARANG", "NAMABRG",
                            "JML_DITERIMA", "SATUAN", "HARGASATUAN_ASLI", "TOTAL_ASLI", "CURR_ASLI"]
                if c in df.columns]
    df["FLAG_DUPLIKAT"] = df.duplicated(subset=dup_cols, keep="first") if dup_cols else False

    # 3. Harga ekstrem dibanding kategori + satuan
    harga_ok = df["HARGASATUAN"].where(df["HARGASATUAN"] > 0)
    keys = [df["KATEGORI_BARU"].astype(str), df["SATUAN"].fillna("?").astype(str)]
    g = harga_ok.groupby(keys)
    med_kat = g.transform("median")
    n_kat = g.transform("count")
    df["RASIO_KATEGORI"] = np.where(n_kat >= MIN_BARIS_KATEGORI, harga_ok / med_kat, np.nan)
    df["FLAG_HARGA_EKSTREM"] = (df["RASIO_KATEGORI"] > RASIO_EKSTREM_KATEGORI)

    # 4. Kemungkinan salah label mata uang
    lokal = df["CURR_ISO"].eq("IDR")
    if "ID_Barang" in df.columns and (~lokal).any():
        med_idr = (df.loc[lokal & (df["HARGASATUAN"] > 0)]
                     .groupby("ID_Barang")["HARGASATUAN"].median())
        ref = df["ID_Barang"].map(med_idr).astype(float)
        df["RASIO_VS_HARGA_IDR"] = np.where(~lokal, df["HARGASATUAN"] / ref, np.nan)
    else:
        df["RASIO_VS_HARGA_IDR"] = np.nan
    df["FLAG_CURR_CURIGA"] = df["RASIO_VS_HARGA_IDR"] > RASIO_CURR_CURIGA

    # Alasan (teks) untuk konfirmasi ke perusahaan
    alasan = pd.Series("", index=df.index, dtype=object)

    def add(mask, text):
        nonlocal alasan
        alasan = np.where(mask, np.where(alasan == "", text, alasan + "; " + text), alasan)
        alasan = pd.Series(alasan, index=df.index, dtype=object)

    add(df["FLAG_DUPLIKAT"], "Duplikat baris identik (dikeluarkan)")
    add(df["FLAG_HARGA_EKSTREM"],
        "Harga satuan > " + f"{RASIO_EKSTREM_KATEGORI:,}" + "x median kategori+satuan (dikeluarkan)")
    add(df["FLAG_CURR_CURIGA"],
        "Harga mata uang asing > " + f"{RASIO_CURR_CURIGA}" + "x harga rupiah barang sama; "
        "cek label mata uang (dikeluarkan)")
    add(df["FLAG_TOTAL_MISMATCH"],
        "TOTAL != Qty x Harga" + (" (TOTAL dikoreksi = Qty x Harga)" if KOREKSI_TOTAL_MISMATCH else ""))
    df["ALASAN_FLAG"] = alasan

    df["VALID_SPEND"] = ~(df["FLAG_DUPLIKAT"] | df["FLAG_HARGA_EKSTREM"] | df["FLAG_CURR_CURIGA"])
    df["HARGA_RELIABLE"] = df["HARGA_RELIABLE"] & df["VALID_SPEND"]

    log(f"Validasi: {int(df['FLAG_TOTAL_MISMATCH'].sum()):,} total dikoreksi, "
        f"{int(df['FLAG_DUPLIKAT'].sum()):,} duplikat, "
        f"{int(df['FLAG_HARGA_EKSTREM'].sum()):,} harga ekstrem, "
        f"{int(df['FLAG_CURR_CURIGA'].sum()):,} mata uang dicurigai; "
        f"{int((~df['VALID_SPEND']).sum()):,} baris dikeluarkan.")
    return df


def flagged_rows(df):
    """Baris yang dikoreksi atau dikeluarkan, beserta alasannya (untuk dikonfirmasi ke perusahaan)."""
    f = df[df["ALASAN_FLAG"].astype(str).ne("")].copy()
    f["STATUS_VALIDASI"] = np.where(f["VALID_SPEND"], "DIKOREKSI (tetap dipakai)", "DIKELUARKAN")
    f["SELISIH_TOTAL"] = f["TOTAL_SEBELUM_VALIDASI"] - np.where(f["VALID_SPEND"], f["TOTAL"], 0)
    cols = ["STATUS_VALIDASI", "ALASAN_FLAG", "BP_NO", "PO_NO", "TGL", "ID_SUPPLIER", "KODE_BARANG",
            "ID_Barang", "NAMABRG", "NAMA_ITEM", "KATEGORI_BARU", "SATUAN", "JML_DITERIMA",
            "CURR_ASLI", "HARGASATUAN_ASLI", "TOTAL_ASLI", "KURS_IDR_PER_UNIT",
            "HARGASATUAN", "TOTAL_SEBELUM_VALIDASI", "TOTAL", "SELISIH_TOTAL",
            "RASIO_KATEGORI", "RASIO_VS_HARGA_IDR", "STATUS_MATCH"]
    return pick(f, cols).sort_values("SELISIH_TOTAL", key=lambda s: s.abs(), ascending=False)


def flag_summary(df):
    """Ringkasan jumlah baris dan nilai per jenis flag."""
    rows = []
    for col, nama in [("FLAG_TOTAL_MISMATCH", "TOTAL != Qty x Harga (dikoreksi)"),
                      ("FLAG_DUPLIKAT", "Duplikat (dikeluarkan)"),
                      ("FLAG_HARGA_EKSTREM", "Harga ekstrem vs kategori (dikeluarkan)"),
                      ("FLAG_CURR_CURIGA", "Mata uang dicurigai (dikeluarkan)")]:
        m = df[col].fillna(False).astype(bool)
        rows.append({"JENIS_FLAG": nama, "BARIS": int(m.sum()),
                     "TOTAL_SEBELUM_VALIDASI": df.loc[m, "TOTAL_SEBELUM_VALIDASI"].sum(),
                     "PCT_SPEND_MENTAH": df.loc[m, "TOTAL_SEBELUM_VALIDASI"].sum()
                     / df["TOTAL_SEBELUM_VALIDASI"].sum() * 100})
    return pd.DataFrame(rows)


def kpi_snapshot(df, spend_col):
    """KPI ringkas untuk satu versi data (dipakai pada perbandingan sebelum/sesudah)."""
    if df.empty:
        return {}
    spend = df[spend_col]
    tot = spend.sum()
    sup = spend.groupby(df["ID_SUPPLIER"]).sum().sort_values(ascending=False)
    share = sup / tot if tot else sup * 0
    item = spend.groupby(df["ITEM_KEY"]).sum().sort_values(ascending=False)
    cum = item.cumsum() / tot * 100 if tot else item * 0
    hs = df.loc[df["HARGASATUAN"] > 0, "HARGASATUAN"]
    bulan = spend.groupby(df["BULAN"]).sum()
    return {
        "Total spend (IDR)": tot,
        "Jumlah baris": len(df),
        "Jumlah PO": df["PO_KEY"].nunique(),
        "Jumlah supplier": df["ID_SUPPLIER"].nunique(),
        "Jumlah item unik": df["ITEM_KEY"].nunique(),
        "Top 1 supplier share (%)": share.head(1).sum() * 100,
        "Top 10 supplier share (%)": share.head(10).sum() * 100,
        "HHI supplier": float((share ** 2).sum() * 10000),
        "Item kelas A (80% spend)": int((cum <= ABC_A * 100).sum() + 1),
        "Spend item teratas (IDR)": item.iloc[0] if len(item) else np.nan,
        "Harga satuan maksimum (IDR)": hs.max() if len(hs) else np.nan,
        "Harga satuan median (IDR)": hs.median() if len(hs) else np.nan,
        "Spend bulan tertinggi (IDR)": bulan.max() if len(bulan) else np.nan,
        "Koefisien variasi spend bulanan (%)": bulan.std() / bulan.mean() * 100 if len(bulan) > 1 else np.nan,
    }


def compare_validation(df):
    """Tabel KPI sebelum vs sesudah validasi."""
    before = kpi_snapshot(df, "TOTAL_SEBELUM_VALIDASI")
    after = kpi_snapshot(df[df["VALID_SPEND"]], "TOTAL")
    t = pd.DataFrame({"KPI": list(before.keys()),
                      "SEBELUM_VALIDASI": list(before.values()),
                      "SESUDAH_VALIDASI": [after.get(k, np.nan) for k in before]})
    t["SELISIH"] = t["SESUDAH_VALIDASI"] - t["SEBELUM_VALIDASI"]
    t["PERUBAHAN_%"] = np.where(t["SEBELUM_VALIDASI"].astype(float) != 0,
                                t["SELISIH"] / t["SEBELUM_VALIDASI"].astype(float) * 100, np.nan)
    return t


# =============================================================================
# 3. DATA QUALITY CHECK
# =============================================================================
def data_quality(df):
    log("Cek kualitas data ...")

    dq = []
    n = len(df)

    if df["TGL"].notna().any():
        rentang = f"{df['TGL'].min():%d-%b-%Y} s/d {df['TGL'].max():%d-%b-%Y}"
    else:
        rentang = "Tanggal tidak tersedia"

    dq.append(("Jumlah baris", n))
    dq.append(("Rentang tanggal", rentang))
    dq.append(("Tanggal tidak terbaca", int(df["TGL"].isna().sum())))
    dq.append(("Supplier kosong", int(df["ID_SUPPLIER"].isna().sum())))
    dq.append(("Qty <= 0 / kosong", int((~(df["JML_DITERIMA"] > 0)).sum())))
    dq.append(("Harga satuan <= 0 / kosong", int((~(df["HARGASATUAN"] > 0)).sum())))
    dq.append(("Mata uang sumber dalam file",
               ", ".join(sorted(df["CURR_ASLI"].dropna().astype(str).unique()))))
    for cur, d in df.groupby("CURR_ASLI"):
        dq.append((f"Mata uang sumber {cur}: baris | spend (IDR)", f"{len(d):,} | {d['TOTAL'].sum():,.0f}".replace(",", ".")))
    n_fb = int((~df["KURS_SUMBER"].isin(["IDR", "TAHUN_SAMA", "SUDAH_IDR_DI_SUMBER"])).sum())
    dq.append(("Baris memakai kurs tahun terdekat (kurs tahun transaksi tidak ada)", n_fb))

    if "FLAG_TOTAL_MISMATCH" in df.columns:
        # TOTAL mungkin sudah dikoreksi di validate_price(); pakai flag aslinya.
        mism = df["FLAG_TOTAL_MISMATCH"].astype(bool)
    else:
        mism = (df["TOTAL"] - df["JML_DITERIMA"] * df["HARGASATUAN"]).abs() > (0.01 * df["TOTAL"].abs() + 1)
    dq.append(("TOTAL != Qty x Harga (toleransi 1%)", int(mism.sum())))

    calon_kolom_duplikat = [
        "BP_NO", "PO_NO", "ID_SUPPLIER", "KODE_BARANG",
        "NAMABRG", "JML_DITERIMA", "SATUAN",
        "HARGASATUAN", "TOTAL", "CURR",
    ]
    dup_cols = [c for c in calon_kolom_duplikat if c in df.columns]

    if dup_cols:
        dup_mask = df.duplicated(subset=dup_cols, keep=False)
        dups = df.loc[dup_mask].copy()
        if not dups.empty:
            dups["JUMLAH_BARIS_SERUPA"] = dups.groupby(dup_cols, dropna=False)["TOTAL"].transform("size")
            sort_cols = [c for c in ["BP_NO", "KODE_BARANG"] if c in dups.columns]
            if sort_cols:
                dups = dups.sort_values(sort_cols, na_position="last")
    else:
        dup_mask = pd.Series(False, index=df.index)
        dups = df.iloc[0:0].copy()
    if "JUMLAH_BARIS_SERUPA" not in dups.columns:
        dups["JUMLAH_BARIS_SERUPA"] = 0

    dq.append(("Kandidat baris identik untuk audit", int(dup_mask.sum())))
    dq.append(("Mata uang analisis", ", ".join(sorted(df["CURR"].dropna().astype(str).unique()))))
    dq.append(("Baris dipakai untuk analisis harga", int(df["HARGA_RELIABLE"].sum())))

    dq = pd.DataFrame(dq, columns=["CEK", "HASIL"])

    match = (df.groupby("STATUS_MATCH", dropna=False)
               .agg(BARIS=("TOTAL", "size"), SPEND=("TOTAL", "sum"))
               .reset_index()
               .sort_values("SPEND", ascending=False)
               .reset_index(drop=True))
    match["PCT_BARIS"] = match["BARIS"] / match["BARIS"].sum() * 100
    match["PCT_SPEND"] = match["SPEND"] / match["SPEND"].sum() * 100

    bad_total = df.loc[mism].head(5000).copy()
    dups = dups.head(5000)
    return dq, match, bad_total, dups


# =============================================================================
# 4. SPEND OVERVIEW + TREN WAKTU
# =============================================================================
def spend_overview(df):
    log("Spend overview & tren ...")
    kpi = {
        "Total spend": df["TOTAL"].sum(),
        "Jumlah baris transaksi": len(df),
        "Jumlah BP (penerimaan)": df["BP_NO"].nunique(),
        "Jumlah PO": df["PO_KEY"].nunique(),
        "Jumlah supplier": df["ID_SUPPLIER"].nunique(),
        "Jumlah item unik": df["ITEM_KEY"].nunique(),
        "Jumlah kategori baru": df["KATEGORI_BARU"].nunique(),
        "Jumlah kapal/unit": df["VESSELCODE"].nunique(),
        "Rata-rata nilai per baris": df["TOTAL"].mean(),
        "Median nilai per baris": df["TOTAL"].median(),
        "Rata-rata nilai per PO": df.groupby("PO_KEY")["TOTAL"].sum().mean(),
    }
    kpi = pd.DataFrame({"KPI": list(kpi.keys()), "NILAI": list(kpi.values())})

    yearly = (df.groupby("TAHUN")
                .agg(SPEND=("TOTAL", "sum"), BARIS=("TOTAL", "size"),
                     PO=("PO_KEY", "nunique"), SUPPLIER=("ID_SUPPLIER", "nunique"),
                     ITEM=("ITEM_KEY", "nunique"))
                .reset_index())
    yearly["YOY_SPEND_%"] = yearly["SPEND"].pct_change() * 100

    monthly = df.groupby("BULAN").agg(SPEND=("TOTAL", "sum"), BARIS=("TOTAL", "size"),
                                      PO=("PO_KEY", "nunique")).reset_index()
    monthly["MOM_%"] = monthly["SPEND"].pct_change() * 100
    monthly["MA3_SPEND"] = monthly["SPEND"].rolling(3).mean()

    by_jenis = df.groupby(["TAHUN", "JENIS_BP"]).agg(SPEND=("TOTAL", "sum"), BARIS=("TOTAL", "size")).reset_index()
    return kpi, yearly, monthly, by_jenis


# =============================================================================
# 5. SPEND CUBE: KATEGORI, AKUN, KAPAL
# =============================================================================
def share_table(df, by, top=None):
    t = (df.groupby(by)
           .agg(SPEND=("TOTAL", "sum"),
                BARIS=("TOTAL", "size"),
                PO=("PO_KEY", "nunique"),
                SUPPLIER=("ID_SUPPLIER", "nunique"),
                ITEM=("ITEM_KEY", "nunique"))
           .sort_values("SPEND", ascending=False).reset_index())
    t["PCT_SPEND"] = t["SPEND"] / t["SPEND"].sum() * 100
    t["CUM_PCT"] = t["PCT_SPEND"].cumsum()
    return t.head(top) if top else t


def spend_cube(df):
    log("Spend per kategori, akun, kapal ...")
    cat = share_table(df, "KATEGORI_BARU")
    acc = share_table(df, ["KODEAKUN_BARANG", "NAMAKODEAKUN_BARANG"])
    ves = share_table(df, "VESSELCODE")
    ves_year = df.pivot_table(index="VESSELCODE", columns="TAHUN", values="TOTAL", aggfunc="sum", fill_value=0)
    if ves_year.shape[1] >= 2:
        a, b = ves_year.columns[-2], ves_year.columns[-1]
        ves_year["YOY_%"] = np.where(ves_year[a] > 0, (ves_year[b] / ves_year[a] - 1) * 100, np.nan)
    ves_year = ves_year.sort_values(ves_year.columns[-2] if "YOY_%" in ves_year else ves_year.columns[-1],
                                    ascending=False).reset_index()
    cat_year = df.pivot_table(index="KATEGORI_BARU", columns="TAHUN", values="TOTAL", aggfunc="sum", fill_value=0)
    if cat_year.shape[1] >= 2:
        a, b = cat_year.columns[-2], cat_year.columns[-1]
        cat_year["SELISIH"] = cat_year[b] - cat_year[a]
        cat_year["YOY_%"] = np.where(cat_year[a] > 0, (cat_year[b] / cat_year[a] - 1) * 100, np.nan)
    cat_year = cat_year.sort_values(cat_year.columns[-1], ascending=False).reset_index()
    return cat, acc, ves, ves_year, cat_year


# =============================================================================
# 6. PARETO / ABC ANALYSIS (ITEM)
# =============================================================================
def abc_analysis(df):
    log("ABC / Pareto item ...")
    items = (df.groupby("ITEM_KEY")
               .agg(NAMA_ITEM=("NAMA_ITEM", "first"),
                    KATEGORI_BARU=("KATEGORI_BARU", "first"),
                    SPEND=("TOTAL", "sum"),
                    QTY=("JML_DITERIMA", "sum"),
                    BARIS=("TOTAL", "size"),
                    PO=("PO_KEY", "nunique"),
                    SUPPLIER=("ID_SUPPLIER", "nunique"))
               .sort_values("SPEND", ascending=False).reset_index())
    items["PCT_SPEND"] = items["SPEND"] / items["SPEND"].sum() * 100
    items["CUM_PCT"] = items["PCT_SPEND"].cumsum()
    items["KELAS_ABC"] = np.where(items["CUM_PCT"] <= ABC_A * 100, "A",
                          np.where(items["CUM_PCT"] <= ABC_B * 100, "B", "C"))
    items.loc[0, "KELAS_ABC"] = "A"
    abc_sum = (items.groupby("KELAS_ABC")
                    .agg(JUMLAH_ITEM=("ITEM_KEY", "size"), SPEND=("SPEND", "sum"), BARIS=("BARIS", "sum"))
                    .reset_index())
    abc_sum["PCT_ITEM"] = abc_sum["JUMLAH_ITEM"] / abc_sum["JUMLAH_ITEM"].sum() * 100
    abc_sum["PCT_SPEND"] = abc_sum["SPEND"] / abc_sum["SPEND"].sum() * 100
    abc_sum["PCT_BARIS"] = abc_sum["BARIS"] / abc_sum["BARIS"].sum() * 100
    return items, abc_sum


# =============================================================================
# 7. SUPPLIER ANALYSIS + KONSENTRASI (HHI)
# =============================================================================
def supplier_analysis(df):
    log("Analisis supplier ...")
    s = (df.groupby("ID_SUPPLIER")
           .agg(SPEND=("TOTAL", "sum"),
                BARIS=("TOTAL", "size"),
                PO=("PO_KEY", "nunique"),
                BP=("BP_NO", "nunique"),
                ITEM=("ITEM_KEY", "nunique"),
                KATEGORI_BARU=("KATEGORI_BARU", "nunique"),
                KAPAL=("VESSELCODE", "nunique"),
                TGL_PERTAMA=("TGL", "min"),
                TGL_TERAKHIR=("TGL", "max"))
           .sort_values("SPEND", ascending=False).reset_index())
    s["PCT_SPEND"] = s["SPEND"] / s["SPEND"].sum() * 100
    s["CUM_PCT"] = s["PCT_SPEND"].cumsum()
    s["AVG_NILAI_PER_PO"] = s["SPEND"] / s["PO"]
    s["KELAS"] = np.where(s["CUM_PCT"] <= ABC_A * 100, "A (strategis)",
                  np.where(s["CUM_PCT"] <= ABC_B * 100, "B", "C (tail)"))
    s.loc[0, "KELAS"] = "A (strategis)"

    share = s["PCT_SPEND"] / 100
    conc = {
        "Jumlah supplier": len(s),
        "Top 1 share (%)": s["PCT_SPEND"].head(1).sum(),
        "Top 5 share (%)": s["PCT_SPEND"].head(5).sum(),
        "Top 10 share (%)": s["PCT_SPEND"].head(10).sum(),
        "HHI (0-10000)": float((share ** 2).sum() * 10000),
        "Supplier untuk 80% spend": int((s["CUM_PCT"] <= 80).sum() + 1),
        "Supplier dgn <=2 PO (tail)": int((s["PO"] <= 2).sum()),
    }
    h = conc["HHI (0-10000)"]
    conc["Interpretasi HHI"] = ("Tidak terkonsentrasi (<1500)" if h < 1500
                                else "Konsentrasi moderat (1500-2500)" if h < 2500
                                else "Sangat terkonsentrasi (>2500)")
    conc = pd.DataFrame({"METRIK": list(conc.keys()), "NILAI": list(conc.values())})

    sy = df.pivot_table(index="ID_SUPPLIER", columns="TAHUN", values="TOTAL", aggfunc="sum", fill_value=0)
    if sy.shape[1] >= 2:
        a, b = sy.columns[-2], sy.columns[-1]
        sy["SELISIH"] = sy[b] - sy[a]
        sy["STATUS"] = np.select([(sy[a] == 0) & (sy[b] > 0), (sy[a] > 0) & (sy[b] == 0)],
                                 ["SUPPLIER BARU", "SUPPLIER HILANG"], default="BERLANJUT")
    sy = sy.sort_values(sy.columns[-1] if sy.shape[1] < 3 else "SELISIH", ascending=False).reset_index()
    return s, conc, sy


# =============================================================================
# 8. ANALISIS HARGA
# =============================================================================
def price_analysis(df):
    log("Analisis harga (variasi, outlier, potensi penghematan) ...")
    p = df[df["HARGA_RELIABLE"]].copy()
    p["GRP"] = p["ITEM_KEY"] + "|" + p["SATUAN"].fillna("?") + "|" + p["CURR"]  # item, satuan, mata uang

    g = p.groupby("GRP")["HARGASATUAN"]
    p["N_TX"] = g.transform("size")
    p = p[p["N_TX"] >= MIN_TX_PRICE].copy()
    g = p.groupby("GRP")["HARGASATUAN"]
    q1, q3 = g.transform(lambda x: x.quantile(0.25)), g.transform(lambda x: x.quantile(0.75))
    iqr = q3 - q1
    p["MEDIAN_HARGA"] = g.transform("median")
    p["BENCH_HARGA"] = g.transform(lambda x: x.quantile(BENCHMARK_Q))
    p["OUTLIER_ATAS"] = p["HARGASATUAN"] > q3 + IQR_K * iqr
    p["OUTLIER_BAWAH"] = p["HARGASATUAN"] < q1 - IQR_K * iqr
    p["PRICE_INDEX"] = p["HARGASATUAN"] / p["MEDIAN_HARGA"]

    ok = ~(p["OUTLIER_ATAS"] | p["OUTLIER_BAWAH"])
    p["POTENSI_HEMAT"] = np.where(ok, (p["HARGASATUAN"] - p["BENCH_HARGA"]).clip(lower=0) * p["JML_DITERIMA"], 0.0)

    def agg_item(d):
        w = d["JML_DITERIMA"].sum()
        return pd.Series({
            "NAMA_ITEM": d["NAMA_ITEM"].iloc[0], "KATEGORI_BARU": d["KATEGORI_BARU"].iloc[0],
            "CURR": d["CURR"].iloc[0],
            "N_TX": len(d), "N_SUPPLIER": d["ID_SUPPLIER"].nunique(), "QTY": w, "SPEND": d["TOTAL"].sum(),
            "HARGA_MIN": d["HARGASATUAN"].min(), "HARGA_MEDIAN": d["HARGASATUAN"].median(),
            "HARGA_MAX": d["HARGASATUAN"].max(),
            "HARGA_RATA2_TERBOBOT": d["TOTAL"].sum() / w if w else np.nan,
            "CV_HARGA_%": d["HARGASATUAN"].std() / d["HARGASATUAN"].mean() * 100 if len(d) > 1 else np.nan,
            "MAX_vs_MIN_%": (d["HARGASATUAN"].max() / d["HARGASATUAN"].min() - 1) * 100,
            "BENCH_HARGA": d["BENCH_HARGA"].iloc[0],
            "POTENSI_HEMAT": d["POTENSI_HEMAT"].sum(),
        })
    item_price = (p.groupby("GRP").apply(agg_item).reset_index()
                    .sort_values("POTENSI_HEMAT", ascending=False))
    item_price["POTENSI_HEMAT_%_SPEND"] = item_price["POTENSI_HEMAT"] / item_price["SPEND"] * 100

    cols = ["BP_NO", "PO_NO", "TGL", "ID_SUPPLIER", "ITEM_KEY", "NAMA_ITEM", "SATUAN", "JML_DITERIMA",
            "HARGASATUAN", "MEDIAN_HARGA", "PRICE_INDEX", "TOTAL", "OUTLIER_ATAS", "OUTLIER_BAWAH"]
    outl = (p[p["OUTLIER_ATAS"] | p["OUTLIER_BAWAH"]][cols]
              .assign(SELISIH_NILAI=lambda d: (d["HARGASATUAN"] - d["MEDIAN_HARGA"]) * d["JML_DITERIMA"])
              .sort_values("SELISIH_NILAI", key=lambda s: s.abs(), ascending=False))

    sp = p.groupby("ID_SUPPLIER").apply(lambda d: pd.Series({
        "BARIS": len(d), "ITEM_DIBANDINGKAN": d["ITEM_KEY"].nunique(), "SPEND": d["TOTAL"].sum(),
        "PRICE_INDEX_TERBOBOT": np.average(d["PRICE_INDEX"], weights=d["TOTAL"]),
        "POTENSI_HEMAT": d["POTENSI_HEMAT"].sum()})).reset_index()
    sp = sp[sp["BARIS"] >= MIN_LINES_SUPPLIER_INDEX].sort_values("POTENSI_HEMAT", ascending=False)

    # Tren harga hanya dari transaksi non-outlier, agar satu salah input tidak merusak tren.
    p_trend = p[~(p["OUTLIER_ATAS"] | p["OUTLIER_BAWAH"])]
    yr = (p_trend.groupby(["GRP", "TAHUN"]).apply(lambda d: pd.Series({
        "HARGA": d["TOTAL"].sum() / d["JML_DITERIMA"].sum(), "QTY": d["JML_DITERIMA"].sum()}))
        .reset_index())
    trend = pd.DataFrame()
    years = sorted(yr["TAHUN"].dropna().unique())
    if len(years) >= 2:
        y0, y1 = years[0], years[-1]
        a = yr[yr["TAHUN"] == y0].set_index("GRP")
        b = yr[yr["TAHUN"] == y1].set_index("GRP")
        trend = a.join(b, lsuffix=f"_{int(y0)}", rsuffix=f"_{int(y1)}", how="inner").reset_index()
        trend["PERUBAHAN_HARGA_%"] = (trend[f"HARGA_{int(y1)}"] / trend[f"HARGA_{int(y0)}"] - 1) * 100
        trend["DAMPAK_RP"] = (trend[f"HARGA_{int(y1)}"] - trend[f"HARGA_{int(y0)}"]) * trend[f"QTY_{int(y1)}"]
        names = p.drop_duplicates("GRP").set_index("GRP")["NAMA_ITEM"]
        trend["NAMA_ITEM"] = trend["GRP"].map(names)
        trend = trend.sort_values("DAMPAK_RP", ascending=False)
    return p, item_price, outl, sp, trend


# =============================================================================
# 9. FRAGMENTASI & KONSOLIDASI SUPPLIER
# =============================================================================
def fragmentation(df):
    log("Fragmentasi supplier per item ...")
    f = (df.groupby("ITEM_KEY")
           .agg(NAMA_ITEM=("NAMA_ITEM", "first"), SPEND=("TOTAL", "sum"), BARIS=("TOTAL", "size"),
                N_SUPPLIER=("ID_SUPPLIER", "nunique"), N_PO=("PO_KEY", "nunique"))
           .reset_index())
    top = (df.groupby(["ITEM_KEY", "ID_SUPPLIER"])["TOTAL"].sum().reset_index()
             .sort_values("TOTAL", ascending=False).drop_duplicates("ITEM_KEY")
             .rename(columns={"ID_SUPPLIER": "SUPPLIER_UTAMA", "TOTAL": "SPEND_SUPPLIER_UTAMA"}))
    f = f.merge(top, on="ITEM_KEY")
    f["SHARE_SUPPLIER_UTAMA_%"] = f["SPEND_SUPPLIER_UTAMA"] / f["SPEND"] * 100
    cand = f[(f["N_SUPPLIER"] >= 3) & (f["SPEND"] > 0)].sort_values("SPEND", ascending=False)

    sc = df.groupby("ID_SUPPLIER").agg(SPEND=("TOTAL", "sum"), PO=("PO_KEY", "nunique")).reset_index()
    tail = sc[(sc["PO"] <= 2)].sort_values("SPEND", ascending=False)
    return cand, tail


# =============================================================================
# 10. ANALISIS PO & TAIL SPEND
# =============================================================================
def po_analysis(df, items):
    log("Analisis PO & tail spend ...")

    po = (
        df.groupby("PO_KEY", dropna=False)
        .agg(
            PO_NO=("PO_NO", "first"),
            SUPPLIER=("ID_SUPPLIER", "first"),
            TGL=("TGL", "min"),
            NILAI=("TOTAL", "sum"),
            BARIS=("TOTAL", "size"),
            ITEM=("ITEM_KEY", "nunique"),
            BP=("BP_NO", "nunique"),
        )
        .reset_index()
    )

    currencies = df["CURR"].dropna().astype(str).unique().tolist()
    if len(currencies) != 1:
        raise ValueError("po_analysis harus menerima data satu mata uang per pemanggilan.")

    curr = currencies[0]
    limit = SMALL_PO_LIMIT_BY_CURR.get(curr)

    if limit is None:
        po["PO_KECIL"] = pd.Series(pd.NA, index=po.index, dtype="boolean")
        po["BATAS_PO_KECIL_DITETAPKAN"] = False
        small_n = small_pct = small_value = small_spend_pct = np.nan
        small_metric = f"PO kecil ({curr}): belum dihitung; ambang belum ditetapkan"
        small_by_sup = pd.DataFrame(columns=["SUPPLIER", "PO_KECIL", "NILAI"])
    else:
        po["PO_KECIL"] = po["NILAI"] < limit
        po["BATAS_PO_KECIL_DITETAPKAN"] = True

        small_n = int(po["PO_KECIL"].sum())
        small_pct = po["PO_KECIL"].mean() * 100
        small_value = po.loc[po["PO_KECIL"], "NILAI"].sum()
        small_spend_pct = small_value / po["NILAI"].sum() * 100 if po["NILAI"].sum() else np.nan
        small_metric = f"PO kecil (< {limit:,.0f} {curr})"

        small_by_sup = (
            po.loc[po["PO_KECIL"]]
            .groupby("SUPPLIER", dropna=False)
            .agg(PO_KECIL=("PO_KEY", "size"), NILAI=("NILAI", "sum"))
            .sort_values("PO_KECIL", ascending=False)
            .reset_index()
        )

    summ = pd.DataFrame({
        "MATA_UANG": [curr] * 9,
        "METRIK": [
            "Jumlah PO",
            f"Rata-rata nilai PO ({curr})",
            f"Median nilai PO ({curr})",
            small_metric,
            "% PO kecil",
            f"Nilai total PO kecil ({curr})",
            "% spend dari PO kecil",
            "Rata-rata baris per PO",
            "Rata-rata BP per PO",
        ],
        "NILAI": [
            len(po), po["NILAI"].mean(), po["NILAI"].median(),
            small_n, small_pct, small_value, small_spend_pct,
            po["BARIS"].mean(), po["BP"].mean(),
        ],
    })

    c = items[items["KELAS_ABC"] == "C"]
    item_count = len(items)
    spend_total = items["SPEND"].sum()
    row_total = items["BARIS"].sum()

    tail = pd.DataFrame({
        "MATA_UANG": [curr] * 6,
        "METRIK": [
            "Jumlah item kelas C",
            "% dari seluruh item",
            f"Spend item kelas C ({curr})",
            "% dari total spend",
            "Baris transaksi item kelas C",
            "% dari seluruh baris",
        ],
        "NILAI": [
            len(c),
            len(c) / item_count * 100 if item_count else np.nan,
            c["SPEND"].sum(),
            c["SPEND"].sum() / spend_total * 100 if spend_total else np.nan,
            c["BARIS"].sum(),
            c["BARIS"].sum() / row_total * 100 if row_total else np.nan,
        ],
    })

    return po.sort_values("NILAI", ascending=False), summ, small_by_sup, tail


# =============================================================================
# 11. GRAFIK
# =============================================================================
def make_charts(monthly, items, sup, cat, item_price, df, out_dir, currency):
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        from matplotlib.ticker import FuncFormatter
    except ImportError:
        log("matplotlib tidak terpasang -> grafik dilewati (pip install matplotlib)")
        return
    fmt = FuncFormatter(lambda x, _: f"{x/1e9:,.1f} miliar {currency}")

    m = monthly.copy()
    m["TAHUN"], m["BLN"] = m["BULAN"].dt.year, m["BULAN"].dt.month
    fig, ax = plt.subplots(figsize=(10, 5))
    for y, d in m.groupby("TAHUN"):
        ax.plot(d["BLN"], d["SPEND"], marker="o", label=str(y))
    ax.set_xticks(range(1, 13)); ax.yaxis.set_major_formatter(fmt)
    ax.set_title(f"Spend Bulanan ({currency} miliar)"); ax.set_xlabel("Bulan"); ax.legend(); ax.grid(alpha=.3)
    fig.tight_layout(); fig.savefig(os.path.join(out_dir, "01_tren_bulanan.png"), dpi=150); plt.close(fig)

    fig, ax = plt.subplots(figsize=(10, 5))
    x = np.arange(1, len(items) + 1) / len(items) * 100
    ax.plot(x, items["CUM_PCT"])
    ax.axhline(ABC_A * 100, ls="--", c="r"); ax.axhline(ABC_B * 100, ls="--", c="orange")
    ax.set_title("Kurva Pareto Item"); ax.set_xlabel("% jumlah item (urut spend)"); ax.set_ylabel("% kumulatif spend")
    ax.grid(alpha=.3); fig.tight_layout(); fig.savefig(os.path.join(out_dir, "02_pareto_item.png"), dpi=150); plt.close(fig)

    t = sup.head(10).iloc[::-1]
    fig, ax = plt.subplots(figsize=(10, 5))
    ax.barh(t["ID_SUPPLIER"].astype(str), t["SPEND"]); ax.xaxis.set_major_formatter(fmt)
    ax.set_title(f"Top 10 Supplier berdasarkan Spend ({currency} miliar)"); ax.set_ylabel("ID Supplier")
    fig.tight_layout(); fig.savefig(os.path.join(out_dir, "03_top_supplier.png"), dpi=150); plt.close(fig)

    t = cat.head(10).iloc[::-1]
    fig, ax = plt.subplots(figsize=(10, 5))
    ax.barh(t["KATEGORI_BARU"], t["SPEND"]); ax.xaxis.set_major_formatter(fmt)
    ax.set_title(f"Top 10 Kategori Baru berdasarkan Spend ({currency} miliar)")
    fig.tight_layout(); fig.savefig(os.path.join(out_dir, "04_top_kategori.png"), dpi=150); plt.close(fig)

    if len(item_price):
        t = item_price.head(15).iloc[::-1]
        fig, ax = plt.subplots(figsize=(11, 6))
        ax.barh(t["NAMA_ITEM"].astype(str).str.slice(0, 45), t["POTENSI_HEMAT"])
        ax.set_title(f"Top 15 Item - Potensi Penghematan (benchmark P{int(BENCHMARK_Q*100)}) {currency}")
        fig.tight_layout(); fig.savefig(os.path.join(out_dir, "05_potensi_hemat.png"), dpi=150); plt.close(fig)


# =============================================================================
# 12. MAIN
# =============================================================================
def autosize(writer):
    for ws in writer.book.worksheets:
        ws.freeze_panes = "A2"
        for col in ws.columns:
            width = max((len(str(c.value)) if c.value is not None else 0) for c in list(col)[:200])
            ws.column_dimensions[col[0].column_letter].width = min(max(width + 2, 10), 55)


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    raw, extra = load_data()
    df = clean(raw)
    log(f"Data bersih: {len(df):,} baris; seluruh nominal dalam IDR.")

    currency_summary = []
    for curr, df_curr in df.groupby("CURR", dropna=False, sort=True):
        df_all = df_curr.copy()                                # data mentah (semua baris)
        val_cmp = compare_validation(df_all)
        val_sum = flag_summary(df_all)
        val_rows = flagged_rows(df_all)
        df_curr = df_all[df_all["VALID_SPEND"]].copy()         # analisis memakai data tervalidasi
        curr_safe = re.sub(r"[^A-Za-z0-9_-]+", "_", str(curr)) or "TIDAK_DIISI"
        curr_dir = os.path.join(OUT_DIR, curr_safe)
        os.makedirs(curr_dir, exist_ok=True)
        log(f"Memproses {len(df_curr):,} baris dalam mata uang {curr}.")

        dq, match, bad_total, dups = data_quality(df_curr)
        kpi, yearly, monthly, by_jenis = spend_overview(df_curr)
        cat, acc, ves, ves_year, cat_year = spend_cube(df_curr)
        items, abc_sum = abc_analysis(df_curr)
        sup, conc, sup_year = supplier_analysis(df_curr)
        p, item_price, outl, sup_price, trend = price_analysis(df_curr)
        frag, tail_sup = fragmentation(df_curr)
        po, po_sum, po_small, tail = po_analysis(df_curr, items)

        kurs_dipakai = (df_curr[df_curr["CURR_ISO"] != "IDR"]
                        .groupby(["CURR_ASLI", "CURR_ISO", "TAHUN", "KURS_SUMBER"], dropna=False)
                        .agg(KURS_IDR_PER_UNIT=("KURS_IDR_PER_UNIT", "mean"), BARIS=("TOTAL", "size"))
                        .reset_index())

        metadata = pd.DataFrame({"KETERANGAN": [
            "Mata uang laporan", "Jumlah baris", "Periode awal", "Periode akhir",
            "Jumlah PERLU_REVIEW", "Jumlah BARANG_LEGACY", "Catatan",
        ], "NILAI": [
            curr, len(df_curr), str(df_curr["TGL"].min().date()), str(df_curr["TGL"].max().date()),
            int(df_curr["STATUS_MATCH"].eq("PERLU_REVIEW").sum()),
            int(df_curr["STATUS_MATCH"].eq("BARANG_LEGACY").sum()),
            "Semua nominal dikonversi ke IDR dengan kurs rata-rata tahunan; "
            "nilai & mata uang sumber ada di sheet 29_Transaksi_Referensi. "
            f"Analisis memakai data tervalidasi ({len(df_curr):,} dari {len(df_all):,} baris); "
            "baris yang dikeluarkan ada di sheet 33_Baris_Dikeluarkan.",
        ]})
        out = os.path.join(curr_dir, f"procurement_analysis_{curr_safe}.xlsx")
        sheets = {
            "00_Metadata": metadata, "01_KPI": kpi, "02_Data_Quality": dq, "03_Kualitas_Match": match,
            "04_Spend_Tahunan": yearly, "05_Spend_Bulanan": monthly, "06_Spend_JenisBP": by_jenis,
            "07_Kategori_Baru": cat, "08_Kategori_YoY": cat_year, "09_Akun": acc,
            "10_Kapal": ves, "11_Kapal_YoY": ves_year,
            "12_ABC_Item": items, "13_ABC_Ringkasan": abc_sum,
            "14_Supplier": sup, "15_Konsentrasi_Supplier": conc, "16_Supplier_YoY": sup_year,
            "17_Harga_Per_Item": item_price, "18_Outlier_Harga": outl.head(10000),
            "19_Supplier_PriceIndex": sup_price, "20_Tren_Harga": trend,
            "21_Item_Multi_Supplier": frag.head(5000), "22_Supplier_Tail": tail_sup,
            "23_PO": po.head(50000), "24_PO_Ringkasan": po_sum, "25_PO_Kecil_Per_Supplier": po_small,
            "26_Tail_Spend": tail,
            "27_Cek_Total_Tidak_Cocok": pick(bad_total, [
                "BP_NO", "PO_NO", "ID_SUPPLIER", "NAMABRG", "JML_DITERIMA", "SATUAN",
                "HARGASATUAN", "TOTAL", "CURR"]),
            "28_Baris_Duplikat": pick(dups, [
                "BP_NO", "PO_NO", "ID_SUPPLIER", "KODE_BARANG", "NAMABRG", "JML_DITERIMA",
                "HARGASATUAN", "TOTAL", "CURR", "JUMLAH_BARIS_SERUPA"]),
            "29_Transaksi_Referensi": pick(df_curr, [
                "_ANALYSIS_ROW", "BP_NO", "PO_NO", "ID_SUPPLIER", "TGL", "ITEM_KEY", "NAMABRG",
                "JML_DITERIMA", "SATUAN", "CURR_ASLI", "TOTAL_ASLI", "HARGASATUAN_ASLI",
                "CURR_ISO", "KURS_IDR_PER_UNIT", "KURS_SUMBER", "TOTAL_IDR", "HARGASATUAN_IDR"]),
            "30_Kurs_Dipakai": kurs_dipakai,
            "31_Validasi_KPI": val_cmp,
            "32_Validasi_Ringkasan": val_sum,
            "33_Baris_Dikeluarkan": val_rows.head(100000),
        }

        with pd.ExcelWriter(out, engine="openpyxl", datetime_format="yyyy-mm-dd") as w:
            for name, t in sheets.items():
                t.to_excel(w, sheet_name=name[:31], index=False)
            autosize(w)

        make_charts(monthly, items, sup, cat, item_price, df_curr, curr_dir, str(curr))
        total_spend = df_curr["TOTAL"].sum()
        currency_summary.append({"CURR": curr, "JUMLAH_BARIS": len(df_curr), "TOTAL": total_spend,
                                 "FILE_HASIL": out})
        log(f"Selesai {curr}: {fmt_money(total_spend, str(curr))}; hasil: {out}")

    summary_path = os.path.join(OUT_DIR, "ringkasan_per_mata_uang.xlsx")
    pd.DataFrame(currency_summary).to_excel(summary_path, index=False)
    log(f"Ringkasan per mata uang: {summary_path}")


if __name__ == "__main__":
    main()