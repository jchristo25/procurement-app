# -*- coding: utf-8 -*-
"""
KONVERSI DATA PEMBELIAN (merge db -> BP)

Diport dari notebook tahap2 (fungsi konversi_pembelian). Logika pencocokan sama;
yang berubah hanya cara input/output:
  - input  : DataFrame BP + database referensi (dim_barang, map_kode, rel)
  - output : DataFrame / tabel (tidak membaca atau menulis file di dalam fungsi)
  - indeks referensi (kamus kode, part number, TF-IDF) dibangun SEKALI (kelas Referensi)

Urutan pencocokan per baris pembelian:
  1) COCOK_KODE          kode barang persis
  2) COCOK_KODE_NORMAL   kode setelah dinormalisasi (hanya A-Z0-9), bila menunjuk 1 ID
  3) COCOK_PART_NUMBER   part number di dalam nama, bila menunjuk tepat 1 ID
  4) COCOK_NAMA_TINGGI   nama mirip (TF-IDF) skor >= BATAS_TINGGI, spesifikasi sama, unggul jelas
  5) PERLU_REVIEW        skor >= BATAS_REVIEW (keputusan manual -> COCOK_REVIEW_MANUAL)
  6) BARANG_LEGACY       sisanya, ID LGC_<hash nama> (stabil antar run & periode)
"""
import hashlib
import re
from pathlib import Path

import numpy as np
import pandas as pd
from sklearn.feature_extraction.text import TfidfVectorizer

KOLOM_KODE, KOLOM_NAMA, KOLOM_NILAI = "KODE_BARANG", "NAMABRG", "TOTAL"
BATAS_TINGGI, BATAS_REVIEW = 0.90, 0.75
MARGIN_AMBIGU = 0.03   # skor kandidat #1 harus unggul min. segini dari kandidat ID lain

# Kolom minimal yang harus ada pada file pembelian (dipakai konversi + procurement_analysis).
KOLOM_WAJIB = [
    "BP_NO", "ID Supplier", "JENIS_BP", "NAMABRG", "SATUAN", "KODEAKUN_BARANG",
    "NAMAKODEAKUN_BARANG", "BP_CREATED_ON", "PO_NO", "KODE_BARANG", "VESSELCODE",
    "JML_DITERIMA", "CURR", "HARGASATUAN", "TOTAL",
    "NAMAKATEGORI",   # [UBAH-10] dulu tidak diwajibkan di sini padahal dashboard memerlukannya
]
KOLOM_DB = {
    "dim_barang": ["ID_Barang", "NAMA_REPRESENTATIF", "DAFTAR_PART_NUMBER", "KATEGORI_BARU", "STATUS_KATEGORI"],
    "map_kode": ["KODEBARANG", "ID_Barang", "NAMABRG"],
    "rel": ["ID_Barang", "id_mesin", "KATEGORI_MESIN", "KEYAKINAN_MESIN"],
}

SISI = {"LH", "RH", "KIRI", "KANAN", "FR", "RR", "FRONT", "REAR", "DEPAN", "BELAKANG"}


# ----------------------------------------------------------------------------
# helper teks (sama dengan notebook)
# ----------------------------------------------------------------------------
def kunci_kode(s):
    return re.sub(r"[^A-Z0-9]", "", str(s).upper()) if pd.notna(s) else ""


def bersih_nama(s):
    if pd.isna(s):
        return ""
    return re.sub(r"\s+", " ", re.sub(r"[^A-Z0-9]+", " ", str(s).upper())).strip()


def tanda_spesifikasi(nama):
    return frozenset(re.findall(r"\d+", nama)) | frozenset(t for t in nama.split() if t in SISI)


def buang_kode_dari_nama(nama, kode):
    """[UBAH-3] Untuk BARANG_LEGACY: buang kode barang (mis. UMUMAS20) dari nama mentah, sehingga nama legacy
    sejenis dengan nama standar di database (yang tidak memuat part number/kode). Nama tidak pernah dikosongkan."""
    if pd.isna(nama):
        return nama
    nama = str(nama)
    kode = "" if pd.isna(kode) else str(kode).strip()
    toks = re.findall(r"[A-Za-z0-9]+", kode)
    if not toks:
        return nama.strip()
    pola = re.compile(r"(?<![A-Za-z0-9])" + r"[\s\-/_.]*".join(re.escape(t) for t in toks) + r"(?![A-Za-z0-9])",
                      re.IGNORECASE)
    hasil = re.sub(r"\s+", " ", pola.sub(" ", nama)).strip(" ,;:/-")
    return hasil or nama.strip()


def id_legacy(kunci):
    """[UBAH-9] ID legacy = hash dari nama ternormalisasi (dulu LGC_000001 berurutan -> berubah tiap run).
    Nama sama -> ID sama, di run/periode/berkas mana pun."""
    return "LGC_" + hashlib.blake2b(str(kunci).encode("utf-8"), digest_size=6).hexdigest()


def token_part_number(s):
    out = set()
    for t in re.findall(r"[A-Za-z0-9][A-Za-z0-9\-\./]*[A-Za-z0-9]", str(s)):
        k = kunci_kode(t)
        if len(k) >= 6 and re.search(r"\d", k):
            out.add(k)
    return out


# ----------------------------------------------------------------------------
# database referensi
# ----------------------------------------------------------------------------
def load_db(db_dir):
    """Baca tiga tabel database dari folder (CSV)."""
    db_dir = Path(db_dir)
    t = {}
    for nama, file in [("dim_barang", "dim_barang.csv"), ("map_kode", "map_kodebarang.csv"),
                       ("rel", "rel_barang_mesin.csv")]:
        p = db_dir / file
        if not p.exists():
            raise FileNotFoundError(f"File database tidak ditemukan: {p}")
        t[nama] = pd.read_csv(p, dtype=str, encoding="utf-8-sig")
        kurang = [c for c in KOLOM_DB[nama] if c not in t[nama].columns]
        if kurang:
            raise ValueError(f"Tabel {file} kehilangan kolom: {', '.join(kurang)}")
    return t["dim_barang"], t["map_kode"], t["rel"]


class Referensi:
    """Indeks pencarian yang dibangun sekali dari database (tidak bergantung pada data pembelian)."""

    def __init__(self, dim_barang, map_kode, rel):
        self.rel = rel
        self.nama_id = dim_barang.set_index("ID_Barang")["NAMA_REPRESENTATIF"]
        self.kat_id = dim_barang.set_index("ID_Barang")["KATEGORI_BARU"]
        self.status_kat = dim_barang.set_index("ID_Barang")["STATUS_KATEGORI"]

        # kamus kode lama -> ID
        self.exact = map_kode.set_index("KODEBARANG")["ID_Barang"]
        mk = map_kode.assign(_k=map_kode["KODEBARANG"].map(kunci_kode))
        g = mk.groupby("_k")["ID_Barang"].nunique()
        self.normal = mk[mk["_k"].isin(g[g == 1].index)].drop_duplicates("_k").set_index("_k")["ID_Barang"]

        # kamus part number -> ID (hanya yang menunjuk tepat 1 barang)
        pn = (dim_barang[["ID_Barang", "DAFTAR_PART_NUMBER"]].dropna()
              .assign(pn=lambda x: x["DAFTAR_PART_NUMBER"].str.split(r"\s*\|\s*")).explode("pn"))
        pn["pn"] = pn["pn"].map(kunci_kode)
        pn = pn[pn["pn"].str.len() >= 6]
        g = pn.groupby("pn")["ID_Barang"].nunique()
        self.pn_id = pn[pn["pn"].isin(g[g == 1].index)].drop_duplicates("pn").set_index("pn")["ID_Barang"]

        # korpus nama untuk pencocokan mirip
        korpus = pd.concat([
            mk[["NAMABRG", "ID_Barang"]].rename(columns={"NAMABRG": "nama"}),
            dim_barang[["NAMA_REPRESENTATIF", "ID_Barang"]].rename(columns={"NAMA_REPRESENTATIF": "nama"}),
        ])
        korpus["nama"] = korpus["nama"].map(bersih_nama)
        korpus = korpus[korpus["nama"] != ""].drop_duplicates().reset_index(drop=True)
        self.ids_k = korpus["ID_Barang"].to_numpy()
        self.nama_k = korpus["nama"].to_numpy()
        self.vec = TfidfVectorizer(analyzer="char_wb", ngram_range=(3, 5), sublinear_tf=True,
                                   min_df=2, dtype=np.float32)
        self.XT = self.vec.fit_transform(korpus["nama"]).T.tocsr()


# ----------------------------------------------------------------------------
# validasi input
# ----------------------------------------------------------------------------
def cek_kolom(df):
    """Daftar kolom wajib yang tidak ada pada data pembelian (setelah strip nama kolom)."""
    kolom = {str(c).strip() for c in df.columns}
    return [c for c in KOLOM_WAJIB if c not in kolom]


def ringkasan_input(df):
    """Ringkasan cepat data unggahan, untuk ditampilkan sebelum konversi."""
    tgl = pd.to_datetime(df["BP_CREATED_ON"], dayfirst=True, errors="coerce") \
        if not pd.api.types.is_datetime64_any_dtype(df["BP_CREATED_ON"]) else df["BP_CREATED_ON"]
    return {
        "baris": len(df),
        "tanggal_min": tgl.min(), "tanggal_max": tgl.max(),
        "tanggal_tak_terbaca": int(tgl.isna().sum()),
        "mata_uang": df["CURR"].fillna("TIDAK_DIISI").astype(str).str.strip().str.upper().value_counts().to_dict(),
    }


# ----------------------------------------------------------------------------
# konversi
# ----------------------------------------------------------------------------
def konversi_pembelian(df_bp, ref, review_df=None, progress=None):
    """
    df_bp     : DataFrame data pembelian (kolom KODE_BARANG & NAMABRG sebaiknya bertipe str)
    ref       : objek Referensi
    review_df : (opsional) DataFrame sheet PERLU_REVIEW yang sudah diisi kolom KEPUTUSAN ('Y')
    progress  : (opsional) fungsi progress(fraksi 0-1, teks)
    Return    : final, ring, review, legacy
    """
    def lapor(f, t):
        if progress:
            progress(f, t)

    d = df_bp.copy()
    d.columns = [str(c).strip() for c in d.columns]
    kurang = [c for c in KOLOM_WAJIB if c not in d.columns]
    if kurang:
        raise ValueError("Kolom wajib tidak ada: " + ", ".join(kurang))

    d[KOLOM_KODE] = d[KOLOM_KODE].astype("string").astype(object)
    d[KOLOM_NAMA] = d[KOLOM_NAMA].astype("string").astype(object)
    d["_kode"] = d[KOLOM_KODE].fillna("").astype(str).str.strip()
    d["_nama"] = d[KOLOM_NAMA].map(bersih_nama)
    d["ID_Barang"] = None
    d["STATUS_MATCH"] = None
    d["SKOR_NAMA"] = np.nan
    d["ID_KANDIDAT"] = None

    # 1) kode persis
    lapor(0.05, "Pencocokan kode persis ...")
    m1 = d["_kode"].isin(ref.exact.index)
    d.loc[m1, "ID_Barang"] = d.loc[m1, "_kode"].map(ref.exact)
    d.loc[m1, "STATUS_MATCH"] = "COCOK_KODE"

    # 2) kode ternormalisasi
    lapor(0.15, "Pencocokan kode ternormalisasi ...")
    sisa = d["ID_Barang"].isna()
    hit = d.loc[sisa, "_kode"].map(kunci_kode).map(ref.normal)
    hit = hit[hit.notna()]
    d.loc[hit.index, "ID_Barang"] = hit
    d.loc[hit.index, "STATUS_MATCH"] = "COCOK_KODE_NORMAL"

    # 3) part number di dalam nama
    lapor(0.25, "Pencocokan part number ...")
    for i in d.index[d["ID_Barang"].isna() & (d["_nama"] != "")]:
        ids = {ref.pn_id[t] for t in token_part_number(d.at[i, KOLOM_NAMA]) if t in ref.pn_id.index}
        if len(ids) == 1:
            d.at[i, "ID_Barang"], d.at[i, "STATUS_MATCH"] = ids.pop(), "COCOK_PART_NUMBER"

    # 4-5) nama mirip (TF-IDF) + cek ambiguitas antar-ID
    sisa = d["ID_Barang"].isna() & (d["_nama"] != "")
    unik = d.loc[sisa, "_nama"].drop_duplicates().tolist()
    hasil = {}
    for s in range(0, len(unik), 500):
        lapor(0.35 + 0.5 * s / max(len(unik), 1), f"Pencocokan nama mirip ({s:,}/{len(unik):,}) ...")
        blok = unik[s:s + 500]
        S = (ref.vec.transform(blok) @ ref.XT).tocsr()
        for j, nm in enumerate(blok):
            row = S.getrow(j)
            if not row.nnz:
                continue
            order = np.argsort(-row.data)[:20]
            b = order[0]
            id1 = ref.ids_k[row.indices[b]]
            skor2 = next((float(row.data[o]) for o in order[1:]
                          if ref.ids_k[row.indices[o]] != id1), 0.0)
            hasil[nm] = (id1, float(row.data[b]), ref.nama_k[row.indices[b]], skor2)
    for i in d.index[sisa]:
        c = hasil.get(d.at[i, "_nama"])
        if not c:
            continue
        id1, skor, nama_c, skor2 = c
        d.at[i, "SKOR_NAMA"] = round(skor, 3)
        sama_spek = tanda_spesifikasi(d.at[i, "_nama"]) == tanda_spesifikasi(nama_c)
        tegas = (skor - skor2) >= MARGIN_AMBIGU
        if skor >= BATAS_TINGGI and sama_spek and tegas:
            d.at[i, "ID_Barang"], d.at[i, "STATUS_MATCH"] = id1, "COCOK_NAMA_TINGGI"
        elif skor >= BATAS_REVIEW:
            d.at[i, "ID_KANDIDAT"], d.at[i, "STATUS_MATCH"] = id1, "PERLU_REVIEW"

    # keputusan review manual (hanya jika diberikan)
    n_review = 0
    if review_df is not None and len(review_df):
        rv = review_df.fillna("").astype(str)
        ya = (rv[rv["KEPUTUSAN"].str.upper().str.strip() == "Y"]
              .drop_duplicates("NAMA_PEMBELIAN_BERSIH").set_index("NAMA_PEMBELIAN_BERSIH")["ID_KANDIDAT"])
        m = d["STATUS_MATCH"].eq("PERLU_REVIEW") & d["_nama"].isin(ya.index)
        d.loc[m, "ID_Barang"] = d.loc[m, "_nama"].map(ya)
        d.loc[m, "STATUS_MATCH"] = "COCOK_REVIEW_MANUAL"
        n_review = int(m.sum())

    # 6) sisanya: barang legacy (ID sementara, nama sama -> ID sama)
    lapor(0.9, "Menyusun hasil ...")
    sisa = d["ID_Barang"].isna()
    d["_kunci_legacy"] = np.where(d["_nama"] != "", d["_nama"], d["_kode"].map(kunci_kode))
    ku = d.loc[sisa, "_kunci_legacy"].drop_duplicates().sort_values().reset_index(drop=True)
    peta = {k: id_legacy(k) for k in ku}                      # [UBAH-9]
    if len(set(peta.values())) != len(peta):
        raise ValueError("Tabrakan hash ID legacy (sangat jarang); naikkan digest_size di id_legacy().")
    d.loc[sisa, "ID_Barang"] = d.loc[sisa, "_kunci_legacy"].map(peta)
    d.loc[sisa & d["STATUS_MATCH"].isna(), "STATUS_MATCH"] = "BARANG_LEGACY"

    leg = d["ID_Barang"].str.startswith("LGC_")
    d["BARANG_LEGACY"] = leg
    d["NAMA_BARU"] = d["ID_Barang"].map(ref.nama_id)
    # [UBAH-3] Dulu: NAMA_BARU legacy = NAMABRG mentah (masih memuat kode barang). Sekarang kode dibuang,
    # nama mentah disimpan di NAMA_ASLI, dan JENIS_NAMA menjelaskan asal NAMA_BARU.
    d["NAMA_ASLI"] = d[KOLOM_NAMA]
    d.loc[leg, "NAMA_BARU"] = [buang_kode_dari_nama(n, k) for n, k in zip(d.loc[leg, KOLOM_NAMA], d.loc[leg, "_kode"])]
    d["JENIS_NAMA"] = np.where(leg, "LEGACY_DARI_NAMA_PEMBELIAN", "STANDAR_DATABASE")
    d["kategori_baru"] = d["ID_Barang"].map(ref.kat_id)
    d["STATUS_KATEGORI_BARU"] = d["ID_Barang"].map(ref.status_kat).fillna("BELUM_TERPETAKAN")

    # ---- ringkasan + sheet pendukung
    ring = d.groupby("STATUS_MATCH").size().rename("JUMLAH_BARIS").to_frame()
    ring["PERSEN_BARIS"] = (ring["JUMLAH_BARIS"] / len(d) * 100).round(2)
    nilai = pd.to_numeric(d[KOLOM_NILAI], errors="coerce")   # kolom TOTAL asli tidak ditimpa
    ring["NILAI"] = nilai.groupby(d["STATUS_MATCH"]).sum()
    ring["PERSEN_NILAI"] = (ring["NILAI"] / nilai.sum() * 100).round(2)
    ring = ring.reset_index()

    review = (d[d["STATUS_MATCH"] == "PERLU_REVIEW"].groupby("_nama")
              .agg(ID_KANDIDAT=("ID_KANDIDAT", "first"), SKOR=("SKOR_NAMA", "first"),
                   JUMLAH_BARIS=("_nama", "size"), CONTOH_NAMA_ASLI=(KOLOM_NAMA, "first"))
              .reset_index().rename(columns={"_nama": "NAMA_PEMBELIAN_BERSIH"}))
    review["NAMA_KANDIDAT_BARU"] = review["ID_KANDIDAT"].map(ref.nama_id)
    review["KEPUTUSAN"] = ""
    review = review.sort_values("JUMLAH_BARIS", ascending=False)

    legacy = (d[leg].groupby("ID_Barang")
              .agg(NAMA_REPRESENTATIF=("NAMA_BARU", "first"),
                   KODEBARANG_PEMBELIAN=("_kode", lambda s: " | ".join(sorted(set(s)))),
                   JUMLAH_BARIS_PEMBELIAN=("ID_Barang", "size")).reset_index())
    legacy["SUMBER"] = "DATA_PEMBELIAN_UNGGAHAN"
    legacy["STATUS"] = "NONAKTIF / TIDAK ADA DI DATABASE"

    final = d.drop(columns=[c for c in d.columns if c.startswith("_")])
    final.attrs["review_diterapkan"] = n_review
    lapor(1.0, "Selesai")
    return final, ring, review, legacy


def pembelian_per_mesin(final, rel):
    """Tampilan per mesin (many-to-many: baris berlipat ganda per mesin, JANGAN dijumlahkan lintas mesin)."""
    return final.merge(rel[["ID_Barang", "id_mesin", "KATEGORI_MESIN", "KEYAKINAN_MESIN"]],
                       on="ID_Barang", how="inner")


def ke_excel_bytes(final, ring, review, legacy):
    """Workbook hasil konversi (format yang sama dengan pembelian_terkonversi.xlsx)."""
    import io
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        ring.to_excel(w, sheet_name="RINGKASAN_MATCH", index=False)
        final.to_excel(w, sheet_name="PEMBELIAN", index=False)
        review.to_excel(w, sheet_name="PERLU_REVIEW", index=False)
        legacy.to_excel(w, sheet_name="BARANG_LEGACY", index=False)
    return buf.getvalue()
