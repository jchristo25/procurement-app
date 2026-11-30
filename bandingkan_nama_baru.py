# -*- coding: utf-8 -*-
"""[BARU] Membandingkan NAMA_BARU / NAMA_REPRESENTATIF antar file untuk mendeteksi sisa selisih.

Pemakaian:
    import bandingkan_nama_baru as bnb
    hasil = bnb.jalankan()            # tulis laporan_konsistensi/laporan_nama_baru.xlsx
    hasil["ringkasan"]

Pemeriksaan:
  C1  master lama (folder induk) vs master di file_fix: ada/tidak, jumlah baris, manifest
  C2  kode barang di file 9 yang tidak ada di master (baris yang terbuang)
  C3  NAMA_BARU file 9  vs  NAMA_BARU master (per KODEBARANG)
  C4  NAMA_REPRESENTATIF master  vs  dim_barang.csv (per ID_Barang)  -> database usang?
  C5  NAMA_BARU pembelian (baris cocok database)  vs  NAMA_REPRESENTATIF dim_barang (per ID_Barang)
  C6  nama yang MASIH memuat part number / kode barang (file 9, dim_barang, pembelian)
  C7  ID_Barang pembelian (COCOK_KODE)  vs  map_kodebarang.csv
"""
import json
import re
from pathlib import Path

import pandas as pd

from config_path import BASE, FILE_FIX, HASIL, LAPORAN, REL_DIR

F9 = FILE_FIX / "9. data_barang_terstandarisasi.xlsx"
MASTER = FILE_FIX / "hasil_master_dengan_id.xlsx"
MASTER_LAMA = BASE / "hasil_master_dengan_id.xlsx"
MANIFEST = FILE_FIX / "hasil_master_dengan_id.manifest.json"
PEMBELIAN = HASIL / "pembelian_terkonversi.xlsx"


def _n(x):
    return "" if pd.isna(x) else re.sub(r"\s+", " ", re.sub(r"[^A-Z0-9]+", " ", str(x).upper())).strip()


def _kol_kode(df):
    return next((c for c in ("KODEBARANG", "KODE_BARANG") if c in df.columns), None)


def _memuat(nama, token, cache={}):
    """True bila token (kode/part number) muncul sebagai kata utuh di nama (abaikan spasi/tanda hubung)."""
    toks = re.findall(r"[A-Z0-9]+", str(token).upper()) if not pd.isna(token) else []
    if len("".join(toks)) < 4 or pd.isna(nama):
        return False
    key = tuple(toks)
    if key not in cache:
        cache[key] = re.compile(r"(?<![A-Z0-9])" + r"[^A-Z0-9]*".join(map(re.escape, toks)) + r"(?![A-Z0-9])")
    return bool(cache[key].search(str(nama).upper()))


def _beda(a, b, kunci, nama_a, nama_b):
    """Gabungkan a dan b lewat kunci; kembalikan (semua, hanya yang namanya berbeda setelah normalisasi)."""
    a = a.rename(columns={nama_a: "NAMA_A"})
    b = b.rename(columns={nama_b: "NAMA_B"})
    m = a.merge(b, on=kunci, how="inner")
    return m, m[m["NAMA_A"].map(_n) != m["NAMA_B"].map(_n)]


def jalankan(simpan=True):
    LAPORAN.mkdir(parents=True, exist_ok=True)
    ring, detail = [], {}

    def catat(kode, uraian, jumlah, dari=None, catatan=""):
        ring.append({"CEK": kode, "URAIAN": uraian, "JUMLAH_TEMUAN": int(jumlah),
                     "DARI_TOTAL": None if dari is None else int(dari), "CATATAN": catatan})

    # ---------- C1
    info = []
    for nama, p in (("master file_fix", MASTER), ("master LAMA (folder induk)", MASTER_LAMA)):
        info.append(f"{nama}: {'ADA' if p.exists() else 'tidak ada'}"
                    + (f", ubah {pd.Timestamp(p.stat().st_mtime, unit='s'):%Y-%m-%d %H:%M}" if p.exists() else ""))
    master = pd.read_excel(MASTER, sheet_name="MASTER_ID", dtype=str) if MASTER.exists() else None
    if MANIFEST.exists() and master is not None:
        mf = json.loads(MANIFEST.read_text(encoding="utf-8"))
        info.append(f"manifest: {mf['n_baris']} baris vs master {len(master)} baris")
    if MASTER_LAMA.exists() and master is not None:
        lama = pd.read_excel(MASTER_LAMA, sheet_name="MASTER_ID", dtype=str)
        info.append(f"master lama {len(lama)} baris vs file_fix {len(master)} baris")
        kb = _kol_kode(lama)
        if kb:
            m, sel = _beda(master[[_kol_kode(master), "NAMA_BARU"]].rename(columns={_kol_kode(master): "K"}),
                           lama[[kb, "NAMA_BARU"]].rename(columns={kb: "K"}), "K", "NAMA_BARU", "NAMA_BARU")
            detail["C1_master_lama_vs_baru"] = sel
            catat("C1", "NAMA_BARU berbeda antara master LAMA (folder induk) dan master file_fix", len(sel), len(m),
                  "; ".join(info))
        else:
            catat("C1", "master lama tidak punya kolom kode", 0, None, "; ".join(info))
    else:
        catat("C1", "status berkas master", 0, None, "; ".join(info))

    # ---------- C2, C3, C6 (file 9 + master)
    if F9.exists() and master is not None:
        f9 = pd.read_excel(F9, dtype=str)
        k9, km = _kol_kode(f9), _kol_kode(master)
        hilang = f9[~f9[k9].isin(master[km])]
        detail["C2_kode_file9_hilang_di_master"] = hilang[[k9, "NAMA_BARU"]]
        catat("C2", "kode di file 9 yang TIDAK ada di master (baris terbuang)", len(hilang), len(f9))
        m, sel = _beda(f9[[k9, "NAMA_BARU"]].rename(columns={k9: "K"}),
                       master[[km, "NAMA_BARU"]].rename(columns={km: "K"}), "K", "NAMA_BARU", "NAMA_BARU")
        detail["C3_file9_vs_master"] = sel
        catat("C3", "NAMA_BARU file 9 != NAMA_BARU master (kode sama)", len(sel), len(m))
        if "part_number" in f9.columns:
            ada = f9[[_memuat(n, p) for n, p in zip(f9["NAMA_BARU"], f9["part_number"])]]
            detail["C6a_file9_memuat_partnumber"] = ada[[k9, "part_number", "NAMA_BARU"]]
            catat("C6a", "NAMA_BARU file 9 masih memuat part_number-nya sendiri", len(ada), len(f9))
        ada = f9[[_memuat(n, k) for n, k in zip(f9["NAMA_BARU"], f9[k9])]]
        detail["C6b_file9_memuat_kode"] = ada[[k9, "NAMA_BARU"]]
        catat("C6b", "NAMA_BARU file 9 memuat KODEBARANG-nya sendiri", len(ada), len(f9),
              "wajar bila SUMBER_NAMA = KODE_BARANG (nama cadangan)")
    else:
        catat("C2/C3/C6", "file 9 atau master tidak ditemukan -> dilewati", 0)

    # ---------- C4 (master vs dim_barang)
    dimp = REL_DIR / "dim_barang.csv"
    dim = pd.read_csv(dimp, dtype=str, encoding="utf-8-sig") if dimp.exists() else None
    if dim is not None and master is not None:
        rep = master.drop_duplicates("ID_Barang")[["ID_Barang", "NAMA_REPRESENTATIF"]]
        m, sel = _beda(rep, dim[["ID_Barang", "NAMA_REPRESENTATIF"]], "ID_Barang",
                       "NAMA_REPRESENTATIF", "NAMA_REPRESENTATIF")
        detail["C4_master_vs_dim_barang"] = sel
        catat("C4", "NAMA_REPRESENTATIF master != dim_barang.csv (ID sama)", len(sel), len(m),
              f"ID hanya di master: {len(set(rep.ID_Barang) - set(dim.ID_Barang))}; "
              f"ID hanya di dim_barang: {len(set(dim.ID_Barang) - set(rep.ID_Barang))}. "
              "Banyak selisih = database (tabel_relasi) dibangun dari master yang berbeda.")
        if "DAFTAR_PART_NUMBER" in dim.columns:
            baris = []
            for _, r in dim.iterrows():
                for pn in str(r["DAFTAR_PART_NUMBER"]).split("|"):
                    if _memuat(r["NAMA_REPRESENTATIF"], pn.strip()):
                        baris.append((r["ID_Barang"], pn.strip(), r["NAMA_REPRESENTATIF"])); break
            d = pd.DataFrame(baris, columns=["ID_Barang", "PART_NUMBER", "NAMA_REPRESENTATIF"])
            detail["C6c_dim_memuat_partnumber"] = d
            catat("C6c", "NAMA_REPRESENTATIF di dim_barang masih memuat part number-nya", len(d), len(dim),
                  "ini yang menyebabkan NAMA_BARU di pembelian ada part number-nya")

    # ---------- C5, C6d, C7 (pembelian)
    if PEMBELIAN.exists():
        pb = pd.read_excel(PEMBELIAN, sheet_name="PEMBELIAN", dtype={"KODE_BARANG": str})
        cocok = pb[~pb["STATUS_MATCH"].isin(["BARANG_LEGACY", "PERLU_REVIEW"])]
        if dim is not None:
            m, sel = _beda(cocok[["ID_Barang", "NAMA_BARU"]].drop_duplicates(),
                           dim[["ID_Barang", "NAMA_REPRESENTATIF"]], "ID_Barang", "NAMA_BARU", "NAMA_REPRESENTATIF")
            detail["C5_pembelian_vs_dim"] = sel
            catat("C5", "NAMA_BARU pembelian (baris cocok) != NAMA_REPRESENTATIF dim_barang", len(sel), len(m),
                  "harus 0: pembelian dibuat dari dim_barang yang sama")
        ada = cocok[[_memuat(n, k) for n, k in zip(cocok["NAMA_BARU"], cocok["KODE_BARANG"])]]
        detail["C6d_pembelian_cocok_memuat_kode"] = ada[["KODE_BARANG", "ID_Barang", "STATUS_MATCH", "NAMA_BARU"]]
        catat("C6d", "NAMA_BARU pembelian (cocok database) memuat KODE_BARANG baris itu", len(ada), len(cocok))
        leg = pb[pb["STATUS_MATCH"] == "BARANG_LEGACY"]
        ada = leg[[_memuat(n, k) for n, k in zip(leg["NAMA_BARU"], leg["KODE_BARANG"])]]
        detail["C6e_legacy_memuat_kode"] = ada[["KODE_BARANG", "ID_Barang", "NAMA_BARU"]]
        catat("C6e", "NAMA_BARU BARANG_LEGACY masih memuat KODE_BARANG", len(ada), len(leg),
              "harus 0 setelah perbaikan konversi.py [UBAH-3]")
        mp = REL_DIR / "map_kodebarang.csv"
        if mp.exists():
            mk = pd.read_csv(mp, dtype=str, encoding="utf-8-sig")
            ex = pb[pb["STATUS_MATCH"] == "COCOK_KODE"][["KODE_BARANG", "ID_Barang"]].drop_duplicates()
            m = ex.merge(mk[["KODEBARANG", "ID_Barang"]], left_on="KODE_BARANG", right_on="KODEBARANG",
                         how="left", suffixes=("", "_map"))
            sel = m[m["ID_Barang"] != m["ID_Barang_map"]]
            detail["C7_id_pembelian_vs_map"] = sel
            catat("C7", "ID_Barang pembelian (COCOK_KODE) != map_kodebarang.csv", len(sel), len(m))
    else:
        catat("C5-C7", f"{PEMBELIAN} tidak ditemukan -> dilewati", 0)

    ringkasan = pd.DataFrame(ring)
    if simpan:
        out = LAPORAN / "laporan_nama_baru.xlsx"
        with pd.ExcelWriter(out, engine="openpyxl") as w:
            ringkasan.to_excel(w, sheet_name="RINGKASAN", index=False)
            for k, v in detail.items():
                v.head(100000).to_excel(w, sheet_name=k[:31], index=False)
        print("Laporan:", out)
    print(ringkasan.to_string(index=False))
    return {"ringkasan": ringkasan, **detail}


if __name__ == "__main__":
    jalankan()
