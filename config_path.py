# -*- coding: utf-8 -*-
"""[BARU] SATU-SATUNYA tempat base path didefinisikan. Semua modul lain meng-import dari sini.

Base path sesuai permintaan:
    C:/Users/HYPE R Series/Documents/Joshua/sidang_akhir/excel
(Untuk pengujian di mesin lain, boleh ditimpa dengan environment variable PROCUREMENT_BASE.)
"""
import os
from pathlib import Path

BASE = Path(os.environ.get("PROCUREMENT_BASE", Path(__file__).parent / "data"))

FILE_FIX = BASE / "file_fix"                 # hasil tahap nama baru + master ber-ID
HASIL = BASE / "hasil"                       # pembelian_terkonversi.*, review_pembelian.xlsx
REL_DIR = BASE / "tabel_relasi"              # dim_barang.csv, map_kodebarang.csv, rel_barang_mesin.csv, ...
LAPORAN = BASE / "laporan_konsistensi"       # [BARU] keluaran skrip pembanding NAMA_BARU
PENGUJIAN = BASE / "hasil_pengujian"         # keluaran uji_perbandingan


def siapkan_folder():
    for d in (FILE_FIX, HASIL, REL_DIR, LAPORAN, PENGUJIAN):
        d.mkdir(parents=True, exist_ok=True)
