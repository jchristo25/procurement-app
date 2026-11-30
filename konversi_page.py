# -*- coding: utf-8 -*-
"""Halaman Konversi Data Pembelian (merge database -> BP)."""
import uuid
from pathlib import Path

import pandas as pd
import streamlit as st

import konversi as kv

from config_path import REL_DIR   # [UBAH] base path terpusat

DB_DIR = REL_DIR   # = BASE/tabel_relasi, folder yang SAMA dengan keluaran tahap2_perbaikan.langkah_relasi()


@st.cache_resource(show_spinner="Memuat database barang & membangun indeks pencarian (sekali, ±15 detik)...")
def muat_referensi():
    """Database bersifat tetap & read-only, aman dibagi antar pengguna."""
    dim, mp, rel = kv.load_db(DB_DIR)
    return kv.Referensi(dim, mp, rel), {"barang": len(dim), "kode": len(mp), "relasi": len(rel)}


def _baca_upload(f):
    nama = f.name.lower()
    if nama.endswith((".xlsx", ".xlsm", ".xls")):
        xl = pd.ExcelFile(f)
        sheet = "PEMBELIAN" if "PEMBELIAN" in xl.sheet_names else xl.sheet_names[0]
        return xl.parse(sheet, dtype={"KODE_BARANG": str, "NAMABRG": str})
    return pd.read_csv(f, sep=None, engine="python", dtype=str, encoding="utf-8-sig")


def _baca_review(f):
    xl = pd.ExcelFile(f)
    sheet = "PERLU_REVIEW" if "PERLU_REVIEW" in xl.sheet_names else xl.sheet_names[0]
    rv = xl.parse(sheet, dtype=str)
    perlu = {"NAMA_PEMBELIAN_BERSIH", "ID_KANDIDAT", "KEPUTUSAN"}
    if not perlu <= set(rv.columns):
        raise ValueError("File review harus punya kolom: " + ", ".join(sorted(perlu)))
    return rv


def render_konversi():
    st.title("Konversi Data Pembelian")
    st.caption("Cocokkan data pembelian (BP) dengan database barang terstandarisasi. "
               "Hasilnya bisa diunduh atau langsung diteruskan ke Procurement Analysis.")

    ref, info = muat_referensi()
    st.info(f"Database: {info['barang']:,} barang | {info['kode']:,} kode lama | "
            f"{info['relasi']:,} relasi barang-mesin.")

    up = st.file_uploader("Unggah data pembelian (Excel/CSV)", type=["xlsx", "xlsm", "xls", "csv"])
    up_rv = st.file_uploader(
        "(Opsional) Unggah file review yang sudah diisi (sheet PERLU_REVIEW, kolom KEPUTUSAN = Y)",
        type=["xlsx"], key="up_review")

    if up is None:
        return

    fid = f"{up.name}:{up.size}"
    if st.session_state.get("_bp_fid") != fid:
        with st.spinner("Membaca file (file besar bisa beberapa menit)..."):
            try:
                df = _baca_upload(up)
            except Exception as e:  # noqa: BLE001
                st.error(f"File tidak bisa dibaca: {e}")
                return
        st.session_state["_bp_fid"], st.session_state["_bp_df"] = fid, df
        st.session_state.pop("hasil_konversi", None)
    df = st.session_state["_bp_df"]

    kurang = kv.cek_kolom(df)
    if kurang:
        st.error("Kolom wajib tidak ditemukan: " + ", ".join(kurang))
        st.caption("Kolom yang terbaca: " + ", ".join(map(str, df.columns)))
        return

    s = kv.ringkasan_input(df)
    c = st.columns(3)
    c[0].metric("Jumlah baris", f"{s['baris']:,}")
    tmin, tmax = s["tanggal_min"], s["tanggal_max"]
    c[1].metric("Periode", f"{tmin:%d %b %Y} – {tmax:%d %b %Y}" if pd.notna(tmin) else "-")
    c[2].metric("Tanggal tak terbaca", f"{s['tanggal_tak_terbaca']:,}")
    st.caption("Mata uang pada file: " + ", ".join(f"{k} ({v:,})" for k, v in s["mata_uang"].items()))
    if s["tanggal_tak_terbaca"]:
        st.warning("Sebagian tanggal tidak terbaca (format yang diharapkan dd/mm/yyyy). "
                   "Baris tersebut tidak akan masuk analisis periode.")
    with st.expander("Pratinjau data"):
        st.dataframe(df.head(50))

    review_df = None
    if up_rv is not None:
        try:
            review_df = _baca_review(up_rv)
            st.caption(f"File review terbaca: {int((review_df['KEPUTUSAN'].fillna('').str.upper().str.strip() == 'Y').sum()):,} keputusan 'Y'.")
        except Exception as e:  # noqa: BLE001
            st.error(f"File review tidak valid: {e}")
            return

    if st.button("▶️ Jalankan konversi", type="primary"):
        bar = st.progress(0.0, text="Memulai ...")
        try:
            final, ring, review, legacy = kv.konversi_pembelian(
                df, ref, review_df=review_df, progress=lambda f, t: bar.progress(min(f, 1.0), text=t))
        except Exception as e:  # noqa: BLE001
            bar.empty()
            st.error(f"Konversi gagal: {e}")
            return
        bar.empty()
        st.session_state["hasil_konversi"] = {
            "final": final, "ring": ring, "review": review, "legacy": legacy,
            "sid": uuid.uuid4().hex, "nama": Path(up.name).stem,
        }
        st.session_state.pop("xlsx_konversi", None)

    h = st.session_state.get("hasil_konversi")
    if not h:
        return

    final, ring, review, legacy = h["final"], h["ring"], h["review"], h["legacy"]
    st.success(f"Konversi selesai: {len(final):,} baris.")
    n = len(final)
    n_leg = int(final["STATUS_MATCH"].eq("BARANG_LEGACY").sum())
    n_rev = int(final["STATUS_MATCH"].eq("PERLU_REVIEW").sum())
    c = st.columns(3)
    c[0].metric("Cocok ke database", f"{n - n_leg - n_rev:,}", f"{(n - n_leg - n_rev) / n * 100:.1f}%", delta_color="off")
    c[1].metric("Perlu review", f"{n_rev:,}")
    c[2].metric("Barang legacy", f"{n_leg:,}")
    if n_rev:
        st.warning(f"{n_rev:,} baris berstatus PERLU_REVIEW tidak dipakai pada analisis harga. "
                   "Unduh hasil, isi kolom KEPUTUSAN = Y pada sheet PERLU_REVIEW untuk pasangan yang benar, "
                   "lalu unggah kembali sebagai file review dan jalankan ulang.")
    if n_leg:
        st.info("Barang legacy = tidak ada di database; diberi ID sementara (LGC_...) dan tetap dihitung pada "
                "ringkasan spend, tetapi tidak dipakai untuk perbandingan harga. ID LGC_ berasal dari hash nama, "
                "sehingga stabil antar run dan bisa dibandingkan antar periode.")   # [UBAH-9]

    t1, t2, t3, t4 = st.tabs(["Ringkasan match", "Hasil (PEMBELIAN)", "PERLU_REVIEW", "BARANG_LEGACY"])
    with t1:
        st.dataframe(ring.round(2))
    with t2:
        st.dataframe(final.head(2000))
    with t3:
        st.dataframe(review.head(2000))
    with t4:
        st.dataframe(legacy.head(2000))

    st.subheader("Unduh / lanjutkan")
    c = st.columns(3)
    c[0].download_button("⬇️ Unduh CSV (cepat)", final.to_csv(index=False).encode("utf-8-sig"),
                         file_name=f"{h['nama']}_terkonversi.csv", mime="text/csv")
    with c[1]:
        if st.button("Siapkan Excel (4 sheet)"):
            with st.spinner("Menulis Excel (data besar bisa beberapa menit)..."):
                st.session_state["xlsx_konversi"] = kv.ke_excel_bytes(final, ring, review, legacy)
        if "xlsx_konversi" in st.session_state:
            st.download_button("⬇️ Unduh Excel", st.session_state["xlsx_konversi"],
                               file_name=f"{h['nama']}_terkonversi.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    if c[2].button("➡️ Teruskan ke Procurement Analysis", type="primary"):
        st.session_state["analysis_source"] = {"kind": "konversi", "sid": h["sid"], "nama": h["nama"]}
        st.session_state["mode"] = "analysis"
        st.rerun()
