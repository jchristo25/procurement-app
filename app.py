# -*- coding: utf-8 -*-
"""
Aplikasi Procurement: halaman awal -> Konversi Data Pembelian | Procurement Analysis

Jalankan:  streamlit run app.py
"""
import uuid

import streamlit as st

from analysis_page import cek_kolom_analisis, render_analysis, siapkan_data
from konversi_page import render_konversi

st.set_page_config(page_title="Procurement", page_icon="📦", layout="wide")

mode = st.session_state.get("mode", "home")


def ke(m):
    st.session_state["mode"] = m


def halaman_awal():
    st.title("📦 Procurement")
    st.write("Pilih yang ingin Anda lakukan:")
    a, b = st.columns(2)
    with a:
        with st.container(border=True):
            st.subheader("🔄 Konversi Data Lama")
            st.write("Unggah data pembelian (BP) mentah. Sistem mencocokkannya dengan database barang terstandarisasi, lalu hasilnya bisa diunduh atau diteruskan ke analisis.")
            st.button("Konversi Data Lama", on_click=ke, args=("konversi",), use_container_width=True)
    with b:
        with st.container(border=True):
            st.subheader("📊 Procurement Analysis")
            st.write("Unggah data pembelian yang sudah terstandarisasi (hasil konversi), lalu jelajahi dashboard analisis spend, supplier, harga, dan kualitas data.")
            st.button("Procurement Analysis", on_click=ke, args=("analysis",), use_container_width=True)


def halaman_analisis():
    src = st.session_state.get("analysis_source")
    hk = st.session_state.get("hasil_konversi")

    if src is None:
        st.title("Procurement Analysis")
        if hk is not None:
            if st.button(f"Gunakan hasil konversi terakhir ({hk['nama']}, {len(hk['final']):,} baris)"):
                st.session_state["analysis_source"] = {"kind": "konversi", "sid": hk["sid"], "nama": hk["nama"]}
                st.rerun()
            st.write("atau")
        up = st.file_uploader("Unggah file pembelian terstandarisasi (Excel/CSV hasil konversi)",
                              type=["xlsx", "xlsm", "xls", "csv"])
        if up is not None and st.button("Mulai analisis", type="primary"):
            st.session_state["analysis_source"] = {"kind": "upload", "sid": f"{up.name}:{up.size}:{uuid.uuid4().hex[:6]}", "nama": up.name, "file": up}
            st.rerun()
        return

    # sumber data terpilih -> bersihkan sekali per sumber
    try:
        source = hk["final"] if src["kind"] == "konversi" else src["file"]
        DF, EXTRA = siapkan_data(source, src["sid"])
    except Exception as e:  # noqa: BLE001
        st.error(str(e))
        if st.button("Pilih data lain"):
            st.session_state.pop("analysis_source", None)
            st.rerun()
        return

    st.sidebar.caption(f"Sumber data: {src['nama']}")
    if st.sidebar.button("📂 Ganti data"):
        st.session_state.pop("analysis_source", None)
        st.session_state.pop("_clean", None)
        st.rerun()
    st.sidebar.markdown("---")
    render_analysis(DF, EXTRA, src["sid"])


if mode != "home":
    if st.sidebar.button("🏠 Halaman awal"):
        st.session_state["mode"] = "home"
        st.rerun()

if mode == "konversi":
    render_konversi()
elif mode == "analysis":
    halaman_analisis()
else:
    halaman_awal()
