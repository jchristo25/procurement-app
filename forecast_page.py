# -*- coding: utf-8 -*-
"""[BARU] Tab Forecast untuk analysis_page.py (data tervalidasi saja)."""
import plotly.graph_objects as go
import streamlit as st

import forecast as fc
from format_id import style_id

LEVEL = {"Total": "total", "Kategori baru": "KATEGORI_BARU", "Kapal / unit": "VESSELCODE"}


def grafik(hasil, nama):
    r = hasil["riwayat"][hasil["riwayat"]["LEVEL"] == nama]
    p = hasil["prakiraan"][hasil["prakiraan"]["LEVEL"] == nama]
    fig = go.Figure()
    if len(p):
        for lo, hi, warna, lbl in (("LO95", "HI95", "rgba(31,119,180,0.12)", "95%"), ("LO80", "HI80", "rgba(31,119,180,0.25)", "80%")):
            fig.add_scatter(x=list(p["BULAN"]) + list(p["BULAN"])[::-1], y=list(p[hi]) + list(p[lo])[::-1],
                            fill="toself", fillcolor=warna, line=dict(width=0), name=f"Interval {lbl}", hoverinfo="skip")
    fig.add_scatter(x=r["BULAN"], y=r["SPEND"], mode="lines+markers", name="Riwayat (tervalidasi)")
    if len(p):
        fig.add_scatter(x=p["BULAN"], y=p["PRAKIRAAN"], mode="lines+markers", name=f"Prakiraan ({p['MODEL'].iloc[0]})",
                        line=dict(dash="dash"))
    fig.update_layout(title=f"Spend bulanan & prakiraan: {nama}", height=420, margin=dict(l=10, r=10, t=50, b=10),
                      yaxis_title="Spend (IDR)", separators=",.")
    return fig


def render_forecast(dff_all, key):
    """dff_all: data sesuai filter sidebar (sebelum dipisah mentah/tervalidasi). key: tuple penanda filter."""
    st.caption("Prakiraan dihitung dari **data tervalidasi saja** (baris VALID_SPEND, TOTAL terkoreksi), terlepas dari "
               "pilihan *Versi data*. Filter di sidebar tetap berlaku. Deret hanya ±24 bulan, jadi dipakai model "
               "sederhana (naive, rata-rata 3 bulan, SES, Holt teredam, regresi tren) yang dipilih lewat backtest; "
               "interval prediksi bersifat pendekatan.")
    a, b, c = st.columns(3)
    nama_level = a.selectbox("Tingkat", list(LEVEL), key="fc_level")
    top_n = b.slider("Top-N (kategori/kapal)", 3, 20, 8, key="fc_topn", disabled=nama_level == "Total")
    horizon = c.slider("Horizon (bulan)", 3, 12, 6, key="fc_h")

    kunci = (key[0],) + key[2:] + (nama_level, top_n, horizon)     # tidak bergantung pada mode data
    if st.button("Hitung forecast", type="primary", key="fc_btn"):
        with st.spinner("Menghitung forecast & backtest..."):
            try:
                st.session_state["_FC"] = (kunci, fc.forecast_spend(dff_all, LEVEL[nama_level], top_n, horizon))
            except Exception as e:  # noqa: BLE001
                st.error(f"Forecast gagal: {e}")
                return
    tersimpan = st.session_state.get("_FC")
    if not tersimpan:
        st.info("Pilih tingkat lalu tekan **Hitung forecast**.")
        return
    if tersimpan[0] != kunci:
        st.warning("Filter/pengaturan berubah sejak hitungan terakhir; tekan **Hitung forecast** lagi.")
    hasil = tersimpan[1]
    info = hasil["info"]
    if info.empty:
        st.warning("Tidak ada deret yang dapat diprakirakan.")
        return
    pilih = st.selectbox("Deret", info["LEVEL"].tolist(), key="fc_seri")
    st.plotly_chart(grafik(hasil, pilih))
    row = info[info["LEVEL"] == pilih].iloc[0]
    if row["CATATAN"]:
        st.warning(row["CATATAN"])
    if row["BULAN_TERAKHIR_DIBUANG_PARSIAL"]:
        st.caption("Bulan terakhir dibuang dari riwayat karena datanya belum penuh.")
    st.subheader("Backtest (data uji = bulan-bulan terakhir)")
    st.dataframe(style_id(hasil["backtest"][hasil["backtest"]["LEVEL"] == pilih].drop(columns="LEVEL").round(2)))
    st.subheader("Prakiraan")
    st.dataframe(style_id(hasil["prakiraan"][hasil["prakiraan"]["LEVEL"] == pilih].drop(columns="LEVEL").round({c: 0 for c in ("PRAKIRAAN", "LO80", "HI80", "LO95", "HI95")}), 0))
    st.subheader("Ringkasan semua deret")
    st.dataframe(style_id(info))
    st.download_button("⬇️ Unduh forecast (Excel)", fc.ke_excel_bytes(hasil), file_name="forecast_spend.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
