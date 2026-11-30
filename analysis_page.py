# -*- coding: utf-8 -*-
"""Halaman Procurement Analysis (dari dashboard.py, dibungkus agar bisa dipanggil dari app.py)."""
import io
import uuid

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

import procurement_analysis as pa
from format_id import fmt_num, style_id, num_to_str   # format angka Indonesia: 5.000.000,02
from forecast_page import render_forecast   # [BARU] tab Forecast

# Kolom yang dibutuhkan procurement_analysis.clean() selain kolom pembelian dasar.
KOLOM_ANALISIS = ["ID_Barang", "STATUS_MATCH", "NAMA_BARU"]   # [UBAH-10] NAMAKATEGORI kini ada di KOLOM_WAJIB (konversi.py)


def fmt_money(x, currency):
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return "-"
    a = abs(x)
    if a >= 1e12:
        return f"{currency} {fmt_num(x/1e12, 2)} T"
    if a >= 1e9:
        return f"{currency} {fmt_num(x/1e9, 2)} M"
    if a >= 1e6:
        return f"{currency} {fmt_num(x/1e6, 1)} Jt"
    return f"{currency} {fmt_num(x, 0)}"


def show(fig, height=420):
    # separators=",." -> desimal koma, ribuan titik pada sumbu & hover grafik
    fig.update_layout(height=height, margin=dict(l=10, r=10, t=50, b=10), separators=",.")
    st.plotly_chart(fig)


def rounded(df, n=2):
    return style_id(df.round(n), n)


def cek_kolom_analisis(df):
    """Kolom yang belum ada agar data bisa dianalisis (kosong = siap)."""
    kolom = {str(c).strip() for c in df.columns}
    kurang = [c for c in pa_kolom_wajib() if c not in kolom]
    kurang += [c for c in KOLOM_ANALISIS if c not in kolom]
    if not ({"kategori_baru", "KATEGORI_BARU"} & kolom):
        kurang.append("kategori_baru")
    return kurang


def pa_kolom_wajib():
    from konversi import KOLOM_WAJIB
    return KOLOM_WAJIB


def siapkan_data(source, sid):
    """Baca + bersihkan data sekali per sumber (disimpan per sesi pengguna)."""
    cur = st.session_state.get("_clean")
    if cur and cur["sid"] == sid:
        return cur["df"], cur["extra"]
    with st.spinner("Membersihkan & memvalidasi data (data besar bisa beberapa menit)..."):
        raw, extra = pa.load_data(source)
        kurang = cek_kolom_analisis(raw)
        if kurang:
            raise ValueError("Kolom berikut tidak ada pada data: " + ", ".join(kurang))
        cleaned = pa.clean(raw)
    st.session_state["_clean"] = {"sid": sid, "df": cleaned, "extra": extra}
    for k in ("_R", "_R_key", "_VAL", "_VAL_key", "xlsx"):
        st.session_state.pop(k, None)
    return cleaned, extra


def run_all(_df):
    """Semua analisis; dipanggil ulang hanya bila filter berubah."""
    currencies = _df["CURR"].dropna().astype(str).unique()
    if len(currencies) != 1:
        raise ValueError("Analisis dashboard harus dibatasi ke satu mata uang.")
    r = {}
    r["dq"], r["match"], r["bad_total"], r["dups"] = pa.data_quality(_df)
    r["kpi"], r["yearly"], r["monthly"], r["by_jenis"] = pa.spend_overview(_df)
    r["cat"], r["acc"], r["ves"], r["ves_year"], r["cat_year"] = pa.spend_cube(_df)
    r["items"], r["abc_sum"] = pa.abc_analysis(_df)
    r["sup"], r["conc"], r["sup_year"] = pa.supplier_analysis(_df)
    r["p"], r["item_price"], r["outl"], r["sup_price"], r["trend"] = pa.price_analysis(_df)
    r["frag"], r["tail_sup"] = pa.fragmentation(_df)
    r["po"], r["po_sum"], r["po_small"], r["tail"] = pa.po_analysis(_df, r["items"])
    return r


def render_analysis(DF, EXTRA, sid):
    # =============================================================================
    # SIDEBAR: FILTER
    # =============================================================================
    st.sidebar.title("📦 Filter")
    selected_curr = "IDR"   # seluruh nominal sudah dikonversi ke IDR oleh procurement_analysis.clean()

    tmin, tmax = DF["TGL"].min().date(), DF["TGL"].max().date()
    rng = st.sidebar.date_input("Periode", value=(tmin, tmax), min_value=tmin, max_value=tmax)
    if isinstance(rng, (list, tuple)) and len(rng) == 2:
        d0, d1 = rng
    else:
        d0, d1 = tmin, tmax


    def opts(col):
        return sorted(DF[col].dropna().astype(str).unique().tolist())


    f_kat = st.sidebar.multiselect("Kategori baru", opts("KATEGORI_BARU"))
    f_ves = st.sidebar.multiselect("Kapal / unit", opts("VESSELCODE"))
    f_jns = st.sidebar.multiselect("Jenis BP", opts("JENIS_BP"))
    f_akun = st.sidebar.multiselect("Akun barang", opts("NAMAKODEAKUN_BARANG"))
    f_sup = st.sidebar.multiselect("Supplier (ID)", opts("ID_SUPPLIER"))
    f_sts = st.sidebar.multiselect("Status match", opts("STATUS_MATCH"))
    source_currencies = sorted(
        DF["CURR_ASLI"].dropna().astype(str).unique().tolist()
    )
    f_curr_src = st.sidebar.multiselect(
        "Mata uang sumber",
        source_currencies,
        help="Kosong berarti semua mata uang sumber; seluruh nominal tetap dianalisis dalam IDR.",
    )
    st.sidebar.caption("Kosong = semua nilai dipilih.")

    st.sidebar.markdown("---")
    mode_data = st.sidebar.radio(
        "Versi data",
        ["Data tervalidasi", "Data mentah"],
        index=0,
        help=(
            "Data tervalidasi: baris duplikat, harga ekstrem, dan mata uang yang dicurigai "
            "dikeluarkan; TOTAL yang tidak cocok dengan Qty x Harga dikoreksi. "
            "Data mentah: semua baris dengan TOTAL asli."
        ),
    )
    PAKAI_VALIDASI = mode_data == "Data tervalidasi"

    # Batas awal inklusif, batas hari setelah tanggal akhir eksklusif.
    mask = DF["TGL"].ge(pd.Timestamp(d0)) & DF["TGL"].lt(pd.Timestamp(d1) + pd.Timedelta(days=1))
    mask &= DF["CURR"].astype(str).eq(selected_curr)
    if f_curr_src:
        mask &= DF["CURR_ASLI"].astype(str).isin(f_curr_src)
    
    for col, sel in [("KATEGORI_BARU", f_kat), ("VESSELCODE", f_ves), ("JENIS_BP", f_jns),
                     ("NAMAKODEAKUN_BARANG", f_akun), ("ID_SUPPLIER", f_sup), ("STATUS_MATCH", f_sts)]:
        if sel:
            mask &= DF[col].astype(str).isin(sel)

    # Data sesuai filter, sebelum dipisah mentah/tervalidasi (dipakai tab validasi).
    dff_all = DF[mask]

    if PAKAI_VALIDASI:
        dff = dff_all[dff_all["VALID_SPEND"]]
    else:
        # Mode mentah: kembalikan TOTAL asli (sebelum koreksi) dan sertakan semua baris.
        dff = dff_all.assign(TOTAL=dff_all["TOTAL_SEBELUM_VALIDASI"])
        dff = dff.assign(HARGA_RELIABLE=(
            dff["STATUS_MATCH"].isin(pa.RELIABLE_STATUS) & dff["ID_Barang"].notna()
            & (dff["HARGASATUAN"] > 0) & (dff["JML_DITERIMA"] > 0)
        ))

    if dff.empty:
        st.warning("Tidak ada data untuk kombinasi filter ini.")
        return

    key = (
        sid,
        mode_data,
        tuple(f_curr_src),
        str(d0),
        str(d1),
        tuple(f_kat),
        tuple(f_ves),
        tuple(f_jns),
        tuple(f_akun),
        tuple(f_sup),
        tuple(f_sts),
    )
    if st.session_state.get("_R_key") != key:
        with st.spinner("Menghitung analisis untuk filter terpilih..."):
            st.session_state["_R"] = run_all(dff)
            st.session_state["_R_key"] = key
    R = st.session_state["_R"]


    # parameter analisis (hanya tampilan; tidak menghitung ulang)
    st.sidebar.markdown("---")
    top_n = st.sidebar.slider("Jumlah baris Top-N pada grafik", 5, 30, 10)

    # =============================================================================
    # HEADER + KPI
    # =============================================================================
    st.title("Procurement Analysis Dashboard")
    st.caption(
        f"Periode {d0:%d %b %Y} – {d1:%d %b %Y}  |  Mata uang: {selected_curr}  |  "
        # f"{len(dff):,} baris dari {len(DF):,} baris total. Semua nominal hanya untuk mata uang ini; "
        # "tidak ada konversi kurs."
        f"{len(dff):,} baris dari {len(DF):,} baris total. "
        "Semua nilai analisis ditampilkan dalam IDR menggunakan kurs historis; "
        "nilai dan mata uang sumber tetap tersedia."
    )
    n_out = int((~dff_all["VALID_SPEND"]).sum())
    if PAKAI_VALIDASI:
        st.info(f"Mode **data tervalidasi**: {n_out:,} baris dikeluarkan dari analisis "
                "(lihat tab *Baris Dikeluarkan*).")
    else:
        st.warning(f"Mode **data mentah**: {n_out:,} baris bermasalah ikut dihitung. "
                   "Angka bisa sangat menyimpang.")

    hhi = float(R["conc"].loc[R["conc"]["METRIK"] == "HHI (0-10000)", "NILAI"].iloc[0])
    hemat = R["item_price"]["POTENSI_HEMAT"].sum() if len(R["item_price"]) else 0
    spend_cmp = R["item_price"]["SPEND"].sum() if len(R["item_price"]) else 0

    c = st.columns(6)
    c[0].metric(f"Total spend ({selected_curr})", fmt_money(dff["TOTAL"].sum(), selected_curr))
    # c[1].metric("Jumlah PO", f"{dff['PO_NO'].nunique():,}")
    c[1].metric("Jumlah PO", fmt_num(dff['PO_KEY'].nunique()))
    c[2].metric("Supplier", fmt_num(dff['ID_SUPPLIER'].nunique()))
    c[3].metric("Item unik", fmt_num(dff['ITEM_KEY'].nunique()))
    c[4].metric("HHI supplier", fmt_num(hhi))
    c[5].metric("Potensi hemat (estimasi)", fmt_money(hemat, selected_curr),
                f"{hemat / spend_cmp * 100:.1f}% dari spend dibandingkan" if spend_cmp else None, delta_color="off")

    tabs = st.tabs(["Ringkasan", "Tren", "Kategori & Kapal", "ABC / Pareto", "Supplier",
                    "Harga & Penghematan", "PO & Tail Spend", "Kualitas Data",
                    "Validasi (Sebelum vs Sesudah)", "Baris Dikeluarkan", "Forecast", "Unduh"])   # [BARU] "Forecast"

    # =============================================================================
    # TAB 1 RINGKASAN
    # =============================================================================
    with tabs[0]:
        m = R["monthly"].copy()
        m["TAHUN"], m["BLN"] = m["BULAN"].dt.year.astype(str), m["BULAN"].dt.month
        fig = px.line(m, x="BLN", y="SPEND", color="TAHUN", markers=True, title="Spend bulanan per tahun")
        fig.update_xaxes(dtick=1, title="Bulan")
        show(fig)

        a, b = st.columns(2)
        with a:
            t = R["cat"].head(top_n).iloc[::-1]
            show(px.bar(t, x="SPEND", y="KATEGORI_BARU", orientation="h", title=f"Top {top_n} kategori baru ({selected_curr})"), 400)
        with b:
            t = R["sup"].head(top_n).iloc[::-1].copy()
            t["ID_SUPPLIER"] = "Supplier " + t["ID_SUPPLIER"].astype(str)
            show(px.bar(t, x="SPEND", y="ID_SUPPLIER", orientation="h", title=f"Top {top_n} supplier"), 400)

        st.subheader("Spend tahunan")
        st.dataframe(rounded(R["yearly"]))

    # =============================================================================
    # TAB 2 TREN
    # =============================================================================
    with tabs[1]:
        m = R["monthly"]
        fig = go.Figure()
        fig.add_bar(x=m["BULAN"], y=m["SPEND"], name="Spend")
        fig.add_scatter(x=m["BULAN"], y=m["MA3_SPEND"], name="Rata-rata 3 bulan", mode="lines")
        fig.update_layout(title="Spend bulanan & moving average")
        show(fig)

        bj = R["by_jenis"].copy()
        bj["TAHUN"] = bj["TAHUN"].astype(str)
        show(px.bar(bj, x="TAHUN", y="SPEND", color="JENIS_BP", barmode="stack", title="Spend per jenis BP"), 350)

        st.subheader("Perubahan spend per kategori (tahun terakhir vs sebelumnya)")
        st.dataframe(rounded(R["cat_year"]))

    # =============================================================================
    # TAB 3 KATEGORI & KAPAL
    # =============================================================================
    with tabs[2]:
        a, b = st.columns(2)
        with a:
            show(px.treemap(R["cat"].head(40), path=["KATEGORI_BARU"], values="SPEND", title=f"Komposisi kategori baru ({selected_curr}, top 40)"), 450)
        with b:
            t = R["ves"].head(top_n).iloc[::-1]
            show(px.bar(t, x="SPEND", y="VESSELCODE", orientation="h", title=f"Top {top_n} kapal / unit"), 450)
        st.subheader("Per akun barang")
        st.dataframe(rounded(R["acc"]))
        st.subheader("Kapal / unit per tahun")
        st.dataframe(rounded(R["ves_year"]))

    # =============================================================================
    # TAB 4 ABC
    # =============================================================================
    with tabs[3]:
        items = R["items"]
        a, b = st.columns(2)
        with a:
            x = np.arange(1, len(items) + 1) / len(items) * 100
            fig = go.Figure(go.Scatter(x=x, y=items["CUM_PCT"], mode="lines"))
            fig.add_hline(y=pa.ABC_A * 100, line_dash="dash", line_color="red")
            fig.add_hline(y=pa.ABC_B * 100, line_dash="dash", line_color="orange")
            fig.update_layout(title="Kurva Pareto item", xaxis_title="% item (urut spend)", yaxis_title="% kumulatif spend")
            show(fig, 380)
        with b:
            s = R["abc_sum"]
            fig = go.Figure()
            fig.add_bar(x=s["KELAS_ABC"], y=s["PCT_ITEM"], name="% item")
            fig.add_bar(x=s["KELAS_ABC"], y=s["PCT_SPEND"], name="% spend")
            fig.update_layout(barmode="group", title="Kelas ABC: % item vs % spend")
            show(fig, 380)
        st.dataframe(rounded(R["abc_sum"]))

        st.subheader("Daftar item")
        kelas = st.multiselect("Kelas ABC", ["A", "B", "C"], default=["A"])
        q = st.text_input("Cari nama item / kategori")
        t = items[items["KELAS_ABC"].isin(kelas)]
        if q:
            t = t[t["NAMA_ITEM"].astype(str).str.contains(q, case=False, na=False)
                        | t["KATEGORI_BARU"].astype(str).str.contains(q, case=False, na=False)]
        st.caption(f"{len(t):,} item")
        st.dataframe(rounded(t.head(5000)))

    # =============================================================================
    # TAB 5 SUPPLIER
    # =============================================================================
    with tabs[4]:
        st.dataframe(num_to_str(R["conc"]))
        sup = R["sup"]
        a, b = st.columns(2)
        with a:
            t = sup.head(50)
            fig = go.Figure()
            fig.add_bar(x=t["ID_SUPPLIER"].astype(str), y=t["PCT_SPEND"], name="% spend")
            fig.add_scatter(x=t["ID_SUPPLIER"].astype(str), y=t["CUM_PCT"], name="% kumulatif", yaxis="y2")
            fig.update_layout(title="Pareto 50 supplier teratas", yaxis2=dict(overlaying="y", side="right", range=[0, 100]),
                              xaxis=dict(type="category", showticklabels=False))
            show(fig, 400)
        with b:
            fig = px.scatter(sup, x="PO", y="SPEND", size="ITEM", color="KELAS", hover_name="ID_SUPPLIER",
                             log_x=True, log_y=True, title="Supplier: jumlah PO vs spend (ukuran = jumlah item)")
            show(fig, 400)

        st.subheader("Tabel supplier")
        st.dataframe(rounded(sup))
        st.subheader("Perubahan spend supplier antar tahun (baru / hilang / berlanjut)")
        if "STATUS" in R["sup_year"].columns:
            st.dataframe(rounded(R["sup_year"].head(2000)))
        st.subheader("Supplier tail (≤ 2 PO) – kandidat konsolidasi")
        st.dataframe(rounded(R["tail_sup"].head(2000)))

    # =============================================================================
    # TAB 6 HARGA
    # =============================================================================
    with tabs[5]:
        ip = R["item_price"]
        if ip.empty:
            st.info("Tidak ada item dengan transaksi cukup (minimal "
                    f"{pa.MIN_TX_PRICE}) untuk analisis harga pada filter ini.")
        else:
            comparable_tx = int(ip["N_TX"].sum())
            st.caption(
                f"Mata uang: {selected_curr}. Benchmark = persentil ke-{int(pa.BENCHMARK_Q*100)} "
                f"harga satuan per ID barang dan satuan; {len(ip):,} kelompok item/satuan, "
                f"{comparable_tx:,} transaksi. Legacy dan PERLU_REVIEW tidak masuk pembandingan harga. "
                "Baris outlier tidak dihitung sebagai penghematan; angka ini estimasi, bukan target pasti."
            )
            a, b = st.columns(2)
            with a:
                t = ip.head(top_n).iloc[::-1].copy()
                t["LABEL"] = t["NAMA_ITEM"].astype(str).str.slice(0, 40)
                show(px.bar(t, x="POTENSI_HEMAT", y="LABEL", orientation="h", title=f"Top {top_n} potensi penghematan"), 450)
            with b:
                sp = R["sup_price"].head(top_n * 2)
                if len(sp):
                    fig = px.scatter(sp, x="PRICE_INDEX_TERBOBOT", y="SPEND", size="POTENSI_HEMAT",
                                     hover_name="ID_SUPPLIER", log_y=True,
                                     title="Price index supplier (>1 = lebih mahal dari median)")
                    fig.add_vline(x=1, line_dash="dash")
                    show(fig, 450)

            st.subheader("Drill-down satu item")
            labels = (ip["NAMA_ITEM"].astype(str).str.slice(0, 70) + "  |  " + ip["GRP"].astype(str)).tolist()
            pick = st.selectbox("Pilih item (urut potensi hemat)", labels[:1000])
            grp = pick.split("  |  ")[-1]
            d = R["p"][R["p"]["GRP"] == grp].sort_values("TGL")
            if len(d):
                d = d.assign(ID_SUPPLIER=d["ID_SUPPLIER"].astype(str))
                fig = px.scatter(d, x="TGL", y="HARGASATUAN", color="ID_SUPPLIER", size="JML_DITERIMA",
                                 hover_data=["PO_NO", "JML_DITERIMA", "TOTAL"],
                                 title="Harga satuan per transaksi")
                fig.add_hline(y=float(d["BENCH_HARGA"].iloc[0]), line_dash="dash", line_color="green",
                              annotation_text="benchmark")
                fig.add_hline(y=float(d["MEDIAN_HARGA"].iloc[0]), line_dash="dot", annotation_text="median")
                show(fig, 420)
                st.dataframe(rounded(ip[ip["GRP"] == grp]))

            st.subheader("Harga per item")
            st.dataframe(rounded(ip.head(5000)))
            st.subheader("Outlier harga (cek kemungkinan salah input)")
            st.dataframe(rounded(R["outl"].head(3000)))
            st.subheader("Tren harga tahun pertama vs terakhir")
            if len(R["trend"]):
                st.dataframe(rounded(R["trend"].head(3000)))
            st.subheader("Item dengan ≥3 supplier (peluang konsolidasi)")
            st.dataframe(rounded(R["frag"].head(3000)))

    # =============================================================================
    # TAB 7 PO & TAIL
    # =============================================================================
    with tabs[6]:
        st.dataframe(rounded(R["po_sum"].astype({"NILAI": float})))
        po = R["po"]
        fig = px.histogram(po, x="NILAI", log_x=True, nbins=60,
                           title=f"Distribusi nilai PO ({selected_curr}, skala log)")
        po_limit = pa.SMALL_PO_LIMIT_BY_CURR.get(selected_curr)
        if po_limit is not None:
            fig.add_vline(x=po_limit, line_dash="dash", line_color="red", annotation_text="batas PO kecil")
        else:
            st.info(f"Ambang PO kecil belum ditetapkan untuk {selected_curr}; klasifikasi PO kecil tidak dihitung.")
        show(fig, 380)
        a, b = st.columns(2)
        with a:
            st.subheader("Tail spend (item kelas C)")
            st.dataframe(rounded(R["tail"]))
        with b:
            st.subheader("PO kecil per supplier")
            st.dataframe(rounded(R["po_small"].head(500)))
        st.subheader("Daftar PO")
        st.dataframe(rounded(po.head(5000)))

    # =============================================================================
    # TAB 8 KUALITAS DATA
    # =============================================================================
    with tabs[7]:
        st.caption(
            "Kategori memakai `KATEGORI_BARU` hasil klasifikasi. Harga hanya memakai status "
            "COCOK_KODE, COCOK_KODE_NORMAL, COCOK_PART_NUMBER, COCOK_NAMA_TINGGI, dan "
            "COCOK_REVIEW_MANUAL dengan ID barang terisi. PERLU_REVIEW tidak dipakai; "
            "BARANG_LEGACY tetap dapat terlihat pada ringkasan spend, tetapi tidak dipakai untuk perbandingan harga."
        )
        st.dataframe(num_to_str(R["dq"]))
        mt = R["match"]
        a, b = st.columns(2)
        with a:
            show(px.pie(mt, names="STATUS_MATCH", values="SPEND", title="Spend per status match"), 380)
        with b:
            show(px.pie(mt, names="STATUS_MATCH", values="BARIS", title="Baris per status match"), 380)
        st.dataframe(rounded(mt))
        st.subheader("TOTAL ≠ Qty × Harga")
        st.dataframe(rounded(R["bad_total"][["BP_NO", "PO_NO", "NAMABRG", "JML_DITERIMA", "HARGASATUAN", "TOTAL"]].head(2000)))
        st.subheader("Baris duplikat")
        st.dataframe(rounded(R["dups"][
            ["BP_NO", "PO_NO", "ID_SUPPLIER", "KODE_BARANG", "NAMABRG",
             "JML_DITERIMA", "HARGASATUAN", "TOTAL", "JUMLAH_BARIS_SERUPA"]
        ].head(2000)))

        for sh in ("PERLU_REVIEW", "BARANG_LEGACY"):
            if sh in EXTRA:
                with st.expander(f"Sheet {sh} dari file sumber ({len(EXTRA[sh]):,} baris)"):
                    st.dataframe(EXTRA[sh])

    # =============================================================================
    # TAB 9 VALIDASI: KPI SEBELUM VS SESUDAH
    # =============================================================================
    _vkey = (key[0],) + key[2:]          # validasi tidak bergantung pada mode data
    if st.session_state.get("_VAL_key") != _vkey:
        with st.spinner("Membandingkan KPI sebelum & sesudah validasi..."):
            st.session_state["_VAL"] = (pa.compare_validation(dff_all), pa.flag_summary(dff_all),
                                        pa.flagged_rows(dff_all))
            st.session_state["_VAL_key"] = _vkey
    VAL_CMP, VAL_SUM, VAL_ROWS = st.session_state["_VAL"]

    with tabs[8]:
        st.caption(
            "Perbandingan KPI pada filter aktif. *Sebelum* = semua baris dengan TOTAL asli; "
            "*Sesudah* = baris tervalidasi dengan TOTAL terkoreksi. Ambang: harga > "
            f"{pa.RASIO_EKSTREM_KATEGORI:,}x median kategori+satuan (min. {pa.MIN_BARIS_KATEGORI} baris), "
            f"mata uang asing > {pa.RASIO_CURR_CURIGA}x harga rupiah barang yang sama."
        )

        def _kpi(nama):
            r = VAL_CMP[VAL_CMP["KPI"] == nama]
            return (float(r["SEBELUM_VALIDASI"].iloc[0]), float(r["SESUDAH_VALIDASI"].iloc[0])) if len(r) else (np.nan, np.nan)

        c = st.columns(4)
        for col, nama, uang in [(c[0], "Total spend (IDR)", True), (c[1], "Jumlah baris", False),
                                (c[2], "Top 1 supplier share (%)", False), (c[3], "Spend bulan tertinggi (IDR)", True)]:
            b, a = _kpi(nama)
            nilai = fmt_money(a, "IDR") if uang else fmt_num(a, 2)
            delta = f"{(a / b - 1) * 100:+.1f}% vs sebelum" if b else None
            col.metric(nama + " (sesudah)", nilai, delta, delta_color="off")

        tampil = VAL_CMP.copy()
        for c_ in ["SEBELUM_VALIDASI", "SESUDAH_VALIDASI", "SELISIH", "PERUBAHAN_%"]:
            tampil[c_] = tampil[c_].astype(float).round(2)
        st.subheader("Tabel KPI sebelum vs sesudah validasi")
        st.dataframe(style_id(tampil))

        a, b = st.columns(2)
        with a:
            bar = VAL_CMP[VAL_CMP["KPI"].isin(["Total spend (IDR)", "Spend item teratas (IDR)",
                                               "Spend bulan tertinggi (IDR)"])]
            bar = bar.melt(id_vars="KPI", value_vars=["SEBELUM_VALIDASI", "SESUDAH_VALIDASI"],
                           var_name="VERSI", value_name="NILAI")
            show(px.bar(bar, x="KPI", y="NILAI", color="VERSI", barmode="group", log_y=True,
                        title="Nilai utama sebelum vs sesudah (skala log)"), 400)
        with b:
            show(px.bar(VAL_SUM, x="JENIS_FLAG", y="BARIS", title="Jumlah baris per jenis flag",
                        text="BARIS"), 400)
        st.subheader("Ringkasan per jenis flag")
        st.dataframe(rounded(VAL_SUM))

        # Spend bulanan sebelum vs sesudah
        bulan = pd.DataFrame({
            "SEBELUM_VALIDASI": dff_all.groupby("BULAN")["TOTAL_SEBELUM_VALIDASI"].sum(),
            "SESUDAH_VALIDASI": dff_all[dff_all["VALID_SPEND"]].groupby("BULAN")["TOTAL"].sum(),
        }).fillna(0).reset_index()
        fig = px.line(bulan, x="BULAN", y=["SEBELUM_VALIDASI", "SESUDAH_VALIDASI"], markers=True,
                      title="Spend bulanan: sebelum vs sesudah validasi")
        show(fig, 380)

    # =============================================================================
    # TAB 10 BARIS DIKELUARKAN
    # =============================================================================
    with tabs[9]:
        st.caption("Daftar baris yang dikoreksi atau dikeluarkan beserta alasannya, "
                   "diurutkan dari dampak nilai terbesar. Gunakan untuk konfirmasi ke PT XYZ.")
        if VAL_ROWS.empty:
            st.success("Tidak ada baris ber-flag pada filter ini.")
        else:
            status_opts = sorted(VAL_ROWS["STATUS_VALIDASI"].unique().tolist())
            pilih_status = st.multiselect("Status validasi", status_opts, default=["DIKELUARKAN"]
                                          if "DIKELUARKAN" in status_opts else status_opts)
            jenis = ["Duplikat", "Harga satuan", "mata uang asing", "TOTAL != Qty"]
            pilih_jenis = st.multiselect("Jenis alasan (kosong = semua)", jenis)
            cari = st.text_input("Cari nama barang / PO / BP")

            t = VAL_ROWS[VAL_ROWS["STATUS_VALIDASI"].isin(pilih_status)]
            if pilih_jenis:
                m_j = pd.Series(False, index=t.index)
                for j in pilih_jenis:
                    m_j |= t["ALASAN_FLAG"].astype(str).str.contains(j, case=False, regex=False)
                t = t[m_j]
            if cari:
                cols_cari = [c_ for c_ in ["NAMABRG", "NAMA_ITEM", "PO_NO", "BP_NO"] if c_ in t.columns]
                m_ = pd.Series(False, index=t.index)
                for c_ in cols_cari:
                    m_ |= t[c_].astype(str).str.contains(cari, case=False, na=False, regex=False)
                t = t[m_]
            st.caption(f"{len(t):,} baris | nilai sebelum validasi "
                       f"{fmt_money(t['TOTAL_SEBELUM_VALIDASI'].sum(), 'IDR')}")
            st.dataframe(rounded(t.head(5000)))

            buf_f = io.BytesIO()
            with pd.ExcelWriter(buf_f, engine="openpyxl", datetime_format="yyyy-mm-dd") as w:
                VAL_SUM.to_excel(w, sheet_name="Ringkasan_Flag", index=False)
                t.head(100000).to_excel(w, sheet_name="Baris_Dikeluarkan", index=False)
            st.download_button("⬇️ Unduh daftar untuk konfirmasi (Excel)", buf_f.getvalue(),
                               file_name="baris_dikeluarkan_untuk_konfirmasi.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    # =============================================================================
    # TAB 11 FORECAST [BARU] (data tervalidasi saja)
    # =============================================================================
    with tabs[10]:
        render_forecast(dff_all, key)

    # =============================================================================
    # TAB 12 UNDUH
    # =============================================================================
    with tabs[11]:   # [UBAH] Unduh bergeser dari tabs[10]
        st.write("Unduh hasil analisis sesuai filter yang sedang aktif.")
        if st.button("Siapkan file Excel"):
            review_n = int(dff["STATUS_MATCH"].eq("PERLU_REVIEW").sum())
            legacy_n = int(dff["STATUS_MATCH"].eq("BARANG_LEGACY").sum())
            metadata = pd.DataFrame({"FILTER": [
                "Versi data", "Mata uang", "Tanggal mulai", "Tanggal akhir", "Kategori baru",
                "Kapal/unit", "Jenis BP", "Akun barang", "Supplier", "Status match",
                "Jumlah baris", "Baris PERLU_REVIEW", "Baris BARANG_LEGACY", "Catatan",
            ], "NILAI": [
                mode_data, selected_curr, str(d0), str(d1), ", ".join(f_kat) if f_kat else "Semua",
                ", ".join(f_ves) if f_ves else "Semua", ", ".join(f_jns) if f_jns else "Semua",
                ", ".join(f_akun) if f_akun else "Semua", ", ".join(f_sup) if f_sup else "Semua",
                ", ".join(f_sts) if f_sts else "Semua", len(dff), review_n, legacy_n,
                "Nilai dipisahkan per mata uang; tidak ada konversi kurs. Status match tetap tersedia pada sheet transaksi.",
            ]})
            sheets = {
                "Metadata_Filter": metadata,
                "KPI": R["kpi"], "Spend_Tahunan": R["yearly"], "Spend_Bulanan": R["monthly"],
                "Kategori_Baru": R["cat"], "Kapal": R["ves"], "ABC_Item": R["items"], "Supplier": R["sup"],
                "Konsentrasi": R["conc"], "Harga_Per_Item": R["item_price"], "Outlier_Harga": R["outl"].head(10000),
                "PriceIndex_Supplier": R["sup_price"], "Tren_Harga": R["trend"],
                "Item_Multi_Supplier": R["frag"].head(5000), "PO": R["po"].head(50000),
                "Data_Quality": R["dq"],
                "Validasi_KPI": VAL_CMP, "Validasi_Ringkasan": VAL_SUM,
                "Baris_Dikeluarkan": VAL_ROWS.head(100000),
            }
            buf = io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl", datetime_format="yyyy-mm-dd") as w:
                for n, t in sheets.items():
                    t.to_excel(w, sheet_name=n[:31], index=False)
            st.session_state["xlsx"] = buf.getvalue()
        if "xlsx" in st.session_state:
            st.download_button("⬇️ Unduh Excel hasil analisis", st.session_state["xlsx"],
                               file_name="procurement_analysis_filtered.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        csv_export = dff.drop(columns=["BULAN", "_ANALYSIS_ROW"], errors="ignore").copy()
        csv_export["FILTER_MATA_UANG"] = selected_curr
        csv_export["FILTER_TANGGAL_MULAI"] = str(d0)
        csv_export["FILTER_TANGGAL_AKHIR"] = str(d1)
        csv_export["FILTER_BARIS_PERLU_REVIEW"] = int(dff["STATUS_MATCH"].eq("PERLU_REVIEW").sum())
        csv_export["FILTER_BARIS_BARANG_LEGACY"] = int(dff["STATUS_MATCH"].eq("BARANG_LEGACY").sum())
        st.download_button(
            "⬇️ Unduh data transaksi terfilter (CSV)",
            csv_export.to_csv(index=False).encode("utf-8-sig"),
            file_name=f"pembelian_{selected_curr}_{d0:%Y%m%d}_{d1:%Y%m%d}.csv",
            mime="text/csv",
        )

