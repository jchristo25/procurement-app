# -*- coding: utf-8 -*-
"""[BARU] Forecast spend bulanan untuk Procurement Analysis (khusus DATA TERVALIDASI).

Pilihan metode (alasan: deret hanya ~24 bulan -> model sederhana yang stabil, dipilih lewat backtest):
    naive         bulan depan = bulan terakhir
    rata2_3bln    rata-rata 3 bulan terakhir
    ses           simple exponential smoothing (tanpa tren)
    holt_teredam  ETS dengan tren teredam (damped) -> tren tidak "meledak" saat diproyeksikan
    regresi_tren  garis tren linear
    holt_winters  (otomatis hanya bila >= 36 bulan) ETS tren teredam + musiman 12 bulan
Model dengan MAE terkecil pada data uji (holdout bulan-bulan terakhir) dipakai untuk prakiraan.
Jika model rumit tidak mengalahkan baseline, otomatis baseline yang menang.

Pemakaian:
    import forecast as fc
    hasil = fc.forecast_spend(df_tervalidasi, level="KATEGORI_BARU", top_n=10, horizon=6)
    hasil["prakiraan"], hasil["backtest"], hasil["riwayat"], hasil["info"]
"""
import warnings

import numpy as np
import pandas as pd

MIN_BULAN = 12          # kurang dari ini: hanya baseline, tanpa pemilihan model
H_DEFAULT = 6
Z80, Z95 = 1.2816, 1.96
URUTAN_MODEL = ["naive", "rata2_3bln", "ses", "regresi_tren", "holt_teredam", "holt_winters"]


# ----------------------------------------------------------------------------- data -> deret bulanan
def deret_bulanan(df, kolom_nilai="TOTAL", kolom_tgl="TGL", buang_bulan_parsial=True):
    """Spend per bulan (index = awal bulan). Bulan tanpa transaksi diisi 0.
    Bulan terakhir dibuang bila datanya belum penuh (tanggal data terakhir < 75% panjang bulan, mis. sebelum tgl 23)."""
    d = df[[kolom_tgl, kolom_nilai]].dropna(subset=[kolom_tgl])
    if d.empty:
        return pd.Series(dtype=float), False
    bulan = d[kolom_tgl].dt.to_period("M").dt.to_timestamp()
    y = d[kolom_nilai].astype(float).groupby(bulan).sum()
    y = y.reindex(pd.date_range(y.index.min(), y.index.max(), freq="MS"), fill_value=0.0)
    parsial = False
    if buang_bulan_parsial and len(y) > 1:
        tmax = d[kolom_tgl].max()
        if tmax.day < 0.75 * tmax.days_in_month:
            y, parsial = y.iloc[:-1], True
    return y, parsial


# ----------------------------------------------------------------------------- model (titik)
def _pred_titik(model, train, h):
    n = len(train)
    if model == "naive":
        return np.repeat(train[-1], h)
    if model == "rata2_3bln":
        return np.repeat(train[-3:].mean(), h)
    if model == "regresi_tren":
        b, a = np.polyfit(np.arange(n), train, 1)
        return a + b * np.arange(n, n + h)
    from statsmodels.tsa.exponential_smoothing.ets import ETSModel
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        if model == "ses":
            r = ETSModel(train, error="add", trend=None).fit(disp=False)
        elif model == "holt_teredam":
            r = ETSModel(train, error="add", trend="add", damped_trend=True).fit(disp=False)
        elif model == "holt_winters":
            r = ETSModel(train, error="add", trend="add", damped_trend=True,
                         seasonal="add", seasonal_periods=12).fit(disp=False)
        else:
            raise ValueError(model)
        return np.asarray(r.forecast(h), dtype=float)


def _smape(a, f):
    a, f = np.asarray(a, float), np.asarray(f, float)
    d = (np.abs(a) + np.abs(f)) / 2
    ok = d > 0
    return float(np.mean(np.abs(a - f)[ok] / d[ok]) * 100) if ok.any() else np.nan


def _sigma_satu_langkah(model, y, n_asal=12):
    """RMSE galat prakiraan 1 langkah (rolling origin) -> dasar interval prediksi."""
    n = len(y)
    mulai = max(6, n - n_asal)
    err = []
    for t in range(mulai, n):
        try:
            err.append(y[t] - _pred_titik(model, y[:t], 1)[0])
        except Exception:  # noqa: BLE001
            pass
    return float(np.sqrt(np.mean(np.square(err)))) if len(err) >= 3 else float(np.std(np.diff(y)) or 1.0)


# ----------------------------------------------------------------------------- satu deret
def forecast_seri(y, horizon=H_DEFAULT, holdout=None, non_negatif=True):
    """y: Series bulanan. Return dict: backtest (DataFrame), model, prakiraan (DataFrame), catatan (list)."""
    catatan, v = [], np.asarray(y.values, float)
    n = len(v)
    kandidat = ["naive", "rata2_3bln"] if n < MIN_BULAN else [m for m in URUTAN_MODEL if m != "holt_winters"]
    if n >= 36:
        kandidat.append("holt_winters")
    if n < MIN_BULAN:
        catatan.append(f"Hanya {n} bulan (< {MIN_BULAN}): hanya baseline, hasil sangat tidak pasti.")
    if n < 4:
        return {"backtest": pd.DataFrame(), "model": None, "prakiraan": pd.DataFrame(), "catatan": catatan + ["Data terlalu pendek."]}
    h_uji = holdout or (6 if n >= 18 else max(2, n // 4))
    train, uji = v[:-h_uji], v[-h_uji:]

    baris = []
    for m in kandidat:
        try:
            f = _pred_titik(m, train, h_uji)
            baris.append({"MODEL": m, "MAE": float(np.mean(np.abs(uji - f))), "sMAPE_%": _smape(uji, f)})
        except Exception as e:  # noqa: BLE001
            catatan.append(f"{m} gagal dihitung: {type(e).__name__}")
    bt = pd.DataFrame(baris)
    if bt.empty:
        return {"backtest": bt, "model": None, "prakiraan": pd.DataFrame(), "catatan": catatan}
    mae_naif = bt.loc[bt["MODEL"] == "naive", "MAE"].iloc[0] if (bt["MODEL"] == "naive").any() else np.nan
    bt["RASIO_MAE_VS_NAIVE"] = bt["MAE"] / mae_naif if mae_naif else np.nan
    bt["URUT"] = bt["MODEL"].map({m: i for i, m in enumerate(URUTAN_MODEL)})
    bt = bt.sort_values(["MAE", "URUT"]).drop(columns="URUT").reset_index(drop=True)   # seri -> model lebih sederhana
    terbaik = bt.loc[0, "MODEL"]
    bt["DIPILIH"] = bt["MODEL"] == terbaik
    bt["N_BULAN"], bt["H_UJI"] = n, h_uji

    # prakiraan final: fit pada SELURUH data
    titik = _pred_titik(terbaik, v, horizon)
    sigma = _sigma_satu_langkah(terbaik, v)
    k = np.arange(1, horizon + 1)
    lebar = sigma * np.sqrt(k)
    idx = pd.date_range(y.index[-1] + pd.offsets.MonthBegin(1), periods=horizon, freq="MS")
    pk = pd.DataFrame({"BULAN": idx, "PRAKIRAAN": titik,
                       "LO80": titik - Z80 * lebar, "HI80": titik + Z80 * lebar,
                       "LO95": titik - Z95 * lebar, "HI95": titik + Z95 * lebar})
    if non_negatif:
        pk[["PRAKIRAAN", "LO80", "LO95", "HI80", "HI95"]] = pk[["PRAKIRAAN", "LO80", "LO95", "HI80", "HI95"]].clip(lower=0)
    pk["MODEL"] = terbaik
    if terbaik in ("naive", "rata2_3bln"):
        catatan.append("Baseline menang: model yang lebih rumit tidak lebih akurat pada data uji.")
    if (v == 0).mean() > 0.3:
        catatan.append("Lebih dari 30% bulan bernilai 0 (deret sporadis): prakiraan kurang andal.")
    return {"backtest": bt, "model": terbaik, "prakiraan": pk, "catatan": catatan}


# ----------------------------------------------------------------------------- semua level
def forecast_spend(df, level="total", top_n=10, horizon=H_DEFAULT, kolom_nilai="TOTAL",
                   hanya_tervalidasi=True, buang_bulan_parsial=True):
    """df: DataFrame hasil procurement_analysis.clean(). level: 'total' atau nama kolom
    (mis. 'KATEGORI_BARU', 'VESSELCODE'). Hanya baris VALID_SPEND yang dipakai (TOTAL sudah terkoreksi)."""
    d = df
    if hanya_tervalidasi:
        if "VALID_SPEND" not in d.columns:
            raise ValueError("Kolom VALID_SPEND tidak ada; jalankan procurement_analysis.clean() dulu.")
        d = d[d["VALID_SPEND"]]
    if d.empty:
        raise ValueError("Tidak ada data tervalidasi untuk diproses.")

    if level == "total":
        grup = {"TOTAL": d}
    else:
        top = d.groupby(level)[kolom_nilai].sum().sort_values(ascending=False).head(top_n).index
        grup = {str(k): d[d[level] == k] for k in top}
        lain = d[~d[level].isin(top)]
        if len(lain):
            grup["LAINNYA"] = lain

    riwayat, prakiraan, backtest, info = [], [], [], []
    for nama, g in grup.items():
        y, parsial = deret_bulanan(g, kolom_nilai, buang_bulan_parsial=buang_bulan_parsial)
        if y.empty:
            continue
        r = forecast_seri(y, horizon)
        riwayat.append(pd.DataFrame({"LEVEL": nama, "BULAN": y.index, "SPEND": y.values}))
        if len(r["prakiraan"]):
            prakiraan.append(r["prakiraan"].assign(LEVEL=nama))
            backtest.append(r["backtest"].assign(LEVEL=nama))
        info.append({"LEVEL": nama, "N_BULAN": len(y), "MODEL_DIPILIH": r["model"],
                     "BULAN_TERAKHIR_DIBUANG_PARSIAL": parsial, "CATATAN": " | ".join(r["catatan"])})
    cat = lambda L: pd.concat(L, ignore_index=True) if L else pd.DataFrame()
    return {"riwayat": cat(riwayat), "prakiraan": cat(prakiraan), "backtest": cat(backtest),
            "info": pd.DataFrame(info),
            "meta": {"level": level, "horizon": horizon, "sumber": "VALID_SPEND (data tervalidasi, TOTAL terkoreksi)"}}


def ke_excel_bytes(hasil):
    import io
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl", datetime_format="yyyy-mm") as w:
        pd.DataFrame([hasil["meta"]]).to_excel(w, sheet_name="Metadata", index=False)
        for nama, kunci in (("Prakiraan", "prakiraan"), ("Riwayat", "riwayat"),
                            ("Backtest", "backtest"), ("Info", "info")):
            hasil[kunci].to_excel(w, sheet_name=nama, index=False)
    return buf.getvalue()
