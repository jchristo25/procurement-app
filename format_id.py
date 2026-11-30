# -*- coding: utf-8 -*-
"""Format angka gaya Indonesia: titik sebagai pemisah ribuan, koma sebagai desimal (5.000.000,02)."""
import re

import numpy as np
import pandas as pd

# Kolom yang berisi kode/ID/tahun: jangan diberi pemisah ribuan.
_KOLOM_KODE = re.compile(r"(^ID|_ID$|_NO$|^NO_|KODE|TAHUN|YEAR|^BLN$|BULAN|_KEY$|^KEY$|^GRP$)", re.I)


def fmt_num(x, dec=0):
    """5000000.02 -> '5.000.000,02'. None/NaN -> '-'."""
    if x is None:
        return "-"
    try:
        if np.isnan(x):
            return "-"
    except TypeError:
        return str(x)
    s = f"{x:,.{dec}f}"
    return s.replace(",", "\0").replace(".", ",").replace("\0", ".")


def style_id(df, dec=2):
    """Styler: kolom angka ditampilkan format Indonesia, nilai asli tetap numerik (sorting tetap benar)."""
    if not isinstance(df, pd.DataFrame) or df.empty or not df.columns.is_unique:
        return df
    fmt = {}
    for c in df.columns:
        if _KOLOM_KODE.search(str(c)):
            continue
        dt = df[c].dtype
        if pd.api.types.is_bool_dtype(dt):
            continue
        if pd.api.types.is_integer_dtype(dt):
            fmt[c] = lambda v: fmt_num(v, 0)
        elif pd.api.types.is_float_dtype(dt):
            fmt[c] = lambda v: fmt_num(v, dec)
    if not fmt:
        return df
    return df.style.format(fmt, na_rep="-")


def num_to_str(df, dec=2):
    """Untuk tabel bertipe campur (METRIK/NILAI): ubah semua nilai angka menjadi teks format Indonesia."""
    def f(v):
        if isinstance(v, (bool, np.bool_)) or not isinstance(v, (int, float, np.integer, np.floating)):
            return str(v)
        return fmt_num(v, 0 if float(v).is_integer() else dec)
    return df.apply(lambda col: col.map(f))
