# -*- coding: utf-8 -*-
"""
سكريبت التحديث التلقائي لمنظومة حالة البحر – الساحل الشمالي المصري
يقوم بسحب التوقعات من 4 مصادر بشكل مستقل مع حماية البيانات القديمة:
  1. COFS (GFS)  -> data.json و COFS_Latest.xlsx
  2. COFS (GEFS) -> data_gefs.json و GEFS_Latest.xlsx (P75 من 30 سيناريو)
  3. WAM         -> data_wam.json و WAM_Latest.xlsx
  4. ECMWF       -> data_ecmwf.json و ECMWF_Latest.xlsx
+ سجل دائم للأمواج الفعلية > 1.5 م -> High_Waves_Log.xlsx (بدون GEFS)
"""

import os
import re
import json
import math
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from zoneinfo import ZoneInfo

import requests
from requests.auth import HTTPBasicAuth
import urllib3
import numpy as np
import pandas as pd
from bs4 import BeautifulSoup

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# =============================================================================
# 1. الإعدادات العامة وقائمة المحطات الـ 11 (من الغرب إلى الشرق)
# =============================================================================
CAIRO = "Africa/Cairo"
DAILY_AGG = "mean"
# المئين المعبّر لنموذج GEFS (0.75 = P75 إنذار تشغيلي | 0.90 = P90 تحفظي عالٍ)
GEFS_QUANTILE = 0.75

STATIONS_META = [
    ("Marsa Matruh",    "Marsa Matruh",    "مرسى مطروح",       31.3853, 27.2157),
    ("Alexandria port", "Alexandria Port", "ميناء الإسكندرية", 31.1848, 29.8129),
    ("Ras Al Tin",      "Ras Al Tin",      "رأس التين",        31.2345, 29.9051),
    ("Alexandria",      "Alexandria",      "الإسكندرية",       31.2093, 29.8530),
    ("Edko",            "Edko",            "إدكو",             31.3383, 30.1808),
    ("Rosetta",         "Rosetta",         "رشيد",             31.4844, 30.3653),
    ("Burullus",        "Burullus",        "البرلس",           31.5971, 30.9651),
    ("Damietta",        "Damietta",        "دمياط",            31.5100, 31.7524),
    ("Port Said",       "Port Said",       "بورسعيد",          31.3150, 32.3408),
    ("Lake Bardawil",   "Lake Bardawil",   "بحيرة البردويل",   31.2217, 32.8776),
    ("El-Arish",        "El-Arish",        "العريش",           31.1845, 33.8273),
]

DEFAULT_COORDS = {st_key: (lat, lon) for st_key, _, _, lat, lon in STATIONS_META}

AR_DAYS = {
    0: "الاثنين", 1: "الثلاثاء", 2: "الأربعاء", 3: "الخميس",
    4: "الجمعة", 5: "السبت", 6: "الأحد"
}
FONT_NAME = "Arial"
thin = Side(border_style="thin", color="000000")
med = Side(border_style="medium", color="000000")
b_box = Border(left=thin, right=thin, top=thin, bottom=thin)
b_tbl_hdr = Border(left=thin, right=thin, top=med, bottom=med)


# =============================================================================
# 2. دوال مساعدة (تنظيف الأرقام، حماية البيانات، الكتابة الذرية)
# =============================================================================
def clean_num(val, decimals=2):
    """تحويل آمن للأرقام يمنع تسرب NaN أو Inf إلى ملفات JSON أو Excel."""
    if val is None or pd.isna(val):
        return None
    f = float(val)
    if not math.isfinite(f):
        return None
    return round(f) if decimals == 0 else round(f, decimals)


def nz(val, fallback="N/A"):
    """بديل آمن لـ (val or 'N/A') يحافظ على القيمة الصفرية 0° ولا يحولها إلى N/A."""
    if val is None or pd.isna(val):
        return fallback
    return val


def atomic_write_json(path, payload):
    """كتابة ذرية لملف JSON مع منع NaN لضمان عدم تلف الملف عند أي انقطاع."""
    tmp_path = f"{path}.tmp"
    with open(tmp_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2, allow_nan=False)
    os.replace(tmp_path, path)


def keep_active_segment(df, max_gap_hours=2):
    """
    الاحتفاظ بالقطعة الزمنية المتصلة التي تحتوي الوقت الحالي (أو أقرب قطعة مستقبلية)
    بدلاً من أخذ ما بعد آخر فجوة فقط، لمنع قص التوقع عند وجود فجوة قرب نهايته.
    """
    if df is None or df.empty:
        return df

    gaps = df.index.to_series().diff() > pd.Timedelta(hours=max_gap_hours)
    if not gaps.any():
        return df

    split_points = [0] + list(np.where(gaps.values)[0]) + [len(df)]
    segments = [df.iloc[split_points[i]:split_points[i + 1]] for i in range(len(split_points) - 1)]
    segments = [seg for seg in segments if not seg.empty]
    if not segments:
        return df

    now_ts = pd.Timestamp.now(tz=CAIRO)

    for seg in segments:
        if seg.index.min() <= now_ts <= seg.index.max():
            return seg

    upcoming = [seg for seg in segments if seg.index.max() >= now_ts]
    if upcoming:
        return upcoming[0]

    return segments[-1]


def is_valid_forecast(hs_df, min_stations=8, min_future_pts=4):
    """التأكد من اكتمال التوقع الجديد ووجود ساعات مستقبلية قبل استبدال القديم."""
    if hs_df is None or hs_df.empty:
        return False, "الجدول فارغ"
    if len(hs_df.columns) < min_stations:
        return False, f"عدد المحطات ناقص ({len(hs_df.columns)})"

    now_ts = pd.Timestamp.now(tz=CAIRO)
    fut_df = hs_df.loc[hs_df.index >= now_ts]
    if fut_df.empty:
        return False, "لا توجد ساعات مستقبلية (توقع قديم)"

    valid_stations = sum(
        1 for col in fut_df.columns if fut_df[col].dropna().shape[0] >= min_future_pts
    )
    if valid_stations < min_stations:
        return False, f"توقع غير مكتمل (محطات صالحة: {valid_stations})"
    return True, "OK"


def circ_mean(s):
    s = s.dropna()
    if s.empty:
        return None
    rad = np.deg2rad(s.values)
    val = (np.rad2deg(np.arctan2(np.sin(rad).mean(), np.cos(rad).mean())) + 360) % 360
    return clean_num(val, decimals=0)


def day_val(df, st_key, d, mode=DAILY_AGG, decimals=2):
    if df is None or st_key not in df.columns:
        return None
    s = df[st_key][df.index.date == d].dropna()
    if s.empty:
        return None
    return clean_num(s.mean() if mode == "mean" else s.max(), decimals=decimals)


def day_dir(df, st_key, d):
    if df is None or st_key not in df.columns:
        return None
    return circ_mean(df[st_key][df.index.date == d])


def get_risk(hs_val):
    if hs_val is None or pd.isna(hs_val):
        return "N/A"
    if hs_val < 1.0:
        return "LOW RISK"
    if hs_val <= 2.5:
        return "MODERATE RISK"
    return "HIGH RISK"


def risk_style(hs_val):
    if not isinstance(hs_val, (int, float)) or pd.isna(hs_val):
        return ("FFFFFF", "000000")
    if hs_val < 1.0:
        return ("00B050", "FFFFFF")
    if hs_val <= 2.5:
        return ("FFC000", "000000")
    return ("FF0000", "FFFFFF")


def make_station_chart(hs_df, ws_df, now_ts, st_key, st_label, model_label, out_path, line_color="#0284C7"):
    s = hs_df[st_key].dropna()
    fig, ax = plt.subplots(figsize=(10.5, 3.6), dpi=140, facecolor="white")
    ax.set_facecolor("#F8FAFC")

    l1, = ax.plot(s.index, s.values, color=line_color, linewidth=2.2, label="Hs (m)", zorder=4)
    ax.set_ylabel("Wave height Hs (m)", fontsize=9.5, fontweight="bold", color="#111827")

    s_fut = s.loc[now_ts:] if len(s.loc[now_ts:]) > 0 else s
    peak_val, peak_t = float(s_fut.max()), s_fut.idxmax()
    y_top = max(2.8, math.ceil(peak_val + 0.6))
    ax.set_ylim(0, y_top)

    ax.axhspan(0, 1.0, color="#DCFCE7", alpha=0.45, zorder=0)
    ax.axhspan(1.0, 2.5, color="#FEF9C3", alpha=0.45, zorder=0)
    if y_top > 2.5:
        ax.axhspan(2.5, y_top, color="#FEE2E2", alpha=0.45, zorder=0)

    ax.axvline(now_ts, color="#374151", linestyle="--", linewidth=1.2, zorder=3)
    ax.axvline(peak_t, color="#1F2937", linestyle="-.", linewidth=1.0, zorder=3)
    ax.plot(peak_t, peak_val, marker="o", markersize=5.5, color=line_color, zorder=5)
    ax.annotate(
        f"Peak: {peak_val:.2f} m",
        xy=(peak_t, peak_val),
        xytext=(10, -4),
        textcoords="offset points",
        fontsize=9.0,
        fontweight="bold",
        color=line_color,
        bbox=dict(boxstyle="round,pad=0.25", fc="white", ec="#CBD5E1", alpha=0.95),
        zorder=6,
    )

    lines_for_legend = [l1]
    if ws_df is not None and st_key in ws_df.columns:
        sw = ws_df[st_key].reindex(s.index, method="nearest", tolerance=pd.Timedelta("30min")).dropna()
        if not sw.empty:
            ax2 = ax.twinx()
            l2, = ax2.plot(
                sw.index, sw.values, color="#4B5563", linestyle="--",
                linewidth=1.6, label="Wind speed (m/s)", zorder=3
            )
            ax2.set_ylabel("Wind speed (m/s)", fontsize=9.5, fontweight="bold", color="#4B5563")
            ax2.set_ylim(0, max(18.0, math.ceil((float(sw.max()) + 2.0) / 2.5) * 2.5))
            ax2.tick_params(axis="y", labelsize=9, colors="#4B5563")
            ax2.spines["top"].set_visible(False)
            lines_for_legend.append(l2)

    ax.legend(
        lines_for_legend, [ln.get_label() for ln in lines_for_legend],
        loc="upper left", fontsize=8.8, frameon=True, facecolor="white"
    )
    ax.set_title(
        f"{st_label} — Wave Height & Wind Speed Forecast ({model_label})",
        loc="left", fontsize=10.2, fontweight="bold", color="#111827", pad=6
    )
    ax.grid(True, linestyle=":", color="#94A3B8", alpha=0.5, linewidth=0.8)
    ax.xaxis.set_major_locator(mdates.HourLocator(byhour=[0, 12], tz=ZoneInfo(CAIRO)))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%d/%m %H:%M", tz=ZoneInfo(CAIRO)))
    plt.setp(ax.get_xticklabels(), rotation=90, ha="center", fontsize=8.0)
    ax.spines["top"].set_visible(False)
    plt.tight_layout(pad=0.5)
    fig.savefig(out_path, dpi=140, facecolor="white")
    plt.close(fig)


# =============================================================================
# 3. سجل الأمواج الفعلية الأعلى من 1.5 م (للنماذج الحتمية فقط – بدون GEFS)
# =============================================================================
def update_high_waves_log(
    hs_df, wp_df, wdir_df, ws_df, winddir_df,
    model_name, threshold=1.5, log_path="High_Waves_Log.xlsx"
):
    """تسجيل الأمواج الفعلية (التي حان وقتها) الأعلى من 1.5 م في ملف إكسل دائم بدون تكرار."""
    if "gefs" in str(model_name).lower():
        return

    columns = [
        "التاريخ والوقت (EET)",
        "المحطة",
        "النموذج",
        "ارتفاع الموج Hs (م)",
        "فترة الموج (ث)",
        "سرعة الرياح (م/ث)",
        "اتجاه الموج (°)",
        "اتجاه الرياح (°)",
    ]

    ar_map = {st_key: st_ar for st_key, _, st_ar, _, _ in STATIONS_META}
    now_ts = pd.Timestamp.now(tz=CAIRO)
    new_rows = []

    if hs_df is not None and not hs_df.empty:
        for st_key in hs_df.columns:
            s_hs = hs_df[st_key].dropna()
            s_hs = s_hs[s_hs.index <= now_ts]
            high_s = s_hs[s_hs > threshold]
            if high_s.empty:
                continue

            for t, hs_val in high_s.items():
                def get_v(df, dec=2):
                    if df is None or st_key not in df.columns or t not in df.index:
                        return None
                    return clean_num(df.at[t, st_key], decimals=dec)

                new_rows.append({
                    "التاريخ والوقت (EET)": t.strftime("%Y-%m-%d %H:%M"),
                    "المحطة": ar_map.get(st_key, st_key),
                    "النموذج": model_name,
                    "ارتفاع الموج Hs (م)": clean_num(hs_val, 2),
                    "فترة الموج (ث)": get_v(wp_df, 1),
                    "سرعة الرياح (م/ث)": get_v(ws_df, 2),
                    "اتجاه الموج (°)": get_v(wdir_df, 0),
                    "اتجاه الرياح (°)": get_v(winddir_df, 0),
                })

    if not new_rows:
        if os.path.exists(log_path):
            # إزالة أي صفوف GEFS قديمة إن وُجدت مسبقاً
            try:
                df_check = pd.read_excel(log_path, engine="openpyxl")
                if "النموذج" in df_check.columns and df_check["النموذج"].astype(str).str.contains("GEFS", case=False, na=False).any():
                    df_all = df_check[~df_check["النموذج"].astype(str).str.contains("GEFS", case=False, na=False)].copy()
                else:
                    return
            except Exception:
                return
        else:
            df_all = pd.DataFrame(columns=columns)
    else:
        df_new = pd.DataFrame(new_rows, columns=columns)
        if os.path.exists(log_path):
            try:
                df_old = pd.read_excel(log_path, engine="openpyxl")
                df_all = pd.concat([df_old, df_new], ignore_index=True)
            except Exception:
                df_all = df_new
        else:
            df_all = df_new

        if "النموذج" in df_all.columns:
            df_all = df_all[~df_all["النموذج"].astype(str).str.contains("GEFS", case=False, na=False)]

        df_all.drop_duplicates(
            subset=["التاريخ والوقت (EET)", "المحطة", "النموذج"],
            keep="last",
            inplace=True,
        )
        df_all.sort_values(
            by=["التاريخ والوقت (EET)", "المحطة"],
            ascending=[False, True],
            inplace=True,
        )

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "High_Waves_Log"
    ws.sheet_view.rightToLeft = True

    ws.append(columns)
    for col_idx in range(1, len(columns) + 1):
        c = ws.cell(row=1, column=col_idx)
        c.font = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1E3A5F")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = b_tbl_hdr
    ws.row_dimensions[1].height = 24

    for r_idx, row in enumerate(df_all.itertuples(index=False), start=2):
        ws.append([None if pd.isna(x) else x for x in row])
        hs_v = row[3]
        bg_r, fg_r = risk_style(hs_v)
        for c_idx in range(1, len(columns) + 1):
            c = ws.cell(row=r_idx, column=c_idx)
            c.font = Font(name=FONT_NAME, size=10.5, bold=(c_idx == 4))
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = b_box
            if c_idx == 4:
                c.fill = PatternFill("solid", fgColor=bg_r)
                c.font = Font(name=FONT_NAME, size=10.5, bold=True, color=fg_r)

    widths = [22, 18, 18, 20, 16, 18, 16, 16]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    wb.save(log_path)
    print(f"✅ Updated {log_path} (Total records: {len(df_all)})")


# =============================================================================
# 4. تصدير ملفات JSON و Excel لكل نموذج
# =============================================================================
def build_outputs(
    hs_df, wp_df, wdir_df, ws_df, winddir_df,
    coords_map, json_path, excel_path, model_name, data_source_label,
    log_high_waves=True, chart_color="#0284C7", header_hex="1E3A5F"
):
    """فحص صلاحية التوقع ثم تصدير JSON (ذرياً) و Excel (بقيم خطورة نصية ثابتة)."""
    ok, reason = is_valid_forecast(hs_df)
    if not ok:
        print(f"⚠️ تم تجاهل تحديث {model_name} ({reason}) — الإبقاء على آخر توقع صحيح.")
        return False

    now_ts = pd.Timestamp.now(tz=CAIRO).floor("h")
    if now_ts < hs_df.index.min() or now_ts > hs_df.index.max():
        now_ts = hs_df.index.max() if now_ts > hs_df.index.max() else hs_df.index.min()
    now_ts = hs_df.index[hs_df.index.get_indexer([now_ts], method="nearest")[0]]
    report_date_only = now_ts.date()
    report_date = pd.Timestamp(report_date_only).to_pydatetime()

    daily_dates = sorted({d for d in hs_df.index.date if d >= report_date_only})
    stations_json = []

    for st_key, st_en, st_ar, def_lat, def_lon in STATIONS_META:
        if st_key not in hs_df.columns:
            continue
        lat, lon = coords_map.get(st_key, (def_lat, def_lon))
        hs_today = day_val(hs_df, st_key, report_date_only)
        if hs_today is None:
            hs_today = clean_num(hs_df[st_key].loc[now_ts], 2)

        s_hs = hs_df[st_key].dropna()
        s_ws = (
            ws_df[st_key].reindex(s_hs.index, method="nearest", tolerance=pd.Timedelta("30min"))
            if (ws_df is not None and st_key in ws_df.columns)
            else pd.Series(dtype=float)
        )

        hourly = []
        for t, h_val in s_hs.items():
            h_clean = clean_num(h_val, 2)
            if h_clean is None:
                continue
            w_val = s_ws.get(t, np.nan)
            hourly.append({
                "time": t.strftime("%Y-%m-%d %H:%M"),
                "hs": h_clean,
                "ws": clean_num(w_val, 2),
            })

        daily = []
        for d in daily_dates:
            hs_d = day_val(hs_df, st_key, d)
            hs_max = day_val(hs_df, st_key, d, mode="max")
            daily.append({
                "date": d.strftime("%Y-%m-%d"),
                "hs_mean": hs_d,
                "hs_max": hs_max,
                "wp": day_val(wp_df, st_key, d, "mean", 1),
                "ws": day_val(ws_df, st_key, d),
                "risk": get_risk(hs_d),
            })

        stations_json.append({
            "id": st_key,
            "name_en": st_en,
            "name_ar": st_ar,
            "lat": clean_num(lat, 4),
            "lon": clean_num(lon, 4),
            "today": {
                "hs": hs_today,
                "wp": day_val(wp_df, st_key, report_date_only, "mean", 1),
                "ws": day_val(ws_df, st_key, report_date_only),
                "wdir": day_dir(wdir_df, st_key, report_date_only),
                "winddir": day_dir(winddir_df, st_key, report_date_only),
                "risk": get_risk(hs_today),
            },
            "hourly": hourly,
            "daily": daily,
        })

    payload = {
        "updated_at": pd.Timestamp.now(tz=CAIRO).strftime("%Y-%m-%d %H:%M EET"),
        "report_date": report_date_only.strftime("%Y-%m-%d"),
        "model": model_name,
        "excel_file": excel_path,
        "stations": stations_json,
    }

    atomic_write_json(json_path, payload)
    print(f"✅ Saved {json_path} ({len(stations_json)} stations)")

    # --- تصدير ملف الإكسل ---
    wb = openpyxl.Workbook()
    default_ws = wb.active
    tmp_imgs = []

    for st_key, st_label, _, _, _ in STATIONS_META:
        if st_key not in hs_df.columns:
            continue
        ws = wb.create_sheet(title=st_label[:31])
        for col_l, w in {"A": 4, "B": 23, "C": 25, "D": 19, "E": 22, "F": 24, "G": 22}.items():
            ws.column_dimensions[col_l].width = w
        for r_i, h_v in {1: 21, 2: 21, 3: 24, 5: 22, 6: 22, 7: 22, 9: 24, 10: 25, 11: 24, 13: 22, 14: 22, 33: 26}.items():
            ws.row_dimensions[r_i].height = h_v

        for r_i, txt, sz, bg, fg in [
            (1, "MARINE CONDITIONS", 13, header_hex, "FFFFFF"),
            (2, "Daily Report & WEEKLY FORECAST", 12, "EBF1F6", header_hex),
            (3, "SHORE PROTECTION AUTHORITY – EGYPT", 12, "FFFFFF", "0F172A"),
        ]:
            ws.merge_cells(f"B{r_i}:G{r_i}")
            c = ws[f"B{r_i}"]
            c.value = txt
            c.font = Font(name=FONT_NAME, size=sz, bold=True, color=fg)
            c.alignment = Alignment(horizontal="center", vertical="center")
            for cell in ws[f"B{r_i}:G{r_i}"][0]:
                cell.fill = PatternFill("solid", fgColor=bg)
                cell.border = Border(
                    top=med if r_i == 1 else thin,
                    bottom=med if r_i == 3 else thin,
                    left=med if cell.column == 2 else None,
                    right=med if cell.column == 7 else None,
                )

        ws["B5"], ws["C5"] = "Location:", st_label
        ws["B6"], ws["C6"], ws["D6"] = "Report Date :", report_date, AR_DAYS[report_date.weekday()]
        ws["C6"].number_format = "mm-dd-yy"
        ws["B7"], ws["C7"] = "Data Source :", data_source_label
        ws.merge_cells("C7:G7")

        ws.merge_cells("B9:G9")
        ws["B9"], ws["B9"].number_format = report_date, "dddd, mmmm dd, yyyy"
        ws["B9"].font = Font(name=FONT_NAME, size=13, bold=True, color=header_hex)
        ws["B9"].alignment = Alignment(horizontal="center", vertical="center")
        for cell in ws["B9:G9"][0]:
            cell.fill = PatternFill("solid", fgColor="EBF1F6")
            cell.border = b_box

        for ci, h_txt in enumerate([
            "wave height (m)", "Wave Period (s)", "wind Speed (m/s)",
            "Dominant Wave Direction", "Dominant Wind Direction", "MARINE RISK LEVEL"
        ], start=2):
            c = ws.cell(row=10, column=ci, value=h_txt)
            c.font = Font(name=FONT_NAME, size=10.5, bold=True)
            c.fill = PatternFill("solid", fgColor="F8FAFC")
            c.border = b_box
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        hs_t = day_val(hs_df, st_key, report_date_only)
        if hs_t is None:
            hs_t = clean_num(hs_df[st_key].loc[now_ts], 2)

        vals_today = [
            nz(hs_t),
            nz(day_val(wp_df, st_key, report_date_only, "mean", 1)),
            nz(day_val(ws_df, st_key, report_date_only)),
            nz(day_dir(wdir_df, st_key, report_date_only)),
            nz(day_dir(winddir_df, st_key, report_date_only)),
            get_risk(hs_t),
        ]
        for ci, v in enumerate(vals_today, start=2):
            c = ws.cell(row=11, column=ci, value=v)
            c.font = Font(name=FONT_NAME, size=11, bold=True)
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = b_box
            if ci == 7:
                bg_r, fg_r = risk_style(hs_t)
                c.fill = PatternFill(start_color=bg_r, end_color=bg_r, fill_type="solid")
                c.font = Font(name=FONT_NAME, size=11, bold=True, color=fg_r)

        ws["B13"] = "WEEKLY MARINE FORECAST"
        ws["B13"].font = Font(name=FONT_NAME, size=11.5, bold=True, color=header_hex)
        ws["B14"], ws["C14"] = "Forecast Period :", f"{len(daily_dates)} Days"

        safe_prefix = re.sub(r"[^A-Za-z0-9]+", "_", model_name)
        img_path = f"_tmp_{safe_prefix}_{st_key.replace(' ', '_')}.png"
        make_station_chart(hs_df, ws_df, now_ts, st_key, st_label, model_name, img_path, line_color=chart_color)
        tmp_imgs.append(img_path)
        xl_img = XLImage(img_path)
        xl_img.width, xl_img.height = 960, 325
        ws.add_image(xl_img, "B15")

        for ci, h_txt in enumerate([
            "Day", "Significant wave height (m)", "Wave Period (s)",
            "wind Speed (m/s)", "MARINE RISK LEVEL", "Peak Hs (m) / Notes"
        ], start=2):
            c = ws.cell(row=33, column=ci, value=h_txt)
            c.font = Font(name=FONT_NAME, size=10.5, bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor=header_hex)
            c.border = b_tbl_hdr
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for idx_d, d in enumerate(daily_dates):
            rn = 34 + idx_d
            ws.row_dimensions[rn].height = 21
            hs_d = day_val(hs_df, st_key, d)
            hs_max = day_val(hs_df, st_key, d, mode="max")
            note = (
                f"Max {hs_max:.2f} m" + (" — تنبيه موج عالٍ" if isinstance(hs_max, float) and hs_max > 2.5 else "")
                if isinstance(hs_max, float)
                else ""
            )
            row_vals = [
                pd.Timestamp(d).to_pydatetime(),
                nz(hs_d),
                nz(day_val(wp_df, st_key, d, "mean", 1)),
                nz(day_val(ws_df, st_key, d)),
                get_risk(hs_d),
                note,
            ]
            for ci, v in enumerate(row_vals, start=2):
                c = ws.cell(row=rn, column=ci, value=v)
                c.font = Font(name=FONT_NAME, size=10.5, bold=(ci in (2, 6)))
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.border = b_box
                if ci == 2:
                    c.number_format = "mm-dd-yy"
                elif ci == 6:
                    bg_r, fg_r = risk_style(hs_d)
                    c.fill = PatternFill(start_color=bg_r, end_color=bg_r, fill_type="solid")
                    c.font = Font(name=FONT_NAME, size=10.5, bold=True, color=fg_r)

    wb.remove(default_ws)
    wb.save(excel_path)
    for p in tmp_imgs:
        if os.path.exists(p):
            os.remove(p)
    print(f"✅ Saved {excel_path}")

    if log_high_waves:
        update_high_waves_log(hs_df, wp_df, wdir_df, ws_df, winddir_df, model_name, threshold=1.5)

    return True


# =============================================================================
# 5. المصدر الأول: COFS (GFS)
# =============================================================================
def run_cofs():
    print("\n================ [1/4] Fetching COFS (GFS) ================")
    api_base = "https://eccadp.mwri.gov.eg/FewsWebServices/rest/fewspiservice/v1"
    api_user = os.environ.get("COFS_USER")
    api_pass = os.environ.get("COFS_PASS")
    if not api_user or not api_pass:
        raise RuntimeError("Missing COFS_USER or COFS_PASS environment variables.")

    auth = HTTPBasicAuth(api_user, api_pass)
    nearshore_stations = [f"Nearshore {st_key}" for st_key, _, _, _, _ in STATIONS_META]
    direct_tasks = [
        ("WebOcOceanography", "SwanGfsForecast",    "WaveHeightSignificant"),
        ("WebOcOceanography", "SwanGfsForecast",    "WavePeriodPeak"),
        ("WebOcOceanography", "SwanGfsForecast",    "WaveDirectionPeak"),
        ("WebOcMeteorology",  "ProcessGfsForecast", "WindSpeed"),
        ("WebOcMeteorology",  "ProcessGfsForecast", "WindDirection"),
    ]

    now_utc = pd.Timestamp.now(tz="UTC").floor("h")
    start_str = (now_utc - pd.Timedelta(days=1)).strftime("%Y-%m-%dT%H:%M:%SZ")
    end_str = (now_utc + pd.Timedelta(days=6)).strftime("%Y-%m-%dT%H:%M:%SZ")

    def fetch_one(task):
        fid, mid, pid = task
        for attempt in range(3):
            try:
                r = requests.get(
                    f"{api_base}/timeseries",
                    auth=auth,
                    verify=False,
                    params={
                        "documentFormat": "PI_JSON",
                        "filterId": fid,
                        "moduleInstanceIds": mid,
                        "locationIds": ",".join(nearshore_stations),
                        "parameterIds": pid,
                        "startTime": start_str,
                        "endTime": end_str,
                        "convertDatum": "true",
                        "useDisplayUnits": "true",
                        "onlyHeaders": "false",
                    },
                    timeout=35,
                )
                r.raise_for_status()
                return pid, r.json()
            except Exception as e:
                if attempt == 2:
                    raise e
                time.sleep(2)

    series_dict = {}
    coords = dict(DEFAULT_COORDS)

    with ThreadPoolExecutor(max_workers=3) as ex:
        futures = [ex.submit(fetch_one, t) for t in direct_tasks]
        for fut in as_completed(futures):
            pid, ts_data = fut.result()
            print(f"  [COFS-GFS] Fetched: {pid}")
            for ts in ts_data.get("timeSeries", []):
                h = ts.get("header", {})
                st = h.get("locationId", "").strip()
                if not st.lower().startswith("nearshore "):
                    continue
                st_clean = st.replace("Nearshore ", "").strip()
                if h.get("lat") and h.get("lon"):
                    coords[st_clean] = (float(h["lat"]), float(h["lon"]))
                miss_val = float(h.get("missVal", -999.0))
                times, vals = [], []
                for ev in ts.get("events", []):
                    v = ev.get("value")
                    if v is not None and float(v) != miss_val:
                        times.append(f"{ev['date']} {ev['time']}")
                        vals.append(float(v))
                if vals:
                    idx = pd.to_datetime(times, utc=True).tz_convert(CAIRO)
                    s = pd.Series(vals, index=idx)
                    s = s[~s.index.duplicated(keep="last")]
                    series_dict.setdefault(pid, {})
                    old = series_dict[pid].get(st_clean)
                    series_dict[pid][st_clean] = s if old is None else (
                        s.combine_first(old) if s.index.max() >= old.index.max() else old.combine_first(s)
                    )

    def to_df(pid):
        if pid not in series_dict:
            return None
        df = pd.DataFrame(series_dict[pid]).sort_index()
        return df[~df.index.duplicated(keep="last")].dropna(how="all")

    hs_df = keep_active_segment(to_df("WaveHeightSignificant"), max_gap_hours=2)
    wp_df = to_df("WavePeriodPeak")
    wdir_df = to_df("WaveDirectionPeak")
    ws_df = to_df("WindSpeed")
    winddir_df = to_df("WindDirection")

    return build_outputs(
        hs_df, wp_df, wdir_df, ws_df, winddir_df,
        coords_map=coords,
        json_path="data.json",
        excel_path="COFS_Latest.xlsx",
        model_name="COFS - GFS",
        data_source_label="Egypt North Coast Operational Forecasting System (COFS - GFS)",
        log_high_waves=True,
        chart_color="#0284C7",
        header_hex="1E3A5F",
    )


# =============================================================================
# 6. المصدر الثاني: COFS (GEFS - Ensemble P75) — لا يُسجَّل في High_Waves_Log
# =============================================================================
def run_gefs():
    q_pct = int(round(GEFS_QUANTILE * 100))
    print(f"\n================ [2/4] Fetching COFS (GEFS P{q_pct}) ================")
    api_base = "https://eccadp.mwri.gov.eg/FewsWebServices/rest/fewspiservice/v1"
    api_user = os.environ.get("COFS_USER")
    api_pass = os.environ.get("COFS_PASS")
    if not api_user or not api_pass:
        raise RuntimeError("Missing COFS_USER or COFS_PASS environment variables.")

    auth = HTTPBasicAuth(api_user, api_pass)
    nearshore_stations = [f"Nearshore {st_key}" for st_key, _, _, _, _ in STATIONS_META]
    now_utc = pd.Timestamp.now(tz="UTC").floor("h")
    start_str = (now_utc - pd.Timedelta(days=1)).strftime("%Y-%m-%dT%H:%M:%SZ")
    end_str = (now_utc + pd.Timedelta(days=8)).strftime("%Y-%m-%dT%H:%M:%SZ")

    ts_data = None
    for attempt in range(3):
        try:
            r = requests.get(
                f"{api_base}/timeseries",
                auth=auth,
                verify=False,
                params={
                    "documentFormat": "PI_JSON",
                    "moduleInstanceIds": "SwanEastMedGefsForecast",
                    "locationIds": ",".join(nearshore_stations),
                    "parameterIds": "WaveHeightSignificant",
                    "ensembleId": "Gefs",
                    "startTime": start_str,
                    "endTime": end_str,
                    "convertDatum": "true",
                    "useDisplayUnits": "true",
                    "onlyHeaders": "false",
                },
                timeout=60,
            )
            r.raise_for_status()
            ts_data = r.json()
            break
        except Exception as e:
            if attempt == 2:
                raise e
            time.sleep(3)

    coords = dict(DEFAULT_COORDS)
    station_runs = {}
    for ts in ts_data.get("timeSeries", []):
        h = ts.get("header", {})
        st = h.get("locationId", "").strip()
        if not st.lower().startswith("nearshore "):
            continue
        st_clean = st.replace("Nearshore ", "").strip()
        if h.get("lat") and h.get("lon"):
            coords[st_clean] = (float(h["lat"]), float(h["lon"]))

        fdate_raw = h.get("forecastDate", "")
        if isinstance(fdate_raw, dict):
            fdate = f"{fdate_raw.get('date', '')} {fdate_raw.get('time', '')}".strip()
        else:
            fdate = str(fdate_raw)

        miss_val = float(h.get("missVal", -999.0))
        times, vals = [], []
        for ev in ts.get("events", []):
            v = ev.get("value")
            if v is not None and float(v) != miss_val:
                times.append(f"{ev['date']} {ev['time']}")
                vals.append(float(v))
        if not vals:
            continue

        idx = pd.to_datetime(times, utc=True).tz_convert(CAIRO)
        s = pd.Series(vals, index=idx)
        s = s[~s.index.duplicated(keep="last")]
        station_runs.setdefault(st_clean, {}).setdefault(fdate, []).append(s)

    hs_cols = {}
    for st_key, _, _, _, _ in STATIONS_META:
        runs = station_runs.get(st_key)
        if not runs:
            continue
        latest_fdate = max(runs.keys())
        members_list = runs[latest_fdate]
        df_members = pd.concat(members_list, axis=1).sort_index()
        hs_cols[st_key] = df_members.quantile(GEFS_QUANTILE, axis=1).dropna()
        print(f"  [COFS-GEFS] {st_key:16s} -> {len(members_list)} members (Run {latest_fdate})")

    hs_df = pd.DataFrame(hs_cols).sort_index().dropna(how="all") if hs_cols else None

    return build_outputs(
        hs_df, None, None, None, None,
        coords_map=coords,
        json_path="data_gefs.json",
        excel_path="GEFS_Latest.xlsx",
        model_name=f"COFS - GEFS (P{q_pct})",
        data_source_label=f"Egypt North Coast Operational Forecasting System (COFS - GEFS P{q_pct})",
        log_high_waves=False,
        chart_color="#D97706",
        header_hex="92400E",
    )


# =============================================================================
# 7. المصدر الثالث: WAM
# =============================================================================
def run_wam():
    print("\n================ [3/4] Fetching WAM Model ================")
    base_url = "https://isramar.ocean.org.il/isramar2009/wave_model"
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                      "(KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36",
        "Referer": f"{base_url}/default.aspx?model=wam&region=coarse",
        "Accept-Language": "en-US,en;q=0.9,ar;q=0.8",
    }
    offshore_shifts = [0.0, 0.05, 0.10, 0.18, 0.28]

    def detect_latest_modeldate():
        try:
            r = requests.get(
                f"{base_url}/default.aspx",
                params={"model": "wam", "region": "coarse"},
                headers=headers,
                timeout=20,
                verify=False,
            )
            r.raise_for_status()
            matches = re.findall(r"(?:modeldate\s*=\s*['\"]?|value=['\"])(\d{10})", r.text, flags=re.I)
            if not matches:
                matches = re.findall(r"\b(2\d(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])(?:00|12)00)\b", r.text)
            if matches:
                return sorted(set(matches))[-1]
        except Exception as e:
            print(f"  [WAM] fallback detection: {e}")

        now_utc = pd.Timestamp.now(tz="UTC")
        candidates = []
        for days_ago in range(0, 3):
            d = (now_utc - pd.Timedelta(days=days_ago)).strftime("%y%m%d")
            candidates.extend([f"{d}1200", f"{d}0000"])

        for mdate in candidates:
            try:
                r = requests.get(
                    f"{base_url}/InfoLabel.aspx",
                    params={"x": 32.4, "y": 31.6, "model": "wam", "modeldate": mdate, "region": "fine"},
                    headers=headers,
                    timeout=15,
                    verify=False,
                )
                if r.status_code == 200 and 'id="wav0"' in r.text:
                    return mdate
            except Exception:
                continue
        raise RuntimeError("Could not detect valid WAM modeldate.")

    def parse_infolabel_html(html_text, base_time_utc):
        if 'id="wav0"' not in html_text:
            return None
        soup = BeautifulSoup(html_text, "html.parser")
        wave_tables = soup.find_all("table", id=re.compile(r"^wav\d+$"))
        wind_tables = soup.find_all("table", id=re.compile(r"^wnd\d+$"))
        if not wave_tables:
            return None

        def extract_vals(tbl):
            vals = {}
            for tr in tbl.find_all("tr"):
                tds = [td.get_text(strip=True) for td in tr.find_all("td")]
                if len(tds) >= 3:
                    lbl, val_str, unit = tds[0].lower(), tds[1], tds[2].lower()
                    try:
                        num = float(val_str)
                    except ValueError:
                        continue
                    if "height" in lbl:
                        vals["hs"] = num
                    elif "period" in lbl:
                        vals["wp"] = num
                    elif "direction" in lbl:
                        vals["dir"] = num
                    elif "speed" in lbl and "m/s" in unit:
                        vals["ws"] = num
            return vals

        waves = {int(t["id"].replace("wav", "")): extract_vals(t) for t in wave_tables}
        winds = {int(t["id"].replace("wnd", "")): extract_vals(t) for t in wind_tables}

        rows = []
        for idx in sorted(waves.keys()):
            t_cairo = (base_time_utc + pd.Timedelta(hours=3 * idx)).tz_convert(CAIRO)
            wv = waves.get(idx, {})
            wn = winds.get(idx, {})
            rows.append({
                "time": t_cairo,
                "hs": wv.get("hs", np.nan),
                "wp": wv.get("wp", np.nan),
                "wdir": wv.get("dir", np.nan),
                "ws": wn.get("ws", np.nan),
                "winddir": wn.get("dir", np.nan),
            })

        df = pd.DataFrame(rows).set_index("time")
        return None if df["hs"].dropna().empty else df

    def fetch_station(st_meta, modeldate, base_time_utc):
        st_key, _, _, lat, lon = st_meta
        for region in ("fine", "coarse"):
            for dy in offshore_shifts:
                try:
                    r = requests.get(
                        f"{base_url}/InfoLabel.aspx",
                        params={
                            "x": round(lon, 4),
                            "y": round(lat + dy, 4),
                            "model": "wam",
                            "modeldate": modeldate,
                            "region": region,
                        },
                        headers=headers,
                        timeout=20,
                        verify=False,
                    )
                    if r.status_code == 200:
                        df = parse_infolabel_html(r.text, base_time_utc)
                        if df is not None and not df.empty:
                            print(f"  [WAM] {st_key:16s} -> {region} (shift +{dy:.2f}°)")
                            return st_key, df
                except Exception:
                    time.sleep(0.5)
        print(f"  [WAM] {st_key:16s} -> FAILED")
        return st_key, None

    modeldate = detect_latest_modeldate()
    base_time_utc = pd.to_datetime(modeldate, format="%y%m%d%H%M", utc=True)
    print(f"  [WAM] Latest modeldate: {modeldate} UTC")

    series_by_var = {"hs": {}, "wp": {}, "wdir": {}, "ws": {}, "winddir": {}}
    with ThreadPoolExecutor(max_workers=4) as ex:
        futures = [ex.submit(fetch_station, st, modeldate, base_time_utc) for st in STATIONS_META]
        for fut in as_completed(futures):
            st_key, df = fut.result()
            if df is not None:
                for col in series_by_var:
                    series_by_var[col][st_key] = df[col]

    def build_df(col):
        if not series_by_var[col]:
            return None
        df = pd.DataFrame(series_by_var[col]).sort_index()
        return df[~df.index.duplicated(keep="last")].dropna(how="all")

    return build_outputs(
        build_df("hs"),
        build_df("wp"),
        build_df("wdir"),
        build_df("ws"),
        build_df("winddir"),
        coords_map=DEFAULT_COORDS,
        json_path="data_wam.json",
        excel_path="WAM_Latest.xlsx",
        model_name="WAM Model",
        data_source_label=f"WAM Wave Forecast Model (Run {modeldate} UTC)",
        log_high_waves=True,
        chart_color="#7C3AED",
        header_hex="4C1D95",
    )


# =============================================================================
# 8. المصدر الرابع: ECMWF (Open-Meteo ecmwf_wam025 & ecmwf_ifs025)
# =============================================================================
def run_ecmwf():
    print("\n================ [4/4] Fetching ECMWF (Open-Meteo) ================")

    def fetch_station(st_meta):
        st_key, _, _, lat, lon = st_meta
        try:
            r_m = requests.get(
                "https://marine-api.open-meteo.com/v1/marine",
                params={
                    "latitude": lat,
                    "longitude": lon,
                    "hourly": "wave_height,wave_period,wave_direction",
                    "models": "ecmwf_wam025",
                    "cell_selection": "sea",
                    "timezone": "UTC",
                    "forecast_days": 6,
                },
                timeout=25,
            )
            r_m.raise_for_status()
            hm = r_m.json().get("hourly", {})
            if not hm.get("time"):
                return st_key, None

            df_m = pd.DataFrame({
                "hs": hm.get("wave_height"),
                "wp": hm.get("wave_period"),
                "wdir": hm.get("wave_direction"),
            }, index=pd.to_datetime(hm["time"], utc=True).tz_convert(CAIRO))

            r_w = requests.get(
                "https://api.open-meteo.com/v1/forecast",
                params={
                    "latitude": lat,
                    "longitude": lon,
                    "hourly": "wind_speed_10m,wind_direction_10m",
                    "models": "ecmwf_ifs025",
                    "wind_speed_unit": "ms",
                    "timezone": "UTC",
                    "forecast_days": 6,
                },
                timeout=25,
            )
            r_w.raise_for_status()
            hw = r_w.json().get("hourly", {})
            df_w = pd.DataFrame({
                "ws": hw.get("wind_speed_10m"),
                "winddir": hw.get("wind_direction_10m"),
            }, index=pd.to_datetime(hw["time"], utc=True).tz_convert(CAIRO))

            df = df_m.join(df_w, how="left")
            if df["hs"].dropna().empty:
                return st_key, None
            print(f"  [ECMWF] {st_key:16s} -> OK ({len(df)} hrs)")
            return st_key, df
        except Exception as e:
            print(f"  [ECMWF] {st_key:16s} -> FAILED ({e})")
            return st_key, None

    series_by_var = {"hs": {}, "wp": {}, "wdir": {}, "ws": {}, "winddir": {}}
    with ThreadPoolExecutor(max_workers=4) as ex:
        futures = [ex.submit(fetch_station, st) for st in STATIONS_META]
        for fut in as_completed(futures):
            st_key, df = fut.result()
            if df is not None:
                for col in series_by_var:
                    series_by_var[col][st_key] = df[col]

    def build_df(col):
        if not series_by_var[col]:
            return None
        df = pd.DataFrame(series_by_var[col]).sort_index()
        return df[~df.index.duplicated(keep="last")].dropna(how="all")

    return build_outputs(
        build_df("hs"),
        build_df("wp"),
        build_df("wdir"),
        build_df("ws"),
        build_df("winddir"),
        coords_map=DEFAULT_COORDS,
        json_path="data_ecmwf.json",
        excel_path="ECMWF_Latest.xlsx",
        model_name="ECMWF",
        data_source_label="ECMWF Marine & Weather Forecast (WAM025 / IFS025)",
        log_high_waves=True,
        chart_color="#059669",
        header_hex="065F46",
    )


# =============================================================================
# 9. التنفيذ الرئيسي + ملخص التحديث
# =============================================================================
if __name__ == "__main__":
    results = {}
    for name, fn in [
        ("COFS-GFS", run_cofs),
        ("COFS-GEFS", run_gefs),
        ("WAM", run_wam),
        ("ECMWF", run_ecmwf),
    ]:
        try:
            updated = fn()
            results[name] = "UPDATED" if updated else "SKIPPED (stale/invalid)"
        except Exception as e:
            print(f"❌ {name} update failed: {e}")
            results[name] = f"FAILED ({e})"

    print("\n================ Run Summary ================")
    for name, status in results.items():
        print(f"  • {name:10s}: {status}")

    # يفشل التشغيل فقط إذا لم يتحدث أي نموذج على الإطلاق
    if not any(s == "UPDATED" for s in results.values()):
        raise RuntimeError("No forecast model updated successfully: " + str(results))
