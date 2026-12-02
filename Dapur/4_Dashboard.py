import configparser
from datetime import datetime, timedelta
import os
import re
import sys
import warnings
import pandas as pd
import xlsxwriter


DEFAULT_SETTINGS = {
    "bobot_lancar": 0.98,
    "bobot_bisa_tertagih": 0.85,
    "bobot_perhatian": 0.55,
    "bobot_sulit": 0.20,
    "bobot_macet": 0.00,
    "batas_bisa_tertagih": 30,
    "batas_perhatian": 60,
    "batas_sulit": 180,
    "batas_zonk": 365,
    "batas_dead_weight": 1000,
    "keyword_sales_legal": "SOMASI,LEGAL,HUKUM,BAD DEBT,MACET",
}

TIERS_META = [
    (
        "1. Lancar (Belum JT)",
        "DPD <= 0 Hari",
        "bobot_lancar",
        "Reminder H-7 s.d. H-0 agar cair tepat waktu",
    ),
    (
        "2. Bisa Tertagih (Prioritas)",
        "DPD 1 - 30 Hari",
        "bobot_bisa_tertagih",
        "Target utama uang segar; follow-up giro/transfer",
    ),
    (
        "3. Perhatian Khusus (Rawan)",
        "DPD 31 - 60 Hari",
        "bobot_perhatian",
        "Eskalasi SPV/AR; cek sengketa nota & pertimbangkan Hold DO",
    ),
    (
        "4. Sulit Tertagih (Kritis)",
        "DPD 61 - 180 Hari",
        "bobot_sulit",
        "Kunjungan langsung, restrukturisasi cicilan / tarik barang",
    ),
    (
        "5. Macet / Zonk (Non-Performing)",
        "DPD > 180 Hari / Legal",
        "bobot_macet",
        "Keluarkan dari proyeksi kas; alihkan ke jalur legal/write-off",
    ),
]


def baca_excel_adaptif(input_file, sheet_name=None):
    try:
        return pd.read_excel(
            input_file, sheet_name=sheet_name, engine="calamine"
        )
    except Exception:
        pass

    with warnings.catch_warnings():
        warnings.filterwarnings("ignore")
        try:
            return pd.read_excel(
                input_file, sheet_name=sheet_name, engine="openpyxl"
            )
        except Exception:
            return pd.read_excel(input_file, sheet_name=sheet_name)


def load_dashboard_settings(conf_filename):
    settings = DEFAULT_SETTINGS.copy()
    gen_fraud = ""

    if not conf_filename or not os.path.exists(conf_filename):
        return settings, gen_fraud

    try:
        config = configparser.ConfigParser()
        config.read(conf_filename)

        if config.has_section("GENERAL"):
            gen_fraud = config.get("GENERAL", "gen_fraud", fallback="").strip()

        if config.has_section("DASHBOARD"):
            sec = config["DASHBOARD"]
            for key in (
                "bobot_lancar",
                "bobot_bisa_tertagih",
                "bobot_perhatian",
                "bobot_sulit",
                "bobot_macet",
            ):
                if key in sec:
                    try:
                        val = float(sec.get(key))
                        settings[key] = val / 100.0 if val > 1.0 else val
                    except ValueError:
                        pass

            for key in (
                "batas_bisa_tertagih",
                "batas_perhatian",
                "batas_sulit",
                "batas_zonk",
                "batas_dead_weight",
            ):
                if key in sec:
                    try:
                        settings[key] = int(sec.get(key))
                    except ValueError:
                        pass

            if "keyword_sales_legal" in sec:
                settings["keyword_sales_legal"] = sec.get(
                    "keyword_sales_legal", settings["keyword_sales_legal"]
                ).strip()
    except Exception as e:
        print(f"--> [Dashboard] Peringatan baca config {conf_filename}: {e}")

    return settings, gen_fraud


def deteksi_mode_umur(series_umur):
    sampel = series_umur.dropna().astype(str).str.strip()
    sampel = sampel[sampel != ""]
    ada_hari = sampel.str.contains("hari", case=False, na=False).any()
    return "BARU" if ada_hari else "LAMA"


def parse_umur_ke_int(val):
    if pd.isna(val):
        return 0
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return int(round(val))

    s = str(val).lower().replace("hari", "").strip()
    if not s:
        return 0
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1].strip()
    s = s.replace(" ", "")

    if s.endswith(",00") or s.endswith(".00"):
        s = s[:-3]
    elif s.endswith(".0") or s.endswith(",0"):
        s = s[:-2]

    if "." in s and "," in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "." in s:
        parts = s.lstrip("-").split(".")
        if len(parts) >= 2 and all(len(p) == 3 for p in parts[1:]):
            s = s.replace(".", "")
    elif "," in s:
        parts = s.lstrip("-").split(",")
        if len(parts) >= 2 and all(len(p) == 3 for p in parts[1:]):
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")

    try:
        return int(round(float(s)))
    except ValueError:
        return 0


def parse_nominal_rupiah(val):
    if pd.isna(val):
        return 0.0
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return float(val)

    s = str(val).strip().replace("Rp", "").replace(" ", "")
    if not s or s == "-":
        return 0.0
    if s.endswith(",00") or s.endswith(".00"):
        s = s[:-3]
    elif s.endswith(".0") or s.endswith(",0"):
        s = s[:-2]

    if "." in s and "," in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "." in s:
        parts = s.lstrip("-").split(".")
        if len(parts) >= 2 and all(len(p) == 3 for p in parts[1:]):
            s = s.replace(".", "")
    elif "," in s:
        parts = s.lstrip("-").split(",")
        if len(parts) >= 2 and all(len(p) == 3 for p in parts[1:]):
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")

    try:
        return float(s)
    except ValueError:
        return 0.0


def paksa_jadi_tanggal(val):
    if pd.isna(val):
        return pd.NaT
    if isinstance(val, (pd.Timestamp, datetime)):
        return pd.Timestamp(val)
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if 20000 < val < 80000:
            return pd.Timestamp("1899-12-30") + pd.to_timedelta(val, unit="D")
        return pd.NaT

    val_str = str(val).strip()
    if not val_str or val_str.lower() == "nan":
        return pd.NaT

    bulan_indo_eng = {
        "jan": "Jan",
        "feb": "Feb",
        "mar": "Mar",
        "apr": "Apr",
        "mei": "May",
        "jun": "Jun",
        "jul": "Jul",
        "agu": "Aug",
        "ags": "Aug",
        "sep": "Sep",
        "okt": "Oct",
        "nop": "Nov",
        "nov": "Nov",
        "des": "Dec",
    }

    val_norm = val_str
    for indo, eng in bulan_indo_eng.items():
        val_norm = re.sub(
            rf"\b{indo}\b", eng, val_norm, flags=re.IGNORECASE
        )

    for fmt in (
        "%d/%m/%Y",
        "%d %b %Y",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d",
        "%d-%m-%Y",
        "%d-%b-%Y",
    ):
        try:
            return pd.to_datetime(val_norm, format=fmt)
        except ValueError:
            continue

    return pd.to_datetime(val_norm, errors="coerce", dayfirst=True)


def normalisasi_dan_enrich_df(df_raw, sheet_name, settings, gen_fraud_pattern):
    df = df_raw.copy()
    df.columns = [str(c).strip() for c in df.columns]

    COL_KODE = "Kode Pelanggan"
    COL_FAKTUR = "No. Faktur"
    COL_TGL = "Tgl Faktur"
    COL_JT = "Jatuh Tempo"
    COL_NILAI = "Nilai Faktur"
    COL_SISA = "Sisa Piutang"
    COL_UMUR = "Umur JT"
    COL_OUTLET = "Nama Pelanggan"
    COL_SALES = "Nama Penjual"

    required = [COL_TGL, COL_SISA, COL_UMUR, COL_OUTLET, COL_SALES]
    if any(c not in df.columns for c in required):
        return None, None

    if gen_fraud_pattern:
        mask_fraud = (
            df[COL_SALES]
            .astype(str)
            .str.contains(gen_fraud_pattern, case=False, na=False, regex=True)
        )
        df = df[~mask_fraud].copy()

    if df.empty:
        return None, None

    mode_umur = deteksi_mode_umur(df[COL_UMUR])

    df["Cabang"] = sheet_name
    df["Tgl_dt"] = df[COL_TGL].apply(paksa_jadi_tanggal)
    if COL_JT in df.columns:
        df["JT_dt"] = df[COL_JT].apply(paksa_jadi_tanggal)
    else:
        df["JT_dt"] = pd.NaT

    df["Umur_Raw_Int"] = df[COL_UMUR].apply(parse_umur_ke_int)
    df["Sisa_Num"] = df[COL_SISA].apply(parse_nominal_rupiah)
    if COL_NILAI in df.columns:
        df["Nilai_Num"] = df[COL_NILAI].apply(parse_nominal_rupiah)
    else:
        df["Nilai_Num"] = df["Sisa_Num"]

    top_series = (df["JT_dt"] - df["Tgl_dt"]).dt.days
    median_top = (
        int(top_series.dropna().median())
        if not top_series.dropna().empty
        else 30
    )
    df["TOP_Riil"] = top_series.fillna(median_top).astype(int)

    if mode_umur == "BARU":
        df["DPD_Riil"] = df["Umur_Raw_Int"]
        df["Umur_Faktur_Est"] = df["DPD_Riil"] + df["TOP_Riil"]
        cutoff_series = df["JT_dt"] + pd.to_timedelta(
            df["DPD_Riil"], unit="D"
        )
    else:
        df["Umur_Faktur_Est"] = df["Umur_Raw_Int"]
        df["DPD_Riil"] = df["Umur_Raw_Int"] - df["TOP_Riil"]
        cutoff_series = df["Tgl_dt"] + pd.to_timedelta(
            df["Umur_Raw_Int"], unit="D"
        )

    valid_cutoffs = cutoff_series.dropna()
    cutoff_date = (
        valid_cutoffs.mode().iloc[0]
        if not valid_cutoffs.empty
        else pd.Timestamp(datetime.today().date())
    )

    outlet_clean = df[COL_OUTLET].fillna("").astype(str).str.strip().str.upper()
    if COL_KODE in df.columns:
        kode_clean = df[COL_KODE].fillna("").astype(str).str.strip().str.upper()
        df["Outlet_Key"] = kode_clean.where(kode_clean != "", outlet_clean)
        df["Kode_Display"] = df[COL_KODE].fillna("-").astype(str).str.strip()
    else:
        df["Outlet_Key"] = outlet_clean
        df["Kode_Display"] = "-"

    df["Outlet_Display"] = df[COL_OUTLET].fillna("-").astype(str).str.strip()
    df["Sales_Display"] = df[COL_SALES].fillna("-").astype(str).str.strip()
    if COL_FAKTUR in df.columns:
        df["Faktur_Display"] = df[COL_FAKTUR].fillna("-").astype(str).str.strip()
    else:
        df["Faktur_Display"] = "-"

    kw_list = [
        re.escape(k.strip())
        for k in settings["keyword_sales_legal"].split(",")
        if k.strip()
    ]
    if kw_list:
        legal_regex = "|".join(kw_list)
        df["Is_Legal_Sales"] = (
            df["Sales_Display"]
            .str.contains(legal_regex, case=False, na=False, regex=True)
        )
    else:
        df["Is_Legal_Sales"] = False

    b_t2 = settings["batas_bisa_tertagih"]
    b_t3 = settings["batas_perhatian"]
    b_t4 = settings["batas_sulit"]

    def tentukan_tier(row):
        if row["Is_Legal_Sales"] or row["DPD_Riil"] > b_t4:
            return TIERS_META[4][0]
        dpd = row["DPD_Riil"]
        if dpd <= 0:
            return TIERS_META[0][0]
        elif dpd <= b_t2:
            return TIERS_META[1][0]
        elif dpd <= b_t3:
            return TIERS_META[2][0]
        else:
            return TIERS_META[3][0]

    bobot_map = {meta[0]: settings[meta[2]] for meta in TIERS_META}
    df["Tier"] = df.apply(tentukan_tier, axis=1)
    df["Bobot"] = df["Tier"].map(bobot_map).fillna(0.0)
    df["Est_Cair"] = df["Sisa_Num"] * df["Bobot"]

    df["Terbayar_Num"] = (df["Nilai_Num"] - df["Sisa_Num"]).clip(lower=0.0)
    df["Is_Parsial"] = (df["Nilai_Num"] > 0) & (df["Terbayar_Num"] >= 1.0) & (
        df["Sisa_Num"] > 0
    )

    meta_info = {
        "sheet_name": sheet_name,
        "mode_umur": mode_umur,
        "cutoff_date": cutoff_date,
        "median_top": median_top,
    }
    return df, meta_info


def hitung_ringkasan_tier(df, settings):
    total_sisa = df["Sisa_Num"].sum()
    rows = []
    for nama_tier, kriteria, bobot_key, aksi in TIERS_META:
        sub = df[df["Tier"] == nama_tier]
        nilai = sub["Sisa_Num"].sum()
        est = sub["Est_Cair"].sum()
        jml_faktur = len(sub)
        jml_outlet = sub["Outlet_Key"].nunique()
        porsi = (nilai / total_sisa) if total_sisa > 0 else 0.0
        rows.append({
            "tier": nama_tier,
            "kriteria": kriteria,
            "faktur": jml_faktur,
            "outlet": jml_outlet,
            "nilai": nilai,
            "porsi": porsi,
            "bobot": settings[bobot_key],
            "est_cair": est,
            "aksi": aksi,
        })
    return rows


def hitung_sub_macet(df, settings):
    b_sulit = settings["batas_sulit"]
    b_zonk = settings["batas_zonk"]
    b_dead = settings["batas_dead_weight"]

    df_macet = df[df["Tier"] == TIERS_META[4][0]]
    sub_legal_muda = df_macet[
        df_macet["Is_Legal_Sales"] & (df_macet["DPD_Riil"] <= b_sulit)
    ]
    sub_181_365 = df_macet[
        (df_macet["DPD_Riil"] > b_sulit) & (df_macet["DPD_Riil"] <= b_zonk)
    ]
    sub_366_1000 = df_macet[
        (df_macet["DPD_Riil"] > b_zonk) & (df_macet["DPD_Riil"] <= b_dead)
    ]
    sub_gt_1000 = df_macet[df_macet["DPD_Riil"] > b_dead]

    hasil = [
        (f"Macet Tahap Awal ({b_sulit + 1} - {b_zonk} Hari)", sub_181_365),
        (f"Zonk Kronis ({b_zonk + 1} - {b_dead} Hari)", sub_366_1000),
        (f"Dead Weight (> {b_dead} Hari / > 3 Tahun)", sub_gt_1000),
    ]
    if not sub_legal_muda.empty:
        hasil.insert(0, ("Override Akun Legal/Somasi (DPD <= 180 Hr)", sub_legal_muda))

    out = []
    for label, sub in hasil:
        out.append({
            "label": label,
            "faktur": len(sub),
            "outlet": sub["Outlet_Key"].nunique(),
            "nilai": sub["Sisa_Num"].sum(),
        })
    return out


def hitung_radar_uang_segar(df):
    jendela = [
        (
            "Jatuh Tempo 1 - 7 Hari Lagi (H-7 s.d. H-0)",
            (df["DPD_Riil"] >= -7) & (df["DPD_Riil"] <= 0) & (~df["Is_Legal_Sales"]),
            "Kirim pengingat jatuh tempo & konfirmasi jadwal bayar",
        ),
        (
            "Jatuh Tempo 8 - 14 Hari Lagi (H-14 s.d. H-8)",
            (df["DPD_Riil"] >= -14) & (df["DPD_Riil"] <= -8) & (~df["Is_Legal_Sales"]),
            "Pastikan kelengkapan tukar faktur & dokumen",
        ),
        (
            "Jatuh Tempo > 14 Hari Lagi",
            (df["DPD_Riil"] < -14) & (~df["Is_Legal_Sales"]),
            "Monitoring normal (piutang baru berjalan)",
        ),
        (
            "Hot Collection: Baru Lewat JT 1 - 14 Hari",
            (df["DPD_Riil"] >= 1) & (df["DPD_Riil"] <= 14) & (~df["Is_Legal_Sales"]),
            "Prioritas tagih harian — pencairan tercepat",
        ),
        (
            "Active Collection: Lewat JT 15 - 30 Hari",
            (df["DPD_Riil"] >= 15) & (df["DPD_Riil"] <= 30) & (~df["Is_Legal_Sales"]),
            "Follow-up intensif sebelum masuk kategori rawan",
        ),
    ]
    rows = []
    for label, mask, aksi in jendela:
        sub = df[mask]
        rows.append({
            "label": label,
            "faktur": len(sub),
            "outlet": sub["Outlet_Key"].nunique(),
            "nilai": sub["Sisa_Num"].sum(),
            "aksi": aksi,
        })
    return rows


def hitung_profil_outlet_dan_parsial(df, settings):
    b_perhatian = settings["batas_perhatian"]
    b_sulit = settings["batas_sulit"]
    b_bisa = settings["batas_bisa_tertagih"]

    grp = df.groupby("Outlet_Key").agg(
        min_dpd=("DPD_Riil", "min"),
        max_dpd=("DPD_Riil", "max"),
        has_legal=("Is_Legal_Sales", "any"),
        sisa=("Sisa_Num", "sum"),
        faktur=("Sisa_Num", "count"),
    )

    def klasifikasi_outlet(r):
        if r["has_legal"] and r["min_dpd"] > b_bisa:
            return "4. Outlet Dormant / Macet Total (Hanya Nota >180 Hr / Legal)"
        if r["max_dpd"] <= b_bisa and not r["has_legal"]:
            return "1. Outlet Sehat (Seluruh Nota DPD <= 30 Hr)"
        if (r["max_dpd"] > b_perhatian or r["has_legal"]) and r["min_dpd"] <= b_bisa:
            return "2. Outlet Campuran / Leverage Tinggi (Nunggak >60 Hr TAPI Masih Order Baru)"
        if r["min_dpd"] > b_sulit:
            return "4. Outlet Dormant / Macet Total (Hanya Nota >180 Hr / Legal)"
        return "3. Outlet Menunggak (Tunggakan 31-180 Hr Tanpa Order Baru)"

    grp["Status_Outlet"] = grp.apply(klasifikasi_outlet, axis=1)

    urutan = [
        "1. Outlet Sehat (Seluruh Nota DPD <= 30 Hr)",
        "2. Outlet Campuran / Leverage Tinggi (Nunggak >60 Hr TAPI Masih Order Baru)",
        "3. Outlet Menunggak (Tunggakan 31-180 Hr Tanpa Order Baru)",
        "4. Outlet Dormant / Macet Total (Hanya Nota >180 Hr / Legal)",
    ]
    profil_rows = []
    for st in urutan:
        sub = grp[grp["Status_Outlet"] == st]
        profil_rows.append({
            "status": st,
            "outlet": len(sub),
            "faktur": int(sub["faktur"].sum()),
            "nilai": float(sub["sisa"].sum()),
        })

    df_od = df[df["DPD_Riil"] > 0]
    df_od_parsial = df_od[df_od["Is_Parsial"]]
    df_od_utuh = df_od[~df_od["Is_Parsial"]]
    parsial_info = [
        {
            "label": "Overdue Sudah Dicicil / Parsial (Sisa Selisih/Klaim)",
            "faktur": len(df_od_parsial),
            "outlet": df_od_parsial["Outlet_Key"].nunique(),
            "nilai": df_od_parsial["Sisa_Num"].sum(),
        },
        {
            "label": "Overdue Utuh 0% Terbayar (Belum Ada Pembayaran)",
            "faktur": len(df_od_utuh),
            "outlet": df_od_utuh["Outlet_Key"].nunique(),
            "nilai": df_od_utuh["Sisa_Num"].sum(),
        },
    ]
    return profil_rows, parsial_info


def hitung_quick_win_top10(df, settings):
    b_bisa = settings["batas_bisa_tertagih"]
    sub = df[
        (df["DPD_Riil"] >= -7)
        & (df["DPD_Riil"] <= b_bisa)
        & (~df["Is_Legal_Sales"])
    ]
    if sub.empty:
        return pd.DataFrame()

    agg = (
        sub.groupby("Outlet_Key")
        .agg(
            Kode=("Kode_Display", "first"),
            Outlet=("Outlet_Display", "first"),
            Sales=("Sales_Display", lambda s: ", ".join(sorted(set(s)))),
            Jml_Faktur=("Sisa_Num", "count"),
            DPD_Max=("DPD_Riil", "max"),
            Total_Sisa=("Sisa_Num", "sum"),
            Ada_Parsial=("Is_Parsial", "any"),
        )
        .sort_values(by="Total_Sisa", ascending=False)
        .head(10)
        .reset_index(drop=True)
    )
    agg["Keterangan"] = agg.apply(
        lambda r: (
            "Jatuh Tempo <= 7 Hr Lagi"
            if r["DPD_Max"] <= 0
            else (
                "Lewat JT (Ada Cicilan)"
                if r["Ada_Parsial"]
                else "Lewat JT (Prioritas Tagih)"
            )
        ),
        axis=1,
    )
    return agg


def hitung_risiko_multi_sales_dan_sales_zonk(df, settings):
    b_sulit = settings["batas_sulit"]
    b_perhatian = settings["batas_perhatian"]

    ms = (
        df.groupby("Outlet_Key")
        .agg(
            Kode=("Kode_Display", "first"),
            Outlet=("Outlet_Display", "first"),
            Jml_Sales=("Sales_Display", "nunique"),
            Daftar_Sales=("Sales_Display", lambda s: ", ".join(sorted(set(s)))),
            DPD_Max=("DPD_Riil", "max"),
            Total_Eksposur=("Sisa_Num", "sum"),
            Total_Overdue_60=(
                "Sisa_Num",
                lambda s: s[df.loc[s.index, "DPD_Riil"] > b_perhatian].sum(),
            ),
        )
        .reset_index(drop=True)
    )
    multi_sales_df = (
        ms[ms["Jml_Sales"] > 1]
        .sort_values(by="Total_Eksposur", ascending=False)
        .head(10)
        .reset_index(drop=True)
    )

    s_grp = (
        df.groupby("Sales_Display")
        .agg(
            Jml_Faktur=("Sisa_Num", "count"),
            Jml_Outlet=("Outlet_Key", "nunique"),
            DPD_Min=("DPD_Riil", "min"),
            DPD_Max=("DPD_Riil", "max"),
            Total_Sisa=("Sisa_Num", "sum"),
            Is_Legal=("Is_Legal_Sales", "any"),
        )
        .reset_index()
    )
    sales_zonk_df = (
        s_grp[(s_grp["DPD_Min"] > b_sulit) | (s_grp["Is_Legal"])]
        .sort_values(by="Total_Sisa", ascending=False)
        .reset_index(drop=True)
    )
    if not sales_zonk_df.empty:
        sales_zonk_df["Status"] = sales_zonk_df.apply(
            lambda r: (
                "Akun Legal / Somasi"
                if r["Is_Legal"]
                else "Ex-Sales / 100% Saldo Macet (>180 Hr)"
            ),
            axis=1,
        )
    return multi_sales_df, sales_zonk_df


def buat_styles(workbook):
    font_base = "Calibri"
    return {
        "banner_title": workbook.add_format({
            "font_name": font_base,
            "bold": True,
            "font_size": 16,
            "font_color": "#FFFFFF",
            "bg_color": "#1B365D",
            "valign": "vcenter",
            "indent": 1,
        }),
        "banner_sub": workbook.add_format({
            "font_name": font_base,
            "italic": True,
            "font_size": 10,
            "font_color": "#D9E1F2",
            "bg_color": "#1B365D",
            "valign": "vcenter",
            "indent": 1,
        }),
        "meta_bar": workbook.add_format({
            "font_name": font_base,
            "font_size": 9.5,
            "font_color": "#1F2937",
            "bg_color": "#E8EEF5",
            "border": 1,
            "border_color": "#CBD5E1",
            "valign": "vcenter",
            "indent": 1,
        }),
        "sec_header": workbook.add_format({
            "font_name": font_base,
            "bold": True,
            "font_size": 11.5,
            "font_color": "#FFFFFF",
            "bg_color": "#2F5597",
            "valign": "vcenter",
            "indent": 1,
        }),
        "branch_banner": workbook.add_format({
            "font_name": font_base,
            "bold": True,
            "font_size": 12,
            "font_color": "#FFFFFF",
            "bg_color": "#1E3A5F",
            "valign": "vcenter",
            "indent": 1,
        }),
        "sub_title": workbook.add_format({
            "font_name": font_base,
            "bold": True,
            "font_size": 10.5,
            "font_color": "#1B365D",
            "bg_color": "#D9E1F2",
            "border": 1,
            "border_color": "#B4C6E7",
            "valign": "vcenter",
            "indent": 1,
        }),
        "tbl_hdr": workbook.add_format({
            "font_name": font_base,
            "bold": True,
            "font_size": 9.5,
            "font_color": "#FFFFFF",
            "bg_color": "#3B5998",
            "border": 1,
            "border_color": "#D1D5DB",
            "align": "center",
            "valign": "vcenter",
            "text_wrap": True,
        }),
        "txt": workbook.add_format({
            "font_name": font_base,
            "font_size": 9.5,
            "border": 1,
            "border_color": "#D1D5DB",
            "valign": "vcenter",
        }),
        "txt_wrap": workbook.add_format({
            "font_name": font_base,
            "font_size": 9.5,
            "border": 1,
            "border_color": "#D1D5DB",
            "valign": "vcenter",
            "text_wrap": True,
        }),
        "txt_c": workbook.add_format({
            "font_name": font_base,
            "font_size": 9.5,
            "border": 1,
            "border_color": "#D1D5DB",
            "align": "center",
            "valign": "vcenter",
        }),
        "txt_bold": workbook.add_format({
            "font_name": font_base,
            "bold": True,
            "font_size": 9.5,
            "border": 1,
            "border_color": "#D1D5DB",
            "valign": "vcenter",
        }),
        "link_branch": workbook.add_format({
            "font_name": font_base,
            "bold": True,
            "underline": True,
            "font_color": "#1D4ED8",
            "font_size": 9.5,
            "border": 1,
            "border_color": "#D1D5DB",
            "valign": "vcenter",
        }),
        "int": workbook.add_format({
            "font_name": font_base,
            "font_size": 9.5,
            "num_format": "#,##0",
            "border": 1,
            "border_color": "#D1D5DB",
            "align": "right",
            "valign": "vcenter",
        }),
        "int_c": workbook.add_format({
            "font_name": font_base,
            "font_size": 9.5,
            "num_format": "#,##0",
            "border": 1,
            "border_color": "#D1D5DB",
            "align": "center",
            "valign": "vcenter",
        }),
        "rp": workbook.add_format({
            "font_name": font_base,
            "font_size": 9.5,
            "num_format": '_-Rp* #,##0_-;-Rp* #,##0_-;_-Rp* "-"_-;_-@_-',
            "border": 1,
            "border_color": "#D1D5DB",
            "valign": "vcenter",
        }),
        "pct": workbook.add_format({
            "font_name": font_base,
            "font_size": 9.5,
            "num_format": "0.0%",
            "border": 1,
            "border_color": "#D1D5DB",
            "align": "right",
            "valign": "vcenter",
        }),
        "tot_txt": workbook.add_format({
            "font_name": font_base,
            "bold": True,
            "font_size": 9.5,
            "bg_color": "#EDF2F8",
            "font_color": "#1B365D",
            "top": 1,
            "bottom": 2,
            "left": 1,
            "right": 1,
            "border_color": "#1B365D",
            "valign": "vcenter",
        }),
        "tot_int": workbook.add_format({
            "font_name": font_base,
            "bold": True,
            "font_size": 9.5,
            "num_format": "#,##0",
            "bg_color": "#EDF2F8",
            "font_color": "#1B365D",
            "top": 1,
            "bottom": 2,
            "left": 1,
            "right": 1,
            "border_color": "#1B365D",
            "align": "right",
            "valign": "vcenter",
        }),
        "tot_rp": workbook.add_format({
            "font_name": font_base,
            "bold": True,
            "font_size": 9.5,
            "num_format": '_-Rp* #,##0_-;-Rp* #,##0_-;_-Rp* "-"_-;_-@_-',
            "bg_color": "#EDF2F8",
            "font_color": "#1B365D",
            "top": 1,
            "bottom": 2,
            "left": 1,
            "right": 1,
            "border_color": "#1B365D",
            "valign": "vcenter",
        }),
        "tot_pct": workbook.add_format({
            "font_name": font_base,
            "bold": True,
            "font_size": 9.5,
            "num_format": "0.0%",
            "bg_color": "#EDF2F8",
            "font_color": "#1B365D",
            "top": 1,
            "bottom": 2,
            "left": 1,
            "right": 1,
            "border_color": "#1B365D",
            "align": "right",
            "valign": "vcenter",
        }),
        "badge_green": workbook.add_format({
            "font_name": font_base,
            "bold": True,
            "font_size": 9.5,
            "bg_color": "#E2EFDA",
            "font_color": "#1E5631",
            "border": 1,
            "border_color": "#C6E0B4",
            "valign": "vcenter",
        }),
        "badge_blue": workbook.add_format({
            "font_name": font_base,
            "bold": True,
            "font_size": 9.5,
            "bg_color": "#DDEBF7",
            "font_color": "#1B365D",
            "border": 1,
            "border_color": "#BDD7EE",
            "valign": "vcenter",
        }),
        "badge_amber": workbook.add_format({
            "font_name": font_base,
            "bold": True,
            "font_size": 9.5,
            "bg_color": "#FFF2CC",
            "font_color": "#8A5A00",
            "border": 1,
            "border_color": "#FFE699",
            "valign": "vcenter",
        }),
        "badge_orange": workbook.add_format({
            "font_name": font_base,
            "bold": True,
            "font_size": 9.5,
            "bg_color": "#FCE4D6",
            "font_color": "#9C3D00",
            "border": 1,
            "border_color": "#F8CBAD",
            "valign": "vcenter",
        }),
        "badge_red": workbook.add_format({
            "font_name": font_base,
            "bold": True,
            "font_size": 9.5,
            "bg_color": "#FFC7CE",
            "font_color": "#9C0006",
            "border": 1,
            "border_color": "#F4A4AC",
            "valign": "vcenter",
        }),
        "note_empty": workbook.add_format({
            "font_name": font_base,
            "italic": True,
            "font_size": 9.5,
            "font_color": "#6B7280",
            "bg_color": "#F9FAFB",
            "border": 1,
            "border_color": "#E5E7EB",
            "align": "center",
            "valign": "vcenter",
        }),
        "kpi_lbl": lambda bg, fg: workbook.add_format({
            "font_name": font_base,
            "bold": True,
            "font_size": 9,
            "font_color": fg,
            "bg_color": bg,
            "align": "center",
            "valign": "vcenter",
            "top": 2,
            "left": 1,
            "right": 1,
            "border_color": fg,
        }),
        "kpi_val": lambda bg, fg: workbook.add_format({
            "font_name": font_base,
            "bold": True,
            "font_size": 12.5,
            "font_color": fg,
            "bg_color": bg,
            "num_format": '"Rp "#,##0',
            "align": "center",
            "valign": "vcenter",
            "left": 1,
            "right": 1,
            "border_color": fg,
        }),
        "kpi_sub": lambda bg, fg: workbook.add_format({
            "font_name": font_base,
            "font_size": 8.5,
            "font_color": "#374151",
            "bg_color": bg,
            "align": "center",
            "valign": "vcenter",
            "bottom": 1,
            "left": 1,
            "right": 1,
            "border_color": fg,
        }),
    }


def _tier_badge_format(tier_name, st):
    if tier_name.startswith("1."):
        return st["badge_green"]
    if tier_name.startswith("2."):
        return st["badge_blue"]
    if tier_name.startswith("3."):
        return st["badge_amber"]
    if tier_name.startswith("4."):
        return st["badge_orange"]
    return st["badge_red"]


def render_dashboard_sheet(
    workbook,
    all_sheets,
    config_filename="",
    gen_fraud_pattern=None,
    enable_hyperlinks=True,
):
    settings, conf_fraud = load_dashboard_settings(config_filename)
    if gen_fraud_pattern is None:
        gen_fraud_pattern = conf_fraud

    branch_dfs = {}
    branch_meta = {}
    for sheet_name, df_raw in all_sheets.items():
        if str(sheet_name).strip().upper().endswith(" JT"):
            continue
        df_enriched, meta = normalisasi_dan_enrich_df(
            df_raw, sheet_name, settings, gen_fraud_pattern
        )
        if df_enriched is not None and not df_enriched.empty:
            branch_dfs[sheet_name] = df_enriched
            branch_meta[sheet_name] = meta

    if not branch_dfs:
        print("--> [Dashboard] Tidak ada data sheet non-JT yang valid untuk diolah.")
        return None

    df_all = pd.concat(branch_dfs.values(), ignore_index=True)
    ws = workbook.add_worksheet("Dashboard")
    ws.set_tab_color("#1B365D")
    ws.hide_gridlines(2)
    ws.activate()
    ws.set_landscape()
    ws.fit_to_pages(1, 0)

    st = buat_styles(workbook)

    col_widths = {
        0: 34,
        1: 22,
        2: 12,
        3: 13,
        4: 20,
        5: 18,
        6: 18,
        7: 20,
        8: 18,
        9: 20,
        10: 20,
        11: 15,
    }
    for col_idx, width in col_widths.items():
        ws.set_column(col_idx, col_idx, width)

    modes_found = sorted({m["mode_umur"] for m in branch_meta.values()})
    mode_label = (
        "MODE BARU (Umur JT = DPD dari Jatuh Tempo)"
        if modes_found == ["BARU"]
        else (
            "MODE LAMA (Umur JT = Umur Faktur -> Dikonversi ke DPD Riil via TOP)"
            if modes_found == ["LAMA"]
            else "CAMPURAN (MODE BARU & MODE LAMA — Dinormalisasi ke DPD Riil)"
        )
    )
    cutoff_dates = [m["cutoff_date"] for m in branch_meta.values()]
    posisi_tgl = max(cutoff_dates).strftime("%d %b %Y") if cutoff_dates else "-"
    daftar_cabang = ", ".join(branch_dfs.keys())
    fraud_info = gen_fraud_pattern if gen_fraud_pattern else "Tidak aktif"

    ws.set_row(0, 28)
    ws.set_row(1, 18)
    ws.set_row(2, 22)
    ws.merge_range(
        0, 0, 0, 11,
        "DASHBOARD ANALISIS PIUTANG & PROYEKSI ARUS KAS (NON-JT)",
        st["banner_title"],
    )
    ws.merge_range(
        1, 0, 1, 11,
        f"Sumber Data: {len(branch_dfs)} Sheet Non-JT ({daftar_cabang})  |  Metode Terdeteksi: {mode_label}",
        st["banner_sub"],
    )
    ws.merge_range(
        2, 0, 2, 11,
        f"Posisi Data (Cut-Off): {posisi_tgl}   |   Config: {os.path.basename(config_filename) or 'Default'}   |   Filter Fraud: {fraud_info}   |   Dibuat: {datetime.now().strftime('%d %b %Y %H:%M')}",
        st["meta_bar"],
    )

    row = 4

    total_gross = df_all["Sisa_Num"].sum()
    total_faktur = len(df_all)
    total_outlet = df_all["Outlet_Key"].nunique()

    macet_df = df_all[df_all["Tier"] == TIERS_META[4][0]]
    total_macet = macet_df["Sisa_Num"].sum()
    total_aktif = total_gross - total_macet
    total_est_cair = df_all["Est_Cair"].sum()

    uang_segar_df = df_all[
        (df_all["DPD_Riil"] >= -7)
        & (df_all["DPD_Riil"] <= settings["batas_bisa_tertagih"])
        & (~df_all["Is_Legal_Sales"])
    ]
    total_uang_segar = uang_segar_df["Sisa_Num"].sum()

    rawan_sulit_df = df_all[
        df_all["Tier"].isin([TIERS_META[2][0], TIERS_META[3][0]])
    ]
    total_rawan_sulit = rawan_sulit_df["Sisa_Num"].sum()

    dead_weight_df = df_all[df_all["DPD_Riil"] > settings["batas_dead_weight"]]
    total_dead_weight = dead_weight_df["Sisa_Num"].sum()

    kpi_cards = [
        (
            "TOTAL PIUTANG GROSS",
            total_gross,
            f"{total_faktur:,} Faktur | {total_outlet:,} Outlet Unik",
            "#EDF2F8",
            "#1B365D",
        ),
        (
            "PIUTANG AKTIF (NETTO)",
            total_aktif,
            f"{(total_aktif / total_gross * 100 if total_gross else 0):.1f}% dari Gross (Excl. Macet)",
            "#E2EFDA",
            "#1E5631",
        ),
        (
            "ESTIMASI TERTAGIH (WEIGHTED)",
            total_est_cair,
            f"Recovery Rate: {(total_est_cair / total_gross * 100 if total_gross else 0):.1f}%",
            "#DDEBF7",
            "#1D4ED8",
        ),
        (
            "RADAR UANG SEGAR (H-7 s.d. +30 Hr)",
            total_uang_segar,
            f"{len(uang_segar_df):,} Faktur | {uang_segar_df['Outlet_Key'].nunique():,} Outlet",
            "#E0F2FE",
            "#0369A1",
        ),
        (
            "RAWAN & SULIT (DPD 31-180 Hr)",
            total_rawan_sulit,
            f"{(total_rawan_sulit / total_gross * 100 if total_gross else 0):.1f}% | {len(rawan_sulit_df):,} Faktur",
            "#FFF2CC",
            "#9A6700",
        ),
        (
            "MACET / ZONK (>180 Hr & LEGAL)",
            total_macet,
            f"NPL: {(total_macet / total_gross * 100 if total_gross else 0):.1f}% | >1000 Hr: Rp {total_dead_weight:,.0f}",
            "#FCE4D6",
            "#9C0006",
        ),
    ]

    ws.set_row(row, 18)
    ws.set_row(row + 1, 26)
    ws.set_row(row + 2, 17)
    for idx, (lbl, val, sub, bg, fg) in enumerate(kpi_cards):
        c1 = idx * 2
        c2 = c1 + 1
        ws.merge_range(row, c1, row, c2, lbl, st["kpi_lbl"](bg, fg))
        ws.merge_range(row + 1, c1, row + 1, c2, val, st["kpi_val"](bg, fg))
        ws.merge_range(row + 2, c1, row + 2, c2, sub, st["kpi_sub"](bg, fg))

    row += 4

    ws.set_row(row, 22)
    ws.merge_range(
        row, 0, row, 11,
        "1. KLASIFIKASI KOLEKTIBILITAS PIUTANG & ESTIMASI PENCAIRAN (KONSOLIDASI AREA)",
        st["sec_header"],
    )
    row += 1

    tier_headers = [
        "Kelas Kolektibilitas",
        "Kriteria DPD Riil",
        "Jml Faktur",
        "Jml Outlet",
        "Total Piutang (Rp)",
        "Porsi (%)",
        "Bobot Est.",
        "Estimasi Tertagih (Rp)",
    ]
    ws.set_row(row, 24)
    for c_idx, h in enumerate(tier_headers):
        ws.write(row, c_idx, h, st["tbl_hdr"])
    ws.merge_range(row, 8, row, 11, "Rekomendasi Strategi Penagihan", st["tbl_hdr"])
    row += 1

    tier_start_row = row
    tier_summary = hitung_ringkasan_tier(df_all, settings)
    for item in tier_summary:
        ws.set_row(row, 20)
        ws.write(row, 0, item["tier"], _tier_badge_format(item["tier"], st))
        ws.write(row, 1, item["kriteria"], st["txt_c"])
        ws.write(row, 2, item["faktur"], st["int"])
        ws.write(row, 3, item["outlet"], st["int"])
        ws.write(row, 4, item["nilai"], st["rp"])
        ws.write(row, 5, item["porsi"], st["pct"])
        ws.write(row, 6, item["bobot"], st["pct"])
        ws.write(row, 7, item["est_cair"], st["rp"])
        ws.merge_range(row, 8, row, 11, item["aksi"], st["txt_wrap"])
        row += 1
    tier_end_row = row - 1

    ws.set_row(row, 21)
    ws.write(row, 0, "GRAND TOTAL KONSOLIDASI", st["tot_txt"])
    ws.write(row, 1, "Seluruh Sheet Non-JT", st["tot_txt"])
    ws.write_formula(
        row, 2, f"=SUM(C{tier_start_row + 1}:C{tier_end_row + 1})", st["tot_int"], total_faktur
    )
    ws.write(row, 3, total_outlet, st["tot_int"])
    ws.write_formula(
        row, 4, f"=SUM(E{tier_start_row + 1}:E{tier_end_row + 1})", st["tot_rp"], total_gross
    )
    ws.write(row, 5, 1.0 if total_gross > 0 else 0.0, st["tot_pct"])
    ws.write(
        row, 6, (total_est_cair / total_gross) if total_gross > 0 else 0.0, st["tot_pct"]
    )
    ws.write_formula(
        row, 7, f"=SUM(H{tier_start_row + 1}:H{tier_end_row + 1})", st["tot_rp"], total_est_cair
    )
    ws.merge_range(
        row, 8, row, 11,
        "Catatan: Jml Outlet di Grand Total adalah outlet unik lintas kelas.",
        st["tot_txt"],
    )
    row += 2

    ws.set_row(row, 20)
    ws.merge_range(
        row, 0, row, 5,
        "Rincian Sub-Kategori Piutang Macet / Zonk (Dikeluarkan dari Proyeksi Uang Segar)",
        st["sub_title"],
    )
    sub_macet_header_row = row + 1
    ws.set_row(sub_macet_header_row, 22)
    ws.merge_range(sub_macet_header_row, 0, sub_macet_header_row, 1, "Sub-Kategori Macet / Zonk", st["tbl_hdr"])
    ws.write(sub_macet_header_row, 2, "Jml Faktur", st["tbl_hdr"])
    ws.write(sub_macet_header_row, 3, "Jml Outlet", st["tbl_hdr"])
    ws.write(sub_macet_header_row, 4, "Total Piutang (Rp)", st["tbl_hdr"])
    ws.write(sub_macet_header_row, 5, "% dari Gross", st["tbl_hdr"])

    sub_macet_list = hitung_sub_macet(df_all, settings)
    cur_sub_row = sub_macet_header_row + 1
    for sm in sub_macet_list:
        ws.set_row(cur_sub_row, 19)
        ws.merge_range(cur_sub_row, 0, cur_sub_row, 1, sm["label"], st["txt"])
        ws.write(cur_sub_row, 2, sm["faktur"], st["int"])
        ws.write(cur_sub_row, 3, sm["outlet"], st["int"])
        ws.write(cur_sub_row, 4, sm["nilai"], st["rp"])
        ws.write(
            cur_sub_row, 5,
            (sm["nilai"] / total_gross) if total_gross > 0 else 0.0,
            st["pct"],
        )
        cur_sub_row += 1

    chart_tier = workbook.add_chart({"type": "column"})
    chart_tier.add_series({
        "name": "Total Piutang (Rp)",
        "categories": ["Dashboard", tier_start_row, 0, tier_end_row, 0],
        "values": ["Dashboard", tier_start_row, 4, tier_end_row, 4],
        "fill": {"color": "#2F5597"},
    })
    chart_tier.add_series({
        "name": "Estimasi Tertagih (Rp)",
        "categories": ["Dashboard", tier_start_row, 0, tier_end_row, 0],
        "values": ["Dashboard", tier_start_row, 7, tier_end_row, 7],
        "fill": {"color": "#70AD47"},
    })
    chart_tier.set_title({"name": "Total Piutang vs Estimasi Tertagih per Kelas"})
    chart_tier.set_legend({"position": "bottom"})
    chart_tier.set_y_axis({"num_format": '#,##0,, "Jt"'})
    chart_tier.set_size({"width": 660, "height": 265})
    ws.insert_chart(row, 6, chart_tier)

    row = max(cur_sub_row + 1, row + 15)

    ws.set_row(row, 22)
    ws.merge_range(
        row, 0, row, 11,
        "2. PERBANDINGAN KINERJA & KESEHATAN PIUTANG PER SHEET / CABANG (NON-JT)",
        st["sec_header"],
    )
    row += 1

    branch_headers = [
        "Nama Sheet / Cabang",
        "Mode Data",
        "Jml Faktur",
        "Jml Outlet",
        "Total Gross (Rp)",
        "1. Lancar (<=0)",
        "2. Bisa Tertagih (1-30)",
        "3. Rawan (31-60)",
        "4. Sulit (61-180)",
        "5. Macet / Zonk (>180)",
        "Estimasi Cair (Rp)",
        "Rasio NPL (%)",
    ]
    ws.set_row(row, 26)
    for c_idx, h in enumerate(branch_headers):
        ws.write(row, c_idx, h, st["tbl_hdr"])
    row += 1

    mat_start_row = row
    for b_name, b_df in branch_dfs.items():
        ws.set_row(row, 20)
        b_tot = b_df["Sisa_Num"].sum()
        b_t1 = b_df.loc[b_df["Tier"] == TIERS_META[0][0], "Sisa_Num"].sum()
        b_t2 = b_df.loc[b_df["Tier"] == TIERS_META[1][0], "Sisa_Num"].sum()
        b_t3 = b_df.loc[b_df["Tier"] == TIERS_META[2][0], "Sisa_Num"].sum()
        b_t4 = b_df.loc[b_df["Tier"] == TIERS_META[3][0], "Sisa_Num"].sum()
        b_t5 = b_df.loc[b_df["Tier"] == TIERS_META[4][0], "Sisa_Num"].sum()
        b_est = b_df["Est_Cair"].sum()
        b_npl = (b_t5 / b_tot) if b_tot > 0 else 0.0

        if enable_hyperlinks:
            safe_sheet = b_name.replace("'", "''")
            ws.write_url(
                row, 0, f"internal:'{safe_sheet}'!A1", st["link_branch"], string=b_name
            )
        else:
            ws.write(row, 0, b_name, st["txt_bold"])

        ws.write(row, 1, f"Mode {branch_meta[b_name]['mode_umur']}", st["txt_c"])
        ws.write(row, 2, len(b_df), st["int"])
        ws.write(row, 3, b_df["Outlet_Key"].nunique(), st["int"])
        ws.write(row, 4, b_tot, st["rp"])
        ws.write(row, 5, b_t1, st["rp"])
        ws.write(row, 6, b_t2, st["rp"])
        ws.write(row, 7, b_t3, st["rp"])
        ws.write(row, 8, b_t4, st["rp"])
        ws.write(row, 9, b_t5, st["rp"])
        ws.write(row, 10, b_est, st["rp"])
        ws.write(row, 11, b_npl, st["badge_red"] if b_npl >= 0.25 else st["pct"])
        row += 1
    mat_end_row = row - 1

    ws.set_row(row, 21)
    ws.write(row, 0, "TOTAL SEMUA CABANG", st["tot_txt"])
    ws.write(row, 1, f"{len(branch_dfs)} Sheet", st["tot_txt"])
    ws.write_formula(row, 2, f"=SUM(C{mat_start_row + 1}:C{mat_end_row + 1})", st["tot_int"], total_faktur)
    ws.write(row, 3, total_outlet, st["tot_int"])
    for col_i, col_let in [(4, "E"), (5, "F"), (6, "G"), (7, "H"), (8, "I"), (9, "J"), (10, "K")]:
        ws.write_formula(
            row, col_i,
            f"=SUM({col_let}{mat_start_row + 1}:{col_let}{mat_end_row + 1})",
            st["tot_rp"],
        )
    ws.write_formula(
        row, 11,
        f"=IF(E{row + 1}=0,0,J{row + 1}/E{row + 1})",
        st["tot_pct"],
        (total_macet / total_gross) if total_gross > 0 else 0.0,
    )
    row += 2

    chart_branch = workbook.add_chart({"type": "column", "subtype": "stacked"})
    series_cfg = [
        (5, "1. Lancar (<=0)", "#70AD47"),
        (6, "2. Bisa Tertagih (1-30)", "#4472C4"),
        (7, "3. Rawan (31-60)", "#FFC000"),
        (8, "4. Sulit (61-180)", "#ED7D31"),
        (9, "5. Macet / Zonk (>180)", "#C00000"),
    ]
    for col_idx, s_name, s_color in series_cfg:
        chart_branch.add_series({
            "name": s_name,
            "categories": ["Dashboard", mat_start_row, 0, mat_end_row, 0],
            "values": ["Dashboard", mat_start_row, col_idx, mat_end_row, col_idx],
            "fill": {"color": s_color},
        })
    chart_branch.set_title({"name": "Struktur Kolektibilitas Piutang per Cabang / Sheet"})
    chart_branch.set_legend({"position": "bottom"})
    chart_branch.set_y_axis({"num_format": '#,##0,, "Jt"'})
    chart_branch.set_size({"width": 980, "height": 270})
    ws.insert_chart(row, 0, chart_branch)

    row += 15

    ws.set_row(row, 22)
    ws.merge_range(
        row, 0, row, 11,
        "3. DEEP-DIVE DATA MINING & PRIORITAS PENAGIHAN PER CABANG / SHEET",
        st["sec_header"],
    )
    row += 2

    for idx_b, (b_name, b_df) in enumerate(branch_dfs.items(), start=1):
        b_meta = branch_meta[b_name]
        b_gross = b_df["Sisa_Num"].sum()
        b_est = b_df["Est_Cair"].sum()
        b_macet = b_df.loc[b_df["Tier"] == TIERS_META[4][0], "Sisa_Num"].sum()
        b_npl = (b_macet / b_gross * 100) if b_gross > 0 else 0.0

        ws.set_row(row, 24)
        ws.merge_range(
            row, 0, row, 11,
            f"CABANG [{idx_b}/{len(branch_dfs)}]: {b_name.upper()}   |   Mode {b_meta['mode_umur']} (Cut-Off: {b_meta['cutoff_date'].strftime('%d %b %Y')})   |   Gross: Rp {b_gross:,.0f}   |   Est. Cair: Rp {b_est:,.0f}   |   NPL: {b_npl:.1f}%",
            st["branch_banner"],
        )
        row += 1

        ws.set_row(row, 20)
        ws.merge_range(
            row, 0, row, 11,
            f"[{b_name}] A. Klasifikasi Kolektibilitas, Estimasi Tertagih & Sub-Breakdown Macet",
            st["sub_title"],
        )
        row += 1

        ws.set_row(row, 22)
        for c_idx, h in enumerate(tier_headers):
            ws.write(row, c_idx, h, st["tbl_hdr"])
        ws.merge_range(row, 8, row, 9, "Sub-Kategori Macet / Zonk", st["tbl_hdr"])
        ws.write(row, 10, "Nilai Macet (Rp)", st["tbl_hdr"])
        ws.write(row, 11, "Faktur / NOA", st["tbl_hdr"])
        row += 1

        b_tier_start = row
        b_tiers = hitung_ringkasan_tier(b_df, settings)
        b_sub_macet = hitung_sub_macet(b_df, settings)

        for i_t, item in enumerate(b_tiers):
            ws.set_row(row, 19)
            ws.write(row, 0, item["tier"], _tier_badge_format(item["tier"], st))
            ws.write(row, 1, item["kriteria"], st["txt_c"])
            ws.write(row, 2, item["faktur"], st["int"])
            ws.write(row, 3, item["outlet"], st["int"])
            ws.write(row, 4, item["nilai"], st["rp"])
            ws.write(row, 5, item["porsi"], st["pct"])
            ws.write(row, 6, item["bobot"], st["pct"])
            ws.write(row, 7, item["est_cair"], st["rp"])

            if i_t < len(b_sub_macet):
                sm = b_sub_macet[i_t]
                ws.merge_range(row, 8, row, 9, sm["label"], st["txt"])
                ws.write(row, 10, sm["nilai"], st["rp"])
                ws.write(row, 11, f"{sm['faktur']} fkt / {sm['outlet']} NOA", st["txt_c"])
            else:
                ws.merge_range(row, 8, row, 11, "", st["note_empty"])
            row += 1
        b_tier_end = row - 1

        ws.set_row(row, 20)
        ws.write(row, 0, f"TOTAL {b_name.upper()}", st["tot_txt"])
        ws.write(row, 1, f"TOP Median: {b_meta['median_top']} Hr", st["tot_txt"])
        ws.write_formula(row, 2, f"=SUM(C{b_tier_start + 1}:C{b_tier_end + 1})", st["tot_int"], len(b_df))
        ws.write(row, 3, b_df["Outlet_Key"].nunique(), st["tot_int"])
        ws.write_formula(row, 4, f"=SUM(E{b_tier_start + 1}:E{b_tier_end + 1})", st["tot_rp"], b_gross)
        ws.write(row, 5, 1.0 if b_gross > 0 else 0.0, st["tot_pct"])
        ws.write(row, 6, (b_est / b_gross) if b_gross > 0 else 0.0, st["tot_pct"])
        ws.write_formula(row, 7, f"=SUM(H{b_tier_start + 1}:H{b_tier_end + 1})", st["tot_rp"], b_est)
        ws.merge_range(row, 8, row, 9, "Total Macet / Zonk", st["tot_txt"])
        ws.write(row, 10, b_macet, st["tot_rp"])
        ws.write(
            row, 11,
            f"{(b_macet / b_gross * 100 if b_gross else 0):.1f}% NPL",
            st["tot_txt"],
        )
        row += 2

        ws.set_row(row, 20)
        ws.merge_range(
            row, 0, row, 5,
            f"[{b_name}] B. Radar Uang Segar (Jendela Jatuh Tempo & Hot Collection)",
            st["sub_title"],
        )
        ws.merge_range(
            row, 6, row, 11,
            f"[{b_name}] C. Profil Kesehatan Outlet & Sinyal Pembayaran Parsial",
            st["sub_title"],
        )
        row += 1

        ws.set_row(row, 22)
        ws.merge_range(row, 0, row, 1, "Jendela Waktu Penagihan", st["tbl_hdr"])
        ws.write(row, 2, "Faktur", st["tbl_hdr"])
        ws.write(row, 3, "Outlet", st["tbl_hdr"])
        ws.write(row, 4, "Nilai Piutang (Rp)", st["tbl_hdr"])
        ws.write(row, 5, "% Cabang", st["tbl_hdr"])

        ws.merge_range(row, 6, row, 8, "Segmen Perilaku Outlet / Status Pembayaran", st["tbl_hdr"])
        ws.write(row, 9, "Outlet / Faktur", st["tbl_hdr"])
        ws.write(row, 10, "Nilai Piutang (Rp)", st["tbl_hdr"])
        ws.write(row, 11, "% Cabang", st["tbl_hdr"])
        row += 1

        radar_rows = hitung_radar_uang_segar(b_df)
        profil_rows, parsial_rows = hitung_profil_outlet_dan_parsial(b_df, settings)
        right_rows = [
            (p["status"], f"{p['outlet']} NOA ({p['faktur']} fkt)", p["nilai"])
            for p in profil_rows
        ] + [
            (pr["label"], f"{pr['faktur']} fkt ({pr['outlet']} NOA)", pr["nilai"])
            for pr in parsial_rows
        ]

        max_side = max(len(radar_rows), len(right_rows))
        for i_s in range(max_side):
            ws.set_row(row, 19)
            if i_s < len(radar_rows):
                rr = radar_rows[i_s]
                ws.merge_range(row, 0, row, 1, rr["label"], st["txt"])
                ws.write(row, 2, rr["faktur"], st["int"])
                ws.write(row, 3, rr["outlet"], st["int"])
                ws.write(row, 4, rr["nilai"], st["rp"])
                ws.write(row, 5, (rr["nilai"] / b_gross) if b_gross > 0 else 0.0, st["pct"])
            else:
                ws.merge_range(row, 0, row, 5, "", st["note_empty"])

            if i_s < len(right_rows):
                lbl_r, cnt_r, val_r = right_rows[i_s]
                fmt_r = (
                    st["badge_amber"]
                    if "Leverage Tinggi" in lbl_r
                    else (st["badge_blue"] if "Parsial" in lbl_r else st["txt"])
                )
                ws.merge_range(row, 6, row, 8, lbl_r, fmt_r)
                ws.write(row, 9, cnt_r, st["txt_c"])
                ws.write(row, 10, val_r, st["rp"])
                ws.write(row, 11, (val_r / b_gross) if b_gross > 0 else 0.0, st["pct"])
            else:
                ws.merge_range(row, 6, row, 11, "", st["note_empty"])
            row += 1
        row += 1

        ws.set_row(row, 20)
        ws.merge_range(
            row, 0, row, 11,
            f"[{b_name}] D. Top 10 Quick-Win Target Uang Segar (DPD -7 s.d. +30 Hari — Non-Legal)",
            st["sub_title"],
        )
        row += 1

        ws.set_row(row, 22)
        ws.write(row, 0, "Nama Outlet / Pelanggan", st["tbl_hdr"])
        ws.write(row, 1, "Kode Pelanggan", st["tbl_hdr"])
        ws.merge_range(row, 2, row, 4, "Nama Sales", st["tbl_hdr"])
        ws.write(row, 5, "Jml Faktur", st["tbl_hdr"])
        ws.write(row, 6, "DPD Maks (Hr)", st["tbl_hdr"])
        ws.merge_range(row, 7, row, 8, "Nilai Target Cepat Cair (Rp)", st["tbl_hdr"])
        ws.merge_range(row, 9, row, 11, "Status / Catatan Penagihan", st["tbl_hdr"])
        row += 1

        qw_df = hitung_quick_win_top10(b_df, settings)
        if qw_df.empty:
            ws.set_row(row, 19)
            ws.merge_range(
                row, 0, row, 11,
                "Tidak ada faktur dalam jendela Quick-Win (DPD -7 s.d. +30 hari) pada cabang ini.",
                st["note_empty"],
            )
            row += 1
        else:
            for _, r_qw in qw_df.iterrows():
                ws.set_row(row, 19)
                ws.write(row, 0, r_qw["Outlet"], st["txt"])
                ws.write(row, 1, r_qw["Kode"], st["txt_c"])
                ws.merge_range(row, 2, row, 4, r_qw["Sales"], st["txt"])
                ws.write(row, 5, int(r_qw["Jml_Faktur"]), st["int"])
                ws.write(row, 6, int(r_qw["DPD_Max"]), st["int_c"])
                ws.merge_range(row, 7, row, 8, float(r_qw["Total_Sisa"]), st["rp"])
                ws.merge_range(row, 9, row, 11, r_qw["Keterangan"], st["txt"])
                row += 1
        row += 1

        multi_df, zonk_sales_df = hitung_risiko_multi_sales_dan_sales_zonk(b_df, settings)

        ws.set_row(row, 20)
        ws.merge_range(
            row, 0, row, 5,
            f"[{b_name}] E. Deteksi Eksposur Ganda (1 Outlet di >1 Sales)",
            st["sub_title"],
        )
        ws.merge_range(
            row, 6, row, 11,
            f"[{b_name}] F. Deteksi Sales Zonk / Ex-Sales / Akun Legal",
            st["sub_title"],
        )
        row += 1

        ws.set_row(row, 22)
        ws.write(row, 0, "Nama Outlet", st["tbl_hdr"])
        ws.merge_range(row, 1, row, 2, "Daftar Sales Terkait", st["tbl_hdr"])
        ws.write(row, 3, "DPD Maks", st["tbl_hdr"])
        ws.write(row, 4, "Total Eksposur (Rp)", st["tbl_hdr"])
        ws.write(row, 5, "Overdue >60 Hr", st["tbl_hdr"])

        ws.merge_range(row, 6, row, 7, "Nama Penjual / Akun", st["tbl_hdr"])
        ws.write(row, 8, "Faktur / NOA", st["tbl_hdr"])
        ws.write(row, 9, "DPD Tertua", st["tbl_hdr"])
        ws.write(row, 10, "Total Saldo (Rp)", st["tbl_hdr"])
        ws.write(row, 11, "Kategori", st["tbl_hdr"])
        row += 1

        max_risk = max(len(multi_df), len(zonk_sales_df), 1)
        for i_r in range(max_risk):
            ws.set_row(row, 19)
            if len(multi_df) == 0 and i_r == 0:
                ws.merge_range(
                    row, 0, row, 5,
                    "Bersih — Tidak ada outlet dengan eksposur lintas sales.",
                    st["note_empty"],
                )
            elif i_r < len(multi_df):
                rm = multi_df.iloc[i_r]
                ws.write(row, 0, rm["Outlet"], st["txt"])
                ws.merge_range(row, 1, row, 2, rm["Daftar_Sales"], st["txt"])
                ws.write(row, 3, int(rm["DPD_Max"]), st["int_c"])
                ws.write(row, 4, float(rm["Total_Eksposur"]), st["rp"])
                ws.write(row, 5, float(rm["Total_Overdue_60"]), st["rp"])
            else:
                ws.merge_range(row, 0, row, 5, "", st["note_empty"])

            if len(zonk_sales_df) == 0 and i_r == 0:
                ws.merge_range(
                    row, 6, row, 11,
                    "Bersih — Tidak ada sales 100% macet atau akun legal.",
                    st["note_empty"],
                )
            elif i_r < len(zonk_sales_df):
                rz = zonk_sales_df.iloc[i_r]
                ws.merge_range(row, 6, row, 7, rz["Sales_Display"], st["badge_red"])
                ws.write(
                    row, 8,
                    f"{int(rz['Jml_Faktur'])} fkt / {int(rz['Jml_Outlet'])} NOA",
                    st["txt_c"],
                )
                ws.write(row, 9, f"{int(rz['DPD_Max']):,} hr", st["txt_c"])
                ws.write(row, 10, float(rz["Total_Sisa"]), st["rp"])
                ws.write(row, 11, rz["Status"], st["txt"])
            else:
                ws.merge_range(row, 6, row, 11, "", st["note_empty"])
            row += 1

        row += 2

    print(
        f"--> [Dashboard] SUKSES membangun sheet 'Dashboard' untuk"
        f" {len(branch_dfs)} sheet non-JT ({daftar_cabang})."
    )
    return ws


def jalankan_standalone(
    input_file="cleandepotemp.xlsx",
    output_file="Dashboard_Preview.xlsx",
    config_file="customized.conf",
):
    print(f"--> [Dashboard Standalone] Membaca sumber: {input_file}...")
    if not os.path.exists(input_file):
        print(f"--> Error: File '{input_file}' tidak ditemukan.")
        return

    all_sheets = baca_excel_adaptif(input_file, sheet_name=None)
    with pd.ExcelWriter(output_file, engine="xlsxwriter") as writer:
        render_dashboard_sheet(
            workbook=writer.book,
            all_sheets=all_sheets,
            config_filename=config_file,
            enable_hyperlinks=False,
        )
    print(f"--> [Dashboard Standalone] File tersimpan di: {output_file}")


if __name__ == "__main__":
    conf = sys.argv[1] if len(sys.argv) > 1 else "customized.conf"
    inp = sys.argv[2] if len(sys.argv) > 2 else "cleandepotemp.xlsx"
    out = sys.argv[3] if len(sys.argv) > 3 else "Dashboard_Preview.xlsx"
    jalankan_standalone(inp, out, conf)