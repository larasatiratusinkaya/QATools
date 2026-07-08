import streamlit as st
import pandas as pd
import numpy as np
import os
import re
from io import BytesIO
from datetime import datetime
import pytz

# Setup page config
st.set_page_config(
    page_title="SEKI QA Tools",
    page_icon="🔍",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom styles for premium look
st.markdown("""
    <style>
    .main-title {
        font-size: 2.5rem;
        font-weight: 800;
        color: #1E3A8A;
        margin-bottom: 0.5rem;
    }
    .subtitle {
        font-size: 1.1rem;
        color: #4B5563;
        margin-bottom: 2rem;
    }
    .stButton>button {
        background-color: #1E3A8A;
        color: white;
        border-radius: 6px;
        font-weight: 600;
    }
    .stButton>button:hover {
        background-color: #3B82F6;
        color: white;
    }
    </style>
""", unsafe_allow_html=True)

st.markdown('<div class="main-title">🔍 SEKI QA Tools</div>', unsafe_allow_html=True)
st.markdown('<div class="subtitle">Horizontal Consistency & Kewajaran Checks for SEKI Table Data</div>', unsafe_allow_html=True)

# -----------------------------------------------------------------------------
# HELPER FUNCTIONS (adapted from copy_of_tools_qa_horizontal.py)
# -----------------------------------------------------------------------------

def detect_table_code(df_raw):
    pattern = r'[A-Z]+\.\d+'
    for row in df_raw.itertuples(index=False):
        for cell in row:
            if pd.isna(cell):
                continue
            text = str(cell)
            match = re.search(pattern, text)
            if match:
                return match.group()
    return None

def find_header_row(df_raw):
    keywords = ['Jan', 'Feb', 'Mar', 'Q1', 'Q2', 'Q3', 'Q4']
    for idx, row in df_raw.iterrows():
        row_text = " ".join([str(x) for x in row])
        count = sum(k in row_text for k in keywords)
        if count >= 2:
            return idx
    return None

def is_period(col):
    col = str(col).strip()
    if re.fullmatch(r"\d{4}", col):
        return True
    if re.match(r"Q[1-4]", col):
        return True
    months = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']
    if any(col.startswith(m) for m in months):
        return True
    return False

def build_year_map(periods, years):
    n = len(periods)
    block_starts = []
    for i in range(n):
        val = periods.iloc[i]
        if pd.isna(val):
            continue
        v = str(val).strip().replace("*", "")
        if v == "Q1" or v == "Jan":
            block_starts.append(i)

    if not block_starts:
        return {}

    block_ranges = []
    for idx, start in enumerate(block_starts):
        end = block_starts[idx + 1] if idx + 1 < len(block_starts) else n
        block_ranges.append((start, end))

    year_map = {}
    for start, end in block_ranges:
        found_year = None
        for i in range(start, end):
            yv = years.iloc[i]
            if pd.notna(yv):
                try:
                    found_year = str(int(float(yv)))
                    break
                except (ValueError, TypeError):
                    continue
        for i in range(start, end):
            year_map[i] = found_year

    return year_map

def process_file(file_obj):
    try:
        xls = pd.ExcelFile(file_obj)
        # Read the last sheet
        sheet_name = xls.sheet_names[-1]
        raw = pd.read_excel(file_obj, sheet_name=sheet_name, header=None)
        
        table_code = detect_table_code(raw)
        if table_code is None:
            return None, f"Table code tidak ditemukan di sheet '{sheet_name}'"

        period_row = find_header_row(raw)
        if period_row is None:
            return None, f"Header periode tidak ditemukan di sheet '{sheet_name}'"

        year_row = period_row - 1
        years = raw.iloc[year_row].copy()
        periods = raw.iloc[period_row].copy()

        year_map = build_year_map(periods, years)
        new_cols = []

        for col_idx in range(len(raw.columns)):
            if col_idx == 0:
                new_cols.append("No")
                continue
            if col_idx == 2:
                new_cols.append("Label")
                continue

            p = periods.iloc[col_idx]
            year = year_map.get(col_idx)

            if pd.notna(p):
                p_str = str(p).strip()
                p_clean = p_str.replace("*", "")

                if re.fullmatch(r"Q[1-4]", p_clean) or p_clean[:3] in ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']:
                    if year:
                        new_cols.append(f"{year}_{p_str}")
                    else:
                        new_cols.append(f"COL_{col_idx}")
                else:
                    try:
                        year_from_p = int(float(p_clean))
                        new_cols.append(str(year_from_p))
                    except ValueError:
                        if year:
                            new_cols.append(str(year))
                        else:
                            new_cols.append(f"COL_{col_idx}")
            else:
                if year:
                    new_cols.append(str(year))
                else:
                    new_cols.append(f"COL_{col_idx}")

        df = raw.iloc[period_row + 1:].copy()
        df.columns = new_cols
        df.reset_index(drop=True, inplace=True)
        df = df[df["No"].notna()]

        return (table_code, df), None
    except Exception as e:
        return None, str(e)

def is_numeric(x):
    try:
        float(str(x).replace(",", ""))
        return True
    except:
        return False

def clean_dataframe(df, min_year=2010):
    df = df.dropna(axis=1, how="all")
    
    seen = set()
    new_cols = []
    for idx, col in enumerate(df.columns):
        if col in seen:
            new_cols.append(f"COL_{idx}")
        else:
            seen.add(col)
            new_cols.append(col)
    df.columns = new_cols

    keep_cols = []
    for col in df.columns:
        if col in ["No", "Label"]:
            keep_cols.append(col)
            continue
        numeric_ratio = df[col].apply(is_numeric).mean()
        if numeric_ratio < 0.5:
            continue
        keep_cols.append(col)

    df = df[keep_cols]

    keep_cols2 = []
    for col in df.columns:
        if col in ["No", "Label"]:
            keep_cols2.append(col)
            continue
        match = re.match(r"(\d{4})", str(col))
        if match and int(match.group(1)) >= min_year:
            keep_cols2.append(col)

    return df[keep_cols2]

def melt_table(df):
    id_cols = ["Tabel", "No", "Label"]
    value_cols = [c for c in df.columns if c not in id_cols]
    long_df = df.melt(
        id_vars=id_cols,
        value_vars=value_cols,
        var_name="Periode",
        value_name="Nilai"
    )
    return long_df

def split_period(long_df):
    long_df = long_df.copy()
    long_df["Periode"] = long_df["Periode"].astype(str).str.replace("*", "", regex=False)
    long_df["Tahun"] = long_df["Periode"].str.extract(r"(\d{4})")
    long_df["Subperiode"] = long_df["Periode"].str.extract(r"_(.*)")
    long_df["Subperiode"] = long_df["Subperiode"].fillna("YEAR")
    return long_df

# -----------------------------------------------------------------------------
# CHECK LOGIC
# -----------------------------------------------------------------------------

def horizontal_check(long_df, tolerance=0.1):
    results = []
    for (tabel_val, no, year), grp in long_df.groupby(["Tabel", "No", "Tahun"]):
        label = grp["Label"].iloc[0]
        rule_ref = grp["Horizontal_Check"].iloc[0]
        if pd.isna(rule_ref):
            continue

        rule_ref = str(rule_ref).strip().upper()

        year_rows = grp[grp["Subperiode"] == "YEAR"]
        if len(year_rows) == 0:
            continue
        year_value = pd.to_numeric(year_rows["Nilai"], errors="coerce").iloc[0]

        detail = grp[grp["Subperiode"] != "YEAR"].copy()
        detail["Nilai"] = pd.to_numeric(detail["Nilai"], errors="coerce")
        detail = detail[detail["Nilai"].notna()]
        if len(detail) == 0:
            continue

        if rule_ref == "SUM":
            check_value = detail["Nilai"].sum()
        elif rule_ref == "AVERAGE":
            check_value = detail["Nilai"].mean()
        elif rule_ref == "LAST":
            check_value = detail["Nilai"].iloc[-1]
        else:
            continue

        diff = abs(check_value - year_value)
        status = "OK" if diff <= tolerance else "SELISIH"

        results.append({
            "Tabel": tabel_val,
            "No": no,
            "Label": label,
            "Tahun": year,
            "Rule": rule_ref,
            "Nilai_Tahunan": float(year_value),
            "Nilai_Check": float(check_value),
            "Diff": float(diff),
            "Status": status,
        })

    return pd.DataFrame(results)

# Consistency Check helpers
MONTH_ORDER = {
    'Jan': 1, 'Feb': 2, 'Mar': 3, 'Apr': 4,
    'May': 5, 'Jun': 6, 'Jul': 7, 'Aug': 8,
    'Sep': 9, 'Oct': 10, 'Nov': 11, 'Dec': 12
}
QUARTER_ORDER = {'Q1': 1, 'Q2': 2, 'Q3': 3, 'Q4': 4}

def get_month_num(s):
    return MONTH_ORDER.get(str(s).strip()[:3], None) if pd.notna(s) else None

def get_quarter_num(s):
    return QUARTER_ORDER.get(str(s).strip()[:2], None) if pd.notna(s) else None

def _make_growth_records(long_df, min_years):
    records = []
    def make_rec(row_curr, row_prev, check_type):
        prev, curr = row_prev["Nilai"], row_curr["Nilai"]
        if prev == 0 or pd.isna(prev) or pd.isna(curr):
            return None
        rate = (curr - prev) / abs(prev)
        return {
            "Tabel": row_curr["Tabel"],
            "No": row_curr["No"],
            "Label": row_curr["Label"],
            "Tahun": int(row_curr["Tahun"]),
            "Subperiode": row_curr["Subperiode"],
            "Check_Type": check_type,
            "Nilai_Curr": curr,
            "Nilai_Prev": prev,
            "Growth_Rate": round(rate, 6),
            "_rate": rate,
        }

    # YoY
    for (tabel, no, label, subperiode), grp in long_df.groupby(["Tabel","No","Label","Subperiode"]):
        grp = grp.sort_values("Tahun").reset_index(drop=True)
        grp = grp[grp["Nilai"].notna()]
        if len(grp) < min_years:
            continue
        for i in range(1, len(grp)):
            rec = make_rec(grp.iloc[i], grp.iloc[i-1], "YoY")
            if rec:
                records.append(rec)
                
    # MoM
    long_df["_mnum"] = long_df["Subperiode"].apply(get_month_num)
    for (tabel, no, label, tahun), grp in long_df[long_df["_mnum"].notna()].groupby(["Tabel","No","Label","Tahun"]):
        grp = grp.sort_values("_mnum").reset_index(drop=True)
        grp = grp[grp["Nilai"].notna()]
        if len(grp) < 2:
            continue
        for i in range(1, len(grp)):
            rec = make_rec(grp.iloc[i], grp.iloc[i-1], "MoM")
            if rec:
                records.append(rec)

    # QoQ
    long_df["_qnum"] = long_df["Subperiode"].apply(get_quarter_num)
    for (tabel, no, label, tahun), grp in long_df[long_df["_qnum"].notna()].groupby(["Tabel","No","Label","Tahun"]):
        grp = grp.sort_values("_qnum").reset_index(drop=True)
        grp = grp[grp["Nilai"].notna()]
        if len(grp) < 2:
            continue
        for i in range(1, len(grp)):
            rec = make_rec(grp.iloc[i], grp.iloc[i-1], "QoQ")
            if rec:
                records.append(rec)

    return records

def compute_growth_rates(long_df, check_types=None, z_thresh=2.5, auto_thresh=False, percentile=95, min_years=5):
    long_df = long_df.copy()
    long_df["Nilai"] = pd.to_numeric(long_df["Nilai"], errors="coerce")
    long_df["Tahun"] = pd.to_numeric(long_df["Tahun"], errors="coerce")

    records = _make_growth_records(long_df, min_years)
    if not records:
        return pd.DataFrame()

    df = pd.DataFrame(records)
    if check_types:
        df = df[df["Check_Type"].isin(check_types)]

    def flag_z(grp):
        rates = grp["_rate"]
        if rates.std() == 0 or len(rates) < 3:
            grp["Score"] = np.nan
            grp["Threshold_Used"] = np.nan
            grp["Flag"] = False
            return grp
        z = (rates - rates.mean()) / rates.std()
        grp["Score"] = z
        thresh = z.abs().quantile(percentile / 100) if auto_thresh else z_thresh
        grp["Threshold_Used"] = thresh
        grp["Flag"] = z.abs() > thresh
        return grp

    df = (df.groupby(["Tabel","No","Label","Subperiode","Check_Type"], group_keys=False)
            .apply(flag_z).drop(columns=["_rate"]))
    df["Metode"] = "Z-Score"
    return df

def compute_modified_zscore(long_df, check_types=None, mod_z_thresh=3.5, auto_thresh=False, percentile=95, min_years=5):
    long_df = long_df.copy()
    long_df["Nilai"] = pd.to_numeric(long_df["Nilai"], errors="coerce")
    long_df["Tahun"] = pd.to_numeric(long_df["Tahun"], errors="coerce")

    records = _make_growth_records(long_df, min_years)
    if not records:
        return pd.DataFrame()

    df = pd.DataFrame(records)
    if check_types:
        df = df[df["Check_Type"].isin(check_types)]

    def flag_modz(grp):
        rates = grp["_rate"]
        if len(rates) < 3:
            grp["Score"] = np.nan
            grp["Threshold_Used"] = np.nan
            grp["Flag"] = False
            return grp
        median = rates.median()
        mad = (rates - median).abs().median()
        if mad == 0:
            grp["Score"] = np.nan
            grp["Threshold_Used"] = np.nan
            grp["Flag"] = False
            return grp
        m = 0.6745 * (rates - median) / mad
        grp["Score"] = m
        thresh = m.abs().quantile(percentile / 100) if auto_thresh else mod_z_thresh
        grp["Threshold_Used"] = thresh
        grp["Flag"] = m.abs() > thresh
        return grp

    df = (df.groupby(["Tabel","No","Label","Subperiode","Check_Type"], group_keys=False)
            .apply(flag_modz).drop(columns=["_rate"]))
    df["Metode"] = "Modified Z-Score"
    return df

def compute_bollinger_bands(long_df, check_types=None, window=4, n_std=2.0, min_years=5):
    long_df = long_df.copy()
    long_df["Nilai"] = pd.to_numeric(long_df["Nilai"], errors="coerce")
    long_df["Tahun"] = pd.to_numeric(long_df["Tahun"], errors="coerce")

    records = _make_growth_records(long_df, min_years)
    if not records:
        return pd.DataFrame()

    df = pd.DataFrame(records)
    if check_types:
        df = df[df["Check_Type"].isin(check_types)]

    def flag_bb(grp):
        rates = grp["_rate"]
        if len(rates) < window + 1:
            grp["BB_Upper"] = np.nan
            grp["BB_Lower"] = np.nan
            grp["Score"] = np.nan
            grp["Flag"] = False
            return grp
        roll_mean = rates.rolling(window=window, min_periods=window).mean()
        roll_std = rates.rolling(window=window, min_periods=window).std()
        upper = roll_mean + n_std * roll_std
        lower = roll_mean - n_std * roll_std
        grp["BB_Upper"] = upper
        grp["BB_Lower"] = lower
        grp["Score"] = (rates - roll_mean) / roll_std.replace(0, np.nan)
        grp["Flag"] = ((rates > upper) | (rates < lower)).fillna(False)
        return grp

    df = (df.groupby(["Tabel","No","Label","Subperiode","Check_Type"], group_keys=False)
            .apply(flag_bb).drop(columns=["_rate"]))
    df["Metode"] = "Bollinger Bands"
    return df

from statsmodels.tsa.seasonal import STL

def compute_stl(long_df, z_thresh=2.5, auto_thresh=False, percentile=95, min_periods=16):
    long_df = long_df.copy()
    long_df["Nilai"] = pd.to_numeric(long_df["Nilai"], errors="coerce")
    long_df["Tahun"] = pd.to_numeric(long_df["Tahun"], errors="coerce")
    long_df["_mnum"] = long_df["Subperiode"].apply(get_month_num)
    long_df["_qnum"] = long_df["Subperiode"].apply(get_quarter_num)

    records = []
    for (tabel, no, label, subperiode), grp in long_df.groupby(["Tabel","No","Label","Subperiode"]):
        grp = grp.sort_values("Tahun").reset_index(drop=True)
        grp = grp[grp["Nilai"].notna()]
        if len(grp) < min_periods:
            continue

        period = 12 if get_month_num(subperiode) else 4
        if len(grp) < 2 * period:
            continue

        try:
            res = STL(grp["Nilai"].values, period=period, robust=True).fit()
            resid = pd.Series(res.resid)
            r_mean, r_std = resid.mean(), resid.std()
            if r_std == 0:
                continue
            z_resid = (resid - r_mean) / r_std
            thresh = z_resid.abs().quantile(percentile / 100) if auto_thresh else z_thresh

            for i, row in grp.iterrows():
                records.append({
                    "Tabel": tabel,
                    "No": no,
                    "Label": label,
                    "Tahun": int(row["Tahun"]),
                    "Subperiode": subperiode,
                    "Check_Type": "STL",
                    "Nilai_Curr": row["Nilai"],
                    "Nilai_Prev": np.nan,
                    "Growth_Rate": np.nan,
                    "Score": round(z_resid.iloc[i], 4),
                    "STL_Trend": round(res.trend[i], 4),
                    "STL_Seasonal": round(res.seasonal[i], 4),
                    "STL_Resid": round(res.resid[i], 4),
                    "Threshold_Used": round(thresh, 4),
                    "Flag": abs(z_resid.iloc[i]) > thresh,
                    "Metode": "STL",
                })
        except Exception as e:
            pass

    return pd.DataFrame(records)

def compute_iqr(long_df, check_types=None, multiplier=1.5, min_years=5):
    long_df = long_df.copy()
    long_df["Nilai"] = pd.to_numeric(long_df["Nilai"], errors="coerce")
    long_df["Tahun"] = pd.to_numeric(long_df["Tahun"], errors="coerce")

    records = _make_growth_records(long_df, min_years)
    if not records:
        return pd.DataFrame()

    df = pd.DataFrame(records)
    if check_types:
        df = df[df["Check_Type"].isin(check_types)]

    def flag_iqr(grp):
        rates = grp["_rate"]
        if len(rates) < 4:
            grp["Score"] = np.nan
            grp["IQR_Lower"] = np.nan
            grp["IQR_Upper"] = np.nan
            grp["Flag"] = False
            return grp
        Q1 = rates.quantile(0.25)
        Q3 = rates.quantile(0.75)
        IQR = Q3 - Q1
        lower = Q1 - multiplier * IQR
        upper = Q3 + multiplier * IQR
        grp["Score"] = rates
        grp["IQR_Lower"] = lower
        grp["IQR_Upper"] = upper
        grp["Flag"] = (rates < lower) | (rates > upper)
        return grp

    df = (df.groupby(["Tabel","No","Label","Subperiode","Check_Type"], group_keys=False)
            .apply(flag_iqr).drop(columns=["_rate"]))
    df["Metode"] = "IQR"
    return df

def build_formula_string(metode, params):
    args = ", ".join(f"{k}={v}" for k, v in params.items())
    return f"{metode}({args})"

def parse_params(param_str):
    match = re.search(r'\((.+)\)', param_str)
    if not match:
        return {}
    raw = match.group(1)
    param_dict = {}
    for part in re.split(r',\s*(?![^[\]]*\])', raw):
        if '=' not in part:
            continue
        k, v = part.split('=', 1)
        k, v = k.strip(), v.strip()
        if v.startswith('['):
            param_dict[k] = eval(v)
        elif v == 'True':
            param_dict[k] = True
        elif v == 'False':
            param_dict[k] = False
        else:
            try:
                param_dict[k] = int(v)
            except:
                try:
                    param_dict[k] = float(v)
                except:
                    param_dict[k] = v.strip("'\"")
    return param_dict

# -----------------------------------------------------------------------------
# SIDEBAR / DATA INGESTION
# -----------------------------------------------------------------------------

st.sidebar.header("📁 Data Ingestion")

tabel_seki_files = st.sidebar.file_uploader(
    "Upload Tabel SEKI (.xls / .xlsx)", 
    type=["xls", "xlsx"], 
    accept_multiple_files=True,
    key="tabel_seki_uploader"
)

ref_master_file = st.sidebar.file_uploader(
    "Upload ref Master & Output NPI + QA.xlsx", 
    type=["xlsx"], 
    key="ref_master_uploader"
)

rules_file = st.sidebar.file_uploader(
    "Upload rules.xlsx (Optional)", 
    type=["xlsx"], 
    key="rules_uploader"
)

# Initialize Session State
if "rules_df" not in st.session_state:
    st.session_state.rules_df = pd.DataFrame(columns=["No", "Nama Rule", "Tabel", "Metode", "Parameter", "Min Years", "Filter Tahun"])

# Load rules file if provided
if rules_file is not None and "loaded_rules_name" not in st.session_state:
    try:
        loaded_rules = pd.read_excel(rules_file)
        if all(col in loaded_rules.columns for col in ["No", "Nama Rule", "Tabel", "Metode", "Parameter", "Min Years", "Filter Tahun"]):
            st.session_state.rules_df = loaded_rules
            st.session_state.loaded_rules_name = rules_file.name
            st.sidebar.success("✓ Rules loaded successfully!")
        else:
            st.sidebar.error("rules.xlsx structure invalid.")
    except Exception as e:
        st.sidebar.error(f"Error loading rules: {e}")

# -----------------------------------------------------------------------------
# MAIN APP PROCESSING
# -----------------------------------------------------------------------------

@st.cache_data(show_spinner=False)
def load_and_process_files(uploaded_files):
    all_long_df_list = []
    errors = []
    for file in uploaded_files:
        # Reset file pointer before reading
        file.seek(0)
        res, err = process_file(file)
        if err:
            errors.append(f"File {file.name}: {err}")
        else:
            table_code, df = res
            cleaned_df = clean_dataframe(df, min_year=2010)
            cleaned_df["Tabel"] = table_code
            melted = melt_table(cleaned_df)
            splitted = split_period(melted)
            all_long_df_list.append(splitted)
    
    if all_long_df_list:
        return pd.concat(all_long_df_list, ignore_index=True), errors
    return pd.DataFrame(), errors

if not tabel_seki_files:
    st.info("👈 Silakan upload file Tabel SEKI di panel kiri untuk memulai.")
else:
    # 1. Process files
    with st.spinner("Processing uploaded Excel files..."):
        all_long_df, errors = load_and_process_files(tabel_seki_files)
        
        if errors:
            with st.expander("⚠️ File Processing Warnings/Errors", expanded=True):
                for err in errors:
                    st.warning(err)
                    
        if not all_long_df.empty:
            tabel_tersedia = sorted(all_long_df["Tabel"].unique())
            
            st.success(f"✓ Berhasil memuat {len(tabel_tersedia)} tabel. ({all_long_df.shape[0]:,} records total)")
            
            # Interactive selections
            col1, col2 = st.columns(2)
            with col1:
                selected_tabel = st.multiselect(
                    "Pilih Tabel yang ingin dicek:",
                    options=tabel_tersedia,
                    default=tabel_tersedia,
                    help="Pilih satu atau beberapa tabel. Default memilih semua."
                )
            with col2:
                jenis_check = st.radio(
                    "Pilih Jenis Pengecekan:",
                    options=["Horizontal Check", "Kewajaran Check"],
                    horizontal=True
                )
                
            df_selected = all_long_df[all_long_df["Tabel"].isin(selected_tabel)].copy()
            
            # --- TAB 1: HORIZONTAL CHECK ---
            if jenis_check == "Horizontal Check":
                st.subheader("📊 Horizontal Check")
                st.write("Memeriksa konsistensi nilai tahunan vs subperiode (jumlah bulanan/triwulanan).")
                
                if ref_master_file is None:
                    st.warning("⚠️ Harap upload file `ref Master & Output NPI + QA.xlsx` di panel kiri untuk menjalankan Horizontal Check.")
                else:
                    try:
                        dictionary = pd.read_excel(ref_master_file, sheet_name="Dictionary")
                        
                        # Prepare data
                        dictionary["No"] = pd.to_numeric(dictionary["No"], errors='coerce').astype(pd.Int64Dtype())
                        df_selected["No"] = pd.to_numeric(df_selected["No"], errors='coerce').astype(pd.Int64Dtype())
                        
                        df_merged = df_selected.merge(
                            dictionary[["Tabel", "No", "Horizontal_Check"]],
                            on=["Tabel", "No"],
                            how="left"
                        )
                        
                        tolerance = st.number_input("Toleransi Selisih:", min_value=0.0, max_value=100.0, value=0.1, step=0.01)
                        
                        with st.spinner("Calculating horizontal checks..."):
                            hasil = horizontal_check(df_merged, tolerance=tolerance)
                        
                        if not hasil.empty:
                            hasil_selisih = hasil[hasil["Status"] == "SELISIH"].copy()
                            hasil_ok = hasil[hasil["Status"] == "OK"].copy()
                            
                            # Metrics dashboard
                            m_col1, m_col2, m_col3 = st.columns(3)
                            m_col1.metric("Total Dicek", f"{len(hasil):,}")
                            m_col2.metric("Total OK", f"{len(hasil_ok):,}", delta_color="normal")
                            m_col3.metric("Total Selisih", f"{len(hasil_selisih):,}", delta=f"-{len(hasil_selisih)}" if len(hasil_selisih) > 0 else "0", delta_color="inverse")
                            
                            # Filter tabs
                            view_tab1, view_tab2, view_tab3 = st.tabs(["Summary (Semua)", "Selisih Only", "OK Only"])
                            with view_tab1:
                                st.dataframe(hasil, use_container_width=True)
                            with view_tab2:
                                if not hasil_selisih.empty:
                                    st.dataframe(hasil_selisih, use_container_width=True)
                                else:
                                    st.success("Tidak ada data dengan status SELISIH! 🎉")
                            with view_tab3:
                                st.dataframe(hasil_ok, use_container_width=True)
                                
                            # Excel Export
                            output = BytesIO()
                            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                                hasil.to_excel(writer, sheet_name="Summary", index=False)
                                hasil_selisih.to_excel(writer, sheet_name="Selisih Only", index=False)
                                hasil_ok.to_excel(writer, sheet_name="OK Only", index=False)
                                
                                # Styling Header
                                from openpyxl.styles import Font
                                numeric_cols = ["Nilai_Tahunan", "Nilai_Check", "Diff"]
                                for sheet_name in ["Summary", "Selisih Only", "OK Only"]:
                                    ws = writer.sheets[sheet_name]
                                    for cell in ws[1]:
                                        cell.font = Font(bold=True)
                                    for cell in ws[1]:
                                        if cell.value in numeric_cols:
                                            col_letter = cell.column_letter
                                            for row in range(2, ws.max_row + 1):
                                                ws[f"{col_letter}{row}"].number_format = "#,##0.00"
                                                
                            excel_data = output.getvalue()
                            tanggal = datetime.now().strftime("%Y%m%d")
                            st.download_button(
                                label="📥 Download Hasil Excel",
                                data=excel_data,
                                file_name=f"Hasil_Horizontal_Check_{tanggal}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                            )
                        else:
                            st.info("Tidak ada baris data yang cocok dengan Horizontal Check rules.")
                            
                    except Exception as e:
                        st.error(f"Terjadi kesalahan saat memproses data: {e}")
                        
            # --- TAB 2: KEWAJARAN CHECK ---
            else:
                st.subheader("📈 Consistency / Kewajaran Check")
                
                # Expandable Rules Config manager
                with st.expander("🛠️ Manage Rules Config"):
                    st.write("### Daftar Rules Aktif")
                    
                    # Convert tables representation to list/string safely
                    edited_rules = st.data_editor(
                        st.session_state.rules_df,
                        num_rows="dynamic",
                        use_container_width=True,
                        key="rules_data_editor"
                    )
                    
                    if st.button("Update Rules"):
                        st.session_state.rules_df = edited_rules.reset_index(drop=True)
                        st.success("Daftar rules berhasil diupdate!")
                    
                    st.write("---")
                    st.write("### Tambah Rule Baru")
                    with st.form("new_rule_form", clear_on_submit=True):
                        col_r1, col_r2 = st.columns(2)
                        with col_r1:
                            new_name = st.text_input("Nama Rule:")
                            new_tabel_sel = st.multiselect("Pilih Tabel untuk rule ini:", options=tabel_tersedia, default=tabel_tersedia)
                            min_years = st.number_input("Minimum tahun data (min_years):", min_value=1, max_value=20, value=5)
                            filter_tahun = st.number_input("Filter output mulai tahun:", min_value=2000, max_value=2100, value=2015)
                        with col_r2:
                            metode_opt = st.selectbox("Pilih Metode:", ["Z-Score", "Modified Z-Score", "Bollinger Bands", "STL", "IQR"])
                            
                            # Method-specific inputs
                            check_types = st.multiselect("Check Type:", options=["YoY", "MoM", "QoQ"], default=["YoY", "MoM", "QoQ"])
                            
                            z_thresh = 2.5
                            mod_z_thresh = 3.5
                            percentile = 95
                            auto_thresh = False
                            window = 4
                            n_std = 2.0
                            multiplier = 1.5
                            
                            if metode_opt in ["Z-Score", "Modified Z-Score", "STL"]:
                                thresh_type = st.radio("Threshold Type:", ["Manual", "Distribusi (Quantile)"], horizontal=True)
                                auto_thresh = (thresh_type == "Distribusi (Quantile)")
                                if auto_thresh:
                                    percentile = st.number_input("Percentile (cth. 95):", min_value=50, max_value=100, value=95)
                                else:
                                    if metode_opt == "Z-Score" or metode_opt == "STL":
                                        z_thresh = st.number_input("Z-score Threshold:", min_value=0.1, max_value=10.0, value=2.5)
                                    else:
                                        mod_z_thresh = st.number_input("Modified Z-Score Threshold:", min_value=0.1, max_value=10.0, value=3.5)
                                        
                            elif metode_opt == "Bollinger Bands":
                                window = st.number_input("BB Window Size:", min_value=2, max_value=24, value=4)
                                n_std = st.number_input("BB n_std:", min_value=0.5, max_value=5.0, value=2.0)
                            elif metode_opt == "IQR":
                                multiplier = st.number_input("IQR Multiplier:", min_value=0.5, max_value=5.0, value=1.5)
                                
                        submit_rule = st.form_submit_button("Simpan Rule Baru")
                        if submit_rule:
                            if not new_name.strip():
                                st.error("Nama Rule tidak boleh kosong.")
                            else:
                                # Build parameters
                                params = {}
                                if metode_opt == "Z-Score":
                                    params = {"check_types": str(check_types), "z_thresh": z_thresh, "auto_thresh": auto_thresh}
                                    if auto_thresh:
                                        params["percentile"] = percentile
                                elif metode_opt == "Modified Z-Score":
                                    params = {"check_types": str(check_types), "mod_z_thresh": mod_z_thresh, "auto_thresh": auto_thresh}
                                    if auto_thresh:
                                        params["percentile"] = percentile
                                elif metode_opt == "Bollinger Bands":
                                    params = {"check_types": str(check_types), "window": window, "n_std": n_std}
                                elif metode_opt == "STL":
                                    params = {"z_thresh": z_thresh, "auto_thresh": auto_thresh, "min_periods": 16}
                                    if auto_thresh:
                                        params["percentile"] = percentile
                                elif metode_opt == "IQR":
                                    params = {"check_types": str(check_types), "multiplier": multiplier}
                                    
                                formula = build_formula_string(metode_opt, params)
                                new_row = {
                                    "No": len(st.session_state.rules_df) + 1,
                                    "Nama Rule": new_name,
                                    "Tabel": str(new_tabel_sel),
                                    "Metode": metode_opt,
                                    "Parameter": formula,
                                    "Min Years": min_years,
                                    "Filter Tahun": filter_tahun,
                                }
                                st.session_state.rules_df = pd.concat([st.session_state.rules_df, pd.DataFrame([new_row])], ignore_index=True)
                                st.success(f"✓ Rule '{new_name}' berhasil ditambahkan!")
                                st.rerun()

                    # Download Rules File
                    if not st.session_state.rules_df.empty:
                        rules_io = BytesIO()
                        st.session_state.rules_df.to_excel(rules_io, index=False)
                        st.download_button(
                            label="📥 Download Rules Config (.xlsx)",
                            data=rules_io.getvalue(),
                            file_name="rules_config.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                
                # Run QA section
                st.write("---")
                if st.session_state.rules_df.empty:
                    st.info("Belum ada rules yang didefinisikan. Tambah rule di bagian atas untuk memulai.")
                else:
                    active_rules = st.multiselect(
                        "Pilih Rule yang akan dijalankan:",
                        options=st.session_state.rules_df["No"].tolist(),
                        default=st.session_state.rules_df["No"].tolist(),
                        format_func=lambda x: f"#{x}: {st.session_state.rules_df.loc[st.session_state.rules_df['No'] == x, 'Nama Rule'].values[0]} ({st.session_state.rules_df.loc[st.session_state.rules_df['No'] == x, 'Metode'].values[0]})"
                    )
                    
                    if st.button("▶ Run Consistency Check"):
                        all_results = []
                        rules_to_run = st.session_state.rules_df[st.session_state.rules_df["No"].isin(active_rules)]
                        
                        with st.spinner("Running consistency rules..."):
                            for _, rule in rules_to_run.iterrows():
                                # Parse parameters
                                params = parse_params(rule["Parameter"])
                                min_years = int(rule["Min Years"])
                                filter_thn = int(rule["Filter Tahun"])
                                
                                # Filter table
                                tabel_rule = eval(rule["Tabel"]) if str(rule["Tabel"]).startswith("[") else [rule["Tabel"]]
                                df_rule = df_selected[df_selected["Tabel"].isin(tabel_rule)].copy()
                                
                                result = pd.DataFrame()
                                if rule["Metode"] == "Z-Score":
                                    result = compute_growth_rates(
                                        df_rule,
                                        check_types=params.get("check_types", ["YoY","MoM","QoQ"]),
                                        z_thresh=params.get("z_thresh", 2.5),
                                        auto_thresh=params.get("auto_thresh", False),
                                        percentile=params.get("percentile", 95),
                                        min_years=min_years
                                    )
                                elif rule["Metode"] == "Modified Z-Score":
                                    result = compute_modified_zscore(
                                        df_rule,
                                        check_types=params.get("check_types", ["YoY","MoM","QoQ"]),
                                        mod_z_thresh=params.get("mod_z_thresh", 3.5),
                                        auto_thresh=params.get("auto_thresh", False),
                                        percentile=params.get("percentile", 95),
                                        min_years=min_years
                                    )
                                elif rule["Metode"] == "Bollinger Bands":
                                    result = compute_bollinger_bands(
                                        df_rule,
                                        check_types=params.get("check_types", ["YoY","MoM","QoQ"]),
                                        window=params.get("window", 4),
                                        n_std=params.get("n_std", 2.0),
                                        min_years=min_years
                                    )
                                elif rule["Metode"] == "STL":
                                    result = compute_stl(
                                        df_rule,
                                        z_thresh=params.get("z_thresh", 2.5),
                                        auto_thresh=params.get("auto_thresh", False),
                                        percentile=params.get("percentile", 95),
                                        min_periods=params.get("min_periods", 16)
                                    )
                                elif rule["Metode"] == "IQR":
                                    result = compute_iqr(
                                        df_rule,
                                        check_types=params.get("check_types", ["YoY","MoM","QoQ"]),
                                        multiplier=params.get("multiplier", 1.5),
                                        min_years=min_years
                                    )
                                    
                                if not result.empty:
                                    result = result[result["Tahun"] >= filter_thn].copy()
                                    result["Status"] = result["Flag"].map({True: "FLAG", False: "OK"})
                                    result["Nama Rule"] = rule["Nama Rule"]
                                    result["Rule No"] = int(rule["No"])
                                    all_results.append(result)
                                    
                        if all_results:
                            final_results = pd.concat(all_results, ignore_index=True)
                            
                            flagged_only = final_results[final_results["Status"] == "FLAG"]
                            st.success(f"✓ Selesai memproses! Total records dicek: {len(final_results):,}. Total Flagged: {len(flagged_only):,}")
                            
                            f_col1, f_col2 = st.columns(2)
                            f_col1.metric("Flagged Records", f"{len(flagged_only):,}")
                            f_col2.metric("OK Records", f"{len(final_results) - len(flagged_only):,}")
                            
                            res_tab1, res_tab2 = st.tabs(["Flagged Only", "All Results"])
                            with res_tab1:
                                if not flagged_only.empty:
                                    st.dataframe(flagged_only, use_container_width=True)
                                else:
                                    st.success("Tidak ada keanehan/Flagged records! 🎉")
                            with res_tab2:
                                st.dataframe(final_results, use_container_width=True)
                                
                            # Excel Export
                            output = BytesIO()
                            WIB = pytz.timezone('Asia/Jakarta')
                            tanggal = datetime.now(WIB).strftime("%Y%m%d_%H%M")
                            
                            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                                # Summary sheet
                                summary_rows = []
                                for rule_no in active_rules:
                                    sub = final_results[final_results["Rule No"] == rule_no]
                                    if sub.empty:
                                        continue
                                    summary_rows.append({
                                        "Rule No": rule_no,
                                        "Nama Rule": sub["Nama Rule"].iloc[0],
                                        "Metode": sub["Metode"].iloc[0],
                                        "Total Dicek": len(sub),
                                        "Total FLAG": sub["Status"].eq("FLAG").sum(),
                                        "Total OK": sub["Status"].eq("OK").sum(),
                                    })
                                pd.DataFrame(summary_rows).to_excel(writer, sheet_name="Summary", index=False)
                                
                                # Rules sheet
                                st.session_state.rules_df.to_excel(writer, sheet_name="Rules Config", index=False)
                                
                                # Specific sheets
                                for rule_no in active_rules:
                                    sub = final_results[final_results["Rule No"] == rule_no]
                                    if sub.empty:
                                        continue
                                    rule_name = sub["Nama Rule"].iloc[0]
                                    sheet_name = f"R{rule_no}_{rule_name}"[:31]
                                    sub.to_excel(writer, sheet_name=sheet_name, index=False)
                                    
                                    flagged = sub[sub["Status"] == "FLAG"]
                                    if not flagged.empty:
                                        sheet_flag = f"R{rule_no}_FLAG"[:31]
                                        flagged.to_excel(writer, sheet_name=sheet_flag, index=False)
                                        
                            excel_data = output.getvalue()
                            st.download_button(
                                label="📥 Download Laporan Kewajaran Excel",
                                data=excel_data,
                                file_name=f"hasil_qa_kewajaran_{tanggal}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                            )
                        else:
                            st.warning("Tidak ada hasil yang dihasilkan dari rule yang dipilih.")
        else:
            st.warning("Tidak ada data yang valid untuk diproses dari file yang diupload.")
