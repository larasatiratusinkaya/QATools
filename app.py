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
    page_title="Statistic Quality",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom styles for premium look
st.markdown("""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
    
    html, body, [class*="css"] {
        font-family: 'Inter', sans-serif;
    }
    .main-title {
        font-size: 2.5rem;
        font-weight: 800;
        background: linear-gradient(135deg, #1E3A8A, #3B82F6);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        margin-bottom: 0.2rem;
    }
    .subtitle {
        font-size: 1.1rem;
        color: #6B7280;
        margin-bottom: 2rem;
    }
    .stButton>button {
        background: linear-gradient(135deg, #1E3A8A, #2563EB);
        color: white;
        border-radius: 8px;
        font-weight: 600;
        border: none;
        padding: 0.5rem 1.5rem;
        transition: all 0.3s ease;
    }
    .stButton>button:hover {
        background: linear-gradient(135deg, #3B82F6, #60A5FA);
        color: white;
        box-shadow: 0 4px 12px rgba(59, 130, 246, 0.4);
        transform: translateY(-1px);
    }
    div[data-testid="stMetric"] {
        background: linear-gradient(135deg, #F8FAFC, #EFF6FF);
        border: 1px solid #DBEAFE;
        border-radius: 12px;
        padding: 1rem;
    }
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
    }
    .stTabs [data-baseweb="tab"] {
        border-radius: 8px 8px 0 0;
        font-weight: 600;
    }
    </style>
""", unsafe_allow_html=True)

st.markdown('<div class="main-title">Statistic Quality</div>', unsafe_allow_html=True)
st.markdown('<div class="subtitle">Consistency and Plausibility Checks for Statistical Table Data</div>', unsafe_allow_html=True)

# =============================================================================
# HELPER FUNCTIONS
# =============================================================================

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
        file_obj.seek(0)
        xls = pd.ExcelFile(file_obj)
        sheet_name = xls.sheet_names[-1]
        file_obj.seek(0)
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

def format_df(df, numeric_cols):
    """Format numeric columns with thousands separator."""
    if df.empty: return df
    format_dict = {col: "{:,.2f}" for col in numeric_cols if col in df.columns}
    return df.style.format(format_dict, na_rep="")

def get_excel_download(df_summary, df_selisih, df_ok, numeric_cols):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        from openpyxl.styles import Font
        df_summary.to_excel(writer, sheet_name="Summary", index=False)
        df_selisih.drop(columns=["Status"], errors="ignore").to_excel(writer, sheet_name="Selisih Only", index=False)
        df_ok.drop(columns=["Status"], errors="ignore").to_excel(writer, sheet_name="OK Only", index=False)
        for sn, df in [("Summary", df_summary), ("Selisih Only", df_selisih.drop(columns=["Status"], errors="ignore")), ("OK Only", df_ok.drop(columns=["Status"], errors="ignore"))]:
            if sn in writer.sheets:
                ws = writer.sheets[sn]
                for cell in ws[1]: cell.font = Font(bold=True)
                for col_idx, col_name in enumerate(df.columns, 1):
                    if col_name in numeric_cols:
                        col_letter = ws.cell(row=1, column=col_idx).column_letter
                        for row in range(2, ws.max_row + 1):
                            ws[f"{col_letter}{row}"].number_format = "#,##0.00"
    return output.getvalue()

# =============================================================================
# CHECK LOGIC — Horizontal
# =============================================================================

def horizontal_check(long_df, tolerance=0.1):
    results = []
    for (tabel_val, no, year), grp in long_df.groupby(["Tabel", "No", "Tahun"]):
        label = grp["Label"].iloc[0]
        rule_ref = grp["Horizontal_Check"].iloc[0]
        if pd.isna(rule_ref):
            continue
        rule_ref = str(rule_ref).strip().upper()
        if rule_ref == "SPC":
            continue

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
            "No_Tabel": no,
            "Label": label,
            "Tahun": year,
            "Nilai_Asli": float(year_value),
            "Nilai_Check": float(check_value),
            "Diff": float(diff),
            "Status": status,
        })

    return pd.DataFrame(results)

# =============================================================================
# CHECK LOGIC — Derived (Spc) / Cross-Indicator Check
# =============================================================================

def parse_and_evaluate_formula(formula, tabel, subperiode, tahun, long_df):
    df_tabel = long_df[long_df["Tabel"] == tabel].copy()
    df_tabel["No"]    = df_tabel["No"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
    df_tabel["Tahun"] = pd.to_numeric(df_tabel["Tahun"], errors="coerce")
    df_tabel = df_tabel[df_tabel["No"] != "<NA>"]

    expr = formula

    for no_ref in re.findall(r'No(\d+)_prev', formula):
        ref_prev = df_tabel[
            (df_tabel["No"] == no_ref) &
            (df_tabel["Subperiode"] == subperiode) &
            (df_tabel["Tahun"] == tahun - 1)
        ]["Nilai"]
        if ref_prev.empty:
            return None, None
        val = pd.to_numeric(ref_prev, errors="coerce").iloc[0]
        if pd.isna(val):
            return None, None
        expr = expr.replace(f"No{no_ref}_prev", str(val))

    for no_ref in re.findall(r'No(\d+)(?!_prev)', formula):
        ref_curr = df_tabel[
            (df_tabel["No"] == no_ref) &
            (df_tabel["Subperiode"] == subperiode) &
            (df_tabel["Tahun"] == tahun)
        ]["Nilai"]
        if ref_curr.empty:
            return None, None
        val = pd.to_numeric(ref_curr, errors="coerce").iloc[0]
        if pd.isna(val):
            return None, None
        expr = expr.replace(f"No{no_ref}", str(val))

    try:
        result = eval(expr)
        return result, expr
    except ZeroDivisionError:
        return None, None
    except Exception:
        return None, None


def derived_check(long_df, dictionary, tolerance=0.01):
    long_df = long_df.copy()
    long_df["Nilai"] = pd.to_numeric(long_df["Nilai"], errors="coerce")
    long_df["No"]    = long_df["No"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
    long_df["Tahun"] = pd.to_numeric(long_df["Tahun"], errors="coerce")
    long_df = long_df[long_df["No"] != "<NA>"]

    spc_rows = dictionary[
        dictionary["Horizontal_Check"] == "Spc"
    ].copy()
    spc_rows["No"] = spc_rows["No"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)

    if spc_rows.empty:
        return pd.DataFrame()

    results = []

    for _, spc in spc_rows.iterrows():
        tabel   = spc["Tabel"]
        no      = str(spc["No"]).strip()
        label   = spc["Label"]
        formula = str(spc.get("Formula", "")).strip()
        if not formula or formula == "nan":
            continue

        spc_data = long_df[
            (long_df["Tabel"] == tabel) &
            (long_df["No"] == no)
        ]

        if spc_data.empty:
            continue

        for (subperiode, tahun), grp in spc_data.groupby(["Subperiode", "Tahun"]):
            nilai_actual = pd.to_numeric(grp["Nilai"], errors="coerce")
            if nilai_actual.isna().all():
                continue
            nilai_actual = nilai_actual.iloc[0]

            nilai_formula, expr_evaluated = parse_and_evaluate_formula(
                formula, tabel, subperiode, int(tahun), long_df
            )

            if nilai_formula is None:
                continue

            diff   = abs(nilai_actual - nilai_formula)
            status = "OK" if diff <= tolerance else "SELISIH"

            results.append({
                "Tabel"         : tabel,
                "No_Tabel"      : no,
                "Label"         : label,
                "Subperiode"    : subperiode,
                "Tahun"         : int(tahun),
                "Nilai_Asli"    : float(nilai_actual),
                "Nilai_Check"   : float(nilai_formula),
                "Diff"          : float(diff),
                "Status"        : status,
            })

    return pd.DataFrame(results)

# =============================================================================
# CHECK LOGIC — Vertical
# =============================================================================

def build_vertical_rules(dictionary):
    dictionary = dictionary.copy()
    dictionary["Key"]    = dictionary["Key"].astype(str).str.strip()
    dictionary["No"]     = dictionary["No"].astype(str).str.strip()
    dictionary["Parent"] = dictionary["Parent"].astype(str).str.strip()

    # Handle duplicate keys: keep first occurrence only
    dict_dedup = dictionary.drop_duplicates(subset=["Tabel", "Key"], keep="first")
    key_lookup = dict_dedup.set_index(["Tabel", "Key"])[["No", "Label"]].to_dict("index")

    rules = []

    for _, row in dictionary.iterrows():
        tabel      = row["Tabel"]
        child_no   = str(row["No"]).strip()
        child_key  = str(row["Key"]).strip()
        child_label = row["Label"]
        parent_raw = str(row["Parent"]).strip() if pd.notna(row["Parent"]) else ""

        # Skip rows without parent
        if parent_raw in ("nan", "", "None", "<NA>") or pd.isna(row["Parent"]):
            continue

        parent_keys = [p.strip() for p in str(parent_raw).split(";") if p.strip()]

        for pk in parent_keys:
            lookup_key = (tabel, pk)
            if lookup_key not in key_lookup:
                continue

            parent_info = key_lookup[lookup_key]

            rules.append({
                "Tabel"       : tabel,
                "Parent_No"   : parent_info["No"],
                "Parent_Key"  : pk,
                "Parent_Label": parent_info["Label"],
                "Child_No"    : child_no,
                "Child_Key"   : child_key,
                "Child_Label" : child_label,
                "Rule_Group"  : str(row.get("Rule_group", "")) if pd.notna(row.get("Rule_group", "")) else "",
            })

    return pd.DataFrame(rules)


def vertical_check(long_df, rules_df, tolerance=0.1):
    long_df = long_df.copy()
    long_df["Nilai"] = pd.to_numeric(long_df["Nilai"], errors="coerce")
    long_df["No"]    = long_df["No"].astype(str).str.strip()

    results = []

    for (tabel, parent_no, parent_label, rule_group), grp_rule in rules_df.groupby(
        ["Tabel", "Parent_No", "Parent_Label", "Rule_Group"]
    ):
        child_nos    = grp_rule["Child_No"].tolist()
        
        df_tabel    = long_df[long_df["Tabel"] == tabel]
        parent_data = df_tabel[df_tabel["No"] == str(parent_no)]
        child_data  = df_tabel[df_tabel["No"].isin(child_nos)]

        if parent_data.empty or child_data.empty:
            continue

        for (tahun, subperiode), p_grp in parent_data.groupby(["Tahun", "Subperiode"]):
            parent_value = pd.to_numeric(p_grp["Nilai"], errors="coerce")
            if parent_value.isna().all():
                continue
            parent_value = parent_value.iloc[0]

            c_grp = child_data[
                (child_data["Tahun"] == tahun) &
                (child_data["Subperiode"] == subperiode)
            ].copy()
            c_grp["Nilai"] = pd.to_numeric(c_grp["Nilai"], errors="coerce")
            child_sum = c_grp["Nilai"].sum()

            diff   = abs(child_sum - parent_value)
            status = "OK" if diff <= tolerance else "SELISIH"

            results.append({
                "Tabel"        : tabel,
                "No_Tabel"     : parent_no,
                "Label"        : parent_label,
                "Subperiode"   : subperiode,
                "Tahun"        : tahun,
                "Nilai_Asli"   : float(parent_value),
                "Nilai_Check"  : float(child_sum),
                "Diff"         : float(diff),
                "Status"       : status,
            })

    return pd.DataFrame(results)

# =============================================================================
# CHECK LOGIC — Consistency / Kewajaran
# =============================================================================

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
            "Tabel": row_curr["Tabel"], "No": row_curr["No"],
            "Label": row_curr["Label"], "Tahun": int(row_curr["Tahun"]),
            "Subperiode": row_curr["Subperiode"], "Check_Type": check_type,
            "Nilai_Curr": curr, "Nilai_Prev": prev,
            "Growth_Rate": round(rate, 6), "_rate": rate,
        }

    for (tabel, no, label, subperiode), grp in long_df.groupby(["Tabel","No","Label","Subperiode"]):
        grp = grp.sort_values("Tahun").reset_index(drop=True)
        grp = grp[grp["Nilai"].notna()]
        if len(grp) < min_years:
            continue
        for i in range(1, len(grp)):
            rec = make_rec(grp.iloc[i], grp.iloc[i-1], "YoY")
            if rec:
                records.append(rec)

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
            grp["Score"] = np.nan; grp["Threshold_Used"] = np.nan; grp["Flag"] = False; return grp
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
            grp["Score"] = np.nan; grp["Threshold_Used"] = np.nan; grp["Flag"] = False; return grp
        median = rates.median()
        mad = (rates - median).abs().median()
        if mad == 0:
            grp["Score"] = np.nan; grp["Threshold_Used"] = np.nan; grp["Flag"] = False; return grp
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
            grp["BB_Upper"] = np.nan; grp["BB_Lower"] = np.nan
            grp["Score"] = np.nan; grp["Flag"] = False; return grp
        roll_mean = rates.rolling(window=window, min_periods=window).mean()
        roll_std = rates.rolling(window=window, min_periods=window).std()
        upper = roll_mean + n_std * roll_std
        lower = roll_mean - n_std * roll_std
        grp["BB_Upper"] = upper; grp["BB_Lower"] = lower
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
                    "Tabel": tabel, "No": no, "Label": label,
                    "Tahun": int(row["Tahun"]), "Subperiode": subperiode,
                    "Check_Type": "STL", "Nilai_Curr": row["Nilai"],
                    "Nilai_Prev": np.nan, "Growth_Rate": np.nan,
                    "Score": round(z_resid.iloc[i], 4),
                    "STL_Trend": round(res.trend[i], 4),
                    "STL_Seasonal": round(res.seasonal[i], 4),
                    "STL_Resid": round(res.resid[i], 4),
                    "Threshold_Used": round(thresh, 4),
                    "Flag": abs(z_resid.iloc[i]) > thresh,
                    "Metode": "STL",
                })
        except Exception:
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
            grp["Score"] = np.nan; grp["IQR_Lower"] = np.nan
            grp["IQR_Upper"] = np.nan; grp["Flag"] = False; return grp
        Q1 = rates.quantile(0.25); Q3 = rates.quantile(0.75)
        IQR = Q3 - Q1
        lower = Q1 - multiplier * IQR; upper = Q3 + multiplier * IQR
        grp["Score"] = rates; grp["IQR_Lower"] = lower; grp["IQR_Upper"] = upper
        grp["Flag"] = (rates < lower) | (rates > upper)
        return grp
    df = (df.groupby(["Tabel","No","Label","Subperiode","Check_Type"], group_keys=False)
            .apply(flag_iqr).drop(columns=["_rate"]))
    df["Metode"] = "IQR"
    return df

# =============================================================================
# UTILITY
# =============================================================================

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

# =============================================================================
# SIDEBAR / DATA INGESTION
# =============================================================================

st.sidebar.header("📁 Data Ingestion")

tabel_seki_files = st.sidebar.file_uploader(
    "Upload Tabel (.xls / .xlsx)",
    type=["xls", "xlsx"],
    accept_multiple_files=True,
    key="tabel_seki_uploader"
)

ref_master_file = st.sidebar.file_uploader(
    "Upload Dictionary (.xlsx)",
    type=["xlsx"],
    key="ref_master_uploader"
)

rules_file = st.sidebar.file_uploader(
    "Upload Daftar Rules (.xlsx)",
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

# =============================================================================
# CACHED PROCESSING
# =============================================================================

@st.cache_data(show_spinner=False)
def load_and_process_files(uploaded_files):
    all_long_df_list = []
    errors = []
    for file in uploaded_files:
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

# =============================================================================
# MAIN APP
# =============================================================================

if not tabel_seki_files:
    st.info("👈 Silakan upload file Tabel di panel kiri untuk memulai.")
else:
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
                    default=[],  # Kosong sebagai default
                    help="Pilih satu atau beberapa tabel."
                )
            with col2:
                jenis_check = st.selectbox(
                    "Pilih Jenis Pengecekan:",
                    options=["Choose options", "Horizontal Check", "Cross-Indicator Check", "Vertical Check", "Plausibility Check"],
                    index=0
                )

            if not selected_tabel:
                st.info("Pilih minimal satu tabel untuk melihat hasil pengecekan.")
            elif jenis_check == "Choose options":
                st.info("Silakan pilih Jenis Pengecekan di dropdown atas.")
            else:
                df_selected = all_long_df[all_long_df["Tabel"].isin(selected_tabel)].copy()

                # =================================================================
                # HORIZONTAL CHECK
                # =================================================================
                if jenis_check == "Horizontal Check":
                    st.subheader("📊 Horizontal Check")
                    st.write("Memeriksa konsistensi nilai tahunan berdasarkan nilai subperiode (bulanan/triwulanan)")

                    if ref_master_file is None:
                        st.warning("⚠️ Harap upload file Dictionary di panel kiri untuk menjalankan Horizontal Check.")
                    else:
                        try:
                            ref_master_file.seek(0)
                            dictionary = pd.read_excel(ref_master_file, sheet_name="Dictionary")

                            dictionary["No"] = pd.to_numeric(dictionary["No"], errors='coerce').astype(pd.Int64Dtype())
                            df_check = df_selected.copy()
                            df_check["No"] = pd.to_numeric(df_check["No"], errors='coerce').astype(pd.Int64Dtype())

                            df_merged = df_check.merge(
                                dictionary[["Tabel", "No", "Horizontal_Check"]],
                                on=["Tabel", "No"],
                                how="left"
                            )

                            hcol1, hcol2 = st.columns(2)
                            with hcol1:
                                tolerance = st.number_input("Toleransi Selisih:", min_value=0.0, max_value=100.0, value=0.1, step=0.01)
                            with hcol2:
                                filter_tahun_h = st.number_input("Filter mulai tahun (0 = semua):", min_value=0, max_value=2100, value=0, step=1)

                            df_check_norm = df_merged.copy()
                            df_check_norm["No"]    = df_check_norm["No"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
                            df_check_norm["Tahun"] = pd.to_numeric(df_check_norm["Tahun"], errors="coerce")
                            df_check_norm = df_check_norm[df_check_norm["No"] != "<NA>"]

                            if filter_tahun_h > 0:
                                df_check_norm = df_check_norm[df_check_norm["Tahun"] >= filter_tahun_h]

                            with st.spinner("Calculating horizontal checks..."):
                                data_to_check = df_merged if filter_tahun_h == 0 else df_check_norm
                                hasil_all = horizontal_check(data_to_check, tolerance=tolerance)
                                numeric_cols = ["Nilai_Asli", "Nilai_Check", "Diff"]

                            if hasil_all.empty:
                                st.info("Tidak ada baris data yang cocok dengan Horizontal Check rules.")
                            else:
                                WIB = pytz.timezone('Asia/Jakarta')
                                tanggal = datetime.now(WIB).strftime("%Y%m%d_%H%M")
                                
                                st.download_button(
                                    label="📥 Download ALL Tabel (Excel)",
                                    data=get_excel_download(hasil_all, hasil_all[hasil_all["Status"]=="SELISIH"], hasil_all[hasil_all["Status"]=="OK"], numeric_cols),
                                    file_name=f"Horizontal_Check_ALL_{tanggal}.xlsx",
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    key="dl_horiz_all"
                                )
                                st.markdown("---")

                                for tbl in selected_tabel:
                                    st.markdown(f"### Hasil: Tabel {tbl}")
                                    hasil = hasil_all[hasil_all["Tabel"] == tbl].copy()
                                    if hasil.empty:
                                        st.write("Tidak ada hasil untuk tabel ini.")
                                        st.markdown("---")
                                        continue
                                    
                                    # Convert No_Tabel to numeric for sorting
                                    hasil["No_Tabel"] = pd.to_numeric(hasil["No_Tabel"], errors="coerce")
                                    hasil = hasil.sort_values(["No_Tabel", "Tahun"]).reset_index(drop=True)
                                    # Convert back to string to remove decimals if any
                                    hasil["No_Tabel"] = hasil["No_Tabel"].astype(str).str.replace(r"\.0$", "", regex=True)

                                    hasil_selisih = hasil[hasil["Status"] == "SELISIH"].copy()
                                    hasil_ok = hasil[hasil["Status"] == "OK"].copy()

                                    m_col1, m_col2, m_col3 = st.columns(3)
                                    m_col1.metric("Total Dicek", f"{len(hasil):,}")
                                    m_col2.metric("Total OK", f"{len(hasil_ok):,}")
                                    m_col3.metric("Total Selisih", f"{len(hasil_selisih):,}")

                                    view_tab1, view_tab2, view_tab3 = st.tabs(["Summary", "Selisih Only", "OK Only"])
                                    with view_tab1:
                                        st.dataframe(format_df(hasil, numeric_cols), use_container_width=True)
                                    with view_tab2:
                                        if not hasil_selisih.empty:
                                            st.dataframe(format_df(hasil_selisih.drop(columns=["Status"], errors="ignore"), numeric_cols), use_container_width=True)
                                        else:
                                            st.success("Tidak ada data dengan status SELISIH! 🎉")
                                    with view_tab3:
                                        if not hasil_ok.empty:
                                            st.dataframe(format_df(hasil_ok.drop(columns=["Status"], errors="ignore"), numeric_cols), use_container_width=True)
                                        else:
                                            st.info("Tidak ada data dengan status OK.")

                                    # Download button for this table
                                    WIB = pytz.timezone('Asia/Jakarta')
                                    tanggal = datetime.now(WIB).strftime("%Y%m%d_%H%M")
                                    st.download_button(
                                        label=f"📥 Download Hasil {tbl} (Excel)",
                                        data=get_excel_download(hasil, hasil_selisih, hasil_ok, numeric_cols),
                                        file_name=f"Horizontal_Check_{tbl}_{tanggal}.xlsx",
                                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                        key=f"dl_horiz_{tbl}"
                                    )
                                    st.markdown("---")
                                    
                        except Exception as e:
                            st.error(f"Terjadi kesalahan saat memproses data: {e}")

                # =================================================================
                # CROSS-INDICATOR CHECK
                # =================================================================
                elif jenis_check == "Cross-Indicator Check":
                    st.subheader("🔗 Cross-Indicator Check")
                    st.write("Memeriksa konsistensi antar indikator (Spc) menggunakan formula dari Dictionary.")

                    if ref_master_file is None:
                        st.warning("⚠️ Harap upload file Dictionary di panel kiri untuk menjalankan Cross-Indicator Check.")
                    else:
                        try:
                            ref_master_file.seek(0)
                            dictionary = pd.read_excel(ref_master_file, sheet_name="Dictionary")

                            dictionary["No"] = pd.to_numeric(dictionary["No"], errors='coerce').astype(pd.Int64Dtype())
                            
                            ccol1, ccol2 = st.columns(2)
                            with ccol1:
                                tolerance_c = st.number_input("Toleransi Selisih:", min_value=0.0, max_value=100.0, value=0.01, step=0.01)
                            with ccol2:
                                filter_tahun_c = st.number_input("Filter mulai tahun (0 = semua):", min_value=0, max_value=2100, value=0, step=1)

                            with st.spinner("Calculating cross-indicator checks..."):
                                df_check_norm = df_selected.copy()
                                df_check_norm["No"]    = df_check_norm["No"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
                                df_check_norm["Tahun"] = pd.to_numeric(df_check_norm["Tahun"], errors="coerce")
                                df_check_norm = df_check_norm[df_check_norm["No"] != "<NA>"]

                                if filter_tahun_c > 0:
                                    df_check_norm = df_check_norm[df_check_norm["Tahun"] >= filter_tahun_c]
                                    
                                hasil_all = derived_check(df_check_norm, dictionary, tolerance=tolerance_c)
                                numeric_cols = ["Nilai_Asli", "Nilai_Check", "Diff"]
                                
                            if hasil_all.empty:
                                st.info("Tidak ada baris data yang cocok dengan Cross-Indicator Check rules (Spc).")
                            else:
                                WIB = pytz.timezone('Asia/Jakarta')
                                tanggal = datetime.now(WIB).strftime("%Y%m%d_%H%M")
                                
                                st.download_button(
                                    label="📥 Download ALL Tabel (Excel)",
                                    data=get_excel_download(hasil_all, hasil_all[hasil_all["Status"]=="SELISIH"], hasil_all[hasil_all["Status"]=="OK"], numeric_cols),
                                    file_name=f"Cross_Indicator_ALL_{tanggal}.xlsx",
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    key="dl_cross_all"
                                )
                                st.markdown("---")

                                for tbl in selected_tabel:
                                    st.markdown(f"### Hasil: Tabel {tbl}")
                                    hasil = hasil_all[hasil_all["Tabel"] == tbl].copy()
                                    if hasil.empty:
                                        st.write("Tidak ada hasil untuk tabel ini.")
                                        st.markdown("---")
                                        continue

                                    hasil["No_Tabel"] = pd.to_numeric(hasil["No_Tabel"], errors="coerce")
                                    hasil = hasil.sort_values(["No_Tabel", "Tahun"]).reset_index(drop=True)
                                    hasil["No_Tabel"] = hasil["No_Tabel"].astype(str).str.replace(r"\.0$", "", regex=True)

                                    hasil_selisih = hasil[hasil["Status"] == "SELISIH"].copy()
                                    hasil_ok      = hasil[hasil["Status"] == "OK"].copy()

                                    d_col1, d_col2, d_col3 = st.columns(3)
                                    d_col1.metric("Total Dicek", f"{len(hasil):,}")
                                    d_col2.metric("Total OK", f"{len(hasil_ok):,}")
                                    d_col3.metric("Total Selisih", f"{len(hasil_selisih):,}")

                                    d_tab1, d_tab2, d_tab3 = st.tabs(["Summary", "Selisih Only", "OK Only"])
                                    with d_tab1:
                                        st.dataframe(format_df(hasil, numeric_cols), use_container_width=True)
                                    with d_tab2:
                                        if not hasil_selisih.empty:
                                            st.dataframe(format_df(hasil_selisih.drop(columns=["Status"], errors="ignore"), numeric_cols), use_container_width=True)
                                        else:
                                            st.success("Tidak ada derived indicator SELISIH! 🎉")
                                    with d_tab3:
                                        if not hasil_ok.empty:
                                            st.dataframe(format_df(hasil_ok.drop(columns=["Status"], errors="ignore"), numeric_cols), use_container_width=True)
                                        else:
                                            st.info("Tidak ada data dengan status OK.")
                                            
                                    WIB = pytz.timezone('Asia/Jakarta')
                                    tanggal = datetime.now(WIB).strftime("%Y%m%d_%H%M")
                                    st.download_button(
                                        label=f"📥 Download Hasil {tbl} (Excel)",
                                        data=get_excel_download(hasil, hasil_selisih, hasil_ok, numeric_cols),
                                        file_name=f"Cross_Indicator_{tbl}_{tanggal}.xlsx",
                                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                        key=f"dl_cross_{tbl}"
                                    )
                                    st.markdown("---")
                                    
                        except Exception as e:
                            st.error(f"Terjadi kesalahan saat memproses data: {e}")

                # =================================================================
                # VERTICAL CHECK
                # =================================================================
                elif jenis_check == "Vertical Check":
                    st.subheader("📐 Vertical Check")
                    st.write("Memeriksa kesesuaian antara nilai total dan jumlah seluruh rinciannya.")

                    if ref_master_file is None:
                        st.warning("⚠️ Harap upload file Dictionary di panel kiri untuk menjalankan Vertical Check.")
                    else:
                        try:
                            ref_master_file.seek(0)
                            dictionary = pd.read_excel(ref_master_file, sheet_name="Dictionary")

                            vcol1, vcol2 = st.columns(2)
                            with vcol1:
                                tolerance_v = st.number_input("Toleransi Selisih:", min_value=0.0, max_value=100.0, value=0.1, step=0.01, key="tol_v")
                            with vcol2:
                                filter_tahun_v = st.number_input("Filter mulai tahun (0 = semua):", min_value=0, max_value=2100, value=0, step=1, key="filter_v")

                            required_cols = ["Tabel", "No", "Key", "Parent", "Label"]
                            missing_cols = [c for c in required_cols if c not in dictionary.columns]
                            if missing_cols:
                                st.error(f"Kolom berikut tidak ditemukan di Dictionary: {missing_cols}. Pastikan Dictionary memiliki kolom Key, Parent, dan Rule_group.")
                            else:
                                with st.spinner("Building vertical rules & checking..."):
                                    v_rules = build_vertical_rules(dictionary)

                                    if v_rules.empty:
                                        st.warning("Tidak ada vertical rules yang bisa di-generate dari Dictionary.")
                                    else:
                                        df_v = df_selected.copy()
                                        df_v["No"] = df_v["No"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)

                                        hasil_v_all = vertical_check(df_v, v_rules, tolerance=tolerance_v)
                                        numeric_cols = ["Nilai_Asli", "Nilai_Check", "Diff"]

                                        if filter_tahun_v > 0 and not hasil_v_all.empty:
                                            hasil_v_all["Tahun_num"] = pd.to_numeric(hasil_v_all["Tahun"], errors="coerce")
                                            hasil_v_all = hasil_v_all[hasil_v_all["Tahun_num"] >= filter_tahun_v].drop(columns=["Tahun_num"])

                                        if hasil_v_all.empty:
                                            st.info("Tidak ada baris data yang cocok dengan Vertical Check rules.")
                                        else:
                                            WIB = pytz.timezone('Asia/Jakarta')
                                            tanggal = datetime.now(WIB).strftime("%Y%m%d_%H%M")
                                            
                                            st.download_button(
                                                label="📥 Download ALL Tabel (Excel)",
                                                data=get_excel_download(hasil_v_all, hasil_v_all[hasil_v_all["Status"]=="SELISIH"], hasil_v_all[hasil_v_all["Status"]=="OK"], numeric_cols),
                                                file_name=f"Vertical_Check_ALL_{tanggal}.xlsx",
                                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                                key="dl_vert_all"
                                            )
                                            st.markdown("---")

                                            for tbl in selected_tabel:
                                                st.markdown(f"### Hasil: Tabel {tbl}")
                                                hasil_v = hasil_v_all[hasil_v_all["Tabel"] == tbl].copy()
                                                if hasil_v.empty:
                                                    st.write("Tidak ada hasil untuk tabel ini.")
                                                    st.markdown("---")
                                                    continue
                                                
                                                hasil_v["No_Tabel"] = pd.to_numeric(hasil_v["No_Tabel"], errors="coerce")
                                                hasil_v = hasil_v.sort_values(["No_Tabel", "Tahun"]).reset_index(drop=True)
                                                hasil_v["No_Tabel"] = hasil_v["No_Tabel"].astype(str).str.replace(r"\.0$", "", regex=True)

                                                hasil_v_selisih = hasil_v[hasil_v["Status"] == "SELISIH"].copy()
                                                hasil_v_ok      = hasil_v[hasil_v["Status"] == "OK"].copy()

                                                m_col1, m_col2, m_col3 = st.columns(3)
                                                m_col1.metric("Total Dicek", f"{len(hasil_v):,}")
                                                m_col2.metric("Total OK", f"{len(hasil_v_ok):,}")
                                                m_col3.metric("Total Selisih", f"{len(hasil_v_selisih):,}")

                                                v_tab1, v_tab2, v_tab3 = st.tabs(["Summary", "Selisih Only", "OK Only"])
                                                with v_tab1:
                                                    st.dataframe(format_df(hasil_v, numeric_cols), use_container_width=True)
                                                with v_tab2:
                                                    if not hasil_v_selisih.empty:
                                                        st.dataframe(format_df(hasil_v_selisih.drop(columns=["Status"], errors="ignore"), numeric_cols), use_container_width=True)
                                                    else:
                                                        st.success("Tidak ada data dengan status SELISIH! 🎉")
                                                with v_tab3:
                                                    if not hasil_v_ok.empty:
                                                        st.dataframe(format_df(hasil_v_ok.drop(columns=["Status"], errors="ignore"), numeric_cols), use_container_width=True)
                                                    else:
                                                        st.info("Tidak ada data dengan status OK.")

                                                # Download per table
                                                WIB = pytz.timezone('Asia/Jakarta')
                                                tanggal = datetime.now(WIB).strftime("%Y%m%d_%H%M")
                                                st.download_button(
                                                    label=f"📥 Download Hasil {tbl} (Excel)",
                                                    data=get_excel_download(hasil_v, hasil_v_selisih, hasil_v_ok, numeric_cols),
                                                    file_name=f"Vertical_Check_{tbl}_{tanggal}.xlsx",
                                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                                    key=f"dl_vert_{tbl}"
                                                )
                                                st.markdown("---")
                                                
                        except Exception as e:
                            st.error(f"Terjadi kesalahan saat memproses data: {e}")

                # =================================================================
                # KEWAJARAN CHECK
                # =================================================================
                else:
                    st.subheader("📈 Plausibility Check")

                    with st.expander("🛠️ Manage Rules Config", expanded=False):
                        st.write("### Daftar Rules Aktif")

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
                        with st.container():
                            col_r1, col_r2 = st.columns(2)
                            with col_r1:
                                new_name = st.text_input("Nama Rule:")
                                new_tabel_sel = st.multiselect("Pilih Tabel untuk rule ini:", options=tabel_tersedia, default=tabel_tersedia)
                                min_years = st.number_input("Panjang data historis minimal (tahun):", min_value=1, max_value=20, value=5, help="Rekomendasi: 5")
                                filter_tahun = st.number_input("Filter tahun:", min_value=2000, max_value=2100, value=2015)
                            with col_r2:
                                metode_opt = st.selectbox("Pilih Metode:", ["Choose options", "Z-Score", "Modified Z-Score", "Bollinger Bands", "STL", "IQR"], index=0)
                                
                                params = {}
                                ready_to_save = False

                                if metode_opt != "Choose options":
                                    if metode_opt in ["Z-Score", "Modified Z-Score"]:
                                        check_types = st.multiselect("Check Type:", options=["YoY", "MoM", "QoQ"], default=["YoY", "MoM", "QoQ"])
                                        thresh_type = st.radio("Threshold Type:", ["Manual", "Distribusi (Quantile)"], horizontal=True)
                                        auto_thresh = (thresh_type == "Distribusi (Quantile)")
                                        
                                        if auto_thresh:
                                            percentile = st.number_input("Percentile (rekomendasi 95):", min_value=50.0, max_value=100.0, value=95.0)
                                            params = {"check_types": str(check_types), "auto_thresh": True, "percentile": percentile}
                                        else:
                                            if metode_opt == "Z-Score":
                                                z_thresh = st.number_input("Z-score Threshold:", min_value=0.1, max_value=10.0, value=2.5)
                                                params = {"check_types": str(check_types), "z_thresh": z_thresh, "auto_thresh": False}
                                            else:
                                                mod_z_thresh = st.number_input("Modified Z-Score Threshold:", min_value=0.1, max_value=10.0, value=3.5)
                                                params = {"check_types": str(check_types), "mod_z_thresh": mod_z_thresh, "auto_thresh": False}
                                        ready_to_save = True
                                        
                                    elif metode_opt == "Bollinger Bands":
                                        check_types = st.multiselect("Check Type:", options=["YoY", "MoM", "QoQ"], default=["YoY", "MoM", "QoQ"])
                                        window = st.number_input("Window size (rekomendasi 4 untuk quarterly, 12 untuk monthly):", min_value=2, max_value=24, value=4)
                                        n_std = st.number_input("n_std (rekomendasi 2.0):", min_value=0.5, max_value=5.0, value=2.0)
                                        params = {"check_types": str(check_types), "window": window, "n_std": n_std}
                                        ready_to_save = True

                                    elif metode_opt == "STL":
                                        thresh_type = st.radio("Threshold Type:", ["Manual", "Distribusi (Quantile)"], horizontal=True)
                                        auto_thresh = (thresh_type == "Distribusi (Quantile)")
                                        if auto_thresh:
                                            percentile = st.number_input("Percentile (rekomendasi 95):", min_value=50.0, max_value=100.0, value=95.0)
                                            params = {"auto_thresh": True, "percentile": percentile, "min_periods": 16}
                                        else:
                                            z_thresh = st.number_input("Nilai z_thresh untuk residual (rekomendasi 2.5):", min_value=0.1, max_value=10.0, value=2.5)
                                            params = {"z_thresh": z_thresh, "auto_thresh": False, "min_periods": 16}
                                        ready_to_save = True

                                    elif metode_opt == "IQR":
                                        check_types = st.multiselect("Check Type:", options=["YoY", "MoM", "QoQ"], default=["YoY", "MoM", "QoQ"])
                                        multiplier = st.number_input("Multiplier IQR (rekomendasi 1.5):", min_value=0.5, max_value=5.0, value=1.5)
                                        params = {"check_types": str(check_types), "multiplier": multiplier}
                                        ready_to_save = True

                            submit_rule = st.button("Simpan Rule Baru")
                            if submit_rule:
                                if metode_opt == "Choose options":
                                    st.error("Silakan pilih Metode terlebih dahulu.")
                                elif not new_name.strip():
                                    st.error("Nama Rule tidak boleh kosong.")
                                elif ready_to_save:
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

                        if not st.session_state.rules_df.empty:
                            rules_io = BytesIO()
                            st.session_state.rules_df.to_excel(rules_io, index=False)
                            st.download_button(
                                label="📥 Download Rules Config (.xlsx)",
                                data=rules_io.getvalue(),
                                file_name="rules_config.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                            )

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

                        if st.button("▶ Run Plausibility Check"):
                            all_results = []
                            rules_to_run = st.session_state.rules_df[st.session_state.rules_df["No"].isin(active_rules)]

                            with st.spinner("Running plausibility rules..."):
                                for _, rule in rules_to_run.iterrows():
                                    params = parse_params(rule["Parameter"])
                                    min_years_val = int(rule["Min Years"])
                                    filter_thn = int(rule["Filter Tahun"])

                                    tabel_rule = eval(rule["Tabel"]) if str(rule["Tabel"]).startswith("[") else [rule["Tabel"]]
                                    df_rule = df_selected[df_selected["Tabel"].isin(tabel_rule)].copy()

                                    result = pd.DataFrame()
                                    if rule["Metode"] == "Z-Score":
                                        result = compute_growth_rates(df_rule, check_types=params.get("check_types", ["YoY","MoM","QoQ"]),
                                            z_thresh=params.get("z_thresh", 2.5), auto_thresh=params.get("auto_thresh", False),
                                            percentile=params.get("percentile", 95), min_years=min_years_val)
                                    elif rule["Metode"] == "Modified Z-Score":
                                        result = compute_modified_zscore(df_rule, check_types=params.get("check_types", ["YoY","MoM","QoQ"]),
                                            mod_z_thresh=params.get("mod_z_thresh", 3.5), auto_thresh=params.get("auto_thresh", False),
                                            percentile=params.get("percentile", 95), min_years=min_years_val)
                                    elif rule["Metode"] == "Bollinger Bands":
                                        result = compute_bollinger_bands(df_rule, check_types=params.get("check_types", ["YoY","MoM","QoQ"]),
                                            window=params.get("window", 4), n_std=params.get("n_std", 2.0), min_years=min_years_val)
                                    elif rule["Metode"] == "STL":
                                        result = compute_stl(df_rule, z_thresh=params.get("z_thresh", 2.5),
                                            auto_thresh=params.get("auto_thresh", False), percentile=params.get("percentile", 95),
                                            min_periods=params.get("min_periods", 16))
                                    elif rule["Metode"] == "IQR":
                                        result = compute_iqr(df_rule, check_types=params.get("check_types", ["YoY","MoM","QoQ"]),
                                            multiplier=params.get("multiplier", 1.5), min_years=min_years_val)

                                    if not result.empty:
                                        result = result[result["Tahun"] >= filter_thn].copy()
                                        result["Status"] = result["Flag"].map({True: "FLAG", False: "OK"})
                                        result["Nama Rule"] = rule["Nama Rule"]
                                        result["Rule No"] = int(rule["No"])
                                        all_results.append(result)

                            if all_results:
                                final_results = pd.concat(all_results, ignore_index=True)
                                
                                # Export ALL
                                output_all = BytesIO()
                                WIB = pytz.timezone('Asia/Jakarta')
                                tanggal = datetime.now(WIB).strftime("%Y%m%d_%H%M")
                                with pd.ExcelWriter(output_all, engine="openpyxl") as writer:
                                    summary_rows = []
                                    for rule_no in active_rules:
                                        sub = final_results[final_results["Rule No"] == rule_no]
                                        if sub.empty: continue
                                        summary_rows.append({
                                            "Rule No": rule_no, "Nama Rule": sub["Nama Rule"].iloc[0],
                                            "Metode": sub["Metode"].iloc[0], "Total Dicek": len(sub),
                                            "Total FLAG": sub["Status"].eq("FLAG").sum(),
                                            "Total OK": sub["Status"].eq("OK").sum(),
                                        })
                                    if summary_rows:
                                        pd.DataFrame(summary_rows).to_excel(writer, sheet_name="Summary", index=False)
                                    st.session_state.rules_df.to_excel(writer, sheet_name="Rules Config", index=False)
                                    for rule_no in active_rules:
                                        sub = final_results[final_results["Rule No"] == rule_no]
                                        if sub.empty: continue
                                        rule_name = sub["Nama Rule"].iloc[0]
                                        sn = f"R{rule_no}_{rule_name}"[:31]
                                        sub.to_excel(writer, sheet_name=sn, index=False)
                                        flagged = sub[sub["Status"] == "FLAG"]
                                        if not flagged.empty:
                                            sf = f"R{rule_no}_FLAG"[:31]
                                            flagged.to_excel(writer, sheet_name=sf, index=False)
                                            
                                st.download_button(
                                    label="📥 Download Laporan ALL Tabel (Excel)",
                                    data=output_all.getvalue(),
                                    file_name=f"Plausibility_ALL_{tanggal}.xlsx",
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                    key="dl_plaus_all"
                                )
                                st.markdown("---")

                                for tbl in selected_tabel:
                                    st.markdown(f"### Hasil: Tabel {tbl}")
                                    res_tbl = final_results[final_results["Tabel"] == tbl]
                                    if res_tbl.empty:
                                        st.write("Tidak ada hasil plausibility untuk tabel ini.")
                                        st.markdown("---")
                                        continue

                                    flagged_only = res_tbl[res_tbl["Status"] == "FLAG"]
                                    f_col1, f_col2 = st.columns(2)
                                    f_col1.metric("Flagged Records", f"{len(flagged_only):,}")
                                    f_col2.metric("OK Records", f"{len(res_tbl) - len(flagged_only):,}")

                                    numeric_cols_plaus = ["Nilai_Curr", "Nilai_Prev"]
                                    res_tab1, res_tab2 = st.tabs(["Flagged Only", "All Results"])
                                    with res_tab1:
                                        if not flagged_only.empty:
                                            st.dataframe(format_df(flagged_only, numeric_cols_plaus), use_container_width=True)
                                        else:
                                            st.success("Tidak ada Flagged records! 🎉")
                                    with res_tab2:
                                        st.dataframe(format_df(res_tbl, numeric_cols_plaus), use_container_width=True)

                                    # Per table download
                                    output_tbl = BytesIO()
                                    with pd.ExcelWriter(output_tbl, engine="openpyxl") as writer:
                                        summary_rows_tbl = []
                                        for rule_no in active_rules:
                                            sub = res_tbl[res_tbl["Rule No"] == rule_no]
                                            if sub.empty: continue
                                            summary_rows_tbl.append({
                                                "Rule No": rule_no, "Nama Rule": sub["Nama Rule"].iloc[0],
                                                "Metode": sub["Metode"].iloc[0], "Total Dicek": len(sub),
                                                "Total FLAG": sub["Status"].eq("FLAG").sum(),
                                                "Total OK": sub["Status"].eq("OK").sum(),
                                            })
                                        if summary_rows_tbl:
                                            pd.DataFrame(summary_rows_tbl).to_excel(writer, sheet_name="Summary", index=False)
                                            for rule_no in active_rules:
                                                sub = res_tbl[res_tbl["Rule No"] == rule_no]
                                                if sub.empty: continue
                                                rule_name = sub["Nama Rule"].iloc[0]
                                                sn = f"R{rule_no}_{rule_name}"[:31]
                                                sub.to_excel(writer, sheet_name=sn, index=False)
                                                flagged = sub[sub["Status"] == "FLAG"]
                                                if not flagged.empty:
                                                    sf = f"R{rule_no}_FLAG"[:31]
                                                    flagged.to_excel(writer, sheet_name=sf, index=False)
                                            
                                    if summary_rows_tbl:
                                        st.download_button(
                                            label=f"📥 Download Laporan {tbl} (Excel)",
                                            data=output_tbl.getvalue(),
                                            file_name=f"Plausibility_{tbl}_{tanggal}.xlsx",
                                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                            key=f"dl_plaus_{tbl}"
                                        )
                                    st.markdown("---")
                            else:
                                st.warning("Tidak ada hasil yang dihasilkan dari rule yang dipilih.")
