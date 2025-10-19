# Refactored module for Baneshwor branch.
# Provides run_report(client, start_date, end_date) -> BytesIO (Excel workbook with analysis sheets)
from io import BytesIO
import pandas as pd
import re
from openpyxl.utils import get_column_letter
from gspread_dataframe import get_as_dataframe

# --- Configuration (kept as in original script but not used as file paths) ---
FRONTDESK_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1cYFSKk9dWu7k5p_eDfKDrD3ODJIof61TH-1Hg3-CEIc/edit'
FRONTDESK_WORKSHEET = 'New Visitors (2025 Jan/Dec)'
AUS_ADMISSION_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1f-UcjTzFdpM1Ggw9336Q9CiyC6pHuo58typlupcLXK8/'
AUS_ADMISSION_WORKSHEET = '2025'
UK_ADMISSION_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1tx9FYi8ayCcvyKQvWGky7N0R2A15HcRDEZse5Y40TMo/edit'
UK_ADMISSION_WORKSHEET = '2025 Data(Kusum)'
USA_SANGITA_SHEET_URL = 'https://docs.google.com/spreadsheets/d/13GBoNtmDvsZyAQ_onwobQ2c9R84DgdBH93Ob0Y6dTw4/'
USA_SANGITA_WORKSHEET = 'Input'

# Mapping files (expected to exist in repo root)
INSTITUTE_MAPPING_FILE = "Institute_Name_Mapping.xlsx"
COUNSELOR_MAPPING_FILE = "Counselor_Name_Mapping.xlsx"

DATE_FORMAT_DAYFIRST = True

# Utilities
def normalize_text(value: str) -> str:
    return re.sub(r"\s+", " ", str(value).strip().lower())

def split_values(cell_value):
    return [normalize_text(c) for c in re.split(r"[,/]", str(cell_value)) if c.strip()]

def load_mapping(file_path):
    try:
        df = pd.read_excel(file_path)
        df["Original_Name"] = df["Original_Name"].apply(lambda x: normalize_text(x))
        df["Mapped_Name"] = df["Mapped_Name"].astype(str).str.strip()
        return dict(zip(df["Original_Name"], df["Mapped_Name"]))
    except Exception:
        return {}

# Fetch functions (use gspread client passed from app)
def fetch_frontdesk_data(client):
    ws = client.open_by_url(FRONTDESK_SHEET_URL).worksheet(FRONTDESK_WORKSHEET)
    all_values = ws.get_all_values()
    if not all_values or len(all_values) < 2:
        return []
    headers = all_values[0]
    rows = all_values[1:]
    return [dict(zip(headers, row)) for row in rows if any(cell for cell in row)]

def clean_frontdesk(df):
    cols = {c: normalize_text(c).replace(" ", "_") for c in df.columns}
    df.rename(columns=cols, inplace=True)
    for col in df.select_dtypes(include=["object"]).columns:
        df[col] = df[col].astype(str).apply(normalize_text)
    # standardize date column if present
    if "date" in df.columns:
        df["date"] = pd.to_datetime(df["date"], dayfirst=DATE_FORMAT_DAYFIRST, errors="coerce")
    return df

def analyze_frontdesk(df, counselor_map):
    # country counts
    country_counts = {}
    phone_col = "phone_no." if "phone_no." in df.columns else ("phone" if "phone" in df.columns else None)
    country_col = "preferred_country" if "preferred_country" in df.columns else None
    counselor_col = "counselor" if "counselor" in df.columns else None

    if country_col and phone_col:
        for _, row in df.iterrows():
            if pd.notna(row.get(country_col)) and pd.notna(row.get(phone_col)):
                for c in split_values(row.get(country_col)):
                    country_counts[c.title()] = country_counts.get(c.title(), 0) + 1
    country_df = pd.DataFrame(list(country_counts.items()), columns=["Country", "Leads"])

    counselor_counts = {}
    if counselor_col and phone_col:
        for _, row in df.iterrows():
            if pd.notna(row.get(counselor_col)) and pd.notna(row.get(phone_col)):
                for c in split_values(row.get(counselor_col)):
                    mapped = counselor_map.get(c, c.title())
                    counselor_counts[mapped] = counselor_counts.get(mapped, 0) + 1
    counselor_df = pd.DataFrame(list(counselor_counts.items()), columns=["Counselor", "Total_Leads"])
    return country_df.sort_values("Leads", ascending=False), counselor_df.sort_values("Counselor")

# Admission fetchers (simplified: return DataFrame or empty df)
def fetch_worksheet_df(client, url, worksheet_name):
    try:
        ws = client.open_by_url(url).worksheet(worksheet_name)
        df = get_as_dataframe(ws, evaluate_formulas=True, header=0)
        df.dropna(how="all", inplace=True)
        return df
    except Exception:
        return pd.DataFrame()

def clean_admission_data(df, column_mapping, country_name):
    if df is None or df.empty:
        return pd.DataFrame(columns=["phone","date","admission_officer","counselor","institute","intake","country"])
    # standardize headers
    df = df.copy()
    df.columns = [str(c).strip().lower().replace(" ", "_") for c in df.columns]
    # rename based on mapping
    for key, orig in column_mapping.items():
        if isinstance(orig, str):
            clean_orig = orig.strip().lower().replace(" ", "_")
            if clean_orig in df.columns:
                df[key] = df[clean_orig]
            else:
                df[key] = orig if orig.lower() in ["sangita","shreni"] else None
    df["country"] = country_name.lower()
    # normalize text
    for col in df.select_dtypes(include=["object"]).columns:
        df[col] = df[col].astype(str).apply(normalize_text)
    return df[["phone","date","admission_officer","counselor","institute","intake","country"]]

def parse_date_flexible(date_str):
    if pd.isna(date_str) or date_str == "":
        return pd.NaT
    try:
        return pd.to_datetime(date_str, dayfirst=DATE_FORMAT_DAYFIRST, errors="coerce")
    except Exception:
        return pd.to_datetime(date_str, errors="coerce")

def analyze_combined_admission(df):
    # ensure columns
    for col in ["phone","admission_officer","counselor","institute","intake","date","country"]:
        if col not in df.columns:
            df[col] = None
    df_clean = df[df["phone"].notna() & (df["phone"] != "")]
    officer_df = df_clean.drop_duplicates(subset=["phone","country","admission_officer"]).groupby(["country","admission_officer"])["phone"].count().reset_index(name="unique_students")
    counselor_df = df_clean.drop_duplicates(subset=["phone","country","counselor"]).groupby(["country","counselor"])["phone"].count().reset_index(name="Applications")
    # institute analyses
    inst_expanded = df_clean.copy()
    inst_expanded["institute"] = inst_expanded["institute"].astype(str).str.split(r"[,/]")
    inst_expanded = inst_expanded.explode("institute")
    inst_expanded["institute"] = inst_expanded["institute"].astype(str).apply(normalize_text)
    institute_table = inst_expanded.drop_duplicates(subset=["phone","country","institute","intake"]).groupby(["country","institute","intake"])["phone"].count().reset_index(name="unique_students")
    total_institute = inst_expanded.drop_duplicates(subset=["phone","country","institute"]).groupby(["country","institute"])["phone"].count().reset_index(name="unique_students")
    total_intake = inst_expanded.drop_duplicates(subset=["phone","country","intake"]).groupby(["country","intake"])["phone"].count().reset_index(name="unique_students")
    # monthly
    month_df = df_clean.copy()
    month_df["date"] = month_df["date"].apply(parse_date_flexible)
    month_df["month"] = pd.to_datetime(month_df["date"], errors="coerce").dt.to_period("M")
    monthly_leads = month_df.groupby(["country","month"])["phone"].nunique().reset_index(name="unique_students")
    # counselor_institute & officer_institute
    counselor_institute = inst_expanded.drop_duplicates(subset=["phone","country","counselor","institute"]).groupby(["country","counselor","institute"])["phone"].count().reset_index(name="unique_students")
    officer_institute = inst_expanded.drop_duplicates(subset=["phone","country","admission_officer","institute"]).groupby(["country","admission_officer","institute"])["phone"].count().reset_index(name="unique_students")
    return officer_df, counselor_df, institute_table, total_institute, total_intake, monthly_leads, counselor_institute, officer_institute

def compute_conversion(frontdesk_counselors, admission_counselors):
    if frontdesk_counselors is None or admission_counselors is None or admission_counselors.empty:
        return pd.DataFrame(columns=["Counselor","Total_Leads","Applications","Conversion_Rate_%","Countries"])
    all_admission = admission_counselors[admission_counselors["country"].isin(["australia","uk","usa"])]
    apps = all_admission.groupby("counselor")["Applications"].sum().reset_index().rename(columns={"counselor":"Counselor"})
    country_break = all_admission.groupby("counselor").agg({"country":lambda x: ", ".join(sorted(x.unique())),"Applications":"sum"}).reset_index().rename(columns={"counselor":"Counselor","country":"Countries"})
    merged = pd.merge(frontdesk_counselors, apps, left_on="Counselor", right_on="Counselor", how="right").fillna(0)
    merged = pd.merge(merged, country_break[["Counselor","Countries"]], on="Counselor", how="left")
    merged["Conversion_Rate_%"] = (merged["Applications"] / merged["Total_Leads"].replace(0, pd.NA) * 100).round(2)
    return merged[["Counselor","Total_Leads","Applications","Conversion_Rate_%","Countries"]]

def to_excel_bytes(sheets: dict):
    from io import BytesIO
    from openpyxl import Workbook
    from openpyxl.writer.excel import save_virtual_workbook
    wb = Workbook()
    wb.remove(wb.active)
    for name, df in sheets.items():
        ws = wb.create_sheet(title=name[:31])
        ws.append(list(df.columns))
        for r in df.itertuples(index=False, name=None):
            ws.append(list(r))
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                if cell.value is not None:
                    max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = min(max_len+2, 50)
    return BytesIO(save_virtual_workbook(wb))

def run_report(client, start_date, end_date):
    # Frontdesk
    front_raw = fetch_frontdesk_data(client)
    front_df = clean_frontdesk(pd.DataFrame(front_raw))
    date_col = None
    for candidate in ["date","submission_date","date_of_visit"]:
        if candidate in front_df.columns:
            date_col = candidate; break
    if date_col:
        front_df[date_col] = pd.to_datetime(front_df[date_col], errors="coerce")
        front_df = front_df[(front_df[date_col] >= start_date) & (front_df[date_col] <= end_date)]
    counselor_map = load_mapping(COUNSELOR_MAPPING_FILE)
    country_df, frontdesk_counselor = analyze_frontdesk(front_df, counselor_map)

    # Admissions
    aus_df = clean_admission_data(fetch_worksheet_df(client, AUS_ADMISSION_SHEET_URL, AUS_ADMISSION_WORKSHEET), {"phone":"Phone. No.","date":"Submission Date","admission_officer":"Admission_Officer","counselor":"Counselor","institute":"Institute","intake":"Intake"}, "Australia")
    uk_df = clean_admission_data(fetch_worksheet_df(client, UK_ADMISSION_SHEET_URL, UK_ADMISSION_WORKSHEET), {"phone":"Phone","date":"Date","admission_officer":"Admission Officer Name","counselor":"Counselor Name","institute":"University","intake":"Intake"}, "UK")
    usa_sangita = clean_admission_data(fetch_worksheet_df(client, USA_SANGITA_SHEET_URL, USA_SANGITA_WORKSHEET), {"phone":"contact","date":"date","admission_officer":"Sangita","counselor":"case_officer","institute":"provider","intake":"intake"}, "USA")

    combined_df = pd.concat([aus_df, uk_df, usa_sangita], ignore_index=True, sort=False)
    combined_df["date"] = combined_df["date"].apply(parse_date_flexible)
    combined_df = combined_df[(combined_df["date"] >= start_date) & (combined_df["date"] <= end_date)]
    (officer_df, counselor_df, institute_table, total_institute, total_intake, monthly_leads, counselor_institute, officer_institute) = analyze_combined_admission(combined_df)

    conversion_df = compute_conversion(frontdesk_counselor, counselor_df)

    sheets = {
        "Admission_Officers": officer_df if not officer_df.empty else pd.DataFrame(),
        "Counselors": counselor_df if not counselor_df.empty else pd.DataFrame(),
        "Institute_Intake": institute_table if not institute_table.empty else pd.DataFrame(),
        "Intake_Total": total_intake if not total_intake.empty else pd.DataFrame(),
        "Monthly_Trends": monthly_leads if not monthly_leads.empty else pd.DataFrame(),
        "Conversion": conversion_df if not conversion_df.empty else pd.DataFrame()
    }
    return to_excel_bytes(sheets)