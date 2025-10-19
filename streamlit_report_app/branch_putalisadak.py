# Refactored module for Putalisadak branch.
from io import BytesIO
import pandas as pd
import re
from openpyxl.utils import get_column_letter
from gspread_dataframe import get_as_dataframe

FRONTDESK_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1CKZAqTzuAMscqM8micrD4ix1OhlSbalh-ODS5N6Vpo8/edit'
FRONTDESK_WORKSHEETS = [
    'New Visitor 2025 Putalisadak',
    'New Visitors (2025 Jan/Dec)'
]
AUS_ADMISSION_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1sScYnmdM6Pi57-m7cvSVbnei6TMsk5-NqPXY28yKr14/edit'
AUS_ADMISSION_WORKSHEET = 'Application forwarded by Anisha'
UK_EKATA_SHEET_URL = 'https://docs.google.com/spreadsheets/d/108WTW2MhvSsSG6dGivEoIYCpK0-vRu32Bmq5w1T1rRc/'
UK_EKATA_WORKSHEET = 'Ekata_Main'
UK_DEEKSHYA_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1GjYqw9R3Ue9QnNhKznSP5bESApZFaXFR0f8JzI3i-b0/'
UK_DEEKSHYA_WORKSHEET = 'Deekshya_Main'
USA_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1Yxea-N3_ZRufw-hGw2IMJh0HOTRtVZKe3dgU2_vM8Hc/'
USA_WORKSHEET = 'Overall'

INSTITUTE_MAPPING_FILE = "Institute_Name_Mapping.xlsx"
COUNSELOR_MAPPING_FILE = "Counselor_Name_Mapping.xlsx"

DATE_FORMAT_DAYFIRST = True

def normalize_text_safe(value):
    try:
        if pd.isna(value) or value is None:
            return ""
        return re.sub(r"\s+", " ", str(value).strip().lower())
    except:
        return ""

def safe_normalize_column(series):
    series = series.fillna('').astype(str)
    series = series.str.strip().str.lower().str.replace(r'\s+', ' ', regex=True)
    return series

def load_mapping(file_path):
    try:
        df = pd.read_excel(file_path)
        df["Original_Name"] = df["Original_Name"].apply(lambda x: normalize_text_safe(x))
        df["Mapped_Name"] = df["Mapped_Name"].astype(str).str.strip()
        return dict(zip(df["Original_Name"], df["Mapped_Name"]))
    except Exception:
        return {}

def fetch_frontdesk_data(client):
    merged = []
    for ws_name in FRONTDESK_WORKSHEETS:
        try:
            sh = client.open_by_url(FRONTDESK_SHEET_URL).worksheet(ws_name)
            all_values = sh.get_all_values()
            if not all_values:
                continue
            headers = all_values[0]
            data_rows = all_values[1:]
            merged.extend([dict(zip(headers, row)) for row in data_rows if any(x for x in row)])
        except Exception:
            continue
    return merged

def clean_frontdesk(df):
    df = df.copy()
    df.columns = df.columns.str.strip().str.lower().str.replace(" ", "_")
    for col in df.columns:
        if df[col].dtype == "object":
            df[col] = safe_normalize_column(df[col])
    if "date" in df.columns:
        df["date"] = pd.to_datetime(df["date"], dayfirst=DATE_FORMAT_DAYFIRST, errors="coerce")
    return df

def analyze_frontdesk(df, counselor_map):
    phone_col = "contact_number" if "contact_number" in df.columns else ("contact" if "contact" in df.columns else None)
    country_col = "preferred_country" if "preferred_country" in df.columns else None
    counselor_col = "counselor" if "counselor" in df.columns else None

    country_counts = {}
    if country_col and phone_col:
        for _, row in df.iterrows():
            if pd.notna(row.get(country_col)) and pd.notna(row.get(phone_col)):
                for c in str(row.get(country_col)).split(","):
                    c = normalize_text_safe(c)
                    country_counts[c.title()] = country_counts.get(c.title(), 0) + 1
    country_df = pd.DataFrame(list(country_counts.items()), columns=["Country","Leads"])

    counselor_counts = {}
    if counselor_col and phone_col:
        for _, row in df.iterrows():
            if pd.notna(row.get(counselor_col)) and pd.notna(row.get(phone_col)):
                for c in str(row.get(counselor_col)).split(","):
                    c = normalize_text_safe(c)
                    mapped = load_mapping(COUNSELOR_MAPPING_FILE).get(c, c.title())
                    counselor_counts[mapped] = counselor_counts.get(mapped, 0) + 1
    counselor_df = pd.DataFrame(list(counselor_counts.items()), columns=["Counselor","Total_Leads"])
    return country_df.sort_values("Leads", ascending=False), counselor_df.sort_values("Counselor")

def fetch_sheet_df(client, url, worksheet):
    try:
        ws = client.open_by_url(url).worksheet(worksheet)
        df = get_as_dataframe(ws, evaluate_formulas=True, header=0)
        df.dropna(how="all", inplace=True)
        return df
    except Exception:
        return pd.DataFrame()

def parse_date_flexible(date_str):
    if pd.isna(date_str) or date_str == "":
        return pd.NaT
    date_str = str(date_str).strip()
    for fmt in ['%Y/%m/%d','%m/%d/%Y','%d/%m/%Y','%d-%m-%Y','%Y-%m-%d','%d-%B-%Y']:
        try:
            return pd.to_datetime(date_str, format=fmt, errors="raise")
        except:
            continue
    return pd.to_datetime(date_str, errors="coerce")

def clean_admission_data_safe(df, column_mapping, country_name):
    if df is None or df.empty:
        return pd.DataFrame(columns=['phone','date','admission_officer','counselor','institute','intake','country'])
    df = df.copy()
    new_cols = []
    counts = {}
    for i, col in enumerate(df.columns):
        c = str(col).strip().lower().replace(" ","_")
        if c == "": c = f"empty_{i}"
        if c in counts:
            counts[c]+=1
            c = f"{c}_{counts[c]}"
        else:
            counts[c]=0
        new_cols.append(c)
    df.columns = new_cols
    for key, orig in column_mapping.items():
        if isinstance(orig, str) and orig.strip().lower() not in ['ekata','deekshya',' ']:
            clean_orig = orig.strip().lower().replace(" ","_")
            matches = [col for col in df.columns if clean_orig in col]
            if matches:
                df[key] = df[matches[0]]
            else:
                df[key] = None
        else:
            df[key] = orig
    df['country'] = country_name.lower()
    if 'phone' in df.columns:
        df['phone'] = df['phone'].astype(str).str.replace(r'\\D','',regex=True)
    for col in df.select_dtypes(include=['object']).columns:
        df[col] = df[col].fillna('').astype(str).str.strip().str.lower().str.replace(r'\s+',' ',regex=True)
    required = ['phone','date','admission_officer','counselor','institute','intake','country']
    for c in required:
        if c not in df.columns:
            df[c]=None
    return df[required]

def analyze_combined_admission(df):
    for col in ['phone','admission_officer','counselor','institute','intake','date','country']:
        if col not in df.columns:
            df[col]=None
    df_clean = df[df['phone'].notna() & (df['phone'] != '')]
    officer_df = df_clean.drop_duplicates(subset=['phone','country','admission_officer']).groupby(['country','admission_officer'])['phone'].count().reset_index(name='unique_students')
    counselor_df = df_clean.drop_duplicates(subset=['phone','country','counselor']).groupby(['country','counselor'])['phone'].count().reset_index(name='Applications')
    inst_expanded = df_clean.copy()
    inst_expanded['institute'] = inst_expanded['institute'].astype(str).str.split(r'[,/]')
    inst_expanded = inst_expanded.explode('institute')
    inst_expanded['institute'] = inst_expanded['institute'].astype(str).str.strip().str.lower().str.replace(r'\s+',' ',regex=True)
    institute_table = inst_expanded.drop_duplicates(subset=['phone','country','institute','intake']).groupby(['country','institute','intake'])['phone'].count().reset_index(name='unique_students')
    total_institute = inst_expanded.drop_duplicates(subset=['phone','country','institute']).groupby(['country','institute'])['phone'].count().reset_index(name='unique_students')
    total_intake = inst_expanded.drop_duplicates(subset=['phone','country','intake']).groupby(['country','intake'])['phone'].count().reset_index(name='unique_students')
    month_df = df_clean.copy()
    month_df['date'] = month_df['date'].apply(parse_date_flexible)
    month_df['month'] = pd.to_datetime(month_df['date'], errors='coerce').dt.to_period('M')
    monthly_leads = month_df.groupby(['country','month'])['phone'].nunique().reset_index(name='unique_students')
    counselor_institute = inst_expanded.drop_duplicates(subset=['phone','country','counselor','institute']).groupby(['country','counselor','institute'])['phone'].count().reset_index(name='unique_students')
    officer_institute = inst_expanded.drop_duplicates(subset=['phone','country','admission_officer','institute']).groupby(['country','admission_officer','institute'])['phone'].count().reset_index(name='unique_students')
    return officer_df, counselor_df, institute_table, total_institute, total_intake, monthly_leads, counselor_institute, officer_institute

def compute_conversion(frontdesk_counselors, admission_counselors):
    if frontdesk_counselors is None or admission_counselors is None or admission_counselors.empty:
        return pd.DataFrame(columns=['Counselor','Total_Leads','Applications','Conversion_Rate_%','Countries'])
    all_admission = admission_counselors[admission_counselors['country'].isin(['australia','uk','usa'])]
    apps = all_admission.groupby('counselor')['Applications'].sum().reset_index().rename(columns={'counselor':'Counselor'})
    country_break = all_admission.groupby('counselor').agg({'country':lambda x: ', '.join(sorted(x.unique())),'Applications':'sum'}).reset_index().rename(columns={'counselor':'Counselor','country':'Countries'})
    merged = pd.merge(frontdesk_counselors, apps, on='Counselor', how='right').fillna(0)
    merged = pd.merge(merged, country_break[['Counselor','Countries']], on='Counselor', how='left')
    merged['Conversion_Rate_%'] = (merged['Applications'] / merged['Total_Leads'].replace(0, pd.NA) * 100).round(2)
    return merged[['Counselor','Total_Leads','Applications','Conversion_Rate_%','Countries']]

def to_excel_bytes(sheets):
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
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = min(max_len+2, 50)
    return BytesIO(save_virtual_workbook(wb))

def run_report(client, start_date, end_date):
    # Frontdesk
    front_raw = fetch_frontdesk_data(client)
    front_df = clean_frontdesk(pd.DataFrame(front_raw))
    if 'date' in front_df.columns:
        front_df['date'] = pd.to_datetime(front_df['date'], dayfirst=DATE_FORMAT_DAYFIRST, errors='coerce')
        front_df = front_df[(front_df['date'] >= start_date) & (front_df['date'] <= end_date)]
    counselor_map = load_mapping(COUNSELOR_MAPPING_FILE)
    country_df, frontdesk_counselor = analyze_frontdesk(front_df, counselor_map)

    # Admissions
    aus_df = clean_admission_data_safe(fetch_sheet_df(client, AUS_ADMISSION_SHEET_URL, AUS_ADMISSION_WORKSHEET), {"phone":"Phone Number","date":"Forwarded Date","admission_officer":"Forwarded to","counselor":"Counselor","institute":"Uni/Location","intake":" "}, "Australia")
    uk_ekata_df = clean_admission_data_safe(fetch_sheet_df(client, UK_EKATA_SHEET_URL, UK_EKATA_WORKSHEET), {"phone":"Mobile Number","date":"Applied Date","admission_officer":"Ekata","counselor":"Counsellor","institute":"Institutions applied","intake":"Intake"}, "UK")
    uk_deekshya_df = clean_admission_data_safe(fetch_sheet_df(client, UK_DEEKSHYA_SHEET_URL, UK_DEEKSHYA_WORKSHEET), {"phone":"Mobile Number","date":"Applied Date","admission_officer":"Deekshya","counselor":"Counsellor","institute":"Institutions applied","intake":"Intake"}, "UK")
    usa_df = clean_admission_data_safe(fetch_sheet_df(client, USA_SHEET_URL, USA_WORKSHEET), {"phone":"Contact","date":"Date","admission_officer":"Admission Officer","counselor":"Counselor","institute":"University/College","intake":"Intake"}, "USA")

    dfs = [df for df in [aus_df, uk_ekata_df, uk_deekshya_df, usa_df] if not df.empty]
    combined = pd.concat(dfs, ignore_index=True) if dfs else pd.DataFrame(columns=['phone','date','admission_officer','counselor','institute','intake','country'])
    combined['date'] = combined['date'].apply(parse_date_flexible)
    combined = combined[(combined['date'] >= start_date) & (combined['date'] <= end_date)]

    (officer_df, counselor_df, institute_table, total_institute, total_intake, monthly_leads, counselor_institute, officer_institute) = analyze_combined_admission(combined)
    conversion_df = compute_conversion(country_df if not country_df.empty else pd.DataFrame(), counselor_df)

    sheets = {
        "Admission_Officers": officer_df if not officer_df.empty else pd.DataFrame(),
        "Counselors": counselor_df if not counselor_df.empty else pd.DataFrame(),
        "Institute_Intake": institute_table if not institute_table.empty else pd.DataFrame(),
        "Intake_Total": total_intake if not total_intake.empty else pd.DataFrame(),
        "Monthly_Trends": monthly_leads if not monthly_leads.empty else pd.DataFrame(),
        "Conversion": conversion_df if not conversion_df.empty else pd.DataFrame()
    }
    return to_excel_bytes(sheets)