import streamlit as st
import pandas as pd
import json
from google.oauth2.service_account import Credentials
from io import BytesIO
import gspread

import branch_baneshwor as baneshwor
import branch_putalisadak as putalisadak

st.set_page_config(page_title="Branch Report Generator", page_icon="📊", layout="wide")
st.title("📊 Branch Application Report Generator")

st.markdown("""
This app runs analysis for two branches and returns a downloadable Excel report (analysis-only, no raw tabs).
Credentials: place your service account JSON into Streamlit secrets as `GOOGLE_CREDENTIALS` (see README).
""")

branch = st.selectbox("Select Branch", ["Baneshwor", "Putalisadak"])
col1, col2 = st.columns(2)
with col1:
    start_date = st.date_input("Start Date")
with col2:
    end_date = st.date_input("End Date")

run = st.button("Run Report")

if run:
    if start_date is None or end_date is None:
        st.warning("Please select both start and end dates.")
    else:
        if start_date > end_date:
            st.warning("Start date must be before or equal to end date.")
        else:
            with st.spinner("Running analysis — this may take a minute..."):
                # Load credentials from secrets
                try:
                    raw = st.secrets["GOOGLE_CREDENTIALS"]
                except Exception as e:
                    st.error("Missing GOOGLE_CREDENTIALS in Streamlit secrets. See README.")
                    st.stop()
                try:
                    creds_info = json.loads(raw)
                except Exception:
                    try:
                        creds_info = eval(raw)
                    except Exception as e:
                        st.error("Unable to parse GOOGLE_CREDENTIALS. Make sure it's valid JSON.")
                        st.stop()
                creds = Credentials.from_service_account_info(creds_info)
                client = gspread.authorize(creds)

                start = pd.to_datetime(start_date)
                end = pd.to_datetime(end_date)

                try:
                    if branch == "Baneshwor":
                        output = baneshwor.run_report(client, start, end)
                    else:
                        output = putalisadak.run_report(client, start, end)
                except Exception as e:
                    st.exception(e)
                    st.stop()

                output.seek(0)
                fname = f"{branch}_Report_{start.strftime('%Y%m%d')}_{end.strftime('%Y%m%d')}.xlsx"
                st.success("Report ready ✅")
                st.download_button("📥 Download Excel Report", data=output.getvalue(), file_name=fname, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")