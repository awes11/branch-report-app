# Streamlit Branch Report App - Deployment Guide

## Overview
This app generates analysis Excel reports for two branches (Baneshwor and Putalisadak) using a Google Service Account.
The app is designed for easy deployment on Streamlit Cloud.

## Files
- `app.py` - main Streamlit application (UI).
- `branch_baneshwor.py` - Baneshwor branch logic, exposes `run_report(client, start_date, end_date)`.
- `branch_putalisadak.py` - Putalisadak branch logic, exposes `run_report(client, start_date, end_date)`.
- `Institute_Name_Mapping.xlsx`, `Counselor_Name_Mapping.xlsx` - mapping templates (replace with real files).
- `requirements.txt` - python dependencies.
- `.streamlit/secrets.toml` - template for service account JSON (do NOT commit your real secrets to public repo!).

## Steps to Deploy on Streamlit Cloud
1. Create a new GitHub repository and push the contents of this folder.
2. On Streamlit Cloud, create a new app and connect it to your GitHub repo. Select `app.py` as the entry file.
3. Add your Google service account JSON to Streamlit Secrets:
   - In the Streamlit app page -> Manage app -> Secrets.
   - Add a secret `GOOGLE_CREDENTIALS` with the entire JSON content as its value. Example:
     ```toml
     GOOGLE_CREDENTIALS = '''
     { "type": "service_account", "project_id": "...", ... }
     '''
     ```
4. Deploy. Wait a minute for the app to build. Open the live URL and test with date ranges.
5. Replace the dummy mapping files with your real mapping Excel files in the repo and redeploy if needed.

## Security notes
- Do NOT commit your real service account JSON into the repo. Use Streamlit Secrets.
- Generated Excel files are produced in-memory and returned to the user; nothing is stored persistently by the app.
- Anyone with the Streamlit URL and access to the app can run reports; control access via Streamlit Cloud settings if needed.

## Troubleshooting
- If authorization fails, check the service account JSON is correct and the service account has access to the Google Sheets.
- If a particular sheet name/worksheet fails, verify the exact worksheet names in the original Google Sheet and update the URL/worksheet constants in the branch module.