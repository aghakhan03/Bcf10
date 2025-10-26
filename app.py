
import streamlit as st
import pandas as pd, re
from io import BytesIO
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

st.set_page_config(page_title="Branch Code Finder v10", layout="wide")
st.title("Branch Code Finder v10 (Progressive)")
priority_file = st.sidebar.file_uploader("Upload PriorityRules.xlsx (optional)", type=["xlsx","xls"])
uploaded_target = st.file_uploader("Upload Target Excel (Bank Code, Branch Code, Bank Branch)", type=["xlsx"])
uploaded_db = st.file_uploader("Upload BankBranches.xlsx (master)", type=["xlsx"])

def normalize(text):
    if pd.isna(text): return ""
    s = str(text).lower()
    s = re.sub(r'[^0-9a-z\\s]+', ' ', s)
    s = re.sub(r'\\s+', ' ', s).strip()
    return s

def load_rules(path=None):
    data = {'Priority Level': ['Priority Keywords','City List'],
            'Keywords': ['head office, main office, cad, rcad, rhq, regional office','karachi, lahore, faisalabad, islamabad, rawalpindi'] ,
            'Type': ['generic','city']}
    df = pd.DataFrame(data)
    if path is not None:
        try:
            df2 = pd.read_excel(path)
            return df2
        except Exception:
            return df
    return df

def find_code(text, group_df, pk_list, cities):
    s = normalize(text)
    if not s: return None
    for pk in pk_list:
        if pk in s:
            found = group_df[group_df['_bank_norm'].str.contains(re.escape(pk))]
            if not found.empty: return found.iloc[0]['Branch Code']
    for city in cities:
        if city in s and len(s.split())>1:
            cand = group_df[group_df['_bank_norm'].str.contains(re.escape(city))]
            if not cand.empty:
                for _, r in cand.iterrows():
                    if s in normalize(r['Bank Branch']): return r['Branch Code']
                return cand.iloc[0]['Branch Code']
    for city in cities:
        if city in s and (len(s.split())==1 or 'main' in s or 'branch' in s):
            cand = group_df[group_df['_bank_norm'].str.contains(re.escape(city))]
            if not cand.empty: return cand.iloc[0]['Branch Code']
    tokens = [t for t in s.split() if len(t)>2]
    if tokens:
        for _, r in group_df.iterrows():
            normb = normalize(r['Bank Branch'])
            match_count = sum(1 for t in tokens if t in normb)
            if match_count>=2: return r['Branch Code']
        for t in tokens[::-1]:
            found = group_df[group_df['_bank_norm'].str.contains(re.escape(t))]
            if not found.empty: return found.iloc[0]['Branch Code']
    return None

if uploaded_target and uploaded_db:
    rules_df = load_rules(priority_file)
    pk_list = []
    cities = []
    if 'Keywords' in rules_df.columns and 'Type' in rules_df.columns:
        for _, r in rules_df.iterrows():
            if str(r['Type']).strip().lower()=='generic':
                pk_list += [k.strip().lower() for k in str(r['Keywords']).split(',') if k.strip()]
            if str(r['Type']).strip().lower()=='city':
                cities += [c.strip().lower() for c in str(r['Keywords']).split(',') if c.strip()]
    if not pk_list: pk_list = ['head office','main office','cad','rcad','rhq','regional office']
    if not cities: cities = ['karachi','lahore','faisalabad','islamabad','rawalpindi']

    master = pd.read_excel(uploaded_db, dtype=str)
    target = pd.read_excel(uploaded_target, dtype=str)
    for col in ['Bank Code','Branch Code','Bank Branch']:
        if col not in master.columns:
            st.error("Master must contain Bank Code, Branch Code, Bank Branch"); st.stop()
    for col in ['Bank Code','Branch Code','Bank Branch']:
        if col not in target.columns:
            st.error("Target must contain Bank Code, Branch Code, Bank Branch"); st.stop()

    master = master.copy()
    master['Bank Code'] = master['Bank Code'].astype(str).str.strip()
    master['Branch Code'] = master['Branch Code'].astype(str).str.strip()
    master['_bank_norm'] = master['Bank Branch'].apply(normalize)
    groups = {k: g.copy() for k,g in master.groupby('Bank Code')}

    total = len(target)
    progress = st.progress(0)
    result_codes = [None]*total
    for i, row in target.iterrows():
        bank_code = str(row.get('Bank Code','')).strip()
        text = row.get('Bank Branch','')
        group = groups.get(bank_code)
        if group is None:
            result_codes[i] = None
        else:
            result_codes[i] = find_code(text, group, pk_list, cities)
        progress.progress(int(((i+1)/total)*100))
    out_df = pd.DataFrame({
        'Bank Code': target['Bank Code'].astype(str),
        'Branch Code': [c if c is not None else '' for c in result_codes],
        'Bank Branch': target['Bank Branch'].astype(str)
    })
    out = BytesIO(); out_df.to_excel(out, index=False, engine='openpyxl'); out.seek(0)
    wb = load_workbook(filename=BytesIO(out.getvalue())); ws = wb.active
    yellow = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
    for idx, c in enumerate(result_codes):
        if c is None:
            excel_row = idx+2
            if excel_row <= ws.max_row:
                for cell in ws[excel_row]:
                    cell.fill = yellow
    final = BytesIO(); wb.save(final); final.seek(0)
    st.success("Matching complete"); st.download_button("📥 Download Results.xlsx", data=final, file_name="Results.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
else:
    st.info("Upload both Target and BankBranches.xlsx to begin")
