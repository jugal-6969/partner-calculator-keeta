import streamlit as st
import pandas as pd
from io import BytesIO
from datetime import datetime
import uuid

# ---------------- PAGE ----------------
st.set_page_config(page_title="Keeta - Partner Earnings", page_icon="🍕", layout="wide")

# ---------------- HELPERS ----------------

def uid():
    return str(uuid.uuid4())[:8]

# Treat deductions and other as negative automatically

def calc_total(base, deduction, bonus, other):
    try:
        return float(base or 0) - float(deduction or 0) - float(other or 0) + float(bonus or 0)
    except Exception:
        return 0.0


def to_excel(df: pd.DataFrame) -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False, sheet_name='Partner Earnings')
        workbook = writer.book
        worksheet = writer.sheets['Partner Earnings']
        for i, col in enumerate(df.columns):
            series = df[col].astype(str)
            max_len = max(series.map(len).max(), len(col)) + 2
            worksheet.set_column(i, i, max_len)
    return output.getvalue()

# ---------------- STATE ----------------
if 'partners' not in st.session_state:
    st.session_state.partners = pd.DataFrame(columns=[
        'Record ID', 'Date Added', 'Partner Name', 'Emirate', 'Base Earning', 'Deduction', 'Bonus', 'Other', 'Total', 'Remarks'
    ])

# ---------------- STYLE ----------------
st.markdown("<style>thead th{color: #000 !important;} .stDataFrame table{font-size:14px;}</style>", unsafe_allow_html=True)

# ---------------- HEADER ----------------
st.title('Keeta — Partner Earnings (Clean)')
st.markdown('**Quick add a partner** — type new or select existing')

# ---------------- QUICK ADD FORM ----------------
existing_partners = st.session_state.partners['Partner Name'].unique().tolist()
with st.form('quick_add', clear_on_submit=True):
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        name_input = st.text_input('New Partner Name', placeholder='e.g. John Doe')
        name_select = st.selectbox('Or select existing', options=[''] + existing_partners, index=0)
        # use new input if provided, else selected
        name = name_input.strip() if name_input.strip() else name_select.strip()
        emirate = st.selectbox('Emirate', options=['Dubai','Abu Dhabi','Sharjah','Ajman','Ras Al Khaimah','Fujairah','Umm Al Quwain'])
    with c2:
        base = st.number_input('Base Earning (AED)', min_value=0.0, step=1.0, format='%f')
        deduction = st.number_input('Deduction (AED)', min_value=0.0, step=1.0, format='%f')
    with c3:
        bonus = st.number_input('Bonus (AED)', min_value=0.0, step=1.0, format='%f')
        other = st.number_input('Other (AED)', min_value=0.0, step=1.0, format='%f')
    with c4:
        remarks = st.text_input('Remarks')
        submitted = st.form_submit_button('Add partner')

    if submitted:
        if not name:
            st.error('Partner name required')
        else:
            total = calc_total(base, deduction, bonus, other)
            new = {
                'Record ID': uid(),
                'Date Added': datetime.today().strftime('%Y-%m-%d'),
                'Partner Name': name.title(),
                'Emirate': emirate,
                'Base Earning': round(base,2),
                'Deduction': round(deduction,2),
                'Bonus': round(bonus,2),
                'Other': round(other,2),
                'Total': round(total,2),
                'Remarks': remarks
            }
            st.session_state.partners = pd.concat([st.session_state.partners, pd.DataFrame([new])], ignore_index=True)
            st.success(f"Added {name.title()} — Total: {new['Total']} AED")

st.markdown('---')

# ---------------- BULK UPLOAD ----------------
st.subheader('Bulk upload — CSV or Excel')
st.markdown('Upload a file with these columns exactly: **Partner Name, Emirate, Base Earning, Deduction, Bonus, Other, Remarks**.')
upload = st.file_uploader('Choose CSV or Excel file', type=['csv','xlsx'])
if upload is not None:
    try:
        if str(upload.name).lower().endswith('.csv'):
            df_up = pd.read_csv(upload)
        else:
            df_up = pd.read_excel(upload, engine='openpyxl')
        required = ['Partner Name','Emirate','Base Earning','Deduction','Bonus','Other']
        if not all(col in df_up.columns for col in required):
            st.error('File missing required columns.')
        else:
            df_up = df_up.copy()
            df_up['Record ID'] = [uid() for _ in range(len(df_up))]
            df_up['Date Added'] = datetime.today().strftime('%Y-%m-%d')
            if 'Remarks' not in df_up.columns:
                df_up['Remarks'] = ''
            for c in ['Base Earning','Deduction','Bonus','Other']:
                df_up[c] = pd.to_numeric(df_up[c], errors='coerce').fillna(0.0)
            df_up['Total'] = df_up.apply(lambda r: calc_total(r['Base Earning'], r['Deduction'], r['Bonus'], r['Other']), axis=1)
            df_up = df_up[['Record ID','Date Added','Partner Name','Emirate','Base Earning','Deduction','Bonus','Other','Total','Remarks']]
            st.session_state.partners = pd.concat([st.session_state.partners, df_up], ignore_index=True)
            st.success(f'Imported {len(df_up)} rows successfully.')
    except Exception as e:
        st.error('Upload failed: ' + str(e))

st.markdown('---')

# ---------------- SIMPLE ACTIONS ----------------
c1, c2, c3 = st.columns([1,1,1])
with c1:
    if st.button('Download current as Excel') and not st.session_state.partners.empty:
        st.download_button('Download Excel', to_excel(st.session_state.partners), 'keeta_partners.xlsx', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
with c2:
    if st.button('Clear all data'):
        st.session_state.partners = st.session_state.partners.iloc[0:0]
        st.success('Cleared all records')
with c3:
    if st.button('Recalculate Totals') and not st.session_state.partners.empty:
        st.session_state.partners['Total'] = st.session_state.partners.apply(lambda r: calc_total(r['Base Earning'], r['Deduction'], r['Bonus'], r['Other']), axis=1)
        st.success('Recalculated totals')

st.markdown('---')

# ---------------- DISPLAY ----------------
st.subheader('Partners list')
if st.session_state.partners.empty:
    st.info('No partners yet — use Quick add or Bulk upload.')
else:
    df_display = st.session_state.partners[['Date Added','Partner Name','Emirate','Base Earning','Deduction','Bonus','Other','Total','Remarks']]
    df_display = df_display.sort_values('Date Added', ascending=False).reset_index(drop=True)
    styled = df_display.style.format({
        'Base Earning': 'AED {:,.2f}',
        'Deduction': 'AED {:,.2f}',
        'Bonus': 'AED {:,.2f}',
        'Other': 'AED {:,.2f}',
        'Total': 'AED {:,.2f}'
    }).set_table_styles([
        {'selector': 'th', 'props': [('color', 'black'), ('text-align','center')]},
        {'selector': 'td', 'props': [('text-align','center')]}
    ])
    st.dataframe(styled, use_container_width=True)

st.markdown('---')
st.caption('Columns: date | partner name | emirate | base earning | deduction | bonus | other | total | remarks — totals are in AED.')
