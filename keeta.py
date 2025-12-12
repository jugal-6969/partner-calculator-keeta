import streamlit as st
import pandas as pd
from io import BytesIO
from datetime import datetime
import uuid
import altair as alt
import os

# ---------------- CONFIG ----------------
st.set_page_config(page_title="Keeta - Partner Dashboard", page_icon="📊", layout="wide")
DATA_FILE = "partners_data.csv"
BACKUP_FOLDER = "backups"

if not os.path.exists(BACKUP_FOLDER):
    os.makedirs(BACKUP_FOLDER)

# ---------------- HELPERS ----------------
def uid():
    return str(uuid.uuid4())[:8]

def calc_total(base, deduction, bonus, other):
    try:
        return float(base or 0) - float(deduction or 0) + float(bonus or 0) - float(other or 0)
    except:
        return 0.0

def save_data(df):
    df.to_csv(DATA_FILE, index=False)
    df.to_csv(f"{BACKUP_FOLDER}/partners_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv", index=False)

def load_data():
    if os.path.exists(DATA_FILE):
        df = pd.read_csv(DATA_FILE)
        df["Date Added"] = pd.to_datetime(df["Date Added"])
        return df
    return pd.DataFrame(columns=[
        'Record ID','Date Added','Partner Name','Emirate',
        'Base Earning','Deduction','Bonus','Other','Total','Remarks'
    ])

def to_excel(df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False, sheet_name="Partner Earnings")
    return output.getvalue()

# ---------------- STATE ----------------
if "partners" not in st.session_state:
    st.session_state.partners = load_data()

# ---------------- STYLING ----------------
st.markdown("""
<style>
thead th { color:black !important; }
.stDataFrame table { font-size: 14px; }
</style>
""", unsafe_allow_html=True)

# ---------------- HEADER ----------------
st.title("Keeta — Partner Dashboard & Analytics")
st.markdown("Add, edit, delete, filter, and visualize partner earnings easily.")

# ---------------- QUICK ADD ----------------
st.subheader("Add Partner Entry")

with st.form("quick_add", clear_on_submit=True):
    c1, c2, c3, c4 = st.columns(4)

    existing_partners = sorted(st.session_state.partners["Partner Name"].unique())
    partner_options = ["Add new partner..."] + existing_partners

    with c1:
        choice = st.selectbox("Select Partner", partner_options)
        if choice == "Add new partner...":
            partner = st.text_input("Enter new Partner name")
        else:
            partner = choice

        emirate = st.selectbox("Emirate", [
            "Dubai","Abu Dhabi","Sharjah","Ajman",
            "Ras Al Khaimah","Fujairah","Umm Al Quwain"
        ])

    with c2:
        base = st.number_input("Base Earning", min_value=0.0, step=1.0)
        deduction = st.number_input("Deduction", min_value=0.0, step=1.0)

    with c3:
        bonus = st.number_input("Bonus", min_value=0.0, step=1.0)
        other = st.number_input("Other", min_value=0.0, step=1.0)

    with c4:
        remarks = st.text_input("Remarks")
        submit_new = st.form_submit_button("Add Partner")

    if submit_new:
        if not partner.strip():
            st.error("Partner name required")
        else:
            total = calc_total(base, deduction, bonus, other)
            new_row = {
                "Record ID": uid(),
                "Date Added": datetime.today(),
                "Partner Name": partner.title(),
                "Emirate": emirate,
                "Base Earning": base,
                "Deduction": deduction,
                "Bonus": bonus,
                "Other": other,
                "Total": total,
                "Remarks": remarks
            }
            st.session_state.partners = pd.concat(
                [st.session_state.partners, pd.DataFrame([new_row])], ignore_index=True
            )
            save_data(st.session_state.partners)
            st.success(f"Added {partner.title()} — Total: AED {total:,.2f}")

# ---------------- FILTERS ----------------
st.subheader("Search / Filter Partners")

name_filter = st.text_input("Partner name contains")
emirate_filter = st.selectbox("Emirate filter", ["All"] + list(st.session_state.partners['Emirate'].unique()))
remarks_filter = st.text_input("Remarks contains")

df_filtered = st.session_state.partners.copy()

if name_filter:
    df_filtered = df_filtered[df_filtered["Partner Name"].str.contains(name_filter, case=False, na=False)]
if emirate_filter != "All":
    df_filtered = df_filtered[df_filtered["Emirate"] == emirate_filter]
if remarks_filter:
    df_filtered = df_filtered[df_filtered["Remarks"].str.contains(remarks_filter, case=False, na=False)]

# ---------------- PARTNERS TABLE ----------------
st.subheader("Partners List")

df_filtered = st.session_state.partners.copy()
df_filtered = df_filtered.sort_values("Date Added", ascending=False).reset_index(drop=True)

if df_filtered.empty:
    st.info("No partners match filters.")
else:
    # Table headers
    headers = ['Date Added','Partner Name','Emirate','Base Earning','Deduction','Bonus','Other','Total','Remarks','Delete']
    cols = st.columns([2,2,1,1,1,1,1,1,2,1])
    for col, header in zip(cols, headers):
        col.markdown(f"**{header}**")

    # Table rows with Delete button per row
    for idx, row in df_filtered.iterrows():
        cols = st.columns([2,2,1,1,1,1,1,1,2,1])
        cols[0].write(row['Date Added'].strftime('%Y-%m-%d') if isinstance(row['Date Added'], pd.Timestamp) else row['Date Added'])
        cols[1].write(row['Partner Name'])
        cols[2].write(row['Emirate'])
        cols[3].write(f"AED {row['Base Earning']:,.2f}")
        cols[4].write(f"AED {row['Deduction']:,.2f}")
        cols[5].write(f"AED {row['Bonus']:,.2f}")
        cols[6].write(f"AED {row['Other']:,.2f}")
        cols[7].write(f"AED {row['Total']:,.2f}")
        cols[8].write(row['Remarks'])

        # Delete button per row
        if cols[9].button("Delete", key=f"del_{row['Record ID']}"):
            st.session_state.partners = st.session_state.partners[st.session_state.partners['Record ID'] != row['Record ID']]
            save_data(st.session_state.partners)
            st.experimental_rerun()

# ---------------- BULK UPLOAD ----------------
st.subheader("Bulk Upload — CSV or Excel")

upload = st.file_uploader("Choose file", type=["csv","xlsx"])

if upload:
    try:
        df_up = pd.read_csv(upload) if upload.name.endswith(".csv") else pd.read_excel(upload)

        required = ['Partner Name','Emirate','Base Earning','Deduction','Bonus','Other']
        if not all(col in df_up.columns for col in required):
            st.error("Missing required columns.")
        else:
            df_up['Record ID'] = [uid() for _ in range(len(df_up))]
            df_up['Date Added'] = datetime.today()
            df_up['Remarks'] = df_up.get("Remarks", "")

            for c in ['Base Earning','Deduction','Bonus','Other']:
                df_up[c] = pd.to_numeric(df_up[c], errors='coerce').fillna(0.0)

            df_up['Total'] = df_up.apply(
                lambda r: calc_total(r['Base Earning'], r['Deduction'], r['Bonus'], r['Other']),
                axis=1
            )

            df_up = df_up[['Record ID','Date Added','Partner Name','Emirate',
                           'Base Earning','Deduction','Bonus','Other','Total','Remarks']]

            st.session_state.partners = pd.concat([st.session_state.partners, df_up], ignore_index=True)
            save_data(st.session_state.partners)
            st.success(f"Imported {len(df_up)} rows successfully.")

    except Exception as e:
        st.error(f"Upload failed: {e}")

# ---------------- DASHBOARD ----------------
st.markdown("---")
st.subheader("Dashboard & Analytics")

df_dash = st.session_state.partners.copy()

if not df_dash.empty:
    df_partner_total = df_dash.groupby("Partner Name")[["Base Earning","Deduction","Bonus","Other","Total"]].sum().reset_index()
    df_emirate_total = df_dash.groupby("Emirate")[["Base Earning","Deduction","Bonus","Other","Total"]].sum().reset_index()

    st.write("**Partner-wise Total**")
    st.dataframe(df_partner_total)

    st.write("**Emirate-wise Total**")
    st.dataframe(df_emirate_total)

    st.altair_chart(
        alt.Chart(df_partner_total).mark_bar().encode(
            x="Partner Name", y="Total", tooltip=["Partner Name","Total"]
        ).properties(title="Total Earnings by Partner"),
        use_container_width=True
    )

    st.altair_chart(
        alt.Chart(df_emirate_total).mark_bar().encode(
            x="Emirate", y="Total", tooltip=["Emirate","Total"]
        ).properties(title="Total Earnings by Emirate"),
        use_container_width=True
    )

# ---------------- DOWNLOAD ----------------
st.markdown("---")
if not df_filtered.empty:
    st.download_button(
        "Download Filtered Excel",
        to_excel(df_filtered),
        "keeta_filtered.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
