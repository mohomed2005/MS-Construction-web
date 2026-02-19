import streamlit as st
import pandas as pd
import os
from datetime import datetime
from io import BytesIO
from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, Spacer
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib import colors

# ඇප් එකේ නම සහ පෙනුම
st.set_page_config(page_title="MS Construction Salary System", layout="wide")

# දත්ත ගොනු (Files)
EXCEL_FILE = "worker_main_db.xlsx"
HISTORY_FILE = "transaction_history.xlsx"

def load_data():
    if os.path.exists(EXCEL_FILE):
        df = pd.read_excel(EXCEL_FILE)
    else:
        df = pd.DataFrame(columns=["Name", "Daily_Wage", "Total_Earned", "Paid_Amount", "Balance"])
    
    if os.path.exists(HISTORY_FILE):
        hist = pd.read_excel(HISTORY_FILE)
    else:
        hist = pd.DataFrame(columns=["Date", "Name", "Description", "Debit", "Credit", "Running_Balance"])
    return df, hist

def save_data(df, hist):
    df.to_excel(EXCEL_FILE, index=False)
    hist.to_excel(HISTORY_FILE, index=False)

df, history = load_data()

st.title("🏗️ MS Construction Salary Management")

# Sidebar - සේවකයින් එකතු කිරීම සහ ඉවත් කිරීම
with st.sidebar:
    st.header("පාලක පුවරුව (Control Panel)")
    
    with st.expander("➕ අලුත් සේවකයෙක් එකතු කරන්න"):
        new_name = st.text_input("සේවකයාගේ නම")
        new_wage = st.number_input("දෛනික වැටුප", min_value=0.0, step=100.0)
        if st.button("Add Worker"):
            if new_name:
                new_row = {"Name": new_name, "Daily_Wage": new_wage, "Total_Earned": 0, "Paid_Amount": 0, "Balance": 0}
                df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
                save_data(df, history)
                st.success(f"{new_name} ඇතුළත් කළා!")
                st.rerun()

    with st.expander("🗑️ සේවකයෙක් ඉවත් කරන්න"):
        rem_name = st.selectbox("ඉවත් කිරීමට නම තෝරන්න", [""] + list(df['Name'].unique()))
        if st.button("Remove Worker") and rem_name != "":
            df = df[df['Name'] != rem_name]
            history = history[history['Name'] != rem_name]
            save_data(df, history)
            st.warning(f"{rem_name} ඉවත් කළා!")
            st.rerun()

# ප්‍රධාන තිරය - සේවක තොරතුරු සාරාංශය
st.subheader("📊 සේවක වැටුප් සාරාංශය")
st.dataframe(df, use_container_width=True)

# ගනුදෙනු සිදුකිරීම (Attendance & Payments)
col1, col2 = st.columns(2)

with col1:
    st.subheader("📅 පැමිණීම (Attendance)")
    att_name = st.selectbox("පැමිණි සේවකයා", [""] + list(df['Name'].unique()), key="att")
    if st.button("Mark Attendance (+1 Day)"):
        if att_name:
            idx = df[df['Name'] == att_name].index[0]
            today = datetime.now().strftime("%Y-%m-%d")
            wage = df.at[idx, 'Daily_Wage']
            df.at[idx, 'Total_Earned'] += wage
            new_bal = df.at[idx, 'Total_Earned'] - df.at[idx, 'Paid_Amount']
            df.at[idx, 'Balance'] = new_bal
            
            new_hist = {"Date": today, "Name": att_name, "Description": "Worked (Attendance)", "Debit": 0, "Credit": wage, "Running_Balance": new_bal}
            history = pd.concat([history, pd.DataFrame([new_hist])], ignore_index=True)
            save_data(df, history)
            st.success(f"{att_name} පැමිණීම සටහන් කළා!")
            st.rerun()

with col2:
    st.subheader("💸 මුදල් ගෙවීම්")
    pay_name = st.selectbox("ගෙවීම් ලබන සේවකයා", [""] + list(df['Name'].unique()), key="pay")
    pay_amount = st.number_input("ගෙවන මුදල (Rs.)", min_value=0.0, step=500.0)
    if st.button("Add Payment"):
        if pay_name and pay_amount > 0:
            idx = df[df['Name'] == pay_name].index[0]
            today = datetime.now().strftime("%Y-%m-%d")
            df.at[idx, 'Paid_Amount'] += pay_amount
            new_bal = df.at[idx, 'Total_Earned'] - df.at[idx, 'Paid_Amount']
            df.at[idx, 'Balance'] = new_bal
            
            new_hist = {"Date": today, "Name": pay_name, "Description": "Cash Payment Made", "Debit": pay_amount, "Credit": 0, "Running_Balance": new_bal}
            history = pd.concat([history, pd.DataFrame([new_hist])], ignore_index=True)
            save_data(df, history)
            st.success(f"රු. {pay_amount} ක ගෙවීම සටහන් කළා!")
            st.rerun()

# PDF වාර්තාව සහ ඉතිහාසය බලන්න
st.divider()
st.subheader("📜 වාර්තාව (Detailed Statement)")
view_name = st.selectbox("නම තෝරන්න", [""] + list(df['Name'].unique()))

if view_name:
    worker_history = history[history['Name'] == view_name].sort_index(ascending=False)
    st.table(worker_history[["Date", "Description", "Debit", "Credit", "Running_Balance"]])
    
    # PDF එකක් සෑදීම
    def generate_pdf(name, hist_df):
        buffer = BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=A4)
        elements = []
        styles = getSampleStyleSheet()
        
        elements.append(Paragraph(f"<b>MS CONSTRUCTION - ACCOUNT STATEMENT</b>", styles["Title"]))
        elements.append(Paragraph(f"Employee: {name} | Date: {datetime.now().strftime('%Y-%m-%d')}", styles["Normal"]))
        elements.append(Spacer(1, 20))
        
        data = [["DATE", "PARTICULARS", "DEBIT (Paid)", "CREDIT (Earned)", "BALANCE"]]
        for _, row in hist_df.sort_index().iterrows():
            data.append([row["Date"], row["Description"], f"{row['Debit']:.2f}", f"{row['Credit']:.2f}", f"{row['Running_Balance']:.2f}"])
        
        t = Table(data, colWidths=[80, 180, 80, 80, 80])
        t.setStyle(TableStyle([('GRID', (0,0), (-1,-1), 0.5, colors.grey), ('BACKGROUND', (0,0), (-1,0), colors.lightgrey), ('ALIGN', (2,0), (-1,-1), 'RIGHT')]))
        elements.append(t)
        doc.build(elements)
        return buffer.getvalue()

    pdf_data = generate_pdf(view_name, history[history['Name'] == view_name])
    st.download_button(label="📥 Download Statement PDF", data=pdf_data, file_name=f"{view_name}_statement.pdf", mime="application/pdf")
