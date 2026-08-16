import streamlit as st
from reconcile_engine import build_reconciliation_workbook

st.set_page_config(page_title="Vendor Reconciliation Automation", layout="wide")

st.title("Automated Vendor Reconciliation Tool")
st.markdown("Upload the **Scania ERP SOA** and **Vendor Accounting Ledger** below to automatically generate the reconciled audit workbook.")

col1, col2 = st.columns(2)

with col1:
    st.subheader("1. Scania ERP SOA")
    scania_file = st.file_uploader("Upload Scania Statement (.xlsx)", type=["xlsx", "xls"], key="scania")

with col2:
    st.subheader("2. Vendor Ledger")
    vendor_file = st.file_uploader("Upload Vendor Ledger (.xlsx)", type=["xlsx", "xls"], key="vendor")

if scania_file and vendor_file:
    st.success("Both files uploaded successfully!")
    
    if st.button("Generate Reconciliation Workbook", type="primary"):
        with st.spinner("Processing transactions, reconciling TDS, and building formulas..."):
            try:
                reco_excel_data = build_reconciliation_workbook(
                    vendor_file.getvalue(), 
                    scania_file.getvalue()
                )
                
                vendor_base_name = vendor_file.name.replace(".xlsx", "").replace(" ", "_").upper()
                output_filename = f"{vendor_base_name}_RECO.xlsx"
                
                st.download_button(
                    label=f"📥 Download {output_filename}",
                    data=reco_excel_data,
                    file_name=output_filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
                st.balloons()
            except Exception as e:
                st.error(f"Error during reconciliation: {str(e)}")