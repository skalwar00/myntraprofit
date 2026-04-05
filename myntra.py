import streamlit as st
import pandas as pd
import io

# Page Configuration
st.set_page_config(page_title="Aavoni Smart Myntra Tool", layout="wide")

st.title("Aavoni Myntra Smart P&L & Return Analyzer 🚀")
st.markdown("---")

# 1. Bulk File Uploader
st.sidebar.header("Bulk Upload")
uploaded_files = st.file_uploader("Saari 6 files (Flow, SKU, Settlements) ek saath yahan daalein", 
                                  type=['csv'], accept_multiple_files=True)

# Fixed Cost Logic
def get_sku_cost(sku_name):
    sku = str(sku_name).upper()
    if sku.startswith('HF'):
        return 230 if ('CBO' in sku or 'COMBO' in sku) else 115
    elif sku.startswith('PT'):
        return 330 if ('CBO' in sku or 'COMBO' in sku) else 165
    return 0

if st.button("Generate Smart Analysis"):
    if len(uploaded_files) >= 4:
        flow_df = None
        sku_df = None
        fwd_list = []
        rev_list = []

        # --- SMART FILE DETECTION ---
        for file in uploaded_files:
            df = pd.read_csv(file)
            cols = [c.strip().lower() for c in df.columns]
            
            if 'sale_order_code' in cols:
                flow_df = df
                st.sidebar.success(f"✅ Flow Report: {file.name}")
            elif 'seller sku code' in cols and 'total_actual_settlement' not in cols:
                sku_df = df
                st.sidebar.success(f"✅ SKU Report: {file.name}")
            elif 'total_actual_settlement' in cols:
                # Type conversion to avoid errors during mean calculation
                temp_val = pd.to_numeric(df['total_actual_settlement'], errors='coerce').mean()
                fname = file.name.lower()
                if 'reverse' in fname or 'return' in fname or (temp_val is not None and temp_val < 0):
                    rev_list.append(df)
                    st.sidebar.warning(f"🔄 Reverse File: {file.name}")
                else:
                    fwd_list.append(df)
                    st.sidebar.info(f"💰 Forward File: {file.name}")

        # --- DATA PROCESSING ---
        if flow_df is not None and sku_df is not None:
            # Merge SKU details
            final = pd.merge(flow_df, sku_df[['order release id', 'seller sku code']], 
                            left_on='sale_order_code', right_on='order release id', how='left')

            # Combine Settlements
            fwd_combined = pd.concat(fwd_list, ignore_index=True) if fwd_list else pd.DataFrame(columns=['order_release_id', 'total_actual_settlement'])
            rev_combined = pd.concat(rev_list, ignore_index=True) if rev_list else pd.DataFrame(columns=['order_release_id', 'total_actual_settlement'])

            fwd_sum = fwd_combined.groupby('order_release_id')['total_actual_settlement'].sum().reset_index()
            rev_sum = rev_combined.groupby('order_release_id')['total_actual_settlement'].sum().reset_index()

            # Merge Settlements
            final = pd.merge(final, fwd_sum, left_on='sale_order_code', right_on='order_release_id', how='left')
            final.rename(columns={'total_actual_settlement': 'Forward_Amt'}, inplace=True)
            
            final = pd.merge(final, rev_sum, left_on='sale_order_code', right_on='order_release_id', how='left')
            final.rename(columns={'total_actual_settlement': 'Reverse_Amt'}, inplace=True)

            # --- FIX: SAFE FILLNA LOGIC (No TypeError) ---
            final['Forward_Amt'] = pd.to_numeric(final['Forward_Amt'], errors='coerce').fillna(0)
            final['Reverse_Amt'] = pd.to_numeric(final['Reverse_Amt'], errors='coerce').fillna(0)
            final['seller sku code'] = final['seller sku code'].fillna("Unknown SKU")
            final['order_item_status'] = final['order_item_status'].fillna("Not Found")
            # ---------------------------------------------

            final['Net_Settlement'] = final['Forward_Amt'] + final['Reverse_Amt']

            # P&L Analytics
            final['Unit_Cost'] = final['seller sku code'].apply(get_sku_cost)
            final['Total_Cost'] = final.apply(lambda x: x['Unit_Cost'] if str(x['order_item_status']).strip().lower() == 'delivered' else 0, axis=1)
            final['Net_Profit'] = final['Net_Settlement'] - final['Total_Cost']
            
            def label_order(net):
                if net == 0: return "RTO"
                if net < 0: return "Customer Return"
                return "Delivered & Paid"
            
            final['Order_Type'] = final['Net_Settlement'].apply(label_order)

            # --- UI DASHBOARD ---
            st.subheader("📊 Business Summary")
            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Net Bank Payout", f"₹{final['Net_Settlement'].sum():,.0f}")
            c2.metric("Total SKU Cost", f"₹{final['Total_Cost'].sum():,.0f}")
            
            net_prof = final['Net_Profit'].sum()
            c3.metric("Net Profit", f"₹{net_prof:,.0f}", delta=f"₹{net_prof:,.0f}")
            
            margin = (net_prof / final['Net_Settlement'].sum() * 100) if final['Net_Settlement'].sum() != 0 else 0
            c4.metric("Profit Margin", f"{margin:.1f}%")

            st.markdown("---")
            st.subheader("📦 Return & RTO Status")
            r1, r2, r3 = st.columns(3)
            rto_c = len(final[final['Order_Type'] == "RTO"])
            ret_c = len(final[final['Order_Type'] == "Customer Return"])
            
            r1.write(f"**Total Orders Scanned:** {len(final)}")
            r2.metric("RTO (Net 0)", f"{rto_c}", f"{(rto_c/len(final)*100):.1f}% Share")
            r3.metric("Returns (Neg)", f"{ret_c}", f"{(ret_c/len(final)*100):.1f}% Share")

            st.subheader("Order-wise Breakup")
            ui_cols = ['sale_order_code', 'seller sku code', 'order_item_status', 'Order_Type', 'Net_Settlement', 'Net_Profit']
            st.dataframe(final[ui_cols], use_container_width=True)

            # --- DOWNLOAD ---
            buffer = io.BytesIO()
            with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
                final.to_excel(writer, index=False)
            
            st.download_button("📥 Download Detailed Excel Analysis", data=buffer.getvalue(), 
                               file_name="Aavoni_Final_PL.xlsx", mime="application/vnd.ms-excel")
            st.success("Analysis Complete!")
        else:
            st.error("Essential files (Flow/SKU) missing in the detection logic.")
    else:
        st.warning("Kam se kam 4 reports upload karein.")
