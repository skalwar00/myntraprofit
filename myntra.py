import streamlit as st
import pandas as pd
import io

# Page Configuration
st.set_page_config(page_title="Aavoni Myntra Smart P&L", layout="wide")

st.title("Aavoni Myntra Smart P&L & Return Analyzer 🚀")
st.markdown("---")

# 1. Bulk File Uploader
st.sidebar.header("Bulk Upload")
uploaded_files = st.file_uploader("Saari 6 files (Flow, SKU, Settlements) ek saath yahan daalein", 
                                  type=['csv'], accept_multiple_files=True)

# Fixed Cost Logic (As per your inputs)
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

        # --- SMART FILE DETECTION LOGIC ---
        for file in uploaded_files:
            df = pd.read_csv(file)
            cols = [c.strip().lower() for c in df.columns]
            
            # Flow Report (Main Base)
            if 'sale_order_code' in cols:
                flow_df = df
                st.sidebar.success(f"✅ Flow Report: {file.name}")
            
            # SKU Mapping (MDirect Report)
            elif 'seller sku code' in cols and 'total_actual_settlement' not in cols:
                sku_df = df
                st.sidebar.success(f"✅ SKU Report: {file.name}")
            
            # Settlement Reports (Forward vs Reverse)
            elif 'total_actual_settlement' in cols:
                avg_val = df['total_actual_settlement'].mean()
                fname = file.name.lower()
                
                # Check if it's Reverse (Negative values or 'return'/'reverse' in name)
                if 'reverse' in fname or 'return' in fname or avg_val < 0:
                    rev_list.append(df)
                    st.sidebar.warning(f"🔄 Reverse File: {file.name}")
                else:
                    fwd_list.append(df)
                    st.sidebar.info(f"💰 Forward File: {file.name}")

        # --- DATA PROCESSING ---
        if flow_df is not None and sku_df is not None:
            # 1. Merge SKU details into Flow
            final = pd.merge(flow_df, sku_df[['order release id', 'seller sku code']], 
                            left_on='sale_order_code', right_on='order release id', how='left')

            # 2. Combine and Group Settlements
            fwd_combined = pd.concat(fwd_list, ignore_index=True) if fwd_list else pd.DataFrame(columns=['order_release_id', 'total_actual_settlement'])
            rev_combined = pd.concat(rev_list, ignore_index=True) if rev_list else pd.DataFrame(columns=['order_release_id', 'total_actual_settlement'])

            fwd_sum = fwd_combined.groupby('order_release_id')['total_actual_settlement'].sum().reset_index()
            rev_sum = rev_combined.groupby('order_release_id')['total_actual_settlement'].sum().reset_index()

            # 3. Merge Settlements with Flow Base
            final = pd.merge(final, fwd_sum, left_on='sale_order_code', right_on='order_release_id', how='left')
            final.rename(columns={'total_actual_settlement': 'Forward_Amt'}, inplace=True)
            
            final = pd.merge(final, rev_sum, left_on='sale_order_code', right_on='order_release_id', how='left')
            final.rename(columns={'total_actual_settlement': 'Reverse_Amt'}, inplace=True)

            final.fillna(0, inplace=True)
            final['Net_Settlement'] = final['Forward_Amt'] + final['Reverse_Amt']

            # 4. Profit & Return Analytics
            final['Unit_Cost'] = final['seller sku code'].apply(get_sku_cost)
            # Cost only if status is 'Delivered'
            final['Total_Cost'] = final.apply(lambda x: x['Unit_Cost'] if str(x['order_item_status']).strip().lower() == 'delivered' else 0, axis=1)
            final['Net_Profit'] = final['Net_Settlement'] - final['Total_Cost']
            
            # Labeling Order Types
            def label_order(net):
                if net == 0: return "RTO"
                if net < 0: return "Customer Return"
                return "Delivered & Paid"
            
            final['Order_Type'] = final['Net_Settlement'].apply(label_order)

            # --- UI DASHBOARD DISPLAY ---
            
            # Row 1: Key Metrics
            st.subheader("📊 Business Summary")
            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Net Bank Payout", f"₹{final['Net_Settlement'].sum():,.0f}")
            c2.metric("Total SKU Cost", f"₹{final['Total_Cost'].sum():,.0f}")
            
            net_prof = final['Net_Profit'].sum()
            c3.metric("Net Profit", f"₹{net_prof:,.0f}", delta=f"₹{net_prof:,.0f}")
            
            margin = (net_prof / final['Net_Settlement'].sum() * 100) if final['Net_Settlement'].sum() != 0 else 0
            c4.metric("Profit Margin", f"{margin:.1f}%")

            st.markdown("---")

            # Row 2: Return Analysis
            st.subheader("📦 Return & RTO Status")
            r1, r2, r3 = st.columns(3)
            rto_c = len(final[final['Order_Type'] == "RTO"])
            ret_c = len(final[final['Order_Type'] == "Customer Return"])
            
            r1.write(f"**Total Orders Scanned:** {len(final)}")
            r2.metric("RTO Count (Net 0)", f"{rto_c}", f"{(rto_c/len(final)*100):.1f}% Share", delta_color="inverse")
            r3.metric("Cust. Returns (Negative)", f"{ret_c}", f"{(ret_c/len(final)*100):.1f}% Share", delta_color="inverse")

            st.markdown("---")

            # Row 3: Data Preview
            st.subheader("Order-wise Breakup")
            ui_cols = ['sale_order_code', 'seller sku code', 'order_item_status', 'Order_Type', 'Net_Settlement', 'Net_Profit']
            st.dataframe(final[ui_cols].style.applymap(
                lambda x: 'color: red' if x in ['RTO', 'Customer Return'] else ('color: green' if x == 'Delivered & Paid' else None),
                subset=['Order_Type']
            ), use_container_width=True)

            # --- DOWNLOAD SECTION ---
            buffer = io.BytesIO()
            with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
                final.to_excel(writer, index=False)
            
            st.download_button(
                label="📥 Download Detailed Excel Analysis",
                data=buffer.getvalue(),
                file_name="Aavoni_Complete_PL_Report.xlsx",
                mime="application/vnd.ms-excel"
            )
            st.success("Bhai, report taiyar hai! Excel download kar lijiye.")

        else:
            st.error("Galti: Flow Report ya SKU Report nahi mil paayi. Check karein ki saari files sahi hain.")
    else:
        st.warning("Please upload all 6 reports in the sidebar.")
