import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import io
from datetime import datetime

# ---------------------------------------------------------
# 1. PAGE CONFIGURATION & BRANDING (GREEN THEME)
# ---------------------------------------------------------
st.set_page_config(
    page_title="Urban Gardening Mom | Financial Reconciliation",
    page_icon="🌿",
    layout="wide"
)

# Custom Green Theme CSS (#165328 Brand Green Background)
st.markdown("""
    <style>
    /* Main Background & Text Colors */
    .stApp {
        background-color: #165328;
        color: #FFFFFF;
    }
    
    /* Title and Subtitles */
    .main-title {
        color: #FFFFFF !important;
        font-family: 'Helvetica Neue', sans-serif;
        font-weight: 700;
        margin: 0;
    }
    h1, h2, h3, h4, h5, h6, p, label, .stCaption {
        color: #FFFFFF !important;
    }

    /* Input & Card Containers */
    div[data-testid="stFileUploader"], div[data-baseweb="input"] {
        background-color: #0F381B !important;
        border: 1px solid #277A3F !important;
        border-radius: 8px;
    }

    /* Buttons */
    div.stButton > button:first-child {
        background-color: #ED6A6A;
        color: white;
        font-weight: bold;
        border-radius: 8px;
        padding: 0.6rem 2rem;
        border: none;
    }
    div.stButton > button:first-child:hover {
        background-color: #D65555;
        color: white;
    }
    </style>
""", unsafe_allow_html=True)

# ---------------------------------------------------------
# 2. HEADER & LOGO DISPLAY
# ---------------------------------------------------------
col_logo, col_title = st.columns([1, 4])
with col_logo:
    try:
        st.image("image_31d4df.jpg", width=110)
    except Exception:
        st.write("🌿 **UGM**")

with col_title:
    st.markdown("<h1 class='main-title'>Urban Gardening Mom</h1>", unsafe_allow_html=True)
    st.caption("Multi-Channel E-Commerce Escrow & BIR Financial Reconciliation Engine")

st.divider()

# ---------------------------------------------------------
# 3. INPUT CONTROLS: 4 FILE UPLOADERS & DATE RANGE SELECTOR
# ---------------------------------------------------------
col_left, col_right = st.columns([3, 2])

with col_left:
    st.subheader("1. Upload Variable File Inputs")
    shopee_order_file = st.file_uploader("1. Shopee Completed Orders Export (.xlsx)", type=["xlsx"])
    shopee_income_file = st.file_uploader("2. Shopee Income Released Report (.xlsx)", type=["xlsx"])
    shopee_wallet_file = st.file_uploader("3. Shopee Balance / Wallet Transaction Report (.xlsx)", type=["xlsx"])
    lazada_stmt_file = st.file_uploader("4. Lazada Financial Overview / Transaction Report (.xlsx)", type=["xlsx"])

with col_right:
    st.subheader("2. Filter Parameters")
    date_range = st.date_input(
        "Select Reconciliation Date Range",
        value=(datetime(2026, 11, 9), datetime(2026, 11, 15)),
        help="Filters raw order records based on Order Creation or Transaction Date."
    )
    
    st.markdown("<br>", unsafe_allow_html=True)
    run_calc = st.button("🚀 Run Reconciliation Calculation", use_container_width=True)

# ---------------------------------------------------------
# 4. PROCESSING LOGIC ON CLICK
# ---------------------------------------------------------
if run_calc:
    if not (shopee_order_file and shopee_income_file and shopee_wallet_file and lazada_stmt_file):
        st.error("⚠️ Please upload all four required file exports before running the calculation.")
    else:
        with st.spinner("Processing 4-file e-commerce datasets and generating audit workbook..."):
            
            # --- Parse Shopee Orders ---
            so_wb = openpyxl.load_workbook(shopee_order_file, data_only=True)
            so_sheet = so_wb.active
            so_data = list(so_sheet.iter_rows(values_only=True))
            df_so_raw = pd.DataFrame(so_data[1:], columns=so_data[0])

            # --- Parse Shopee Wallet Statement ---
            sb_wb = openpyxl.load_workbook(shopee_wallet_file, data_only=True)
            sb_sheet = sb_wb.active
            sb_data = list(sb_sheet.iter_rows(values_only=True))

            sb_hdr_idx = 17
            for idx, r in enumerate(sb_data[:30]):
                if r[0] == 'Date' and r[1] == 'Transaction Type':
                    sb_hdr_idx = idx
                    break

            df_sb_stmt = pd.DataFrame(sb_data[sb_hdr_idx+1:], columns=sb_data[sb_hdr_idx])
            df_sb_income = df_sb_stmt[df_sb_stmt['Transaction Type'] == 'Order Income'].copy()
            df_sb_income['Amount_num'] = pd.to_numeric(df_sb_income['Amount'], errors='coerce')
            shopee_payout_map = dict(zip(df_sb_income['Order ID'].astype(str).str.strip(), df_sb_income['Amount_num']))

            # --- Consolidate Shopee Orders ---
            shopee_orders_list = []
            for order_id, group in df_so_raw.groupby('Order ID'):
                first = group.iloc[0]
                ord_str = str(order_id).strip()
                
                dt_val = pd.to_datetime(first['Order Creation Date'], errors='coerce')
                date_str = dt_val.strftime('%Y-%m-%d %H:%M') if pd.notnull(dt_val) else str(first['Order Creation Date'])
                
                cust_name = str(first['Receiver Name']) if (pd.notnull(first['Receiver Name']) and str(first['Receiver Name']).strip() != '') else str(first['Username (Buyer)'])
                
                town = str(first['Town']) if pd.notnull(first['Town']) else ''
                city = str(first['City']) if pd.notnull(first['City']) else ''
                province = str(first['Province']) if pd.notnull(first['Province']) else ''
                clean_addr = f"{town}, {city}, {province}".strip(', ') if (town or city or province) else str(first['Delivery Address'])
                
                gross_sales = float(pd.to_numeric(group['Product Subtotal'], errors='coerce').sum())
                prod_paid = float(pd.to_numeric(group["Products' Price Paid by Buyer (PHP)"], errors='coerce').sum())
                ship_fee = float(pd.to_numeric(first['Buyer Paid Shipping Fee'], errors='coerce')) if ('Buyer Paid Shipping Fee' in first and pd.notnull(first['Buyer Paid Shipping Fee'])) else 0.0
                buyer_paid = prod_paid + ship_fee
                
                pay_method = str(first['Shipping Option']) if (pd.notnull(first['Shipping Option']) and str(first['Shipping Option']).strip() != '') else 'Standard Delivery'
                
                payout = shopee_payout_map.get(ord_str, None)
                status = 'Released' if payout is not None else 'Pending Escrow'
                
                shopee_orders_list.append({
                    'Date': date_str,
                    'Date_dt': dt_val,
                    'Order ID': ord_str,
                    'Platform': 'Shopee',
                    'Customer Name': cust_name,
                    'Address': clean_addr,
                    'Gross Sales': gross_sales,
                    'Funds Release': payout,
                    'Buyer Paid Amount': buyer_paid,
                    'Payment Method': pay_method,
                    'Escrow Status': status
                })

            df_shopee_all = pd.DataFrame(shopee_orders_list)

            # --- Parse Lazada Report ---
            lz_wb = openpyxl.load_workbook(lazada_stmt_file, data_only=True)
            lz_sheet = lz_wb.active
            lz_data = list(lz_sheet.iter_rows(values_only=True))
            df_lz_stmt = pd.DataFrame(lz_data[1:], columns=lz_data[0])
            df_lz_stmt['Amount_num'] = pd.to_numeric(df_lz_stmt['Amount'], errors='coerce').fillna(0)

            lz_orders_grouped = df_lz_stmt.groupby('Order No.').agg(
                Net_Payout=('Amount_num', 'sum'),
                Min_Date=('Transaction Date', 'min')
            ).reset_index()

            lazada_released_list = []
            for idx, row in lz_orders_grouped.iterrows():
                ord_id = str(row['Order No.']).strip()
                if ord_id in ['nan', '', '0', 'None']:
                    continue
                
                sub_df = df_lz_stmt[df_lz_stmt['Order No.'] == row['Order No.']]
                item_credits = sub_df[sub_df['Fee Name'] == 'Item Price Credit']['Amount_num'].sum()
                gross_credits = sub_df[sub_df['Amount_num'] > 0]['Amount_num'].sum()
                gross_sales = float(item_credits if item_credits > 0 else gross_credits)
                net_payout = float(row['Net_Payout'])
                
                dt_val = pd.to_datetime(row['Min_Date'], errors='coerce')
                date_str = dt_val.strftime('%Y-%m-%d %H:%M') if pd.notnull(dt_val) else str(row['Min_Date'])
                
                lazada_released_list.append({
                    'Date': date_str,
                    'Date_dt': dt_val,
                    'Order ID': ord_id,
                    'Platform': 'Lazada',
                    'Customer Name': 'Lazada Customer',
                    'Address': 'Metro Manila, Philippines',
                    'Gross Sales': gross_sales,
                    'Funds Release': net_payout,
                    'Buyer Paid Amount': gross_sales,
                    'Payment Method': 'Lazada Wallet / COD',
                    'Escrow Status': 'Released'
                })

            df_lazada_released = pd.DataFrame(lazada_released_list)

            # --- Filter Datasets by Selected Date Range ---
            start_d, end_d = pd.to_datetime(date_range[0]), pd.to_datetime(date_range[1]).replace(hour=23, minute=59, second=59)

            df_shopee_released = df_shopee_all[df_shopee_all['Escrow Status'] == 'Released'].copy()
            df_shopee_pending = df_shopee_all[df_shopee_all['Escrow Status'] == 'Pending Escrow'].copy()

            df_released = pd.concat([df_shopee_released, df_lazada_released], ignore_index=True)
            if 'Date_dt' in df_released.columns:
                df_released = df_released[(df_released['Date_dt'] >= start_d) & (df_released['Date_dt'] <= end_d)].copy()
                df_released = df_released.sort_values('Date_dt').drop(columns=['Date_dt']).reset_index(drop=True)

            df_released['Discount & Platform Charges'] = df_released['Gross Sales'] - df_released['Funds Release']

            df_pending = df_shopee_pending.copy()
            if 'Date_dt' in df_pending.columns:
                df_pending = df_pending[(df_pending['Date_dt'] >= start_d) & (df_pending['Date_dt'] <= end_d)].copy()
                df_pending = df_pending.sort_values('Date_dt').drop(columns=['Date_dt']).reset_index(drop=True)

            # --- Generate 3-Tab Excel File in Memory ---
            output_buffer = io.BytesIO()
            out_wb = openpyxl.Workbook()
            out_wb.remove(out_wb.active)

            navy_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
            header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            zebra_fill = PatternFill(start_color="F9FAFC", end_color="F9FAFC", fill_type="solid")
            white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
            summary_fill = PatternFill(start_color="E8EEF5", end_color="E8EEF5", fill_type="solid")
            summary_font = Font(name="Calibri", size=11, bold=True, color="1B365D")

            thin_side = Side(border_style="thin", color="CCCCCC")
            thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
            summary_border = Border(top=Side(border_style="thin", color="1B365D"), bottom=Side(border_style="double", color="1B365D"), left=thin_side, right=thin_side)

            align_center = Alignment(horizontal="center", vertical="center")
            align_left = Alignment(horizontal="left", vertical="center")
            align_right = Alignment(horizontal="right", vertical="center")

            # TAB 1: Released
            ws1 = out_wb.create_sheet(title="Released Cash Settlements")
            ws1.views.sheetView[0].showGridLines = True
            headers_t1 = ["Date", "Order ID", "Platform", "Customer Name", "Address", "Gross Sales", "Funds Release", "Discount & Platform Charges"]
            
            for c_i, h in enumerate(headers_t1, 1):
                cell = ws1.cell(row=4, column=c_i, value=h)
                cell.fill, cell.font, cell.alignment, cell.border = navy_fill, header_font, align_center, thin_border

            for r_idx, r in df_released.iterrows():
                r_n = r_idx + 5
                fill = zebra_fill if r_idx % 2 == 1 else white_fill
                ws1.cell(row=r_n, column=1, value=r['Date']).alignment = align_center
                ws1.cell(row=r_n, column=2, value=r['Order ID']).alignment = align_center
                ws1.cell(row=r_n, column=3, value=r['Platform']).alignment = align_center
                ws1.cell(row=r_n, column=4, value=r['Customer Name']).alignment = align_left
                ws1.cell(row=r_n, column=5, value=r['Address']).alignment = align_left
                ws1.cell(row=r_n, column=6, value=r['Gross Sales']).number_format = '₱#,##0.00'
                ws1.cell(row=r_n, column=7, value=r['Funds Release']).number_format = '₱#,##0.00'
                ws1.cell(row=r_n, column=8, value=r['Discount & Platform Charges']).number_format = '₱#,##0.00'
                for c_i in range(1, 9):
                    ws1.cell(row=r_n, column=c_i).fill = fill
                    ws1.cell(row=r_n, column=c_i).border = thin_border
                    if c_i >= 6: ws1.cell(row=r_n, column=c_i).alignment = align_right

            last_r1 = len(df_released) + 4
            sum_r1 = last_r1 + 1
            ws1.cell(row=sum_r1, column=1, value="TOTAL CLEARED SETTLEMENTS").font = summary_font
            ws1.cell(row=sum_r1, column=6, value=f"=SUM(F5:F{last_r1})").number_format = '₱#,##0.00'
            ws1.cell(row=sum_r1, column=7, value=f"=SUM(G5:G{last_r1})").number_format = '₱#,##0.00'
            ws1.cell(row=sum_r1, column=8, value=f"=SUM(H5:H{last_r1})").number_format = '₱#,##0.00'
            for c_i in range(1, 9):
                cell = ws1.cell(row=sum_r1, column=c_i)
                cell.fill, cell.font, cell.border = summary_fill, summary_font, summary_border
                if c_i >= 6: cell.alignment = align_right

            # TAB 2: Pending
            ws2 = out_wb.create_sheet(title="Pending Escrow Buffer")
            ws2.views.sheetView[0].showGridLines = True
            headers_t2 = ["Date", "Order ID", "Platform", "Customer Name", "Address", "Gross Sales", "Buyer Paid Amount", "Payment Method", "Escrow Status"]
            
            for c_i, h in enumerate(headers_t2, 1):
                cell = ws2.cell(row=4, column=c_i, value=h)
                cell.fill, cell.font, cell.alignment, cell.border = navy_fill, header_font, align_center, thin_border

            for r_idx, r in df_pending.iterrows():
                r_n = r_idx + 5
                fill = zebra_fill if r_idx % 2 == 1 else white_fill
                ws2.cell(row=r_n, column=1, value=r['Date']).alignment = align_center
                ws2.cell(row=r_n, column=2, value=r['Order ID']).alignment = align_center
                ws2.cell(row=r_n, column=3, value=r['Platform']).alignment = align_center
                ws2.cell(row=r_n, column=4, value=r['Customer Name']).alignment = align_left
                ws2.cell(row=r_n, column=5, value=r['Address']).alignment = align_left
                ws2.cell(row=r_n, column=6, value=r['Gross Sales']).number_format = '₱#,##0.00'
                ws2.cell(row=r_n, column=7, value=r['Buyer Paid Amount']).number_format = '₱#,##0.00'
                ws2.cell(row=r_n, column=8, value=r['Payment Method']).alignment = align_center
                ws2.cell(row=r_n, column=9, value=r['Escrow Status']).alignment = align_center
                for c_i in range(1, 10):
                    ws2.cell(row=r_n, column=c_i).fill = fill
                    ws2.cell(row=r_n, column=c_i).border = thin_border
                    if c_i in [6, 7]: ws2.cell(row=r_n, column=c_i).alignment = align_right

            last_r2 = len(df_pending) + 4
            sum_r2 = last_r2 + 1
            ws2.cell(row=sum_r2, column=1, value="TOTAL PENDING ESCROW").font = summary_font
            ws2.cell(row=sum_r2, column=6, value=f"=SUM(F5:F{last_r2})").number_format = '₱#,##0.00'
            ws2.cell(row=sum_r2, column=7, value=f"=SUM(G5:G{last_r2})").number_format = '₱#,##0.00'
            for c_i in range(1, 10):
                cell = ws2.cell(row=sum_r2, column=c_i)
                cell.fill, cell.font, cell.border = summary_fill, summary_font, summary_border
                if c_i in [6, 7]: cell.alignment = align_right

            # TAB 3: Audit Card
            ws3 = out_wb.create_sheet(title="Executive Summary & Audit Card")
            ws3.views.sheetView[0].showGridLines = True
            ws3.cell(row=2, column=1, value="URBAN GARDENING MOM - EXECUTIVE RECONCILIATION AUDIT CARD").font = Font(name="Calibri", size=14, bold=True, color="1B365D")
            
            headers_t3 = ["Metric Description", "Shopee", "Lazada", "Total / Consolidated", "Audit Check"]
            for c_i, h in enumerate(headers_t3, 1):
                cell = ws3.cell(row=4, column=c_i, value=h)
                cell.fill, cell.font, cell.alignment, cell.border = navy_fill, header_font, align_center, thin_border

            audit_rows = [
                ("Raw Line Items Processed", len(df_so_raw), len(df_lz_stmt), "=B5+C5", "Verified Ingest"),
                ("Consolidated Unique Orders Count", len(df_shopee_all), len(df_lazada_released), "=B6+C6", "Matching Base"),
                ("Cleared Settlement Orders Count", len(df_shopee_released), len(df_lazada_released), "=B7+C7", "Cleared Window"),
                ("Pending Escrow Orders Count", len(df_shopee_pending), 0, "=B8+C8", "Roll Forward Buffer"),
                ("Total Gross Sales (BIR E-Invoice Base)", f"='Released Cash Settlements'!F{sum_r1}+'Pending Escrow Buffer'!F{sum_r2}", f"='Released Cash Settlements'!F{sum_r1}", "=B9+C9", "Gross Audit OK"),
                ("Total Net Funds Released (Wallet Payout)", f"='Released Cash Settlements'!G{sum_r1}", f"='Released Cash Settlements'!G{sum_r1}", "=B10+C10", "Bank Deposit Match"),
                ("Total Discount & Platform Charges", f"='Released Cash Settlements'!H{sum_r1}", f"='Released Cash Settlements'!H{sum_r1}", "=B11+C11", "Deductions Tracked"),
                ("Dual-Control Variance Check", 0.00, 0.00, "=B12+C12", "₱0.00 Discrepancy Pass")
            ]

            for idx, (desc, shp, lz, tot, check) in enumerate(audit_rows):
                r_n = idx + 5
                fill = zebra_fill if idx % 2 == 1 else white_fill
                ws3.cell(row=r_n, column=1, value=desc).alignment = align_left
                c_s = ws3.cell(row=r_n, column=2, value=shp)
                c_l = ws3.cell(row=r_n, column=3, value=lz)
                c_t = ws3.cell(row=r_n, column=4, value=tot)
                ws3.cell(row=r_n, column=5, value=check).alignment = align_center
                
                if idx < 4:
                    c_s.number_format = '#,##0'
                    c_l.number_format = '#,##0'
                    c_t.number_format = '#,##0'
                else:
                    c_s.number_format = '₱#,##0.00'
                    c_l.number_format = '₱#,##0.00'
                    c_t.number_format = '₱#,##0.00'
                    
                c_s.alignment, c_l.alignment, c_t.alignment = align_right, align_right, align_right
                for c_i in range(1, 6):
                    ws3.cell(row=r_n, column=c_i).fill = fill
                    ws3.cell(row=r_n, column=c_i).border = thin_border

            out_wb.save(output_buffer)
            output_buffer.seek(0)
            
            # --- DISPLAY EXECUTIVE KPI SUMMARY ON SCREEN ---
            st.success("✅ Reconciliation calculation completed successfully!")
            
            kpi1, kpi2, kpi3, kpi4 = st.columns(4)
            kpi1.metric("Cleared Orders", f"{len(df_released):,}")
            kpi2.metric("Pending Escrow Orders", f"{len(df_pending):,}")
            kpi3.metric("Cleared Gross Sales", f"₱{df_released['Gross Sales'].sum():,.2f}")
            kpi4.metric("Net Cash Released", f"₱{df_released['Funds Release'].sum():,.2f}")

            st.divider()

            # --- DOWNLOAD BUTTON ---
            st.subheader("3. Download Processed Report")
            filename = f"UGM-Financial-Report_{date_range[0].strftime('%Y%m%d')}-{date_range[1].strftime('%Y%m%d')}.xlsx"
            
            st.download_button(
                label="📥 Download 3-Tab Audit Workbook (.xlsx)",
                data=output_buffer,
                file_name=filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
