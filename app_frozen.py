import streamlit as st
import pandas as pd
import io
import re
from openpyxl import load_workbook
from datetime import datetime
import plotly.express as px  


st.set_page_config(page_title="Frozen Dashboard", layout="wide")
st.title("❄️ Dashboard Alokasi Frozen Automatis")


def extract_plu_number(text):
    text_str = str(text).strip()
    match = re.search(r'20\d{6,}', text_str)
    if match: return match.group(0)
    return None

def is_carton_column(header_text):
    text = str(header_text).upper()
    keywords = ['CTN', 'KARTON', 'CARTON', 'COLI', 'KOLI', 'BOX']
    return any(k in text for k in keywords)


with st.sidebar:
    st.header("📂 Upload Area")
    file_master = st.file_uploader("1. Format Master (.xlsx)", type=['xlsx'])
    files_opr = st.file_uploader("2. Data Order (.xlsx)", type=['xlsx'], accept_multiple_files=True)
    st.divider()
    st.info("ADMIN SJ ALERGI MANUAL")


if file_master and files_opr:
    if st.button("🚀 PROSES & LIHAT DIAGRAM"):
        
        tab1, tab2, tab3 = st.tabs(["📊 Diagram & Analisa", "📥 Download Master", "📋 Rekap Gudang"])
        
        log_messages = []
        all_order_data = [] 
        
        try:
            
            
            df_master_logic = pd.read_excel(file_master, header=3)
            row_nama_item = df_master_logic.iloc[0] 
            
            target_plu_map = {} 
            plu_to_name_map = {} 

            for col in df_master_logic.columns:
                plu_clean = extract_plu_number(col)
                if plu_clean:
                    target_plu_map[plu_clean] = col
                    
                    
                    nama_asli = str(row_nama_item[col]).strip()
                    if nama_asli in ['nan', '', 'None']:
                        nama_asli = f"PLU {plu_clean}"
                    plu_to_name_map[plu_clean] = nama_asli
            
            
            df_master_logic['Toko'] = df_master_logic['Toko'].astype(str).str.strip()
            valid_master_tokos = set(t for t in df_master_logic['Toko'].unique() if t not in ['Kode', 'Code', 'KODE', 'None', 'nan', '', 'nan'])

            
            for idx, uploaded_file in enumerate(files_opr):
                xls = pd.ExcelFile(uploaded_file)
                for sheet in xls.sheet_names:
                    df_scan = pd.read_excel(xls, sheet_name=sheet, header=None, nrows=25)
                    
                    kdtk_row = -1
                    kdtk_col = -1
                    for r in range(len(df_scan)):
                        for c in range(len(df_scan.columns)):
                            val = str(df_scan.iloc[r, c]).upper()
                            if 'KDTK' in val or 'KODE TOKO' in val:
                                kdtk_row = r
                                kdtk_col = c
                                break
                        if kdtk_row != -1: break
                    if kdtk_row == -1: continue 

                    found_plu_cols = {} 
                    max_header_row = kdtk_row
                    for r in range(len(df_scan)):
                        for c in range(len(df_scan.columns)):
                            val = df_scan.iloc[r, c]
                            plu_found = extract_plu_number(val)
                            if plu_found and plu_found in target_plu_map:
                                final_col = c
                                if c + 1 < len(df_scan.columns):
                                    nearby_text = ""
                                    for scan_r in range(r, min(r+5, 25)):
                                        nearby_text += str(df_scan.iloc[scan_r, c+1]).upper() + " "
                                    if is_carton_column(nearby_text): final_col = c + 1
                                found_plu_cols[plu_found] = final_col
                                if r > max_header_row: max_header_row = r
                    
                    if not found_plu_cols: continue

                    start_row = max_header_row + 1
                    df_full = pd.read_excel(xls, sheet_name=sheet, header=None)
                    source_kdtk = df_full.iloc[start_row:, kdtk_col].astype(str).str.strip()
                    
                    for plu_clean, col_idx in found_plu_cols.items():
                        source_qty = df_full.iloc[start_row:, col_idx]
                        temp_df = pd.DataFrame({'Toko': source_kdtk, 'Qty': source_qty})
                        temp_df = temp_df.dropna(subset=['Toko'])
                        temp_df = temp_df[temp_df['Toko'].str.len() > 1]
                        temp_df = temp_df[~temp_df['Toko'].isin(['Kode', 'Code', 'KODE', 'None', 'nan', ''])]
                        temp_df['Qty'] = pd.to_numeric(temp_df['Qty'], errors='coerce').fillna(0)
                        
                        for _, row in temp_df.iterrows():
                            if row['Qty'] > 0: 
                                all_order_data.append({'PLU': plu_clean, 'Toko': row['Toko'], 'Qty': row['Qty']})

            if not all_order_data:
                st.error("Tidak ada data order ditemukan!")
                st.stop()
                
            big_df = pd.DataFrame(all_order_data)
            clean_df = big_df.drop_duplicates(subset=['PLU', 'Toko'], keep='first')
            
            GLOBAL_DATA_MAP = {}
            for _, row in clean_df.iterrows():
                p = row['PLU']
                t = row['Toko']
                q = row['Qty']
                if p not in GLOBAL_DATA_MAP: GLOBAL_DATA_MAP[p] = {}
                GLOBAL_DATA_MAP[p][t] = q

            with tab1:
                st.subheader("🍰 Komposisi Order Hari Ini")
                
                
                plu_summary = clean_df.groupby('PLU')['Qty'].sum().reset_index()
                plu_summary['Nama Item'] = plu_summary['PLU'].map(plu_to_name_map)
                plu_summary = plu_summary.sort_values(by='Qty', ascending=False)
                
                
                c1, c2, c3 = st.columns(3)
                c1.metric("Total Toko", f"{clean_df['Toko'].nunique()}")
                c2.metric("Total Qty (Ctn)", f"{clean_df['Qty'].sum():,.0f}")
                c3.metric("Top Item", f"{plu_summary.iloc[0]['Nama Item']}")
                
                st.divider()
                
                
                top_n = 10
                if len(plu_summary) > top_n:
                    top_df = plu_summary.head(top_n).copy()
                    other_qty = plu_summary.iloc[top_n:]['Qty'].sum()
                    
                    new_row = pd.DataFrame([{'PLU': 'OTHERS', 'Qty': other_qty, 'Nama Item': 'LAIN-LAIN (Others)'}])
                    chart_df = pd.concat([top_df, new_row], ignore_index=True)
                else:
                    chart_df = plu_summary

                
                fig = px.pie(
                    chart_df, 
                    values='Qty', 
                    names='Nama Item', 
                    title=f'Top {top_n} Item Dominasi (Berdasarkan Qty)',
                    hole=0.4, 
                )
                fig.update_traces(textposition='inside', textinfo='percent+label')
                st.plotly_chart(fig, use_container_width=True)

            
            with tab3:
                st.subheader("📋 ESTIMASI FROZEN")
                display_df = plu_summary[['PLU', 'Nama Item', 'Qty']]
                st.dataframe(display_df, use_container_width=True)
                
                csv_buffer = io.StringIO()
                display_df.to_csv(csv_buffer, index=False)
                ts = datetime.now().strftime("%Y-%m-%d")
                st.download_button("📥 Download CSV ESTIMASI", csv_buffer.getvalue(), f"PICKING_{ts}.csv", "text/csv")

            
            with tab2:
                file_master.seek(0)
                wb = load_workbook(file_master)
                ws = wb.active 
                header_row_excel = 4
                col_mapping = {} 
                toko_col_idx = -1
                for cell in ws[header_row_excel]:
                    val = str(cell.value)
                    plu_clean = extract_plu_number(val)
                    if plu_clean: col_mapping[plu_clean] = cell.column
                    elif 'Toko' in val: toko_col_idx = cell.column

                for row in range(header_row_excel + 1, ws.max_row + 1):
                    toko_val = str(ws.cell(row=row, column=toko_col_idx).value).strip()
                    if toko_val in ['Kode', 'Code', 'KODE', 'None', 'nan', '']: continue
                    for plu, target_col in col_mapping.items():
                        qty_to_fill = 0
                        if plu in GLOBAL_DATA_MAP:
                            qty_to_fill = GLOBAL_DATA_MAP[plu].get(toko_val, 0)
                        ws.cell(row=row, column=target_col).value = qty_to_fill

                
                cols_to_delete = []
                for plu, col_idx in col_mapping.items():
                    total_qty_item = 0
                    if plu in GLOBAL_DATA_MAP: total_qty_item = sum(GLOBAL_DATA_MAP[plu].values())
                    if total_qty_item == 0: cols_to_delete.append(col_idx)

                if cols_to_delete:
                    cols_to_delete.sort(reverse=True)
                    for c in cols_to_delete: ws.delete_cols(c)

                buffer = io.BytesIO()
                wb.save(buffer)
                buffer.seek(0)
                
                st.success("File Master Siap!")
                ts_file = datetime.now().strftime("%d-%b-%H%M")
                st.download_button(f"📥 DOWNLOAD HASIL (XLSX)", buffer, f"ALOKASI_{ts_file}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                
                with st.expander("Log Audit"):
                    dups = big_df[big_df.duplicated(subset=['PLU', 'Toko'], keep=False)]
                    if not dups.empty: st.warning(f"{len(dups)} Duplikat dibersihkan.")
                    else: st.success("Tidak ada duplikat.")

        except Exception as e:
            st.error(f"Error: {e}")