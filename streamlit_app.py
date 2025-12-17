import streamlit as st
import pandas as pd
from io import BytesIO

st.set_page_config(page_title="Excel 合併大師", page_icon="📊")

st.title("📊 Excel 多檔合併雲端工具")
st.markdown("現在支援 **.xlsx** (新版) 與 **.xls** (舊版) 檔案合併。")

# 修改處：type 增加 "xls"
files = st.file_uploader("請上傳 Excel 檔案 (可多選)", type=["xlsx", "xls"], accept_multiple_files=True)

if files:
    all_data = []
    for f in files:
        try:
            # Pandas 會根據副檔名自動判斷引擎 (openpyxl 或 xlrd)
            df = pd.read_excel(f)
            df["來源檔案"] = f.name
            all_data.append(df)
        except Exception as e:
            st.error(f"讀取檔案 {f.name} 時發生錯誤: {e}")
    
    if st.button("🚀 開始合併資料"):
        if all_data:
            combined_df = pd.concat(all_data, ignore_index=True)
            
            st.success(f"成功合併 {len(all_data)} 個檔案！")
            st.dataframe(combined_df.head())

            output = BytesIO()
            # 統一輸出為新版的 .xlsx 格式
            with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                combined_df.to_excel(writer, index=False)
            
            st.download_button(
                label="📥 下載合併後的 Excel (.xlsx)",
                data=output.getvalue(),
                file_name="merged_data.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        else:
            st.warning("沒有可合併的資料。")
