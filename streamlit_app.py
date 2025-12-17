import streamlit as st
import pandas as pd
from io import BytesIO

# 網頁標題與圖示
st.set_page_config(page_title="Excel 合併大師", page_icon="📊")

st.title("📊 Excel 多檔合併雲端工具")
st.markdown("將多個 Excel 檔案上傳，系統會自動對齊欄位並合併成一個檔案。")

# 檔案上傳器
files = st.file_uploader("請上傳 Excel 檔案 (可多選)", type=["xlsx"], accept_multiple_files=True)

if files:
    all_data = []
    for f in files:
        # 讀取 Excel
        df = pd.read_excel(f)
        # 加上一欄紀錄來源檔名，方便追蹤
        df["來源檔案"] = f.name
        all_data.append(df)
    
    if st.button("🚀 開始合併資料"):
        # 合併所有 DataFrame
        combined_df = pd.concat(all_data, ignore_index=True)
        
        st.success(f"成功合併 {len(files)} 個檔案！")
        st.write("### 預覽前 5 筆資料")
        st.dataframe(combined_df.head())

        # 轉成 Excel 二進位流
        output = BytesIO()
        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
            combined_df.to_excel(writer, index=False)
        
        # 下載按鈕
        st.download_button(
            label="📥 下載合併後的 Excel",
            data=output.getvalue(),
            file_name="merged_data.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )