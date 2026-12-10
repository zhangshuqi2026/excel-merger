import streamlit as st
import os
from openpyxl import load_workbook, Workbook
import io
import zipfile

st.set_page_config(page_title="智能Excel合并工具", page_icon="📊")
st.title("📊 智能多表合并神器")
st.write("解决表格列名不一致、顺序错乱的痛点，一键合并，自动对齐！")

# 让客户上传多个 Excel 文件
uploaded_files = st.file_uploader("请上传你需要合并的 Excel 文件", type=["xlsx"], accept_multiple_files=True)

if uploaded_files:
    if st.button("🚀 开始合并"):
        sheets = []
        all_columns = []
        
        # 这里复用你的核心逻辑
        for uploaded_file in uploaded_files:
            try:
                # 从内存中读取文件
                wb = load_workbook(io.BytesIO(uploaded_file.getvalue()), data_only=True)
                ws = wb.active
                rows = list(ws.iter_rows(values_only=True))
                
                if not rows:
                    continue
                    
                header = list(rows[0])
                for col in header:
                    if col not in all_columns:
                        all_columns.append(col)
                        
                sheets.append((uploaded_file.name, header, rows[1:]))
            except Exception as e:
                st.error(f"读取 {uploaded_file.name} 时出错: {e}")

        # 写入新表
        if sheets:
            wb_out = Workbook()
            ws_out = wb_out.active
            ws_out.title = "合并数据"
            ws_out.append(["来源文件"] + all_columns)
            
            total_rows = 0
            for filename, header, data_rows in sheets:
                for row in data_rows:
                    record = dict(zip(header, row))
                    ws_out.append([filename] + [record.get(col) for col in all_columns])
                    total_rows += 1
            
            # 把合并好的文件保存到内存中，供客户下载
            output = io.BytesIO()
            wb_out.save(output)
            output.seek(0)
            
            st.success(f"🎉 搞定！共合并了 {total_rows} 条数据。")
            
            # 提供下载按钮
            st.download_button(
                label="📥 点击下载合并结果",
                data=output,
                file_name="合并结果_最终版.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )