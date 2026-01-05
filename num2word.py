import streamlit as st
import pandas as pd
from num2words import num2words
import io

st.set_page_config(page_title="Excel Converter", layout="wide")

st.title("🔢 Number & Word Formatter")

uploaded_file = st.file_uploader("Upload your Excel file", type=['xlsx'])

if uploaded_file:
    # Read the excel file
    df = pd.read_excel(uploaded_file)
    
    if not df.empty:
        # --- START INDEX FROM 1 ---
        # This changes the grey sidebar numbers from 0,1,2 to 1,2,3
        df.index = df.index + 1
        
        if st.button("Process Data"):
            # Target the first column
            first_col = df.columns[0]
            
            word_list = []

            for index, row in df.iterrows():
                val = row[first_col]
                
                if str(val).strip() == "-" or pd.isna(val):
                    word_list.append("")
                    continue
                
                try:
                    # 1. Convert to float and round to 2 decimals
                    num = float(val)
                    rounded_num = round(num, 2)
                    
                    # Update the original column
                    df.at[index, first_col] = rounded_num
                    
                    # 2. Generate words
                    words = num2words(rounded_num).upper()
                    word_list.append(words)
                    
                except (ValueError, TypeError):
                    word_list.append("")

            # Add the words column
            df['Converted Words'] = word_list
            
            st.success(f"Processed {len(df)} rows.")
            
            # Show the table with width='stretch' for 2026 version
            st.dataframe(df, width='stretch')

            # --- Excel Download Logic ---
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                # index=True will include the 1, 2, 3 in the downloaded Excel file
                df.to_excel(writer, index=True, sheet_name='Results')
                
                workbook  = writer.book
                worksheet = writer.sheets['Results']
                
                # Format the number column (now Column B because index is Column A)
                num_format = workbook.add_format({'num_format': '0.00'})
                worksheet.set_column(1, 1, None, num_format) 

            st.download_button(
                label="📥 Download Updated Excel",
                data=output.getvalue(),
                file_name="formatted_results.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )