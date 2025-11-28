import pandas as pd


file_path = "C:/Users/jun1yin5/vsCode/_5.xlsx"
df = pd.read_excel(file_path, sheet_name="Sheet1")
# #索引从0开始
selected_columns = df.iloc[:,[5,7,12,10,20]]
new_df = selected_columns.copy()
output_file_path = "_5.xlsx"
new_df.to_excel(output_file_path, sheet_name="Sheet1", index=False)
new_df.to_excel(output_file_path, sheet_name="Sheet1", index=False)

print("Done!")
