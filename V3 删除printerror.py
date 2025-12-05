import pandas as pd

def delete_rows_with_printerror(file_path):
    # 读取 Excel 文件
    xls = pd.ExcelFile(file_path)

    # 确保 "MergedData" 工作表存在
    if "MergedData" not in xls.sheet_names:
        print("错误：Excel 文件中未找到 'MergedData' 工作表！")
        return
    
    # 读取 "MergedData" Sheet
    df = pd.read_excel(file_path, sheet_name="MergedData")

    # 确保 "包号" 列存在
    if '包号' not in df.columns:
        print("错误：'MergedData' 工作表中未找到 '包号' 列！")
        return

    # 遍历每一行并打印当前行的“包号”
    for index, row in df.iterrows():
        print(f"正在处理第 {index + 1} 排，包号: {row['包号']}")

    # 删除 “包号” 值包含 '-printerror' 的行
    df_cleaned = df[~df['包号'].astype(str).str.contains('-printerror', na=False)]

    # 将清理后的数据写回 "MergedData" Sheet，保持其他 Sheet 不变
    with pd.ExcelWriter(file_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
        df_cleaned.to_excel(writer, sheet_name="MergedData", index=False)
    
    print("✅ 文件已更新，删除了包含 '-printerror' 的行")

# 调用函数
file_path = 'merged.1611.xlsx'  
delete_rows_with_printerror(file_path)
