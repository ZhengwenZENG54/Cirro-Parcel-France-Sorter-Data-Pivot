import pandas as pd
from openpyxl import load_workbook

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


def generate_pivot_table(file_path):
    """ 生成数据透视表：落袋格口（筛选），供包台号（列），流水线号（行），单号（值），写入 S2 """
    xls = pd.ExcelFile(file_path)

    # 确保 'MergedData' 存在
    if "MergedData" not in xls.sheet_names:
        print("❌ 错误：未找到 'MergedData' 工作表！")
        return
    
    # 读取 'MergedData' 数据
    df = pd.read_excel(file_path, sheet_name="MergedData")

    # 确保所有必需列都存在
    required_cols = {"落袋格口", "供包台号", "流水线号", "单号"}
    if not required_cols.issubset(df.columns):
        print(f"❌ 错误：缺少必需列 {required_cols - set(df.columns)}！")
        return

    # 处理特殊符号，防止 Excel 解析出错
    df = df.applymap(lambda x: str(x).strip().replace("'", "").replace('"', '') if isinstance(x, str) else x)

    # 生成数据透视表
    pivot = df.pivot_table(index="流水线号", columns="供包台号", values="单号", aggfunc="count")

    # 加载 Excel 并获取 'MergedData' Sheet
    wb = load_workbook(file_path)
    sheet = wb["MergedData"]

    # 计算数据透视表的起始位置 (S2)
    start_row, start_col = 2, 19  # S2 的 Excel 坐标转换为 (row=2, col=19)

    # 写入列名
    sheet.cell(row=start_row, column=start_col, value="流水线号")  # 左上角标题
    for c_idx, col_name in enumerate(pivot.columns, start=1):
        sheet.cell(row=start_row, column=start_col + c_idx, value=col_name)  # 列名
    
    # 写入数据
    for r_idx, (row_name, row_values) in enumerate(pivot.iterrows(), start=1):
        sheet.cell(row=start_row + r_idx, column=start_col, value=row_name)  # 行名
        for c_idx, value in enumerate(row_values, start=1):
            sheet.cell(row=start_row + r_idx, column=start_col + c_idx, value=value)  # 值

    # 保存 Excel 文件
    wb.save(file_path)
    print("✅ 数据透视表已成功生成，并存放到 S2 位置！")

def delete_abnormal_rows(file_path):
    """ 删除 Abnormal 表单中 '分拣原因' 为 '最大循环件' 和 '无分拣计划' 的行 """
    xls = pd.ExcelFile(file_path)

    # 确保 'Abnormal' 工作表存在
    if "Abnormal" not in xls.sheet_names:
        print("❌ 错误：未找到 'Abnormal' 工作表！")
        return

    # 读取 'Abnormal' 数据
    df = pd.read_excel(file_path, sheet_name="Abnormal")

    # 确保 '分拣原因' 列存在
    if '分拣原因' not in df.columns:
        print("❌ 错误：'Abnormal' 中未找到 '分拣原因' 列！")
        return

    # 删除 '分拣原因' 为 '最大循环件' 或 '无分拣计划' 的行
    df_cleaned = df[~df['分拣原因'].astype(str).isin(["最大循环件", "无分拣计划"])]

    # 写回 Excel，仅修改 'Abnormal'
    with pd.ExcelWriter(file_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
        df_cleaned.to_excel(writer, sheet_name="Abnormal", index=False)
    
    print("✅ 文件已更新，已删除 '最大循环件' 和 '无分拣计划' 的行")


# 📌 调用函数
file_path = "merged.1611.xlsx"
# delete_rows_with_printerror(file_path)
# generate_pivot_table(file_path)
delete_abnormal_rows(file_path)