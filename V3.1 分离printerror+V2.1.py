import os
import time
import pandas as pd
from datetime import datetime

def get_timestamped_filename(directory: str) -> str:
    """ 生成带时间戳的 merged 文件名，如 merged.0326-10h59.xlsx """
    timestamp = datetime.now().strftime("%m%d-%Hh%M")
    return os.path.join(directory, f"merged.{timestamp}.xlsx")

def convert_to_xlsx(file_path: str) -> str:
    """ 将 .xls 转换为 .xlsx 并保存为带时间戳的 merged 文件 """
    dir_path = os.path.dirname(file_path)
    output_path = get_timestamped_filename(dir_path)

    try:
        sheets = pd.read_excel(file_path, sheet_name=None, engine="xlrd")
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            for sheet_name, sheet_data in sheets.items():
                sheet_data.to_excel(writer, sheet_name=sheet_name, index=False)
        print(f"转换完成: {output_path}")
        return output_path
    except Exception as e:
        print(f"转换失败: {e}")
        return ""

def merge_and_filter_abnormal(file_path: str):
    """ 读取所有表单数据，合并后筛选出 '包号' 列包含 'Abnormal' 和 '-printerror' 的数据 """
    try:
        sheets = pd.read_excel(file_path, sheet_name=None, engine="openpyxl")

        # 读取第一个非空表单作为参考格式
        first_sheet = next((df for df in sheets.values() if not df.empty), None)
        if first_sheet is None:
            raise ValueError("所有表单均为空，未合并任何数据。")

        header_ref = first_sheet.columns.tolist()
        merged_data = [df for df in sheets.values() if not df.empty and df.columns.tolist() == header_ref]

        if not merged_data:
            raise ValueError("所有表单的表头均不匹配，无法合并。")

        final_df = pd.concat(merged_data, ignore_index=True)

        # 确保存在 "包号" 列
        if "包号" not in final_df.columns:
            raise ValueError("未找到‘包号’列，无法筛选数据。")

        # 筛选不同类别的数据
        abnormal_df = final_df[final_df["包号"] == "Abnormal"]
        printerror_df = final_df[final_df["包号"].astype(str).str.contains("-printerror", na=False)]
        normal_df = final_df[~final_df["包号"].isin(["Abnormal"])]
        normal_df = normal_df[~normal_df["包号"].astype(str).str.contains("-printerror", na=False)]

        # 保存到 Excel 文件
        with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
            normal_df.to_excel(writer, sheet_name="MergedData", index=False)
            if not abnormal_df.empty:
                abnormal_df.to_excel(writer, sheet_name="Abnormal", index=False)
            if not printerror_df.empty:
                printerror_df.to_excel(writer, sheet_name="PrinterError", index=False)

        print(f"数据合并及筛选完成，已保存至: {file_path}")

    except Exception as e:
        print(f"错误: {e}")

# 运行流程
start_time = time.time()  # 记录程序开始时间

file_path = "单号明细0324.xls"
xlsx_path = convert_to_xlsx(file_path)
if xlsx_path:
    merge_and_filter_abnormal(xlsx_path)

end_time = time.time()  # 记录程序结束时间
print(f"程序运行总时长: {end_time - start_time:.2f} 秒")
