import os
import pandas as pd
from tqdm import tqdm
from datetime import datetime

def get_timestamped_filename(directory: str) -> str:
    """ 生成带时间戳的 merged 文件名，如 merged.0925.xlsx """
    timestamp = datetime.now().strftime("%H%M")
    return os.path.join(directory, f"merged.{timestamp}.xlsx")

def convert_to_xlsx(file_path: str) -> str:
    """ 将 .xls 转换为 .xlsx 并保存为带时间戳的 merged 文件 """
    dir_path = os.path.dirname(file_path)
    output_path = get_timestamped_filename(dir_path)

    try:
        sheets = pd.read_excel(file_path, sheet_name=None, engine="xlrd")
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            for sheet_name, sheet_data in tqdm(sheets.items(), desc="转换 Excel 格式", unit="表单"):
                sheet_data.to_excel(writer, sheet_name=sheet_name, index=False)
        print(f"转换完成: {output_path}")
        return output_path
    except Exception as e:
        print(f"转换失败: {e}")
        return ""

def merge_and_filter_abnormal(file_path: str):
    """ 从带时间戳的 merged.xlsx 读取所有表单并进行合并与筛选 """
    try:
        sheets = pd.read_excel(file_path, sheet_name=None, engine="openpyxl")

        merged_data = []
        header_ref = None  # 参考表头

        for sheet_name, df in tqdm(sheets.items(), desc="合并表单数据", unit="表单"):
            if df.empty:
                continue  # 跳过空表单

            # 确保所有表单格式一致
            if header_ref is None:
                header_ref = df.columns.tolist()
            elif df.columns.tolist() != header_ref:
                raise ValueError(f"表单 '{sheet_name}' 的表头与其他表单不一致，无法合并。")

            merged_data.append(df)

        if not merged_data:
            raise ValueError("所有表单均为空，未合并任何数据。")

        final_df = pd.concat(merged_data, ignore_index=True)

        # 筛选“包号”列中值为 "Abnormal" 的数据
        if "包号" in final_df.columns:
            abnormal_df = final_df[final_df["包号"] == "Abnormal"]
            normal_df = final_df[final_df["包号"] != "Abnormal"]
        else:
            raise ValueError("未找到‘包号’列，无法筛选 Abnormal 数据。")

        # 保存到同一 Excel 文件
        with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
            tqdm.write("正在保存合并数据...")
            normal_df.to_excel(writer, sheet_name="MergedData", index=False)
            if not abnormal_df.empty:
                abnormal_df.to_excel(writer, sheet_name="Abnormal", index=False)

        print(f"数据合并及筛选完成，已保存至: {file_path}")

    except Exception as e:
        print(f"错误: {e}")

# 运行流程
file_path = "单号明细0325.xls"
xlsx_path = convert_to_xlsx(file_path)
if xlsx_path:
    merge_and_filter_abnormal(xlsx_path)
