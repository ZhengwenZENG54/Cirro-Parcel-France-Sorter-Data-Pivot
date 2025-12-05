import os
import time
import pandas as pd
from datetime import datetime
import re

date = '0403'

def get_timestamped_filename(original_file: str, directory: str) -> str:
    """ 生成带时间戳的 merged 文件名，如 单号明细0324-merged.0327-11h43.xlsx """
    filename = os.path.splitext(os.path.basename(original_file))[0]
    timestamp = datetime.now().strftime("%m%d-%Hh%M")
    return os.path.join(directory, f"{filename}-merged.{timestamp}.xlsx")

def clean_illegal_characters(df):
    """ 清理非法字符，并打印出含有非法字符的“单号”值 """
    illegal_chars = re.compile(r'[\x00-\x1F\x7F]')  # 非法字符的正则表达式
    for index, row in df.iterrows():
        for col in df.columns:
            if isinstance(row[col], str) and illegal_chars.search(row[col]):  # 检查是否为字符串并且含有非法字符
                order_number = row['单号'] if '单号' in df.columns else '未知单号'
                print(f"在'{col}'遇到非法字符的值: {order_number}，准备移除")
                df.at[index, col] = illegal_chars.sub('', row[col])  # 移除非法字符
    return df

def convert_to_xlsx(file_path: str) -> str:
    dir_path = os.path.dirname(file_path)
    output_path = get_timestamped_filename(file_path, dir_path)

    try:
        # 读取 Excel 文件的所有表单
        sheets = pd.read_excel(file_path, sheet_name=None, engine="xlrd")

        # 清理非法字符
        for sheet_name, sheet_data in sheets.items():
            sheets[sheet_name] = clean_illegal_characters(sheet_data)

        # 将处理后的数据保存为 .xlsx 格式
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            for sheet_name, sheet_data in sheets.items():
                sheet_data.to_excel(writer, sheet_name=sheet_name, index=False)
        print(f"转换完成: {output_path}")
        return output_path
    except Exception as e:
        print(f"转换失败: {e}")
        return ""


def merge_and_filter_abnormal(file_path: str):
    """
    读取所有表单数据，合并后筛选出 '包号' 列包含 'Abnormal' 和 '-printerror' 的数据，
    并将 'Abnormal' 数据中符合 A+B 规则的单号存入 "多个单号" 表单，
    以及 '分拣原因' 为 '最大循环件' 或 '无分拣计划' 的数据移动到 "最大循环件或无分拣计划"。
    最后在 MergedData 表单生成后，在 ‘单号’ 字段前新增一列 ‘Hour’，值为对同排字段 "分拣时间" 使用 Excel 内置函数 Hour。
    """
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
        abnormal_df = final_df[final_df["包号"] == "Abnormal"].copy()
        printerror_df = final_df[final_df["包号"].astype(str).str.contains("-printerror", na=False)].copy()
        normal_df = final_df[~final_df["包号"].isin(["Abnormal"])].copy()
        normal_df = normal_df[~normal_df["包号"].astype(str).str.contains("-printerror", na=False)].copy()

        # 正则模式
        pattern_A = re.compile(r'CIFR\d{13}')  # A: CIFR + 13位数字
        pattern_B = re.compile(r'.*\S')

        def should_delete(value):
            """ 判断该行是否应删除 """
            if not isinstance(value, str):
                return False
            matches_A = pattern_A.findall(value)
            if not matches_A:
                return False
            value_after_removal = value.replace(matches_A[0], "", 1)
            matches_B_after_removal = pattern_B.findall(value_after_removal)
            return bool(matches_B_after_removal)

        # 处理 "分拣原因" 为 "最大循环件" 或 "无分拣计划" 的数据
        if "分拣原因" in abnormal_df.columns:
            special_reason_df = abnormal_df[abnormal_df["分拣原因"].isin(["最大循环件", "无分拣计划"])].copy()
            abnormal_df = abnormal_df[~abnormal_df["分拣原因"].isin(["最大循环件", "无分拣计划"])].copy()
            normal_special_reason_df = normal_df[normal_df["分拣原因"].isin(["最大循环件", "无分拣计划"])].copy()
            normal_df = normal_df[~normal_df["分拣原因"].isin(["最大循环件", "无分拣计划"])].copy()
        else:
            special_reason_df = pd.DataFrame()
            normal_special_reason_df = pd.DataFrame()

        # 处理符合 A+B 规则的 "单号" 并存入 "多个单号" 表单
        if "单号" in abnormal_df.columns:
            multiple_orders_df = abnormal_df[abnormal_df['单号'].astype(str).apply(should_delete)].copy()
            abnormal_df = abnormal_df[~abnormal_df['单号'].astype(str).apply(should_delete)].copy()
            normal_multiple_orders_df = normal_df[normal_df['单号'].astype(str).apply(should_delete)].copy()
            normal_df = normal_df[~normal_df['单号'].astype(str).apply(should_delete)].copy()
        else:
            multiple_orders_df = pd.DataFrame()
            normal_multiple_orders_df = pd.DataFrame()

        # 去重功能：查找重复的“单号”并保留分拣时间最新的记录
        if "单号" in normal_df.columns and "分拣时间" in normal_df.columns:
            # 转换“分拣时间”为 datetime 格式，确保其是标准的日期时间类型
            normal_df["分拣时间"] = pd.to_datetime(normal_df["分拣时间"], errors='coerce')

            # 使用 groupby 和 idxmax 找到每个单号对应的最新分拣时间记录
            unique_normal_df = normal_df.loc[normal_df.groupby("单号")["分拣时间"].idxmax()]

            # 找到重复的单号记录
            duplicate_normal_df = normal_df[~normal_df.index.isin(unique_normal_df.index)]

            # 新增一个表单 “重复单号” 保存重复的数据
            duplicate_normal_df = duplicate_normal_df.drop(columns="分拣时间")  # 删除“分拣时间”列（如果不需要）

        else:
            unique_normal_df = normal_df
            duplicate_normal_df = pd.DataFrame()


        # 保存到 Excel 文件
        with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
            unique_normal_df.to_excel(writer, sheet_name="MergedData", index=False)
            if not printerror_df.empty:
                printerror_df.to_excel(writer, sheet_name="PrinterError", index=False)
            if not abnormal_df.empty:
                abnormal_df.to_excel(writer, sheet_name="Abnormal", index=False)
            if not special_reason_df.empty:
                special_reason_df.to_excel(writer, sheet_name="最大循环件或无分拣计划", index=False)
            if not normal_special_reason_df.empty:
                normal_special_reason_df.to_excel(writer, sheet_name="最大循环件或无分拣计划", index=False)
            if not multiple_orders_df.empty:
                multiple_orders_df.to_excel(writer, sheet_name="多个单号", index=False)
            if not normal_multiple_orders_df.empty:
                normal_multiple_orders_df.to_excel(writer, sheet_name="多个单号", index=False)
            if not duplicate_normal_df.empty:
                duplicate_normal_df.to_excel(writer, sheet_name="重复单号", index=False)

    except Exception as e:
        print(f"❌ 错误: {e}")




# 运行流程
start_time = time.time()  # 记录程序开始时间

file_path = f"单号明细{date}.xls"
xlsx_path = convert_to_xlsx(file_path)
if xlsx_path:
    merge_and_filter_abnormal(xlsx_path)

end_time = time.time()  # 记录程序结束时间
print(f"程序运行总时长: {end_time - start_time:.2f} 秒")
print()
