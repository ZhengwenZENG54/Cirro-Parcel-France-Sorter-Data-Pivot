import os
import pandas as pd
import time
from datetime import datetime
from openpyxl import load_workbook
import re

def get_timestamped_filename(directory: str) -> str:
    """ 生成带时间戳的 merged 文件名 """
    timestamp = datetime.now().strftime("%m%d-%Hh%M")
    return os.path.join(directory, f"merged.{timestamp}.xlsx")

def convert_to_xlsx(file_path: str) -> str:
    """ 将 .xls 转换为 .xlsx 并保存 """
    start_time = time.time()
    print("🔄 开始转换 .xls -> .xlsx")
    dir_path = os.path.dirname(file_path)
    output_path = get_timestamped_filename(dir_path)

    try:
        # 读取所有工作表
        sheets = pd.read_excel(file_path, sheet_name=None, engine="xlrd")
        
        # 初始化 ExcelWriter，确保文件打开一次
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            for sheet_name, sheet_data in sheets.items():
                # 对每个工作表写入 Excel
                sheet_data.to_excel(writer, sheet_name=sheet_name, index=False)

        print(f"✅ 转换完成: {output_path} ({time.time() - start_time:.2f}s)")
        return output_path
    except Exception as e:
        print(f"❌ 转换失败: {e}")
        return ""

def merge_and_filter(file_path: str):
    """读取所有表单并合并数据，同时筛选出 'Abnormal' 和删除 '包号' 包含 '-printerror' 的行"""
    start_time = time.time()
    print("🔄 开始合并数据，筛选出 'Abnormal' 和删除 '包号' 包含 '-printerror' 的行")
    
    try:
        sheets = pd.read_excel(file_path, sheet_name=None, engine="openpyxl")
        merged_data = []
        header_ref = None

        for sheet_name, df in sheets.items():
            if df.empty:
                continue  # 如果表单为空，跳过该表单

            # 检查表头是否一致
            if header_ref is None:
                header_ref = df.columns.tolist()
            elif df.columns.tolist() != header_ref:
                raise ValueError(f"表单 '{sheet_name}' 的表头与其他表单不一致！")

            merged_data.append(df)

        if not merged_data:
            raise ValueError("所有表单均为空，未合并任何数据。")

        # 合并数据
        final_df = pd.concat(merged_data, ignore_index=True)

        # 筛选 '包号' 为 'Abnormal'
        if "包号" in final_df.columns:
            abnormal_df = final_df[final_df["包号"] == "Abnormal"]
            normal_df = final_df[final_df["包号"] != "Abnormal"]
            
            # 删除包含 '-printerror' 的行
            normal_df = normal_df[~normal_df['包号'].astype(str).str.contains('-printerror', na=False)]
        else:
            raise ValueError("未找到 ‘包号’ 列，无法筛选 Abnormal 数据。")

        # 写入结果
        with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
            normal_df.to_excel(writer, sheet_name="MergedData", index=False)
            if not abnormal_df.empty:
                abnormal_df.to_excel(writer, sheet_name="Abnormal", index=False)

        print(f"✅ 数据合并及筛选完成，已保存至: {file_path}，耗时 ：{time.time() - start_time:.2f}s")
    
    except Exception as e:
        print(f"❌ 错误: {e}")

        
def generate_pivot_table(file_path, sheet_name):
    """ 生成数据透视表，写入指定表单的 S2 位置 """
    start_time = time.time()
    print(f"🔄 开始生成 {sheet_name} 数据透视表")
    try:
        df = pd.read_excel(file_path, sheet_name=sheet_name)

        required_cols = {"落袋格口", "供包台号", "流水线号", "单号"}
        if not required_cols.issubset(df.columns):
            print(f"❌ {sheet_name} 缺少必要列: {required_cols - set(df.columns)}")
            return

        # 仅对字符串列进行处理，去除空格和引号
        df[df.select_dtypes(include=['object']).columns] = df.select_dtypes(include=['object']).apply(lambda x: x.str.strip().replace("'", "").replace('"', ''))

        # 创建数据透视表
        pivot = df.pivot_table(index="流水线号", columns="供包台号", values="单号", aggfunc="count")

        wb = load_workbook(file_path)
        if sheet_name not in wb.sheetnames:
            print(f"❌ 表单 {sheet_name} 不存在，跳过数据透视表")
            return

        sheet = wb[sheet_name]

        start_row, start_col = 2, 19  

        sheet.cell(row=start_row, column=start_col, value="流水线号")
        for c_idx, col_name in enumerate(pivot.columns, start=1):
            sheet.cell(row=start_row, column=start_col + c_idx, value=col_name)

        for r_idx, (row_name, row_values) in enumerate(pivot.iterrows(), start=1):
            sheet.cell(row=start_row + r_idx, column=start_col, value=row_name)
            for c_idx, value in enumerate(row_values, start=1):
                sheet.cell(row=start_row + r_idx, column=start_col + c_idx, value=value)

        wb.save(file_path)
        print(f"✅ {sheet_name} 数据透视表完成，耗时： {time.time() - start_time:.2f}s")
        
    except Exception as e:
        print(f"❌ 处理失败: {e}")


def delete_abnormal_rows(file_path):
    """ 删除 'Abnormal' 表单中 '分拣原因' 为 '最大循环件' 和 '无分拣计划' 的行 """
    start_time = time.time()
    print(f"🔄 开始删除 'Abnormal' 表单中 '分拣原因' 为 '最大循环件' 和 '无分拣计划' 的行")
    try:
        df = pd.read_excel(file_path, sheet_name="Abnormal")

        if '分拣原因' not in df.columns:
            print("❌ 'Abnormal' 无 '分拣原因' 列！")
            return

        df_cleaned = df[~df['分拣原因'].astype(str).isin(["最大循环件", "无分拣计划"])]

        with pd.ExcelWriter(file_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            df_cleaned.to_excel(writer, sheet_name="Abnormal", index=False)
        
        print(f"✅ 清理 'Abnormal' 表单完成，耗时：{time.time() - start_time:.2f}s")
    except Exception as e:
        print(f"❌ 处理失败: {e}")

import time
import re
import pandas as pd
from openpyxl import load_workbook

def delete_rows_with_matching_single_number_in_abnormal(file_path):
    """ 
    删除 '单号' 符合新的规则：
    1. 先剔除一个 A（CIFR+13位数字）
    2. 再检查剩余部分是否仍包含至少一个 B（13位数字，前后不受限制）
    3. 只有满足上述条件的行才会被删除
    """
    start_time = time.time()
    print(f"🔄 开始删除 'Abnormal' 中符合 A+B 规则的行")

    try:
        # 读取 Excel
        df = pd.read_excel(file_path, sheet_name=None)  # 读取所有表单
        if "Abnormal" not in df:
            print("❌ 'Abnormal' 表单不存在！")
            return

        df_abnormal = df["Abnormal"]

        if '单号' not in df_abnormal.columns:
            print("❌ 'Abnormal' 无 '单号' 列！")
            return

        # 正则模式
        pattern_A = re.compile(r'CIFR\d{13}')  # A: CIFR + 13位数字
        pattern_B = re.compile(r'\d{13}')  # B: 13位数字（无 CIFR 限制）

        def should_delete(value):
            """ 判断该行是否应删除 """
            if not isinstance(value, str):
                return False  # 非字符串不处理

            matches_A = pattern_A.findall(value)  # 找到所有 A
            if not matches_A:
                return False  # 没有 A，直接跳过
            
            # 先去掉一个 A
            value_after_removal = value.replace(matches_A[0], "", 1)

            # 再检查去掉 A 之后是否仍然存在 B
            matches_B_after_removal = pattern_B.findall(value_after_removal)

            return bool(matches_B_after_removal)  # 若去除 A 后仍有 B，则删除该行

        # 过滤掉符合 A+B 规则的行
        df_cleaned = df_abnormal[~df_abnormal['单号'].astype(str).apply(should_delete)]

        num_deleted = len(df_abnormal) - len(df_cleaned)
        print(f"🗑️ 共删除 {num_deleted} 行符合 A+B 规则的单号")

        # **保存 Excel，不覆盖其他表单**
        with pd.ExcelWriter(file_path, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            df_cleaned.to_excel(writer, sheet_name="Abnormal", index=False)

        print(f"✅ 清理 'Abnormal' 单号完成, 耗时：{time.time() - start_time:.2f}s")

    except Exception as e:
        print(f"❌ 处理失败: {e}")

    
def add_hour_column_and_create_pivot(file_path):
    start_time = time.time()
    print(f"🔄 处理每小时的供包量数据")
    try:
        df = pd.read_excel(file_path, sheet_name="MergedData")  

        if '分拣时间' not in df.columns:
            print("MergedData表单中没有 '分拣时间' 列，跳过该表单")
            return

        df['分拣时间'] = pd.to_datetime(df['分拣时间'], errors='coerce') 
        df['Hour'] = df['分拣时间'].dt.hour
        
        pivot_table = pd.pivot_table(df, values='单号', index='Hour', aggfunc='count')     
        with pd.ExcelWriter(file_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            
            pivot_table.to_excel(writer, sheet_name="Hour", startrow=0, startcol=0, header=True, index=True)     
            df.to_excel(writer, sheet_name="MergedData", index=False)

        print(f"✅更新MergedData的Hour字段，新增Hour表单，耗时：{time.time() - start_time:.2f}s")
        
    except Exception as e:
        print(f"❌ 处理失败: {e}")
        
def main(file_path):
    total_start_time = time.time()
    print("🚀 开始处理 Excel 文件")
    print()
    xlsx_path = convert_to_xlsx(file_path)
    print()
    if xlsx_path:
        merge_and_filter(xlsx_path)
        print()
        generate_pivot_table(xlsx_path, "MergedData")  
        print()
        delete_abnormal_rows(xlsx_path)
        print()
        delete_rows_with_matching_single_number_in_abnormal(xlsx_path)
        print()
        generate_pivot_table(xlsx_path, "Abnormal")  
        print()
        add_hour_column_and_create_pivot(xlsx_path)
        print()
        print(f"🎯 所有处理完成: {xlsx_path}，总耗时: {time.time() - total_start_time:.2f}s")

file_path = "单号明细0324.xls"
main(file_path)
