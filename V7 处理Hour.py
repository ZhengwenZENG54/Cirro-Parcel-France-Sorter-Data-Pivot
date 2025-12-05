import pandas as pd
from openpyxl import load_workbook
import re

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


def generate_pivot_table(file_path,sheet_name):
    """ 生成数据透视表：落袋格口（筛选），供包台号（列），流水线号（行），单号（值），写入 S2 """
    xls = pd.ExcelFile(file_path)

    # 确保 'MergedData' 存在
    if sheet_name not in xls.sheet_names:
        print(f"❌ 错误：未找到 '{sheet_name}' 工作表！")
        return
    
    # 读取 'MergedData' 数据
    df = pd.read_excel(file_path, sheet_name=sheet_name)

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
    sheet = wb[f"{sheet_name}"]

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


def delete_rows_with_matching_single_number_in_abnormal(file_path):
    # 读取Excel文件
    df = pd.read_excel(file_path, sheet_name="Abnormal")  # 仅读取Abnormal表单

    # 检查是否包含 "单号" 列
    if '单号' not in df.columns:
        print("Abnormal表单中没有 '单号' 列，跳过该表单")
        return

    # 创建正则表达式，匹配 CIFR+13位数字和其他13位数字
    cifr_pattern = r'CIFR\d{13}'
    other_pattern = r'\d{13}'  # 匹配其他13位数字

    # 删除符合条件的行
    rows_to_delete = []
    for index, row in df.iterrows():
        single_number = row['单号']

        if single_number == 'noread' or single_number == 'NOREAD':
            continue
        
        # 分割逗号分隔的单号项并去除空格
        items = [item.strip() for item in single_number.split(',')]

        # 查找所有CIFR+13位数字和其他13位数字
        cifr_matches = []
        other_matches = []

        for item in items:
            cifr_matches.extend(re.findall(cifr_pattern, item))
            other_matches.extend(re.findall(other_pattern, item))

        # 如果找到了至少一个CIFR+13位数字，并且其他部分还有一个13位数字（无论前缀是什么）
        if cifr_matches and len(cifr_matches) >= 1:
            # 查找剩余部分是否有其他13位数字
            if len(other_matches) >= 1:
                rows_to_delete.append(index)
    
    # 删除符合条件的行
    if rows_to_delete:
        print(f"Abnormal表单中有 {len(rows_to_delete)} 行符合删除条件，正在删除...")
        df.drop(rows_to_delete, inplace=True)
    
    # 保存修改后的数据回Excel，替换已存在的'Abnormal'表单
    with pd.ExcelWriter(file_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        df.to_excel(writer, sheet_name="Abnormal", index=False)

    print("操作完成，Abnormal表单已更新！")

import pandas as pd

def add_hour_column_and_create_pivot(file_path):
    # 读取Excel文件
    df = pd.read_excel(file_path, sheet_name="MergedData")  # 仅读取MergedData表单

    # 检查是否包含 "分拣时间" 列
    if '分拣时间' not in df.columns:
        print("MergedData表单中没有 '分拣时间' 列，跳过该表单")
        return

    # 将'分拣时间'列转换为日期时间格式
    df['分拣时间'] = pd.to_datetime(df['分拣时间'], errors='coerce')  # 处理无效日期为NaT

    # 新增一列“Hour”，提取分拣时间的小时部分
    df['Hour'] = df['分拣时间'].dt.hour

    # 创建数据透视表，行是Hour，值是单号数量
    pivot_table = pd.pivot_table(df, values='单号', index='Hour', aggfunc='count')

    # 创建Excel writer对象
    with pd.ExcelWriter(file_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        # 将数据透视表放入新表单“Hour”，从第1行开始写入
        pivot_table.to_excel(writer, sheet_name="Hour", startrow=0, startcol=0, header=True, index=True)

        # 将修改后的MergedData表单写回文件
        df.to_excel(writer, sheet_name="MergedData", index=False)

    print("操作完成，新增Hour表单并更新MergedData表单！")


# 📌 调用函数
file_path = "merged.1907.xlsx"
delete_rows_with_printerror(file_path)
generate_pivot_table(file_path,"MergedData")
delete_abnormal_rows(file_path)
delete_rows_with_matching_single_number_in_abnormal(file_path)
generate_pivot_table(file_path,"Abnormal")
add_hour_column_and_create_pivot(file_path)
