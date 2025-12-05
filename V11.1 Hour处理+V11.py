import pandas as pd
import shutil
import datetime
from openpyxl import load_workbook
import time

def pivot_excel_data(excel_path):
    # 生成带时间戳的新文件名
    timestamp = datetime.datetime.now().strftime("%m%d_%Hh%M")
    new_excel_path = excel_path.replace(".xlsx", f"_透视.{timestamp}.xlsx")

    # 复制 Excel 文件
    shutil.copy(excel_path, new_excel_path)

    # 读取 Excel 文件
    xls = pd.ExcelFile(new_excel_path)

    # 读取 MergedData 和 Abnormal 表单
    df_merged = pd.read_excel(xls, sheet_name="MergedData")
    df_abnormal = pd.read_excel(xls, sheet_name="Abnormal")

    # 透视表函数
    def create_pivot_table(df):
        return df.pivot_table(
            values="单号", 
            index="流水线号", 
            columns="供包台号", 
            aggfunc="count",
            margins=True,  # 添加总计行/列
            margins_name="总计"
        ).fillna(0)  # 避免 NaN

    # 生成 MergedData 和 Abnormal 透视表
    pivot_merged = create_pivot_table(df_merged)
    pivot_abnormal = create_pivot_table(df_abnormal)

    # === 新增：基于 "分拣时间" 进行透视 ===
    if "分拣时间" in df_merged.columns:
        # 转换 "分拣时间" 为小时
        df_merged["分拣时间"] = pd.to_datetime(df_merged["分拣时间"], errors="coerce").dt.strftime("%Y-%m-%d %H")

        # 按小时透视
        pivot_time = df_merged.pivot_table(
            values="单号",
            index="分拣时间",
            aggfunc="count",
            margins=True,  # 添加总计
            margins_name="总计"
        ).fillna(0)

    # 加载 Excel 文件
    wb = load_workbook(new_excel_path)

    # 创建或获取 "透视数据" 表单
    if "透视数据" in wb.sheetnames:
        ws = wb["透视数据"]
    else:
        ws = wb.create_sheet(title="透视数据")

    # === 写入 MergedData 透视表 ===
    ws.append(["MergedData 透视表"])
    ws.append(["流水线号"] + pivot_merged.columns.astype(str).tolist())  # 添加列标签
    for row in pivot_merged.reset_index().values.tolist():
        ws.append(row)

    ws.append([])  # 空行分隔
    ws.append(["Abnormal 透视表"])
    ws.append(["流水线号"] + pivot_abnormal.columns.astype(str).tolist())  # 添加列标签
    for row in pivot_abnormal.reset_index().values.tolist():
        ws.append(row)

    # === 新增：写入基于 "分拣时间" 的透视表 ===
    ws.append([])
    ws.append(["MergedData 按分拣时间透视表"])
    ws.append(["分拣时间", "单号计数"])
    for row in pivot_time.reset_index().values.tolist():
        ws.append(row)

    # 保存 Excel
    wb.save(new_excel_path)
    print(f"透视数据已成功保存至: {new_excel_path}")

# 运行流程
start_time = time.time()  # 记录程序开始时间
pivot_excel_data("单号明细0403-merged.0404-11h46.xlsx")
end_time = time.time()  # 记录程序结束时间
print(f"程序运行总时长: {end_time - start_time:.2f} 秒")
print()
