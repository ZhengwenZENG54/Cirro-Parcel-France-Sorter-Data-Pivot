import os
import time
import shutil
import pandas as pd
import datetime
import re
from openpyxl import load_workbook

date = '0327'

def get_timestamped_filename(original_file: str, directory: str) -> str:
    filename = os.path.splitext(os.path.basename(original_file))[0]
    timestamp = datetime.datetime.now().strftime("%m%d-%Hh%M")
    return os.path.join(directory, f"{filename}-merged.{timestamp}.xlsx")

def clean_illegal_characters(df):
    illegal_chars = re.compile(r'[\x00-\x1F\x7F]')
    for index, row in df.iterrows():
        for col in df.columns:
            if isinstance(row[col], str) and illegal_chars.search(row[col]):
                order_number = row['单号'] if '单号' in df.columns else '未知单号'
                print(f"在'{col}'遇到非法字符的值: {order_number}，准备移除")
                df.at[index, col] = illegal_chars.sub('', row[col])
    return df

def convert_to_xlsx(file_path: str) -> str:
    dir_path = os.path.dirname(file_path)
    output_path = get_timestamped_filename(file_path, dir_path)
    try:
        sheets = pd.read_excel(file_path, sheet_name=None, engine="xlrd")
        for sheet_name, sheet_data in sheets.items():
            sheets[sheet_name] = clean_illegal_characters(sheet_data)
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            for sheet_name, sheet_data in sheets.items():
                sheet_data.to_excel(writer, sheet_name=sheet_name, index=False)
        print(f"转换完成: {output_path}")
        return output_path
    except Exception as e:
        print(f"转换失败: {e}")
        return ""

def merge_and_filter_abnormal(file_path: str) -> str:
    try:
        sheets = pd.read_excel(file_path, sheet_name=None, engine="openpyxl")
        first_sheet = next((df for df in sheets.values() if not df.empty), None)
        if first_sheet is None:
            raise ValueError("所有表单均为空，未合并任何数据。")
        header_ref = first_sheet.columns.tolist()
        merged_data = [df for df in sheets.values() if not df.empty and df.columns.tolist() == header_ref]
        if not merged_data:
            raise ValueError("所有表单的表头均不匹配，无法合并。")
        final_df = pd.concat(merged_data, ignore_index=True)
        if "包号" not in final_df.columns:
            raise ValueError("未找到‘包号’列，无法筛选数据。")

        abnormal_df = final_df[final_df["包号"] == "Abnormal"].copy()
        printerror_df = final_df[final_df["包号"].astype(str).str.contains("-printerror", na=False)].copy()
        normal_df = final_df[~final_df["包号"].isin(["Abnormal"])].copy()
        normal_df = normal_df[~normal_df["包号"].astype(str).str.contains("-printerror", na=False)].copy()

        pattern_A = re.compile(r'CIFR\d{13}')
        pattern_B = re.compile(r'.*\S')

        def should_delete(value):
            if not isinstance(value, str):
                return False
            matches_A = pattern_A.findall(value)
            if not matches_A:
                return False
            value_after_removal = value.replace(matches_A[0], "", 1)
            matches_B_after_removal = pattern_B.findall(value_after_removal)
            return bool(matches_B_after_removal)

        if "分拣原因" in abnormal_df.columns:
            special_reason_df = abnormal_df[abnormal_df["分拣原因"].isin(["最大循环件", "无分拣计划"])].copy()
            abnormal_df = abnormal_df[~abnormal_df["分拣原因"].isin(["最大循环件", "无分拣计划"])].copy()
            normal_special_reason_df = normal_df[normal_df["分拣原因"].isin(["最大循环件", "无分拣计划"])].copy()
            normal_df = normal_df[~normal_df["分拣原因"].isin(["最大循环件", "无分拣计划"])].copy()
        else:
            special_reason_df = pd.DataFrame()
            normal_special_reason_df = pd.DataFrame()

        if "单号" in abnormal_df.columns:
            multiple_orders_df = abnormal_df[abnormal_df['单号'].astype(str).apply(should_delete)].copy()
            abnormal_df = abnormal_df[~abnormal_df['单号'].astype(str).apply(should_delete)].copy()
            normal_multiple_orders_df = normal_df[normal_df['单号'].astype(str).apply(should_delete)].copy()
            normal_df = normal_df[~normal_df['单号'].astype(str).apply(should_delete)].copy()
        else:
            multiple_orders_df = pd.DataFrame()
            normal_multiple_orders_df = pd.DataFrame()

        if "单号" in normal_df.columns and "分拣时间" in normal_df.columns:
            normal_df["分拣时间"] = pd.to_datetime(normal_df["分拣时间"], errors='coerce')
            unique_normal_df = normal_df.loc[normal_df.groupby("单号")["分拣时间"].idxmax()]
            duplicate_normal_df = normal_df[~normal_df.index.isin(unique_normal_df.index)]
            duplicate_normal_df = duplicate_normal_df.drop(columns="分拣时间", errors='ignore')
        else:
            unique_normal_df = normal_df
            duplicate_normal_df = pd.DataFrame()

        # 保存新文件用于下一步透视
        new_path = file_path.replace(".xlsx", "_已合并.xlsx")
        with pd.ExcelWriter(new_path, engine="openpyxl") as writer:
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
        return new_path

    except Exception as e:
        print(f"❌ 错误: {e}")
        return ""

def pivot_excel_data(excel_path):
    timestamp = datetime.datetime.now().strftime("%m%d_%Hh%M")
    new_excel_path = excel_path.replace(".xlsx", f"_透视.{timestamp}.xlsx")
    shutil.copy(excel_path, new_excel_path)

    xls = pd.ExcelFile(new_excel_path)
    df_merged = pd.read_excel(xls, sheet_name="MergedData")
    df_abnormal = pd.read_excel(xls, sheet_name="Abnormal")

    def create_pivot_table(df):
        return df.pivot_table(
            values="单号", 
            index="流水线号", 
            columns="供包台号", 
            aggfunc="count",
            margins=True,
            margins_name="总计"
        ).fillna(0)

    pivot_merged = create_pivot_table(df_merged)
    pivot_abnormal = create_pivot_table(df_abnormal)

    if "分拣时间" in df_merged.columns:
        df_merged["分拣时间"] = pd.to_datetime(df_merged["分拣时间"], errors="coerce").dt.strftime("%Y-%m-%d %H")
        pivot_time = df_merged.pivot_table(
            values="单号",
            index="分拣时间",
            aggfunc="count",
            margins=True,
            margins_name="总计"
        ).fillna(0)
    else:
        pivot_time = pd.DataFrame()

    wb = load_workbook(new_excel_path)
    ws = wb.create_sheet("透视数据") if "透视数据" not in wb.sheetnames else wb["透视数据"]

    for df, title in zip([pivot_merged, pivot_abnormal, pivot_time], ["MergedData透视", "Abnormal透视", "按小时统计"]):
        if not df.empty:
            ws.append([title])
            for r in df.reset_index().itertuples(index=False):
                ws.append(list(r))

    wb.save(new_excel_path)
    print(f"✅ 透视完成: {new_excel_path}")

# ======== 执行主流程 ========
start_time = time.time()

file_path = f"单号明细{date}.xls"
xlsx_path = convert_to_xlsx(file_path)
if xlsx_path:
    merged_path = merge_and_filter_abnormal(xlsx_path)
    if merged_path:
        pivot_excel_data(merged_path)

end_time = time.time()
print(f"程序运行总时长: {end_time - start_time:.2f} 秒")
