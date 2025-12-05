import os
import time
import shutil
import pandas as pd
import datetime
import re
from openpyxl import load_workbook
from tqdm import tqdm

# 设置原始文件日期标识
date = '0403'

def get_final_filename(original_file: str, directory: str) -> str:
    """
    生成最终文件名：原始文件名称 + "_" + 时间后缀 + ".xlsx"
    例如：单号明细0403_0407-15h30.xlsx
    """
    filename = os.path.splitext(os.path.basename(original_file))[0]
    timestamp = datetime.datetime.now().strftime("%m%d-%Hh%M")
    return os.path.join(directory, f"{filename}_{timestamp}.xlsx")

def clean_illegal_characters(df):
    """ 清理非法字符，并打印出含有非法字符的‘单号’值 """
    illegal_chars = re.compile(r'[\x00-\x1F\x7F]')
    for index, row in df.iterrows():
        for col in df.columns:
            if isinstance(row[col], str) and illegal_chars.search(row[col]):
                order_number = row['单号'] if '单号' in df.columns else '未知单号'
                tqdm.write(f"在'{col}'遇到非法字符的值: {order_number}，准备移除")
                df.at[index, col] = illegal_chars.sub('', row[col])
    return df

def convert_to_xlsx(file_path: str) -> str:
    """
    将 .xls 文件转换为 .xlsx 格式，清洗非法字符后保存为最终文件。
    """
    dir_path = os.path.dirname(file_path)
    output_path = get_final_filename(file_path, dir_path)
    try:
        tqdm.write("开始转换文件并清洗数据...")
        sheets = pd.read_excel(file_path, sheet_name=None, engine="xlrd")
        # 细致显示每个工作表的处理进度
        for sheet_name, sheet_data in tqdm(sheets.items(), desc="清洗各工作表", leave=False):
            sheets[sheet_name] = clean_illegal_characters(sheet_data)
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            for sheet_name, sheet_data in tqdm(sheets.items(), desc="写入各工作表", leave=False):
                sheet_data.to_excel(writer, sheet_name=sheet_name, index=False)
        tqdm.write(f"转换完成: {output_path}")
        return output_path
    except Exception as e:
        tqdm.write(f"转换失败: {e}")
        return ""

def merge_and_filter_abnormal(file_path: str) -> None:
    """
    合并各工作表数据并进行筛选：
      - 合并相同表头的表单数据
      - 筛选 '包号' 为 "Abnormal"、包含"-printerror" 的数据等
      - 针对 '分拣原因'、'单号' 进行特殊处理（多个单号、重复单号、特殊原因）
    最终将处理好的数据写入对应的工作表。
    """
    try:
        tqdm.write("开始合并与筛选数据...")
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

        # 分类数据
        tqdm.write("分类数据中...")
        abnormal_df = final_df[final_df["包号"] == "Abnormal"].copy()
        printerror_df = final_df[final_df["包号"].astype(str).str.contains("-printerror", na=False)].copy()
        normal_df = final_df[~final_df["包号"].isin(["Abnormal"])].copy()
        normal_df = normal_df[~normal_df["包号"].astype(str).str.contains("-printerror", na=False)].copy()

        # 多个单号相关处理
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

        tqdm.write("处理分拣原因数据...")
        if "分拣原因" in abnormal_df.columns:
            special_reason_df = abnormal_df[abnormal_df["分拣原因"].isin(["最大循环件", "无分拣计划"])].copy()
            abnormal_df = abnormal_df[~abnormal_df["分拣原因"].isin(["最大循环件", "无分拣计划"])].copy()
            normal_special_reason_df = normal_df[normal_df["分拣原因"].isin(["最大循环件", "无分拣计划"])].copy()
            normal_df = normal_df[~normal_df["分拣原因"].isin(["最大循环件", "无分拣计划"])].copy()
        else:
            special_reason_df = pd.DataFrame()
            normal_special_reason_df = pd.DataFrame()

        tqdm.write("处理多个单号数据...")
        if "单号" in abnormal_df.columns:
            multiple_orders_df = abnormal_df[abnormal_df['单号'].astype(str).apply(should_delete)].copy()
            abnormal_df = abnormal_df[~abnormal_df['单号'].astype(str).apply(should_delete)].copy()
            normal_multiple_orders_df = normal_df[normal_df['单号'].astype(str).apply(should_delete)].copy()
            normal_df = normal_df[~normal_df['单号'].astype(str).apply(should_delete)].copy()
        else:
            multiple_orders_df = pd.DataFrame()
            normal_multiple_orders_df = pd.DataFrame()

        tqdm.write("处理重复单号数据...")
        if "单号" in normal_df.columns and "分拣时间" in normal_df.columns:
            normal_df["分拣时间"] = pd.to_datetime(normal_df["分拣时间"], errors='coerce')
            unique_normal_df = normal_df.loc[normal_df.groupby("单号")["分拣时间"].idxmax()]
            duplicate_normal_df = normal_df[~normal_df.index.isin(unique_normal_df.index)]
            duplicate_normal_df = duplicate_normal_df.drop(columns="分拣时间", errors='ignore')
        else:
            unique_normal_df = normal_df
            duplicate_normal_df = pd.DataFrame()

        tqdm.write("写入合并数据到Excel...")
        with pd.ExcelWriter(file_path, engine="openpyxl", mode='w') as writer:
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
        tqdm.write("数据合并与筛选完成。")
    except Exception as e:
        tqdm.write(f"❌ 合并数据时错误: {e}")

def add_pivot_sheet(file_path: str) -> None:
    """
    在生成的 Excel 文件中添加 “透视数据” 工作表，
    根据 MergedData 和 Abnormal 工作表数据生成透视表，并写入该工作表。
    """
    try:
        tqdm.write("开始生成透视表...")
        wb = load_workbook(file_path)
        df_merged = pd.read_excel(file_path, sheet_name="MergedData")
        df_abnormal = pd.read_excel(file_path, sheet_name="Abnormal")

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

        if "透视数据" in wb.sheetnames:
            ws = wb["透视数据"]
        else:
            ws = wb.create_sheet("透视数据")
        
        # 清空透视数据工作表
        ws.delete_rows(1, ws.max_row)

        tqdm.write("写入透视表数据到Excel...")
        # 写入 MergedData 透视表
        ws.append(["MergedData 透视表"])
        ws.append(["流水线号"] + list(pivot_merged.columns.astype(str)))
        for row in tqdm(pivot_merged.reset_index().values.tolist(), desc="MergedData透视", leave=False):
            ws.append(row)
        ws.append([])

        # 写入 Abnormal 透视表
        ws.append(["Abnormal透视表"])
        ws.append(["流水线号"] + list(pivot_abnormal.columns.astype(str)))
        for row in tqdm(pivot_abnormal.reset_index().values.tolist(), desc="Abnormal透视", leave=False):
            ws.append(row)
        ws.append([])

        # 写入按小时统计的透视表（如果存在）
        if not pivot_time.empty:
            ws.append(["按小时统计透视表"])
            ws.append(["分拣时间", "单号计数"])
            for row in tqdm(pivot_time.reset_index().values.tolist(), desc="按小时透视", leave=False):
                ws.append(row)
        
        wb.save(file_path)
        tqdm.write("透视表生成完成。")
    except Exception as e:
        tqdm.write(f"❌ 生成透视表时错误: {e}")

if __name__ == "__main__":
    start_time = time.time()
    with tqdm(total=3, desc="整体流程进度") as pbar:
        # 1. 转换文件并清洗数据
        file_path = f"单号明细{date}.xls"
        final_file = convert_to_xlsx(file_path)
        pbar.update(1)
        
        if final_file:
            # 2. 合并与筛选数据
            merge_and_filter_abnormal(final_file)
            pbar.update(1)
            # 3. 添加透视表工作表
            add_pivot_sheet(final_file)
            pbar.update(1)
        else:
            tqdm.write("转换文件失败，终止流程。")
    
    end_time = time.time()
    tqdm.write(f"程序运行总时长: {end_time - start_time:.2f} 秒")
