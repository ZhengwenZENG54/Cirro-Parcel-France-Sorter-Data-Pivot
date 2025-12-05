import os
import time
import pandas as pd
import datetime
import re
from openpyxl import load_workbook

# 设置原始文件日期标识
date = '0801'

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
                print(f"在'{col}'遇到非法字符的值: {order_number}，准备移除")
                df.at[index, col] = illegal_chars.sub('', row[col])
    return df

def convert_to_xlsx(file_path: str) -> str:
    """
    将 .xls 文件转换为 .xlsx 格式，清洗非法字符后保存为最终文件。
    """
    print(f"**处理单号明细{date}**")
    print("【开始转换文件并清洗数据...】")
    start = time.time()
    dir_path = os.path.dirname(file_path)
    output_path = get_final_filename(file_path, dir_path)
    try:
        sheets = pd.read_excel(file_path, sheet_name=None, engine="xlrd")
        for sheet_name, sheet_data in sheets.items():
            sheets[sheet_name] = clean_illegal_characters(sheet_data)
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            for sheet_name, sheet_data in sheets.items():
                sheet_data.to_excel(writer, sheet_name=sheet_name, index=False)
        end = time.time()
        print(f"✅转换完成得到文件: {output_path}  耗时: {end - start:.2f} 秒"+'\n')
        return output_path
    except Exception as e:
        print(f"转换失败: {e}")
        return ""

def merge_and_filter_abnormal(file_path: str) -> None:
    """
    合并各工作表数据并进行筛选：
      - 合并相同表头的表单数据
      - 筛选 '包号' 为 "Abnormal"、包含 "-printerror" 的数据等
      - 针对 '分拣原因'、'单号' 进行特殊处理（多个单号、重复单号、特殊原因）
    最终将处理好的数据写入对应的工作表。
    """
    print("【开始合并与筛选数据...】")
    start = time.time()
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
        
        # 分类数据
        print("分类数据中...")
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

        print("处理分拣原因数据...")
        if "分拣原因" in abnormal_df.columns:
            special_reason_df = abnormal_df[abnormal_df["分拣原因"].isin(["最大循环件", "无分拣计划"])].copy()
            abnormal_df = abnormal_df[~abnormal_df["分拣原因"].isin(["最大循环件", "无分拣计划"])].copy()
            normal_special_reason_df = normal_df[normal_df["分拣原因"].isin(["最大循环件", "无分拣计划"])].copy()
            normal_df = normal_df[~normal_df["分拣原因"].isin(["最大循环件", "无分拣计划"])].copy()
        else:
            special_reason_df = pd.DataFrame()
            normal_special_reason_df = pd.DataFrame()

        print("处理多个单号数据...")
        if "单号" in abnormal_df.columns:
            multiple_orders_df = abnormal_df[abnormal_df['单号'].astype(str).apply(should_delete)].copy()
            abnormal_df = abnormal_df[~abnormal_df['单号'].astype(str).apply(should_delete)].copy()
            normal_multiple_orders_df = normal_df[normal_df['单号'].astype(str).apply(should_delete)].copy()
            normal_df = normal_df[~normal_df['单号'].astype(str).apply(should_delete)].copy()
        else:
            multiple_orders_df = pd.DataFrame()
            normal_multiple_orders_df = pd.DataFrame()

        print("处理重复单号数据...")
        if "单号" in normal_df.columns and "分拣时间" in normal_df.columns:
            normal_df["分拣时间"] = pd.to_datetime(normal_df["分拣时间"], errors='coerce')
            unique_normal_df = normal_df.loc[normal_df.groupby("单号")["分拣时间"].idxmax()]
            duplicate_normal_df = normal_df[~normal_df.index.isin(unique_normal_df.index)]
            duplicate_normal_df = duplicate_normal_df.drop(columns="分拣时间", errors='ignore')
        else:
            unique_normal_df = normal_df
            duplicate_normal_df = pd.DataFrame()

        print("写入合并数据到Excel...")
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
        end = time.time()
        print(f"✅数据合并与筛选完成。  耗时: {end - start:.2f} 秒"+'\n')
    except Exception as e:
        print(f"❌ 合并数据时错误: {e}")

def add_pivot_sheet(file_path: str) -> None:
    """
    在生成的 Excel 文件中添加 “透视数据” 工作表，
    根据 MergedData 和 Abnormal 工作表数据生成透视表，并写入该工作表。
    """
    print("【开始生成透视表...】")
    start = time.time()
    try:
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
        
        # 清空透视数据工作表内容
        ws.delete_rows(1, ws.max_row)

        print("写入透视表数据到Excel...")
        # 写入 MergedData 透视表
        ws.append(["MergedData 透视表"])
        ws.append(["流水线号"] + list(pivot_merged.columns.astype(str)))
        for row in pivot_merged.reset_index().values.tolist():
            ws.append(row)
        ws.append([])

        # 写入 Abnormal 透视表
        ws.append(["Abnormal透视表"])
        ws.append(["流水线号"] + list(pivot_abnormal.columns.astype(str)))
        for row in pivot_abnormal.reset_index().values.tolist():
            ws.append(row)
        ws.append([])

        # 写入按小时统计透视表（如果存在）
        if not pivot_time.empty:
            ws.append(["按小时统计透视表"])
            ws.append(["分拣时间", "单号计数"])
            for row in pivot_time.reset_index().values.tolist():
                ws.append(row)
        
        wb.save(file_path)
        end = time.time()
        print(f"✅透视表生成完成。  耗时: {end - start:.2f} 秒"+'\n')
    except Exception as e:
        print(f"❌ 生成透视表时错误: {e}")



def analyze_excel_data(file_path: str):
    """
    读取指定 Excel 文件，执行以下两项操作：
      1. 分析 “Abnormal” 表单，打印并返回该表单的总数据行数、
         ‘分拣原因’为“空”的行数和‘分拣原因’为“无码下架”的行数。
      2. 从 “透视数据” 表单中返回单元格 K5、B5 和 J11 的值。
    
    返回:
      一个字典，包含键 'abnormal' 和 'pivot' 对应的分析结果：
        - abnormal: (总行数, ‘分拣原因’为“空”的行数, ‘分拣原因’为“无码下架”的行数)
        - pivot: (K5, B5, J11) 的值
      如果发生错误，则对应项返回 None。
    """
    start = time.time()
    result = {}

    # 分析 Abnormal 表单数据
    print("【开始分析 Abnormal 表单数据...】")
    try:
        df_abnormal = pd.read_excel(file_path, sheet_name="Abnormal")
        total_rows = df_abnormal.shape[0]
        # 判断‘分拣原因’为"空"（字符串完全等于 "空"）
        count_empty = (df_abnormal["分拣原因"].astype(str).str.strip() == "空").sum()
        count_no_code = (df_abnormal["分拣原因"].astype(str).str.strip() == "无码下架").sum()
        print(f"Abnormal 表单总数据行数: {total_rows}")
        print(f"‘分拣原因’为“空”的排数: {count_empty}")
        print(f"‘分拣原因’为“无码下架”的排数: {count_no_code}")
        print()
        result['abnormal'] = (total_rows, count_empty, count_no_code)
    except Exception as e:
        print(f"❌ 分析 Abnormal 表单时出错: {e}")
        result['abnormal'] = None

    # 读取透视数据工作表中的指定单元格
    print("【开始获取 透视数据 表单的指定单元格值...】")
    try:
        wb = load_workbook(file_path, data_only=True)
        if "透视数据" not in wb.sheetnames:
            print("错误：工作簿中不存在‘透视数据’工作表。")
            result['pivot'] = None
        else:
            ws = wb["透视数据"]
            k5 = int(ws["K5"].value) if ws["K5"].value is not None else None
            b5 = int(ws["B5"].value) if ws["B5"].value is not None else None
            k11 = int(ws["K11"].value) if ws["K11"].value is not None else None
            # print(f"透视数据工作表 K5: {k5}, B5: {b5}, K11 or J11: {k11}")
            # k11 = ws["K11"].value
            if k11 is None:
                k11 = ws["J11"].value
            k11 = int(k11) if k11 is not None else None
            print(f"透视数据工作表 K5: {k5}, B5: {b5}, K11 or J11: {k11}")
            result['pivot'] = (k5, b5, k11)
    except Exception as e:
        print(f"❌ 获取透视数据工作表单元格的值时出错: {e}")
        result['pivot'] = None

    end = time.time()
    print(f"✅日报文本数据获取完成。  耗时: {end - start:.2f} 秒"+'\n')
    return result


if __name__ == "__main__":
    total_start = time.time()
    # 1. 转换文件并清洗数据
    file_path = f"单号明细{date}.xls"
    final_file = convert_to_xlsx(file_path)
    
    if final_file:
        # 2. 合并与筛选数据
        merge_and_filter_abnormal(final_file)
        # 3. 添加透视表工作表
        add_pivot_sheet(final_file)
        # 4. 分析 Abnormal 表单数据（在所有数据处理完成后）
        result = analyze_excel_data(final_file)
        print(f"获取的数据：date：{date}, result:{result}"+'\n')
    else:
        print("转换文件失败，终止流程。")

    total_end = time.time()
    print(f"✅✅✅处理Excel完成，运行总时长: {total_end - total_start:.2f} 秒"+'\n')

    today_rejection_count = result['pivot'][2]
    total_rows = result['abnormal'][0]
    if today_rejection_count != total_rows:
        print("❌错误！今日拒识量与筛选后的Abnormal量不一致！+\n")
        print(f"今日拒识量{today_rejection_count},筛选后的Abnormal量{total_rows}")
    count_empty = result['abnormal'][1]
    count_no_code = result['abnormal'][2]
    valid_sorting_count = result['pivot'][0]

    recognition_rate = (valid_sorting_count )/(valid_sorting_count+today_rejection_count)
    recognition_rate_str = f"{recognition_rate * 100:.2f}%"
    rejection_rate = 1 - recognition_rate
    rejection_rate_str = f"{rejection_rate * 100:.2f}%"
    supply_station_index_0 = result['pivot'][1]
    startup_time = ""
    shutdown_time = ""
    print(f"有效分拣量：{valid_sorting_count}，其中0号供包台：{supply_station_index_0}，其余供包台分拣量{valid_sorting_count-supply_station_index_0}。\n\n")
    print(f'数据来源为分拣机系统，已去重。\n1.有效分拣量：{valid_sorting_count}票，识别率：{recognition_rate_str}，拒识率：{rejection_rate_str}。\n2.今日拒识量为{today_rejection_count}票，其中无读无码下架{count_no_code}票，读错条码{count_empty}票。\n3.分拣机开机时间：{startup_time}，关机时间：{shutdown_time}。\n\n下表为本月分拣机故障维修记录\n')
