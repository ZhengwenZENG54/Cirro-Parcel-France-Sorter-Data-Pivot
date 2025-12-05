import os
import time
import pandas as pd

def merge_excel_sheets(file_path: str, output_name: str = "mergedV1.xlsx") -> str:
    start_time = time.time()  # 记录开始时间

    try:
        # 获取文件所在目录
        dir_path = os.path.dirname(file_path)
        output_path = os.path.join(dir_path, output_name)

        # 读取所有表单
        sheets = pd.read_excel(file_path, sheet_name=None)

        # 提取所有表单的数据
        merged_data = []
        header_ref = None  # 参考表头

        for sheet_name, df in sheets.items():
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

        # 合并所有表单数据
        final_df = pd.concat(merged_data, ignore_index=True)

        # 保存新 Excel 文件
        final_df.to_excel(output_path, index=False, sheet_name="MergedData")

        end_time = time.time()  # 记录结束时间
        elapsed_time = end_time - start_time  # 计算运行时间

        print(f"合并成功，新文件保存在: {output_path}")
        print(f"程序运行时间: {elapsed_time:.2f} 秒")
        return output_path

    except Exception as e:
        print(f"错误: {e}")
        return ""

file_path = "单号明细031902.xls"
merge_excel_sheets(file_path)
