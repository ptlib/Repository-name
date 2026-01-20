import os
import pandas as pd

def batch_process_excel(input_dir, output_dir, output_filename):
    """
    批量处理Excel文件：合并、去重、缺失值处理
    :param input_dir: 输入Excel文件文件夹路径
    :param output_dir: 输出汇总文件文件夹路径
    :param output_filename: 输出汇总文件名称（带.xlsx）
    """
    # 1. 初始化空列表，用于存储所有Excel数据的DataFrame
    all_excel_data = []
    
    # 2. 遍历输入文件夹中的所有Excel文件
    for filename in os.listdir(input_dir):
        # 只处理.xlsx格式文件（排除.xls和其他非Excel文件）
        if filename.endswith(".xlsx"):
            file_path = os.path.join(input_dir, filename)
            try:
                # 读取Excel文件（默认读取第一个工作表）
                df = pd.read_excel(file_path, engine="openpyxl")
                # 可选：添加"数据来源"列，便于追溯数据
                df["数据来源"] = filename
                # 将当前Excel数据加入列表
                all_excel_data.append(df)
                print(f"成功读取文件：{filename}")
            except Exception as e:
                print(f"读取文件{filename}失败：{str(e)}")
    
    # 3. 数据合并：将所有Excel数据拼接成一个大的DataFrame
    if all_excel_data:
        combined_df = pd.concat(all_excel_data, ignore_index=True)
        print(f"\n数据合并完成，总数据条数：{len(combined_df)}")
        
        # 4. 数据清洗：核心步骤（接单时可根据客户需求调整）
        # 4.1 缺失值处理：删除关键列（日期、产品名称、销售额）存在缺失的行
        key_columns = ["日期", "产品名称", "销售额"]  # 可根据客户需求修改
        combined_df = combined_df.dropna(subset=key_columns)
        # 4.2 重复值处理：删除完全重复的行（可根据需求指定列去重，如：日期+产品名称）
        combined_df = combined_df.drop_duplicates(ignore_index=True)
        # 4.3 数据格式优化：将"销售额"转为数值类型（避免后续计算出错）
        combined_df["销售额"] = pd.to_numeric(combined_df["销售额"], errors="coerce").fillna(0)
        
        print(f"数据清洗完成，清洗后数据条数：{len(combined_df)}")
        
        # 5. 生成汇总报表：保存到输出文件夹
        # 确保输出文件夹存在
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)
        output_path = os.path.join(output_dir, output_filename)
        
        # 保存汇总Excel文件（不保存索引列，便于客户查看）
        combined_df.to_excel(output_path, index=False, engine="openpyxl")
        print(f"\n汇总文件已生成：{output_path}")
    else:
        print("未读取到有效Excel文件，请检查输入文件夹和文件格式")

# 主函数调用（修改路径为你自己的文件夹路径，Windows路径注意用\\或r''）
if __name__ == "__main__":
    INPUT_DIR = r"Excel_Batch_Process/input_excel"
    OUTPUT_DIR = r"Excel_Batch_Process/output_excel"
    OUTPUT_FILENAME = "门店销售数据汇总表.xlsx"
    
    batch_process_excel(INPUT_DIR, OUTPUT_DIR, OUTPUT_FILENAME)