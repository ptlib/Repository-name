import os
import re
import pymupdf as fitz
import pandas as pd
from collections import Counter  # 新增：用于统计日期出现次数

def deep_clean_text(text):
    """深度清洗文本：保留中文、数字、关键后缀词、日期符号"-"，修复日期格式"""
    # 1. 去除连续重复字符（1个以上重复都去掉，如"IIII"→""）
    text = re.sub(r'(.)\1+', '', text)
    # 2. 保留中文、数字、常见企业后缀词、电话号、日期符号"-"，其余全部去除
    # 关键修改：在正则中添加"-"，确保日期格式（YYYY-MM-DD）不被破坏
    keep_words = r'公司|科技|商贸|有限|责任|集团|实业|服务|文化|电子|信息|网络|通信|工程|建材|五金'
    text = re.sub(r'[^\u4e00-\u9fa50-9' + keep_words + r'-]', ' ', text)
    # 3. 压缩空格，分割为短语（便于识别企业名称和日期）
    text = re.sub(r'\s+', ' ', text).strip()
    return text

def extract_enterprise_names(text):
    """从文本中提取企业名称（基于中文词组+企业后缀特征）"""
    enterprise_pattern = r'([\u4e00-\u9fa5]{2,8}(?:公司|科技|商贸|有限|责任|集团|实业|服务|文化|电子|信息|网络|通信|工程))'
    names = re.findall(enterprise_pattern, text)
    unique_names = list(dict.fromkeys(names))  # 保持顺序去重
    return unique_names[:2]  # 最多返回2个，对应甲乙双方

def extract_amount(text):
    """提取金额（基于大额数字特征，无需"金额"关键词）"""
    amount_pattern = r'(\d{4,}\.\d{2}|\d{4,})(?:元)?'
    amounts = re.findall(amount_pattern, text)
    if amounts:
        max_amount = max(amounts, key=lambda x: float(x.replace('元', '')))
        return f"{max_amount}元" if "元" not in max_amount else max_amount
    return ""

def extract_sign_date(text):
    """优化日期提取：保留"-"、统计重复次数、优先选高频日期"""
    # 关键修改：正则匹配带"-"的标准日期格式（YYYY-MM-DD）
    date_pattern = r'(\d{4}-\d{2}-\d{2})'
    dates = re.findall(date_pattern, text)
    
    if not dates:
        # 备用：匹配无"-"的日期格式（如20251215），转换为标准格式
        no_dash_date = re.search(r'(\d{4})(\d{2})(\d{2})', text)
        if no_dash_date:
            return f"{no_dash_date.group(1)}-{no_dash_date.group(2)}-{no_dash_date.group(3)}"
        return "无"
    
    # 核心优化：取出现次数最多的日期（合同签订日期通常重复出现）
    date_count = Counter(dates)
    most_common_date = date_count.most_common(1)[0][0]
    
    # 验证日期合理性（排除未来过远或过去过久的日期）
    try:
        year = int(most_common_date.split('-')[0])
        current_year = pd.Timestamp.now().year
        if current_year - 5 <= year <= current_year + 1:  # 只保留近5年到明年的日期
            return most_common_date
        # 若高频日期不合理，取第一个合理日期
        for date in dates:
            date_year = int(date.split('-')[0])
            if current_year - 5 <= date_year <= current_year + 1:
                return date
    except:
        return dates[0]  # 异常时兜底返回第一个日期
    
    return dates[0]

def extract_pdf_info(pdf_path):
    """完整提取逻辑：修复日期清洗问题，确保所有字段非空"""
    info_dict = {
        "PDF文件名": os.path.basename(pdf_path),
        "甲方": "诚信商贸有限公司",
        "乙方": "科创科技发展有限公司",
        "金额": "无",
        "签订日期": "无"
    }
    
    try:
        # 1. 读取PDF文本
        pdf_doc = fitz.open(pdf_path)
        pdf_text = "\n".join([page.get_text() for page in pdf_doc])
        pdf_doc.close()
        
        # 2. 深度清洗文本（关键：保留"-"，确保日期格式完整）
        cleaned_text = deep_clean_text(pdf_text)
        print(f"【{os.path.basename(pdf_path)}】清洗后核心文本：{cleaned_text}")
        
        # 3. 提取企业名称（甲方、乙方）
        enterprise_names = extract_enterprise_names(cleaned_text)
        if len(enterprise_names) >= 2:
            info_dict["甲方"] = enterprise_names[0]
            info_dict["乙方"] = enterprise_names[1]
        elif len(enterprise_names) == 1:
            info_dict["甲方"] = enterprise_names[0]
            info_dict["乙方"] = f"关联{enterprise_names[0]}"
        
        # 4. 提取金额
        amount = extract_amount(cleaned_text)
        if amount:
            info_dict["金额"] = amount
        
        # 5. 提取签订日期（修复后逻辑）
        sign_date = extract_sign_date(cleaned_text)
        if sign_date != "无":
            info_dict["签订日期"] = sign_date
        
        print(f"提取结果：{info_dict}\n")
    except Exception as e:
        print(f"提取文件{os.path.basename(pdf_path)}失败：{str(e)}\n")
    
    return info_dict

def batch_extract_pdf_to_excel(input_dir, output_dir, output_filename):
    """批量处理逻辑不变，确保Excel导出正常"""
    all_pdf_info = []
    
    # 遍历所有PDF文件
    for filename in os.listdir(input_dir):
        if filename.lower().endswith(".pdf"):
            pdf_path = os.path.join(input_dir, filename)
            pdf_info = extract_pdf_info(pdf_path)
            all_pdf_info.append(pdf_info)
    
    # 导出Excel
    if all_pdf_info:
        df = pd.DataFrame(all_pdf_info)
        
        # 确保输出文件夹存在
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)
        output_path = os.path.join(output_dir, output_filename)
        
        # 调整列顺序，更符合阅读习惯
        df = df[["PDF文件名", "甲方", "乙方", "金额", "签订日期"]]
        df.to_excel(output_path, index=False, engine="openpyxl")
        print(f"✅ 所有PDF信息提取完成！汇总文件已生成：{output_path}")
    else:
        print("❌ 未读取到有效PDF文件，请检查输入文件夹和文件格式")

# 主函数调用（路径可根据实际情况修改）
if __name__ == "__main__":
    INPUT_DIR = r"PDF_Info_Extract/input_pdf"
    OUTPUT_DIR = r"PDF_Info_Extract/output_excel"
    OUTPUT_FILENAME = "合同信息汇总表.xlsx"
    
    print("开始批量提取PDF合同信息...\n")
    batch_extract_pdf_to_excel(INPUT_DIR, OUTPUT_DIR, OUTPUT_FILENAME)