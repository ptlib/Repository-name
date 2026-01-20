import os
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns

# 解决matplotlib中文显示问题（接单时根据客户电脑环境调整）
plt.rcParams["font.sans-serif"] = ["SimHei"]  # Windows：黑体；Mac：Arial Unicode MS
plt.rcParams["axes.unicode_minus"] = False  # 解决负号显示异常

def sales_data_visualization(input_excel, output_dir):
    """
    销售数据可视化：生成多维度图表
    :param input_excel: 输入销售汇总Excel文件路径
    :param output_dir: 输出图表文件夹路径
    """
    # 1. 读取并清洗销售数据
    try:
        df = pd.read_excel(input_excel, engine="openpyxl")
        print(f"成功读取销售数据，总数据条数：{len(df)}")
        
        # 数据预处理
        # 1.1 日期格式转换（转为datetime类型，便于趋势分析）
        df["日期"] = pd.to_datetime(df["日期"], errors="coerce").fillna(pd.Timestamp.now())
        # 1.2 缺失值处理（填充销量/销售额为0）
        df["销量"] = pd.to_numeric(df["销量"], errors="coerce").fillna(0)
        df["销售额"] = pd.to_numeric(df["销售额"], errors="coerce").fillna(0)
        
    except Exception as e:
        print(f"读取销售数据失败：{str(e)}")
        return
    
    # 2. 确保输出图表文件夹存在
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
    
    # 3. 多维度可视化（生成3张核心图表，满足企业报告需求）
    # 3.1 图表1：每日销售额趋势图（折线图，展示整体趋势）
    daily_sales = df.groupby("日期").agg({"销售额": "sum"}).reset_index()
    plt.figure(figsize=(12, 6))
    sns.lineplot(data=daily_sales, x="日期", y="销售额", color="#2F4F4F", linewidth=2)
    plt.title("每日销售额趋势图", fontsize=16, pad=20)
    plt.xlabel("日期", fontsize=12)
    plt.ylabel("销售额（元）", fontsize=12)
    plt.grid(alpha=0.3, linestyle="--")
    plt.tight_layout()
    chart1_path = os.path.join(output_dir, "每日销售额趋势图.png")
    plt.savefig(chart1_path, dpi=300, bbox_inches="tight")
    plt.close()
    print(f"图表1已生成：{chart1_path}")
    
    # 3.2 图表2：各区域销售额分布（柱状图，展示区域表现）
    # 修正：添加hue="区域"，设置legend=False，消除seaborn未来警告
    region_sales = df.groupby("区域").agg({"销售额": "sum"}).reset_index().sort_values("销售额", ascending=False)
    plt.figure(figsize=(10, 6))
    sns.barplot(
        data=region_sales, 
        x="区域", 
        y="销售额", 
        hue="区域",  # 新增：赋值x变量对应的值给hue
        palette="Blues_r", 
        legend=False  # 新增：关闭图例（保持原有图表效果）
    )
    plt.title("各区域销售额分布柱状图", fontsize=16, pad=20)
    plt.xlabel("区域", fontsize=12)
    plt.ylabel("销售额（元）", fontsize=12)
    # 在柱状图上标注具体数值
    for i, v in enumerate(region_sales["销售额"]):
        plt.text(i, v + max(region_sales["销售额"])*0.01, f"{int(v)}", ha="center", fontsize=10)
    plt.tight_layout()
    chart2_path = os.path.join(output_dir, "各区域销售额分布柱状图.png")
    plt.savefig(chart2_path, dpi=300, bbox_inches="tight")
    plt.close()
    print(f"图表2已生成：{chart2_path}")
    
    # 3.3 图表3：TOP5产品销量排名（水平柱状图，突出核心产品）
    # 修正：添加hue="产品名称"，设置legend=False，消除seaborn未来警告
    product_sales = df.groupby("产品名称").agg({"销量": "sum"}).reset_index().sort_values("销量", ascending=False).head(5)
    plt.figure(figsize=(10, 6))
    sns.barplot(
        data=product_sales, 
        x="销量", 
        y="产品名称", 
        hue="产品名称",  # 新增：赋值y变量对应的值给hue
        palette="Greens_r", 
        legend=False  # 新增：关闭图例（保持原有图表效果）
    )
    plt.title("TOP5产品销量排名图", fontsize=16, pad=20)
    plt.xlabel("销量（件）", fontsize=12)
    plt.ylabel("产品名称", fontsize=12)
    # 标注具体数值
    for i, v in enumerate(product_sales["销量"]):
        plt.text(v + max(product_sales["销量"])*0.01, i, f"{int(v)}", va="center", fontsize=10)
    plt.tight_layout()
    chart3_path = os.path.join(output_dir, "TOP5产品销量排名图.png")
    plt.savefig(chart3_path, dpi=300, bbox_inches="tight")
    plt.close()
    print(f"图表3已生成：{chart3_path}")
    
    print("\n所有销售数据可视化图表生成完成，可直接用于企业正式报告！")

# 主函数调用
if __name__ == "__main__":
    INPUT_EXCEL = r"Sales_Data_Visualization/input_excel/销售数据汇总.xlsx"
    OUTPUT_CHARTS = r"Sales_Data_Visualization/output_charts"
    
    sales_data_visualization(INPUT_EXCEL, OUTPUT_CHARTS)