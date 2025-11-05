import pandas as pd
import numpy as np
from openpyxl.styles import PatternFill, Font

# 定义输入和输出文件路径
input_file = 'CRB03J11C01第三编第十一卷第一册.xlsx'
output_file = 'processed_data.xlsx'

# 读取Excel文件
df = pd.read_excel(input_file)

print(f"原始数据形状: {df.shape}")
print(f"唯一篇章id数量: {df['篇章id'].nunique()}")

# 获取所有列名，用于创建新的空行
columns = df.columns.tolist()

# 用于存储处理后的数据和需要填充的行索引
processed_df_list = []
rows_to_fill = []

# 遍历唯一的篇章id
for chapter_id in df["篇章id"].unique():
    # 获取当前篇章id的所有行
    chapter_rows = df[df["篇章id"] == chapter_id].copy()
    processed_df_list.append(chapter_rows)

    # 获取当前篇章id对应的篇章名称（假设每个ID只有一个篇章名称）
    chapter_name = df[df["篇章id"] == chapter_id]["篇章名称"].iloc[0] if "篇章名称" in df.columns else np.nan

    # 记录当前已处理的行数（用于计算新增行的索引）
    current_total_rows = sum([len(item) for item in processed_df_list])

    # 创建要插入的两行数据，其他列用反斜杠填充
    new_rows_data = [
        {
            "篇章id": chapter_id,
            "篇章名称": chapter_name,
            "事件属性": "小事件",
            "模型提取时间":"一九五六年九月七日",
            "时间（起）": "1956年9月7日",
            "时间（止）":"1956年9月7日",
            "整理后事件": chapter_name,
            "模型提取人物": chapter_name,
            **{col: '\\' for col in columns if col not in ["篇章id", "篇章名称", "事件属性","模型提取时间","时间（起）","时间（止）", "整理后事件","模型提取人物"]},
        },
        {
            "篇章id": chapter_id,
            "篇章名称": chapter_name,
            "事件属性": "文章主要事件",
            "模型提取时间":"\\",
            "时间（起）": "1956年9月7日",
            "时间（止）": "1956年9月7日",
            **{col: '\\' for col in columns if col not in ["篇章id", "篇章名称", "事件属性","模型提取时间","时间（起）","时间（止）"]},
        },
        {
            "篇章id": chapter_id,
            "篇章名称": chapter_name,
            "事件属性": "文章主要事件",
            "时间（起）": "\\",
            "时间（止）": "\\",
            "整理后事件": "永远保持艰苦奋斗的作风",
            **{col: '\\' for col in columns if col not in ["篇章id", "篇章名称", "事件属性","时间（起）","时间（止）", "整理后事件"]},
        },
    ]
    new_rows_df = pd.DataFrame(new_rows_data, columns=columns)
    processed_df_list.append(new_rows_df)
    
    # 记录需要填充的行索引（相对于最终processed_df的索引）
    # 修改: 记录三行而不是两行
    rows_to_fill.append((current_total_rows, "orange1"))
    rows_to_fill.append((current_total_rows + 1, "orange2"))
    rows_to_fill.append((current_total_rows + 2, "yellow"))

processed_df = pd.concat(processed_df_list, ignore_index=True)

print(f"处理后数据形状: {processed_df.shape}")
print(f"需要填充橙色的行数: {len(rows_to_fill)}")

# 保存处理后的数据到Excel文件，并设置橙色填充
with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
    processed_df.to_excel(writer, index=False, sheet_name='Sheet1')

    # 获取工作簿和工作表
    workbook = writer.book
    worksheet = writer.sheets['Sheet1']

    # 定义橙色填充样式#黄色为FFFF00
    orange_fill = PatternFill(start_color='FFA500', end_color='FFA500', fill_type='solid')
    yellow_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')

    # 遍历需要填充的行索引，并进行整行填充
    # 修改: 处理三行颜色而不是两行
    for row_info in rows_to_fill:
        row_idx_df, fill_type = row_info
        excel_row_idx = row_idx_df + 2  # +1 for 1-based index, +1 for header row
        for col_idx in range(1, len(columns) + 1):
            if fill_type in ["orange1", "orange2"]:  # Apply orange fill for the first two rows
                worksheet.cell(row=excel_row_idx, column=col_idx).fill = orange_fill
            else:  # Apply yellow fill for the third row
                worksheet.cell(row=excel_row_idx, column=col_idx).fill = yellow_fill
            # Set red font for "整理后事件" column only when 事件属性 is "小事件"
            if columns[col_idx-1] == "整理后事件" and processed_df.iloc[row_idx_df]["事件属性"] == "小事件":
                worksheet.cell(row=excel_row_idx, column=col_idx).font = Font(color='FF0000')

print(f"处理后的Excel文件已保存到: {output_file}")
print("处理完成！")