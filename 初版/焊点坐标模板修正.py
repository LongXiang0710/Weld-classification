import pandas as pd
import re
from pathlib import Path

# 输入和输出文件路径
script_dir = Path(__file__).resolve().parent
input_file_path = script_dir / '焊点坐标模板.csv'  # 输入CSV文件路径
output_file_path = script_dir / '焊点坐标模板修正.csv'  # 输出CSV文件路径
excel_output_path = script_dir / '模型原焊点坐标.xlsx'  # 新增Excel输出文件路径

# 以文本方式读取CSV文件内容
with open(input_file_path, 'r', encoding='utf-8') as file:
    lines = file.readlines()

# 存储原始数据，用于生成Excel文件
original_data = []
for line in lines:
    # 使用正则表达式匹配第一列数据（假设它是行首的引号包围的内容）
    match = re.match(r'"(.*?)"', line.strip())
    if match:
        # 提取引号中的内容
        original_data.append(match.group(1))
    else:
        # 如果没有引号，保存整行
        original_data.append(line.strip().strip('"'))

# 处理坐标：对于超过两位小数的保留原始小数位数，否则保留两位小数
def format_coordinates(coord_str):
    # 分割坐标字符串
    coords = coord_str.split(',')
    # 处理每个坐标值
    formatted_coords = []
    for coord in coords:
        try:
            value = float(coord.strip())
            # 判断原始值是否超过两位小数
            original_str = coord.strip()
            if '.' in original_str:
                decimal_part = original_str.split('.')[-1]
                if len(decimal_part) > 2:
                    # 超过两位小数，保留原始小数位数
                    formatted_coords.append(f"{value}")
                else:
                    # 不超过两位小数，保留两位小数
                    formatted_coords.append(f"{value:.2f}")
            else:
                # 没有小数部分，保留两位小数
                formatted_coords.append(f"{value:.2f}")
        except ValueError:
            # 如果无法转换为浮点数，保持原样
            formatted_coords.append(coord.strip())
    # 重新组合为字符串
    return ','.join(formatted_coords)

# 处理数据：提取第一列并去除引号，然后格式化坐标
extracted_data = []
for line in lines:
    # 使用正则表达式匹配第一列数据（假设它是行首的引号包围的内容）
    match = re.match(r'"(.*?)"', line.strip())
    if match:
        # 提取引号中的内容并格式化坐标
        coord_str = match.group(1)
        formatted_coord = format_coordinates(coord_str)
        extracted_data.append(formatted_coord)
    else:
        # 如果没有引号，尝试获取以逗号分隔的第一部分
        parts = line.strip().split(',')
        if parts:
            # 对整行进行格式化（假设整行都是坐标）
            formatted_coord = format_coordinates(line.strip().strip('"'))
            extracted_data.append(formatted_coord)

# 创建DataFrame
df = pd.DataFrame({'焊点坐标': extracted_data})

# 添加空的"元件编号"列
df['元件编号'] = ''

# 删除第2-4行数据（保留第1行的列名）
if len(df) > 5:  # 确保DataFrame有足够的行
    df = pd.concat([df.iloc[:0], df.iloc[5:]], ignore_index=True)

# 将数据保存为CSV文件
df.to_csv(output_file_path, index=False)

# 创建Excel文件，将原始数据写入第一列
df_excel = pd.DataFrame({'焊点坐标': original_data})
df_excel.to_excel(excel_output_path, index=False)

print(f'已将处理后的数据保存到 {output_file_path} (已删除第2-4行并修改列名)')
print(f'已将原始数据保存到 {excel_output_path}') 
