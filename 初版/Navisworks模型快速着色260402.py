# Navisworks导出的焊点坐标和元件编号csv文件
# 待着色的焊口表，管段编号与焊点类型匹配，材料唯一码与模型匹配

import numpy as np
import pandas as pd

def read_csv_with_fallback(path):
    """优先按UTF-8读取，失败时兼容常见中文Windows编码。"""
    for encoding in ('utf-8-sig', 'gb18030'):
        try:
            return pd.read_csv(path, encoding=encoding)
        except UnicodeDecodeError:
            continue
    return pd.read_csv(path)

def process_coordinates(coord):
    # 处理NaN或空字符串等无效输入
    if pd.isna(coord) or not isinstance(coord, str) or not coord.strip():
        return np.nan
    try:
        # 分割字符串为x,y,z
        parts = coord.split(',')
        # 将x,y,z转换为浮点数，四舍五入，然后转换回字符串
        rounded_parts = [str(round(float(part))) for part in parts]
        # 重新组合为一个字符串
        return ','.join(rounded_parts)
    except (ValueError, TypeError):
        # 如果转换失败（例如，由于空字符串或'nan'），则返回NaN
        return np.nan

# 读取Excel文件为DataFrame
excel_file = '焊口表-运行后.xlsx'
df = pd.read_excel(excel_file)

# 提取焊口表中的焊点位置和焊点类型，建立“取整坐标 -> 焊点类型”映射
filtered_df = df[['焊点位置', '焊点类型']].dropna(subset=['焊点位置', '焊点类型']).copy()
filtered_df['坐标取整'] = filtered_df['焊点位置'].apply(process_coordinates)
filtered_df = filtered_df.dropna(subset=['坐标取整'])
coordinate_type_map = filtered_df.drop_duplicates(subset=['坐标取整']).set_index('坐标取整')['焊点类型'].to_dict()

# 读取CSV文件
csv_file = '焊点坐标模板修正.csv'

df_csv_1 = read_csv_with_fallback(csv_file)

# 修改列名
df_csv_1.columns = ['焊点坐标', '坐标取整']

# 添加新列'焊点类型'，并初始化为空
df_csv_1['焊点类型'] = np.nan

# 应用函数到每个坐标，赋值给新列'坐标取整'
df_csv_1['坐标取整'] = df_csv_1['焊点坐标'].apply(process_coordinates)

# 对 df_csv_1['坐标取整'] 进行匹配，匹配到则继承焊口表中的焊点类型，否则标记为“未匹配”
df_csv_1['焊点类型'] = df_csv_1['坐标取整'].apply(lambda x: coordinate_type_map.get(x, '未匹配'))

# 保存为Excel文件
excel_file = '焊点坐标.xlsx'
df_csv_1.to_excel(excel_file, index=False)

# 读取 CSV 文件
csv_file_2 = '元件编号模板.csv'

df_csv_2 = read_csv_with_fallback(csv_file_2)
        
df_csv_2.drop(df_csv_2.columns[0], axis=1, inplace=True)

# 修改列名
df_csv_2.columns = ['元件编号']

# 添加新列'匹配'，并初始化为空
df_csv_2['元件类型'] = np.nan

# 定义去除空格函数
def remove_spaces(x):
    if pd.isna(x):
        return x
    return str(x).replace(" ", "")

# 处理数据：去除元件编号和材料唯一码中的空格
df_csv_2['元件编号_无空格'] = df_csv_2['元件编号'].apply(remove_spaces)
df['材料唯一码1_无空格'] = df['材料唯一码1'].apply(remove_spaces)
df['材料唯一码2_无空格'] = df['材料唯一码2'].apply(remove_spaces)

def unique_non_empty(series_list):
    combined = pd.concat(series_list, ignore_index=True)
    return {
        code for code in combined
        if pd.notna(code) and str(code).strip()
    }

# 第1步：定义一个函数来检查管段编号是否为奇数或偶数英文字母
def is_odd_alpha(alpha):
    # Excel列编号的奇偶性与其ASCII值的奇偶性相同
    # A=1, B=2, ..., Z=26, AA=27, ...
    # 这里仅处理到AZ，对于更复杂的情况可能需要额外的逻辑
    sum_alpha = sum([ord(c) - ord('A') + 1 for c in alpha])
    return sum_alpha % 2 != 0

# 第2步：筛选奇数和偶数管段编号的行
odd_rows = df.dropna(subset=['管段编号'])
odd_rows = odd_rows[odd_rows['管段编号'].apply(is_odd_alpha)]
even_rows = df.dropna(subset=['管段编号'])
even_rows = even_rows[~even_rows['管段编号'].apply(is_odd_alpha)]

# 第3步：合并和去重材料唯一码（无空格版本）
odd_material_codes = unique_non_empty([odd_rows['材料唯一码1_无空格'], odd_rows['材料唯一码2_无空格']])
even_material_codes = unique_non_empty([even_rows['材料唯一码1_无空格'], even_rows['材料唯一码2_无空格']])
prefab_material_codes = odd_material_codes | even_material_codes
all_material_codes = unique_non_empty([df['材料唯一码1_无空格'], df['材料唯一码2_无空格']])
install_material_codes = all_material_codes - prefab_material_codes

# 第4步：匹配元件编号（忽略空格）
def match_material_code(element_code_no_space):
    if pd.isna(element_code_no_space) or not str(element_code_no_space).strip():
        return '未匹配'
    if element_code_no_space in odd_material_codes:
        return '奇'
    elif element_code_no_space in even_material_codes:
        return '偶'
    elif element_code_no_space in install_material_codes:
        return '安装'
    else:
        return '未匹配'

df_csv_2['元件类型'] = df_csv_2['元件编号_无空格'].apply(match_material_code)

# 删除临时列，避免在最终输出中出现
df_csv_2.drop('元件编号_无空格', axis=1, inplace=True)

# 保存为Excel文件
excel_file = '元件编号.xlsx'
df_csv_2.to_excel(excel_file, index=False)

print('已生成用于DataTools着色的和元件编号表格')
