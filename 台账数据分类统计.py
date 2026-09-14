import pandas as pd

# ====== 用户可修改路径及列配置 ======
input_file = r"E:\管道数据分类\小区管道台账(1).xlsx"
output_file = r"E:\管道数据分类\小区统计5.19.xlsx"

# 请输入你 Excel 表格中代表“小区”的那一列的【真实列名】
place_column_name = '名称'  
# ===================================

# 读取 Excel
df = pd.read_excel(input_file, dtype=str)  # 全部按字符串读取

# 检查列名是否存在
if place_column_name not in df.columns:
    raise KeyError(f"在Excel中找不到列名 '{place_column_name}'，请检查是否拼写错误。当前Excel的列名有：{list(df.columns)}")

# 1. 清洗“小区”数据
df['小区'] = df[place_column_name].str.strip().fillna('未知小区')
df['小区'] = df['小区'].replace({'': '未知小区'})

# 2. 清洗“管径”列（将空值填补为'未知管径'，不再丢弃数据）
df['管径'] = df['管径'].str.strip().fillna('未知管径')
df['管径'] = df['管径'].replace({'': '未知管径'})

# 3. 清洗管段类型列（L列）
df['管段类型'] = df.iloc[:, 11].str.strip().fillna('未知')
df['管段类型'] = df['管段类型'].replace({'': '未知'})

# 标准化管段类型
valid_types = ['雨水', '污水', '雨污合流']
df['管段类型'] = df['管段类型'].where(df['管段类型'].isin(valid_types), '未知')

# 4. 清洗管段材质列（J列，索引为9）
df['管段材质'] = df.iloc[:, 9].str.strip().fillna('未知材质')  
df['管段材质'] = df['管段材质'].replace({'': '未知材质'})

# 5. 清洗管段长度列
df['管段长度'] = pd.to_numeric(df['管段长度'], errors='coerce').fillna(0)


# ================= 纵向分组统计逻辑（写入Excel） =================

# 1. 按 小区 + 管段类型 + 管径 分组求总长度
result = df.groupby(['小区', '管段类型', '管径'], sort=False)['管段长度'].sum().reset_index()
result.columns = ['小区', '管段类型', '管径', '总长度']
result = result.sort_values(by=['小区', '管段类型', '管径']).reset_index(drop=True)

# 2. 按 小区 + 管段类型 + 管径 + 管段材质 分组求总长度
result_material = df.groupby(['小区', '管段类型', '管径', '管段材质'], sort=False)['管段长度'].sum().reset_index()
result_material.columns = ['小区', '管段类型', '管径', '管段材质', '总长度']
result_material = result_material.sort_values(by=['小区', '管段类型', '管径', '管段材质']).reset_index(drop=True)


# 保存结果到同一个Excel文件的不同工作表
with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
    result.to_excel(writer, sheet_name='按管径统计', index=False)
    result_material.to_excel(writer, sheet_name='按材质统计', index=False)

print(f"统计完成，已生成新文件 '{output_file}'")
print(f"  - 工作表1: 按管径统计 (已按小区竖向排列)")
print(f"  - 工作表2: 按材质统计 (已按小区竖向排列)")


# ================= 控制台直观打印各小区雨污水及总计 =================
print("\n" + "="*85)
print("【各小区雨水/污水统计快报】(不区分管径和材质)")
print("="*85)

# 直接按 小区 + 管段类型 分组求和
summary = df.groupby(['小区', '管段类型'])['管段长度'].sum().reset_index()

# 获取所有不重复的小区名称并排序
all_places = sorted(summary['小区'].unique())

for place in all_places:
    # 提取当前小区的数据
    place_data = summary[summary['小区'] == place]
    
    # 获取雨水和污水的长度（如果不存在则为 0）
    rain_len = place_data[place_data['管段类型'] == '雨水']['管段长度'].sum()
    sewage_len = place_data[place_data['管段类型'] == '污水']['管段长度'].sum()
    
    # 【新增逻辑】：计算当前小区雨水和污水的总计
    both_total = rain_len + sewage_len
    
    # 格式化打印，增加了“雨污总计”一列
    print(f"小区: {place:<15} | 雨水: {rain_len:>10.2f} 米 | 污水: {sewage_len:>10.2f} 米 | 雨污总计: {both_total:>10.2f} 米")

print("-"*85)
# 打印全表不分类型的所有管道绝对总长，用于和你的原始表核对总数
grand_total = df['管段长度'].sum()
print(f"【全表所有管道绝对总长（含雨污合流及未知）】: {grand_total:.2f} 米")
print("="*85)