import pandas as pd

# ====== 用户可修改路径 ======
input_file = r"E:\管道数据分类\小区.xlsx"
basin_file = r"E:\管道数据分类\上饶物探报告名单(1).xlsx"
output_file = r"E:\管道数据分类\小区统计_按流域.xlsx"
# ===========================

# === 1. 读取原始数据 ===
df = pd.read_excel(input_file, dtype=str)

# === 2. 读取流域表（C列名称, D列所属流域） ===
# 注意：pandas 的 usecols 是从 0 开始计数的
# C列→索引2，D列→索引3
basin_df = pd.read_excel(basin_file, usecols=[2, 3], names=['名称', '所属流域'], header=0, dtype=str)
basin_df = basin_df.dropna(subset=['名称'])

# 清洗名称
basin_df['名称'] = basin_df['名称'].str.strip()
df['名称'] = df['名称'].astype(str).str.strip()

# === 3. 合并流域信息 ===
df = df.merge(basin_df, on='名称', how='left')

# === 4. 清洗与标准化 ===
df['管径'] = df['管径'].str.strip().replace({'': None})
df['管段类型'] = df.iloc[:, 11].astype(str).str.strip()  # 第12列 (L列)
valid_types = ['雨水', '污水', '雨污合流']
df['管段类型'] = df['管段类型'].where(df['管段类型'].isin(valid_types), '未知')
df['管段长度'] = pd.to_numeric(df['管段长度'], errors='coerce').fillna(0)

# === 5. 校验：合并前后总长度对比 ===
total_before = df['管段长度'].sum()

# === 6. 创建 ExcelWriter 并写入多sheet ===
with pd.ExcelWriter(output_file) as writer:

    # 总表统计
    total_result = df.groupby(['管段类型', '管径'], sort=False)['管段长度'].sum().reset_index()
    total_result.columns = ['管段类型', '管径', '总长度']
    total_result.to_excel(writer, sheet_name='总汇总', index=False)

    # 分流域统计
    for basin, group in df.groupby('所属流域', dropna=False):
        basin_name = basin if pd.notna(basin) else '未知流域'
        result = group.groupby(['管段类型', '管径'], sort=False)['管段长度'].sum().reset_index()
        result.columns = ['管段类型', '管径', '总长度']
        result.to_excel(writer, sheet_name=str(basin_name)[:31], index=False)

    # 输出未匹配流域记录
    no_match = df[df['所属流域'].isna()]
    if not no_match.empty:
        no_match.to_excel(writer, sheet_name='未匹配流域明细', index=False)

# === 7. 输出总量核对 ===
total_after = df['管段长度'].sum()
print("=== 核对信息 ===")
print(f"原始总长度: {total_before}")
print(f"统计后总长度: {total_after}")
print(f"差值: {total_before - total_after}")
print(f"结果已保存：{output_file}")
