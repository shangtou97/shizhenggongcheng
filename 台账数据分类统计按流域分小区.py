import pandas as pd
import math
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment

# ====== 用户可修改路径 ======
input_file = r"E:\管道数据分类\小区管道台账(1).xlsx"
basin_file = r"E:\管道数据分类\上饶物探报告名单(1).xlsx"
output_file = r"E:\管道数据分类\小区统计5.19_按流域细分.xlsx"
# ===========================

# === 1. 读取原始数据 ===
df = pd.read_excel(input_file, dtype=str)

# === 2. 读取流域表（C列名称, D列所属流域） ===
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


# === 5. 定义淤泥量计算函数 ===
def calc_silt_volume(diameter_str, length):
    """根据管径字符串和长度计算淤泥量"""
    if pd.isna(diameter_str) or length <= 0:
        return 0.0

    s = str(diameter_str).lower().replace('×', '*').replace('x', '*').replace(' ', '')
    if '*' in s:
        # 矩形或方形管道
        try:
            a, b = map(float, s.split('*'))
        except:
            return 0.0
        # 去掉“小于100就20%”逻辑，只用平均值判断
        ratio = 0.3 if (a + b) / 2 >= 300 else 0.3
        volume = ratio * (a / 1000) * (b / 1000) * length
        return round(volume, 6)
    else:
        # 圆形管道
        try:
            d = float(s)
        except:
            return 0.0
        ratio = 0.3 if d >= 300 else 0.3
        volume = ratio * 3.14 * (d / 2000) ** 2 * length
        return round(volume, 6)


# === 6. 计算淤泥量 ===
df['淤泥量'] = df.apply(lambda x: calc_silt_volume(x['管径'], x['管段长度']), axis=1)

# === 7. 校验：合并前后总长度对比 ===
total_before = df['管段长度'].sum()

# === 8. 创建 ExcelWriter ===
with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
    # 总表统计（全局汇总）
    total_result = (
        df.groupby(['管段类型', '管径'], sort=False)
        .agg({'管段长度': 'sum', '淤泥量': 'sum'})
        .reset_index()
    )
    total_result.columns = ['管段类型', '管径', '总长度', '淤泥量']
    total_result.to_excel(writer, sheet_name='总汇总', index=False)

    # 分流域统计 + 小区细分（同一sheet中）
    for basin, basin_group in df.groupby('所属流域', dropna=False):
        basin_name = basin if pd.notna(basin) else '未知流域'
        sheet_name = str(basin_name)[:31]
        startrow = 0

        # ① 流域汇总
        basin_summary = (
            basin_group.groupby(['管段类型', '管径'], sort=False)
            .agg({'管段长度': 'sum', '淤泥量': 'sum'})
            .reset_index()
        )
        basin_summary.columns = ['管段类型', '管径', '总长度', '淤泥量']
        basin_summary.to_excel(writer, sheet_name=sheet_name, startrow=startrow + 1, index=False)
        ws = writer.sheets[sheet_name]
        ws.cell(row=1, column=1, value=f"流域汇总：{basin_name}")
        startrow += len(basin_summary) + 3

        # ② 每个小区明细
        for community, comm_group in basin_group.groupby('名称', dropna=False):
            community_name = community if pd.notna(community) else '未知小区'
            result = (
                comm_group.groupby(['管段类型', '管径'], sort=False)
                .agg({'管段长度': 'sum', '淤泥量': 'sum'})
                .reset_index()
            )
            result.columns = ['管段类型', '管径', '总长度', '淤泥量']
            ws.cell(row=startrow, column=1, value=f"小区：{community_name}")
            result.to_excel(writer, sheet_name=sheet_name, startrow=startrow, startcol=0, index=False, header=True)
            startrow += len(result) + 3

    # 输出未匹配流域记录
    no_match = df[df['所属流域'].isna()]
    if not no_match.empty:
        no_match.to_excel(writer, sheet_name='未匹配流域明细', index=False)

# === 9. 美化表格 ===
wb = load_workbook(output_file)
for ws in wb.worksheets:
    # 自动列宽
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
            except:
                pass
        ws.column_dimensions[col_letter].width = max_len + 2

    # 居中表头
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        for cell in row:
            cell.alignment = Alignment(vertical='center')
            if cell.row == 1:
                cell.font = Font(bold=True)

wb.save(output_file)

# === 10. 输出核对信息 ===
total_after = df['管段长度'].sum()
print("=== 核对信息 ===")
print(f"原始总长度: {total_before}")
print(f"统计后总长度: {total_after}")
print(f"差值: {total_before - total_after}")
print(f"结果已保存：{output_file}")
