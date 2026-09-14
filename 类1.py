import pandas as pd
import re

# 1. 设置：您的 Excel 文件名
file_name = 'E:\新建文件夹 (2)\新建 XLSX 工作表.xlsx' 
output_name = '片区工程量汇总总表.xlsx'

all_data = []

def get_main_area(sheet_name):
    """从工作表名称提取片区"""
    match = re.search(r'(.+?片区)', sheet_name)
    if match:
        return match.group(1)
    return "其他片区"

def to_float(val):
    """数值清洗"""
    if pd.isna(val): return 0.0
    val_str = str(val).strip().replace(',', '')
    if val_str in ['/', '', 'nan', '-']: return 0.0
    try: return float(val_str)
    except: return 0.0

print(f"开始汇总工程量（包含抽水台班）...")

try:
    xlsx = pd.ExcelFile(file_name)
    for sheet in xlsx.sheet_names:
        area = get_main_area(sheet)
        df_raw = pd.read_excel(file_name, sheet_name=sheet, header=None)
        
        # 寻找标题行
        header_idx = -1
        for i, row in df_raw.iterrows():
            if '修复施工类别' in [str(x).strip() for x in row.values]:
                header_idx = i
                break
        
        if header_idx == -1: continue
            
        df = df_raw.iloc[header_idx:].copy()
        df.columns = [str(c).strip() for c in df.iloc[0]]
        df = df.iloc[1:]
        
        type_col = '修复施工类别'
        len_col = '长度/米'
        num_col = '数量'
        spec_col = '管径'

        for _, row in df.iterrows():
            cat = str(row.get(type_col, '')).strip()
            if not cat or cat == 'nan': continue
            
            spec = str(row.get(spec_col, '未知')).strip()
            length = to_float(row.get(len_col, 0))
            count = to_float(row.get(num_col, 0))

            # --- 完整的分类逻辑 ---
            item = None
            val = 0
            
            if "紫外光" in cat:
                item, val = "紫外光固化(m)", length
            elif "局部树脂" in cat:
                item, val = "局部树脂固化(环)", count
            elif "疏通管段" in cat:
                item, val = "疏通管段(m)", length
            elif "疏通井室" in cat:
                item, val = "疏通井室(个)", count
            elif "气囊" in cat or "封堵" in cat:
                item, val = "气囊封堵(处)", count
            elif "抽水" in cat: # 新增抽水台班识别
                item, val = "抽水台班(台班/个)", count
            
            if item:
                all_data.append({'片区': area, '管径': spec, '项目': item, '数值': val})
        print(f"已处理: {sheet}")

    if all_data:
        full_df = pd.DataFrame(all_data)
        summary = full_df.groupby(['片区', '管径', '项目'])['数值'].sum().reset_index()
        final_table = summary.pivot_table(index=['片区', '管径'], columns='项目', values='数值', aggfunc='sum').fillna(0).reset_index()

        # 规范列顺序
        desired_order = ['片区', '管径', '紫外光固化(m)', '局部树脂固化(环)', '疏通管段(m)', '疏通井室(个)', '气囊封堵(处)', '抽水台班(台班/个)']
        cols = [c for c in desired_order if c in final_table.columns]
        final_table = final_table[cols]
        
        final_table.to_excel(output_name, index=False)
        print(f"\n✅ 汇总完成！已包含抽水台班。生成文件: {output_name}")
    else:
        print("\n❌ 未能提取到数据。")

except Exception as e:
    print(f"\n❌ 程序出错: {e}")