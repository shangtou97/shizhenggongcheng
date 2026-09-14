import os
import pandas as pd
import re
from collections import Counter

# === 参数设置 ===
folder_path = r"E:\检查井所有报告\市政各个流域检查井\汇总无前缀2"
output_path = os.path.join(folder_path, "化粪池缺陷统计汇总_v_final.xlsx")
os.makedirs(os.path.dirname(output_path), exist_ok=True)

# === 固定缺陷类型 ===
TARGET_DEFECTS = [
    "111", "井壁泥垢", "井壁裂缝", "井壁渗漏",
    "抹面脱落", "管口孔洞", "流槽破损", "井底积泥、杂物",
    "水流不畅", "浮渣"
]

# === 固定材质类型 ===
WELL_BODY_MATERIALS = ["塑料", "砖砌", "钢筋混凝土"]
WELL_COVER_MATERIALS = ["铸铁", "钢筋混凝土", "树脂"]

# === 需要检查的C列内容（只统计化粪池） ===
VALID_C_COLUMN_VALUES = ["化粪池"]

# === 井类型识别逻辑 ===
def classify_well(well_id):
    if not isinstance(well_id, str): return None
    well_id = well_id.upper()
    if 'YS' in well_id: return '雨水'
    if 'WS' in well_id or 'YW' in well_id: return '污水'
    reversed_id = well_id[::-1]
    match = re.search(r'(\d+[A-Z])', reversed_id)
    if match:
        reversed_code = match.group(1)[::-1]
        if reversed_code.startswith('Y'): return '雨水'
        elif reversed_code.startswith('W'): return '污水'
    match = re.search(r'([A-Z]{1,2})(\d+)', reversed_id)
    if match:
        code = match.group(1)[::-1]
        if code.startswith('Y'): return '雨水'
        elif code.startswith('W'): return '污水'
    return None

# === 匹配缺陷 ===
def extract_defects(text):
    if not isinstance(text, str): return []
    return [defect for defect in TARGET_DEFECTS if defect in text]

# === 改进的C列内容检查函数 ===
def is_valid_c_column_content(content):
    """检查C列内容是否为化粪池，去除空格后再比较"""
    if not isinstance(content, str):
        return False
    # 去除所有空格后再比较
    cleaned_content = content.replace(" ", "").replace("　", "")  # 普通空格和全角空格
    return cleaned_content in VALID_C_COLUMN_VALUES

# === 主程序逻辑 ===
summary_data, rain_defect_summary, sewage_defect_summary = [], [], []
defective_well_count_summary = []
unclassified_wells = []
material_summary = []  # 材质统计

total_well_count = 0
identified_well_count = 0
filtered_total = 0  # 记录被过滤的非化粪池行数

for file in os.listdir(folder_path):
    if file.endswith((".xlsx", ".xls")):
        file_path = os.path.join(folder_path, file)
        try:
            print(f"⚙️  正在处理文件: {file}")
            df = pd.read_excel(file_path, dtype=str)
        except Exception as e:
            print(f"❌ 读取失败: {file}，错误：{e}")
            continue

        columns = df.columns.astype(str)
        well_col_candidates = ['井号', '检查井编号', '井编号']
        defect_col_candidates = ['缺陷描述', '内部检查状况']
        well_col = next((c for c in well_col_candidates if c in columns), columns[0])
        defect_col = next((c for c in defect_col_candidates if c in columns), columns[-1])

        # 初始化计数器
        rain_count, sewage_count, unknown_count = 0, 0, 0
        defect_counter = Counter()
        rain_defect_counter, sewage_defect_counter = Counter(), Counter()
        rain_defect_times, sewage_defect_times, unknown_defect_times = 0, 0, 0
        rain_wells_with_defects, sewage_wells_with_defects = 0, 0
        
        # 材质统计计数器
        body_counter = Counter()
        cover_counter = Counter()
        
        file_filtered_count = 0  # 当前文件过滤的行数
        
        # 逐行处理
        for idx, row in df.iterrows():
            well_id = str(row.get(well_col, "")).strip()
            if not well_id: 
                continue
            
            # === C列内容检查 - 只统计化粪池 ===
            # 检查C列（第三列，索引为2）是否为化粪池
            if df.shape[1] >= 3:  # 确保至少有C列
                c_column_content = str(row.iloc[2]) if pd.notna(row.iloc[2]) else ""
                if not is_valid_c_column_content(c_column_content):
                    # 如果C列内容不是化粪池，则跳过该行
                    file_filtered_count += 1
                    filtered_total += 1
                    continue
            else:
                # 如果没有C列，也跳过（可以根据需求调整）
                print(f"⚠️  文件 {file} 第 {idx+2} 行没有C列，跳过")
                file_filtered_count += 1
                filtered_total += 1
                continue
            
            # 统计总井数（只统计化粪池行）
            total_well_count += 1
            
            # 分类井类型
            well_type = classify_well(well_id)
            
            # 提取缺陷
            defect_str = str(row.get(defect_col, ""))
            defects_found = extract_defects(defect_str)
            
            # 统计材质
            if df.shape[1] >= 4:  # 至少有D列
                material = str(row.iloc[3]) if pd.notna(row.iloc[3]) else ""
                if material in WELL_BODY_MATERIALS:
                    body_counter[material] += 1
            if df.shape[1] >= 5:  # 至少有E列
                material = str(row.iloc[4]) if pd.notna(row.iloc[4]) else ""
                if material in WELL_COVER_MATERIALS:
                    cover_counter[material] += 1
            
            # 根据井类型统计
            if well_type == "雨水":
                rain_count += 1
                identified_well_count += 1
                if defects_found:
                    rain_wells_with_defects += 1
                    rain_defect_times += len(defects_found)
                    rain_defect_counter.update(defects_found)
                defect_counter.update(defects_found)
            elif well_type == "污水":
                sewage_count += 1
                identified_well_count += 1
                if defects_found:
                    sewage_wells_with_defects += 1
                    sewage_defect_times += len(defects_found)
                    sewage_defect_counter.update(defects_found)
                defect_counter.update(defects_found)
            else:
                unknown_count += 1
                unclassified_wells.append({"文件名": file, "未识别井号": well_id})
                if defects_found:
                    unknown_defect_times += len(defects_found)
                defect_counter.update(defects_found)
        
        print(f"  文件 {file} 中：化粪池行数 {rain_count+sewage_count+unknown_count}，过滤掉 {file_filtered_count} 行非化粪池数据")
        
        # 添加文件统计结果
        summary_data.append({
            "文件名": file, "雨水井数量": rain_count, "污水井数量": sewage_count, "未识别井数量": unknown_count, 
            "雨水井缺陷数量": rain_defect_times, "污水井缺陷数量": sewage_defect_times, "未识别井号缺陷数量": unknown_defect_times,
            **{defect: defect_counter.get(defect, 0) for defect in TARGET_DEFECTS}
        })

        defective_well_count_summary.append({
            "文件名": file, "雨水井总数": rain_count, "有缺陷的雨水井数量": rain_wells_with_defects,
            "污水井总数": sewage_count, "有缺陷的污水井数量": sewage_wells_with_defects
        })
        
        rain_defect_summary.append({"文件名": file, **{defect: rain_defect_counter.get(defect, 0) for defect in TARGET_DEFECTS}})
        sewage_defect_summary.append({"文件名": file, **{defect: sewage_defect_counter.get(defect, 0) for defect in TARGET_DEFECTS}})
        
        material_summary.append({
            "文件名": file,
            **{f"井体_{mat}": body_counter.get(mat, 0) for mat in WELL_BODY_MATERIALS},
            **{f"井盖_{mat}": cover_counter.get(mat, 0) for mat in WELL_COVER_MATERIALS}
        })

# --- DataFrame 创建与Excel写入 ---
columns = ["文件名", "雨水井数量", "污水井数量", "未识别井数量", "雨水井缺陷数量", "污水井缺陷数量", "未识别井号缺陷数量"] + TARGET_DEFECTS
df_summary = pd.DataFrame(summary_data).fillna(0)
if not df_summary.empty:
    df_summary = df_summary[columns]
else:
    df_summary = pd.DataFrame(columns=columns)

if unclassified_wells:
    df_unclassified = pd.DataFrame(unclassified_wells)[["文件名", "未识别井号"]]
else:
    df_unclassified = pd.DataFrame(columns=["文件名", "未识别井号"])

summary_info = {
    "统计信息": "化粪池统计结果",
    "化粪池总数": total_well_count, 
    "已识别井号总数（雨水+污水）": identified_well_count, 
    "未识别井号总数": total_well_count - identified_well_count,
    "过滤的非化粪池行数": filtered_total
}
df_summary_row = pd.DataFrame([summary_info])

# 在未识别井号sheet中添加汇总信息
df_unclassified = pd.concat([df_unclassified, pd.DataFrame([{}]), df_summary_row], ignore_index=True)

df_defective_wells = pd.DataFrame(defective_well_count_summary).fillna(0)

df_rain = pd.DataFrame(rain_defect_summary).fillna(0)
if not df_rain.empty:
    df_rain = df_rain[["文件名"] + TARGET_DEFECTS]
else:
    df_rain = pd.DataFrame(columns=["文件名"] + TARGET_DEFECTS)

df_sewage = pd.DataFrame(sewage_defect_summary).fillna(0)
if not df_sewage.empty:
    df_sewage = df_sewage[["文件名"] + TARGET_DEFECTS]
else:
    df_sewage = pd.DataFrame(columns=["文件名"] + TARGET_DEFECTS)

# === 材质统计 ===
df_material = pd.DataFrame(material_summary).fillna(0)
if not df_material.empty:
    df_material = df_material[["文件名"] + [f"井体_{mat}" for mat in WELL_BODY_MATERIALS] + [f"井盖_{mat}" for mat in WELL_COVER_MATERIALS]]
else:
    df_material = pd.DataFrame(columns=["文件名"] + [f"井体_{mat}" for mat in WELL_BODY_MATERIALS] + [f"井盖_{mat}" for mat in WELL_COVER_MATERIALS])

# 写入Excel
with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
    df_summary.to_excel(writer, index=False, sheet_name='缺陷类型总数统计')
    df_defective_wells.to_excel(writer, index=False, sheet_name='有缺陷的井数统计')
    df_unclassified.to_excel(writer, index=False, sheet_name='未识别井号及汇总')
    df_rain.to_excel(writer, index=False, sheet_name='雨水井缺陷详情')
    df_sewage.to_excel(writer, index=False, sheet_name='污水井缺陷详情')
    df_material.to_excel(writer, index=False, sheet_name='材质统计')

print(f"\n✅ 化粪池缺陷统计完成！")
print(f"📊 统计结果：")
print(f"   - 共处理 {len(summary_data)} 个文件")
print(f"   - 化粪池总记录数：{total_well_count} 条")
print(f"   - 过滤的非化粪池行数：{filtered_total} 条")
print(f"   - 已识别的井号（雨水+污水）：{identified_well_count} 条")
print(f"   - 未识别的井号：{total_well_count - identified_well_count} 条")
print(f"📁 结果保存于：{output_path}")
print(f"注意：只统计了C列内容为'化粪池'的行（已去除空格检查）")