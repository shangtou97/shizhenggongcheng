import os
import pandas as pd
import re
from collections import Counter

# === 参数设置 ===
folder_path = r"E:\检查井缺陷\检查井所有报告\测试文件"
output_path = os.path.join(folder_path, "缺陷统计汇总_v_final.xlsx")
os.makedirs(os.path.dirname(output_path), exist_ok=True)

# === 固定缺陷类型 ===
TARGET_DEFECTS = [
    "爬梯松动、锈蚀或缺损", "井壁泥垢", "井壁裂缝", "井壁渗漏",
    "抹面脱落", "管口孔洞", "流槽破损", "井底积泥、杂物",
    "水流不畅", "浮渣"
]

# === 固定材质类型 ===
WELL_BODY_MATERIALS = ["塑料", "砖砌", "钢筋混凝土"]
WELL_COVER_MATERIALS = ["铸铁",  "钢筋混凝土","塑料"]

# === 井类型识别逻辑 (保持不变) ===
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

# === 匹配缺陷 (保持不变) ===
def extract_defects(text):
    if not isinstance(text, str): return []
    return [defect for defect in TARGET_DEFECTS if defect in text]

# === 主程序逻辑 ===
summary_data, rain_defect_summary, sewage_defect_summary = [], [], []
defective_well_count_summary = []
unclassified_wells = []
material_summary = []  # ★ 新增：材质统计

total_well_count = 0
identified_well_count = 0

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

        # ★★★ 核心修改：以井号为中心的临时数据结构 ★★★
        file_wells_data = {}

        # 第一遍遍历：收集每个井号的信息
        for _, row in df.iterrows():
            well_id = str(row.get(well_col, "")).strip()
            if not well_id: continue

            if well_id not in file_wells_data:
                well_type = classify_well(well_id)
                file_wells_data[well_id] = {
                    "type": well_type, 
                    "has_defect": False,
                    "defects_list": []
                }
            
            defect_str = str(row.get(defect_col, ""))
            defects_found = extract_defects(defect_str)
            if defects_found:
                file_wells_data[well_id]["has_defect"] = True
                file_wells_data[well_id]["defects_list"].extend(defects_found)

        # ★★★ 材质统计 ★★★
        body_counter = Counter()
        cover_counter = Counter()
        if df.shape[1] >= 4:  # 至少有D列
            for material in df.iloc[:, 3].dropna().astype(str):
                if material in WELL_BODY_MATERIALS:
                    body_counter[material] += 1
        if df.shape[1] >= 5:  # 至少有E列
            for material in df.iloc[:, 4].dropna().astype(str):
                if material in WELL_COVER_MATERIALS:
                    cover_counter[material] += 1

        material_summary.append({
            "文件名": file,
            **{f"井体_{mat}": body_counter.get(mat, 0) for mat in WELL_BODY_MATERIALS},
            **{f"井盖_{mat}": cover_counter.get(mat, 0) for mat in WELL_COVER_MATERIALS}
        })

        # ★★★ 第二遍处理：统计井号分类和缺陷 ★★★
        rain_count, sewage_count, unknown_count = 0, 0, 0
        defect_counter = Counter()
        rain_defect_counter, sewage_defect_counter = Counter(), Counter()
        rain_defect_times, sewage_defect_times, unknown_defect_times = 0, 0, 0
        rain_wells_with_defects, sewage_wells_with_defects = 0, 0
        
        for well_id, data in file_wells_data.items():
            well_type = data["type"]
            all_defects_for_well = data["defects_list"]
            
            defect_counter.update(all_defects_for_well)
            total_well_count += 1
            
            if well_type == "雨水":
                rain_count += 1
                identified_well_count += 1
                rain_defect_counter.update(all_defects_for_well)
                rain_defect_times += len(all_defects_for_well)
                if data["has_defect"]:
                    rain_wells_with_defects += 1
            elif well_type == "污水":
                sewage_count += 1
                identified_well_count += 1
                sewage_defect_counter.update(all_defects_for_well)
                sewage_defect_times += len(all_defects_for_well)
                if data["has_defect"]:
                    sewage_wells_with_defects += 1
            else:
                unknown_count += 1
                unclassified_wells.append({"文件名": file, "未识别井号": well_id})
                unknown_defect_times += len(all_defects_for_well)
                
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

# --- DataFrame 创建与Excel写入 (保持不变) ---
columns = ["文件名", "雨水井数量", "污水井数量", "未识别井数量", "雨水井缺陷数量", "污水井缺陷数量", "未识别井号缺陷数量"] + TARGET_DEFECTS
df_summary = pd.DataFrame(summary_data).fillna(0)
df_summary = df_summary[columns] if not df_summary.empty else pd.DataFrame(columns=columns)

if unclassified_wells:
    df_unclassified = pd.DataFrame(unclassified_wells)[["文件名", "未识别井号"]]
else:
    df_unclassified = pd.DataFrame(columns=["文件名", "未识别井号"])

summary_info = {
    "原始井号总数": total_well_count, 
    "已识别井号总数（雨水+污水）": identified_well_count, 
    "未识别井号总数": total_well_count - identified_well_count
}
df_summary_row = pd.DataFrame([summary_info])
df_unclassified = pd.concat([df_unclassified, pd.DataFrame([{}]), df_summary_row], ignore_index=True)

df_defective_wells = pd.DataFrame(defective_well_count_summary).fillna(0)

df_rain = pd.DataFrame(rain_defect_summary).fillna(0)
df_rain = df_rain[["文件名"] + TARGET_DEFECTS] if not df_rain.empty else pd.DataFrame(columns=["文件名"] + TARGET_DEFECTS)
df_sewage = pd.DataFrame(sewage_defect_summary).fillna(0)
df_sewage = df_sewage[["文件名"] + TARGET_DEFECTS] if not df_sewage.empty else pd.DataFrame(columns=["文件名"] + TARGET_DEFECTS)

# === 材质统计 ===
df_material = pd.DataFrame(material_summary).fillna(0)
df_material = df_material[["文件名"] + [f"井体_{mat}" for mat in WELL_BODY_MATERIALS] + [f"井盖_{mat}" for mat in WELL_COVER_MATERIALS]] if not df_material.empty else pd.DataFrame(columns=["文件名"] + [f"井体_{mat}" for mat in WELL_BODY_MATERIALS] + [f"井盖_{mat}" for mat in WELL_COVER_MATERIALS])

with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
    df_summary.to_excel(writer, index=False, sheet_name='缺陷类型总数统计')
    df_defective_wells.to_excel(writer, index=False, sheet_name='有缺陷的井数统计')
    df_unclassified.to_excel(writer, index=False, sheet_name='未识别井号及汇总')
    df_rain.to_excel(writer, index=False, sheet_name='雨水井缺陷详情')
    df_sewage.to_excel(writer, index=False, sheet_name='污水井缺陷详情')
    df_material.to_excel(writer, index=False, sheet_name='材质统计')

print(f"✅ 缺陷统计完成，共处理不重复井号：{total_well_count} 个，结果保存于：{output_path}")
