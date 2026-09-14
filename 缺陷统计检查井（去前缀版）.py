import os
import pandas as pd
import re
from collections import Counter

# === 参数设置 ===
folder_path = r"E:\检查井缺陷\检查井所有报告\市政各个流域检查井\汇总无前缀2"
output_path = os.path.join(folder_path, "缺陷统计汇总_v_final.xlsx")
os.makedirs(os.path.dirname(output_path), exist_ok=True)

# === 用户选择材质筛选类型 ===
print("请选择要统计的井体材质类型：")
print("1. 统计任何井体材质的数据（不筛选）")
print("2. 统计井体材质为'砖砌'的井数据")
print("3. 统计井体材质为'钢筋混凝土'的井数据")
print("4. 统计井体材质为'塑料'的井数据")

while True:
    try:
        choice = int(input("请输入选项编号（1-4）：").strip())
        if choice in [1, 2, 3, 4]:
            break
        else:
            print("请输入有效的选项编号（1-4）")
    except ValueError:
        print("请输入数字1-4")

# 根据选择设置材质筛选条件
if choice == 1:
    material_filter = None
    filter_name = "所有材质"
    print(f"将统计{filter_name}的井数据")
elif choice == 2:
    material_filter = "砖砌"
    filter_name = "砖砌井"
    print(f"将统计{filter_name}的数据")
elif choice == 3:
    material_filter = "钢筋混凝土"
    filter_name = "钢筋混凝土井"
    print(f"将统计{filter_name}的数据")
elif choice == 4:
    material_filter = "塑料"
    filter_name = "塑料井"
    print(f"将统计{filter_name}的数据")

# === 固定缺陷类型 ===
TARGET_DEFECTS = [
    "爬梯松动、锈蚀或缺损", "井壁泥垢", "井壁裂缝", "井壁渗漏",
    "抹面脱落", "管口孔洞", "流槽破损", "井底积泥、杂物",
    "水流不畅", "浮渣"
]

# === 固定材质类型 ===
WELL_BODY_MATERIALS = ["塑料", "砖砌", "钢筋混凝土"]
WELL_COVER_MATERIALS = ["铸铁", "钢筋混凝土", "树脂"]

# === 需要检查的C列内容 ===
VALID_C_COLUMN_VALUES = ["检查井", "打不开", "车压", "暗井", "压埋", "找不到井"]

# === 严重缺陷判定 ===
SEVERE_DEFECTS = ["井壁渗漏", "抹面脱落"]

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

# === 检查是否为严重损坏的井 ===
def is_severely_damaged(defects_list):
    """检查是否同时存在'井壁渗漏'和'抹面脱落'缺陷"""
    if not defects_list:
        return False
    # 检查是否同时包含两个严重缺陷
    has_seepage = "井壁渗漏" in defects_list
    has_peeling = "抹面脱落" in defects_list
    return has_seepage and has_peeling

# === 改进的C列内容检查函数 ===
def is_valid_c_column_content(content):
    """检查C列内容是否为有效的检查井类型，去除空格后再比较"""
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
severe_damage_summary = []  # 严重损坏的井统计
rain_info_summary = []  # 雨水信息表统计
sewage_info_summary = []  # 污水信息表统计

# 用于存储每个文件的详细数据，以便后续重新统计雨污水信息表
file_detailed_data = {}  # 格式: {文件名: [(well_type, well_id, defects_found), ...]}

total_well_count = 0
identified_well_count = 0
filtered_well_count = 0  # 经过材质筛选的井数量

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
        
        # 严重损坏井统计
        severe_damage_data = []
        
        # 用于存储每个井的详细信息，以便后续重新统计
        file_wells_data = []
        
        # 逐行处理，不考虑井号重复
        for _, row in df.iterrows():
            well_id = str(row.get(well_col, "")).strip()
            if not well_id: 
                continue
            
            # === 改进的C列内容检查逻辑 ===
            # C列通常是第三列（索引为2），但为了更安全，我们检查是否有足够的列
            if df.shape[1] >= 3:  # 确保至少有C列（第三列）
                c_column_content = str(row.iloc[2]) if pd.notna(row.iloc[2]) else ""
                if not is_valid_c_column_content(c_column_content):
                    # 如果C列内容不是有效的检查井类型，则跳过该行
                    continue
            
            # === 材质筛选逻辑 ===
            # 检查井体材质（D列，索引为3）
            if material_filter is not None and df.shape[1] >= 4:
                body_material = str(row.iloc[3]) if pd.notna(row.iloc[3]) else ""
                # 如果用户选择了特定材质筛选，且当前井的材质不匹配，则跳过
                if body_material != material_filter:
                    continue
            
            # 统计总井数
            total_well_count += 1
            
            # 如果通过材质筛选，统计筛选后的井数量
            if material_filter is None or (df.shape[1] >= 4 and str(row.iloc[3]) == material_filter):
                filtered_well_count += 1
            
            # 分类井类型
            well_type = classify_well(well_id)
            
            # 提取缺陷
            defect_str = str(row.get(defect_col, ""))
            defects_found = extract_defects(defect_str)
            
            # 存储每个井的详细信息
            file_wells_data.append((well_type, well_id, defects_found))
            
            # 检查是否为严重损坏的井
            is_severe = is_severely_damaged(defects_found)
            if is_severe:
                severe_damage_data.append({
                    "井号": well_id,
                    "井类型": well_type if well_type else "未识别",
                    "缺陷描述": defect_str,
                    "所有缺陷": "，".join(defects_found) if defects_found else "无"
                })
            
            # 统计材质
            if df.shape[1] >= 4:  # 至少有D列
                material = str(row.iloc[3]) if pd.notna(row.iloc[3]) else ""
                if material in WELL_BODY_MATERIALS:
                    body_counter[material] += 1
            if df.shape[1] >= 5:  # 至少有E列
                material = str(row.iloc[4]) if pd.notna(row.iloc[4]) else ""
                if material in WELL_COVER_MATERIALS:
                    cover_counter[material] += 1
            
            # 根据井类型统计（原有逻辑保持不变）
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
        
        # 存储文件的详细数据
        file_detailed_data[file] = file_wells_data
        
        # 添加文件统计结果（原有逻辑保持不变）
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
        
        # 添加严重损坏井统计
        if severe_damage_data:
            for item in severe_damage_data:
                severe_damage_summary.append({
                    "文件名": file,
                    "井号": item["井号"],
                    "井类型": item["井类型"],
                    "缺陷描述": item["缺陷描述"],
                    "所有缺陷": item["所有缺陷"]
                })
        else:
            # 如果没有严重损坏的井，仍然添加一个空行以保持文件列表一致
            severe_damage_summary.append({
                "文件名": file,
                "井号": "",
                "井类型": "",
                "缺陷描述": "",
                "所有缺陷": ""
            })

# === 重新统计雨污水信息表（新逻辑）===
print("开始重新统计雨污水信息表...")
for file, wells_data in file_detailed_data.items():
    # 初始化计数器
    rain_count = 0
    sewage_count = 0
    rain_peeling_count = 0  # 雨水井抹面脱落数量（单独存在）
    rain_seepage_count = 0  # 雨水井井壁渗漏数量（单独存在）
    rain_severe_count = 0   # 雨水井损坏严重数量
    sewage_peeling_count = 0  # 污水井抹面脱落数量（单独存在）
    sewage_seepage_count = 0  # 污水井井壁渗漏数量（单独存在）
    sewage_severe_count = 0   # 污水井损坏严重数量
    
    # 遍历该文件的所有井
    for well_type, well_id, defects_found in wells_data:
        # 统计井类型数量
        if well_type == "雨水":
            rain_count += 1
            
            # 检查是否为严重损坏的井
            is_severe = is_severely_damaged(defects_found)
            
            if is_severe:
                # 如果是损坏严重的井，只计入损坏严重数量
                rain_severe_count += 1
            else:
                # 如果不是损坏严重的井，分别统计单独存在的缺陷
                if "抹面脱落" in defects_found:
                    rain_peeling_count += 1
                if "井壁渗漏" in defects_found:
                    rain_seepage_count += 1
                    
        elif well_type == "污水":
            sewage_count += 1
            
            # 检查是否为严重损坏的井
            is_severe = is_severely_damaged(defects_found)
            
            if is_severe:
                # 如果是损坏严重的井，只计入损坏严重数量
                sewage_severe_count += 1
            else:
                # 如果不是损坏严重的井，分别统计单独存在的缺陷
                if "抹面脱落" in defects_found:
                    sewage_peeling_count += 1
                if "井壁渗漏" in defects_found:
                    sewage_seepage_count += 1
    
    # 添加雨水信息表统计
    rain_info_summary.append({
        "文件名": file,
        "雨水井总数": rain_count,
        "存在抹面脱落的雨水井数量": rain_peeling_count,
        "存在井壁渗漏的雨水井数量": rain_seepage_count,
        "损坏严重的雨水井数量": rain_severe_count
    })
    
    # 添加污水信息表统计
    sewage_info_summary.append({
        "文件名": file,
        "污水井总数": sewage_count,
        "存在抹面脱落的污水井数量": sewage_peeling_count,
        "存在井壁渗漏的污水井数量": sewage_seepage_count,
        "损坏严重的污水井数量": sewage_severe_count
    })

# --- DataFrame 创建与Excel写入 ---
columns = ["文件名", "雨水井数量", "污水井数量", "未识别井数量", "雨水井缺陷数量", "污水井缺陷数量", "未识别井号缺陷数量"] + TARGET_DEFECTS
df_summary = pd.DataFrame(summary_data).fillna(0)
df_summary = df_summary[columns] if not df_summary.empty else pd.DataFrame(columns=columns)

if unclassified_wells:
    df_unclassified = pd.DataFrame(unclassified_wells)[["文件名", "未识别井号"]]
else:
    df_unclassified = pd.DataFrame(columns=["文件名", "未识别井号"])

# 修改汇总信息，包含材质筛选信息
summary_info = {
    "统计类型": filter_name,
    "原始井号总数": total_well_count, 
    f"{filter_name}井号总数": filtered_well_count,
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

# === 严重损坏的井统计 ===
df_severe_damage = pd.DataFrame(severe_damage_summary).fillna("")
# 移除完全空白的行（针对没有严重损坏井的文件）
df_severe_damage = df_severe_damage[~(df_severe_damage["井号"].eq("") & df_severe_damage["井类型"].eq("") & df_severe_damage["缺陷描述"].eq(""))]

# === 雨水信息表 ===
df_rain_info = pd.DataFrame(rain_info_summary).fillna(0)
df_rain_info = df_rain_info[["文件名", "雨水井总数", "存在抹面脱落的雨水井数量", "存在井壁渗漏的雨水井数量", "损坏严重的雨水井数量"]]

# === 污水信息表 ===
df_sewage_info = pd.DataFrame(sewage_info_summary).fillna(0)
df_sewage_info = df_sewage_info[["文件名", "污水井总数", "存在抹面脱落的污水井数量", "存在井壁渗漏的污水井数量", "损坏严重的污水井数量"]]

# 修改输出文件名以包含材质筛选信息
output_filename = f"缺陷统计汇总_{filter_name}.xlsx"
output_path = os.path.join(folder_path, output_filename)

with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
    df_summary.to_excel(writer, index=False, sheet_name='缺陷类型总数统计')
    df_defective_wells.to_excel(writer, index=False, sheet_name='有缺陷的井数统计')
    df_unclassified.to_excel(writer, index=False, sheet_name='未识别井号及汇总')
    df_rain.to_excel(writer, index=False, sheet_name='雨水井缺陷详情')
    df_sewage.to_excel(writer, index=False, sheet_name='污水井缺陷详情')
    df_material.to_excel(writer, index=False, sheet_name='材质统计')
    df_severe_damage.to_excel(writer, index=False, sheet_name='损坏严重的井')
    df_rain_info.to_excel(writer, index=False, sheet_name='雨水信息表')
    df_sewage_info.to_excel(writer, index=False, sheet_name='污水信息表')

print(f"✅ 缺陷统计完成，统计类型：{filter_name}")
print(f"原始井号记录：{total_well_count} 条")
print(f"{filter_name}井号记录：{filtered_well_count} 条")
print(f"结果保存于：{output_path}")
print(f"注意：只统计了C列内容为'检查井'、'打不开'、'压埋'、车压'、'找不到井'或'暗井'的行（已去除空格检查）")
print(f"严重损坏井统计：共发现 {len(df_severe_damage)} 个同时存在'井壁渗漏'和'抹面脱落'缺陷的井")
print(f"雨污水信息表统计说明：同时存在'井壁渗漏'和'抹面脱落'的井只计入'损坏严重'数量，不计入单独的'抹面脱落'或'井壁渗漏'数量")