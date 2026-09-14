import os
import random
from datetime import datetime, timedelta
import pandas as pd
import re

# ======== 配置区域 ========
excel_path_v1 = r"E:\考勤制作\人员信息表(1)(1).xlsx"          # 人员编号对照表
excel_path_v2 = r"E:\考勤制作\三江劳务人员考勤-26年8月.xlsx" # 考勤表
output_txt_path = r"E:\考勤制作\26年8月.TXT"
fixed_code = "3001"

# 考勤表是6月，所以设置为6月
start_date = datetime(2026, 8, 1)
end_date = datetime(2026, 8, 31)

# 【打卡时间段配置】
time_slots = {
    "morning_in": (datetime(2026, 1, 1, 7, 30), datetime(2026, 1, 1, 7, 45)),
    "morning_out": (datetime(2026, 1, 1, 11, 45), datetime(2026, 1, 1, 12, 0)),
    "afternoon_in": (datetime(2026, 1, 1, 13, 0), datetime(2026, 1, 1, 13, 15)),
    "afternoon_out": (datetime(2026, 1, 1, 17, 45), datetime(2026, 1, 1, 18, 0))
}
# ===========================

print("=" * 60)
print("开始处理考勤数据...")
print("=" * 60)

# 1. 读取第一个文件（人员基本信息：编号与姓名）
print("\n[1] 读取人员信息表...")
df_person = pd.read_excel(excel_path_v1, usecols=[0, 1], dtype=str)
df_person.columns = ["person_id", "name"]
df_person = df_person.dropna(subset=["person_id", "name"])
df_person["person_id"] = df_person["person_id"].astype(str).str.strip().str.zfill(5)
df_person["name"] = df_person["name"].astype(str).str.replace(r"\s+", "", regex=True)
name_to_id = dict(zip(df_person["name"], df_person["person_id"]))
print(f"  ✅ 读取到 {len(name_to_id)} 名人员")

# 2. 读取考勤表 - 不转换日期，保持原始格式
print("\n[2] 读取考勤表...")

# 读取整个Excel文件，不指定header，保持原始格式
df_raw = pd.read_excel(excel_path_v2, header=None, dtype=str)

# 打印前几行看看数据结构
print("  调试信息 - 前3行数据预览:")
for i in range(min(3, len(df_raw))):
    row_values = []
    for j in range(min(10, len(df_raw.columns))):
        val = str(df_raw.iloc[i, j]) if pd.notna(df_raw.iloc[i, j]) else ""
        row_values.append(val[:20] if len(val) > 20 else val)
    print(f"    行{i}: {row_values}")

# 根据您的文件结构：
# 第0行（第1行）：序号、姓名、工种、日期...
# 第1行（第2行）：空、空、空、星期...
# 所以表头在第0行

# 直接使用第0行作为表头
header_row = df_raw.iloc[0]
name_col_idx = 1  # 姓名在第2列（索引1）

# 获取日期列 - 从第3列开始（索引3，因为D列是第4列）
date_col_indices = []
date_col_dates = []

print("\n  正在解析日期列...")
for col_idx in range(3, len(header_row)):  # 从D列开始
    val = header_row[col_idx]
    
    # 跳过空值
    if pd.isna(val) or str(val).strip() == "":
        continue
    
    val_str = str(val).strip()
    
    # 尝试解析日期 - 处理多种格式
    parsed_date = None
    
    # 方法1: 直接使用 pandas 解析
    try:
        parsed_date = pd.to_datetime(val, errors='coerce')
        if pd.isna(parsed_date):
            parsed_date = None
    except:
        pass
    
    # 方法2: 如果解析失败，尝试手动提取
    if parsed_date is None:
        try:
            # 尝试提取 "2026-06-01" 格式
            match = re.search(r'(\d{4})-(\d{2})-(\d{2})', val_str)
            if match:
                year, month, day = int(match.group(1)), int(match.group(2)), int(match.group(3))
                parsed_date = datetime(year, month, day)
        except:
            pass
    
    # 方法3: 尝试其他常见格式
    if parsed_date is None:
        try:
            # 尝试 "2026/06/01" 格式
            match = re.search(r'(\d{4})/(\d{2})/(\d{2})', val_str)
            if match:
                year, month, day = int(match.group(1)), int(match.group(2)), int(match.group(3))
                parsed_date = datetime(year, month, day)
        except:
            pass
    
    if parsed_date is not None:
        # 检查是否在6月范围内
        if start_date <= parsed_date <= end_date:
            date_col_indices.append(col_idx)
            date_col_dates.append(parsed_date)
            print(f"    ✅ 列{col_idx}: {parsed_date.strftime('%Y-%m-%d')}")

print(f"\n  ✅ 找到 {len(date_col_indices)} 个日期列")

if not date_col_indices:
    # 如果还是没找到，尝试打印所有列看看
    print("\n  调试信息 - 表头所有列内容:")
    for col_idx in range(len(header_row)):
        val = str(header_row[col_idx]) if pd.notna(header_row[col_idx]) else ""
        if val and val != "nan" and val != "None":
            print(f"    列{col_idx}: {val[:30]}")
    raise ValueError("❌ 未找到日期列！")

# 3. 提取人员考勤数据
print("\n[3] 提取人员考勤数据...")
person_attendance = []

# 数据从第2行开始（索引2），跳过表头和星期行
data_start_row = 2

for row_idx in range(data_start_row, len(df_raw)):
    row = df_raw.iloc[row_idx]
    
    # 获取姓名（第2列，索引1）
    name_val = row.iloc[1] if len(row) > 1 else ""
    name = str(name_val).strip() if pd.notna(name_val) else ""
    
    # 跳过空行或非数据行
    if not name or name == "nan" or name == "None":
        continue
    
    # 跳过包含"备注"、"班组长"等文字的行
    if any(keyword in name for keyword in ["备注", "班组长", "项目", "共计", "签字"]):
        continue
    
    # 收集该人员的考勤日期
    attendance_dates = []
    for i, col_idx in enumerate(date_col_indices):
        if col_idx < len(row):
            val = row.iloc[col_idx]
            val_str = str(val).strip() if pd.notna(val) else ""
            
            # 检查是否为 "1"
            if val_str == "1" or val_str == "1.0":
                if i < len(date_col_dates):
                    attendance_dates.append(date_col_dates[i])
            # 尝试转为数值判断
            elif val_str and val_str != "nan" and val_str != "None":
                try:
                    if float(val_str) == 1.0:
                        if i < len(date_col_dates):
                            attendance_dates.append(date_col_dates[i])
                except:
                    pass
    
    if attendance_dates:
        person_attendance.append({
            "name": name,
            "attendance_dates": attendance_dates
        })

print(f"  ✅ 读取到 {len(person_attendance)} 名有考勤记录的人员")

# 4. 校验人员匹配
print("\n[4] 校验人员匹配...")
missing_names = []
valid_person_configs = []

for p in person_attendance:
    if p["name"] in name_to_id:
        valid_person_configs.append((name_to_id[p["name"]], p["name"], p["attendance_dates"]))
    else:
        missing_names.append(p["name"])

if missing_names:
    print(f"  ⚠️ 警告：以下 {len(missing_names)} 人在编号表中未找到：")
    for name in missing_names[:5]:
        print(f"     - {name}")
    if len(missing_names) > 5:
        print(f"     ... 还有 {len(missing_names) - 5} 人")
else:
    print("  ✅ 所有人员均匹配成功！")

print(f"  ✅ 有效人员共 {len(valid_person_configs)} 人")

# 5. 显示每个人的出勤天数
print("\n[5] 出勤统计:")
if valid_person_configs:
    total_days_all = 0
    for person_id, name, attendance_dates in valid_person_configs:
        unique_dates = list(set([dt.date() for dt in attendance_dates]))
        total_days_all += len(unique_dates)
    
    print(f"  📊 总出勤天数: {total_days_all} 天")
    print(f"  📊 平均每人: {total_days_all / len(valid_person_configs):.1f} 天")
    
    # 显示前10个人的明细
    print("\n  前10人明细:")
    for i, (person_id, name, attendance_dates) in enumerate(valid_person_configs[:10]):
        unique_dates = sorted(list(set([dt.date() for dt in attendance_dates])))
        print(f"    {i+1:2}. {name:8} 出勤 {len(unique_dates):2} 天")
    if len(valid_person_configs) > 10:
        print(f"    ... 共 {len(valid_person_configs)} 人")
else:
    print("  ⚠️ 没有有效人员！")
    print("  请检查人员信息表是否包含所有考勤人员")

# 6. 生成打卡记录
print("\n[6] 生成打卡记录...")

def generate_time(time_range):
    """在指定时间范围内随机生成时间"""
    start, end = time_range
    start_seconds = start.hour * 3600 + start.minute * 60
    end_seconds = end.hour * 3600 + end.minute * 60
    rand_seconds = random.randint(start_seconds, end_seconds)
    return f"{rand_seconds // 3600:02d}:{(rand_seconds % 3600) // 60:02d}"

records = []

for person_id, name, attendance_dates in valid_person_configs:
    # 去重并排序
    unique_dates = sorted(list(set([dt.date() for dt in attendance_dates])))
    
    used_times = set()
    for date_obj in unique_dates:
        date_str = date_obj.strftime('%Y-%m-%d')
        
        # 生成4次打卡时间
        for slot_name, time_range in time_slots.items():
            # 防止时间重复
            attempts = 0
            while attempts < 100:
                time_str = generate_time(time_range)
                full_time = f"{date_str} {time_str}"
                if full_time not in used_times:
                    used_times.add(full_time)
                    records.append(f"{person_id}{full_time}{fixed_code}")
                    break
                attempts += 1

print(f"  ✅ 共生成 {len(records)} 条打卡记录")

# 7. 写入文件
print(f"\n[7] 写入文件: {output_txt_path}")
with open(output_txt_path, "w", encoding="utf-8") as f:
    for record in records:
        f.write(record + "\n")

print(f"  ✅ 写入完成！")

# 8. 统计信息
print("\n" + "=" * 60)
print("📊 生成统计")
print("=" * 60)
print(f"  人员数量: {len(valid_person_configs)} 人")
if valid_person_configs:
    print(f"  总出勤天数: {total_days_all} 天")
print(f"  总打卡记录: {len(records)} 条 (每人每天4次打卡)")
print(f"  输出文件: {output_txt_path}")

if valid_person_configs:
    print("\n  详细统计:")
    print("  " + "-" * 50)
    print(f"  {'姓名':<10} {'出勤天数':<10} {'打卡记录':<10}")
    print("  " + "-" * 50)
    for person_id, name, attendance_dates in valid_person_configs:
        unique_dates = sorted(list(set([dt.date() for dt in attendance_dates])))
        record_count = len(unique_dates) * 4
        print(f"  {name:<10} {len(unique_dates):<10} {record_count:<10}")
    print("  " + "-" * 50)
    print(f"  {'合计':<10} {total_days_all:<10} {len(records):<10}")
print("=" * 60)
print("🎉 处理完成！")