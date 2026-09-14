import pandas as pd
import random
from datetime import datetime, timedelta

# ======== 配置区域 ========
excel_path = r"E:\考勤制作\2026年3月份工资表(3).xlsx"          # 工资表文件路径（以这里的人员为准）
person_id_path = r"E:\考勤制作\人员名单-2024(1).xlsx"           # 人员编号文档路径（用于匹配编号）
output_txt_path = r"E:\考勤制作\2026年3月打卡记录.TXT"        # 输出 TXT 文件路径
fixed_code = "3001"                              # 固定值

# 人员编号文档的列配置（根据实际文件修改）
person_id_column = "编号"     # 人员编号所在列名
person_name_column = "姓名"   # 人员姓名所在列名

# 工资表列名配置（根据实际文件修改）
salary_name_column = "姓名"     # 姓名列名
salary_attendance_column = "月考勤（以实际考勤天数为准）"  # 考勤列名

# 打卡日期范围设置（手动设置年月和总天数）
year = 2026
month = 3
total_days_in_month = 31  # 手动设置当月总天数（2月28天，如果是3月就设为31）

# 时间段范围配置（打卡具体时间）
morning_range = (datetime(2026, 1, 1, 7, 30), datetime(2026, 1, 1, 8, 0))
evening_range = (datetime(2026, 1, 1, 17, 0), datetime(2026, 1, 1, 17, 30))
# ===========================

def get_all_dates_in_month(year, month, total_days):
    """根据手动设置的总天数生成当月所有日期"""
    all_dates = [datetime(year, month, day) for day in range(1, total_days + 1)]
    return all_dates

def select_random_dates(all_dates, target_days):
    """从所有日期中随机选择指定天数的日期"""
    total_days = len(all_dates)
    
    if target_days == total_days:
        return all_dates  # 只有等于总天数时才返回所有日期（满勤）
    elif target_days < total_days:
        return sorted(random.sample(all_dates, target_days))  # 随机选择并排序
    else:
        # 如果目标天数大于总天数，返回None表示错误
        return None

# 步骤1：读取人员编号文档（建立姓名到编号的映射）
print("📖 正在读取人员编号文档...")
print(f"   文件路径：{person_id_path}")
try:
    df_id = pd.read_excel(person_id_path, dtype=str)
    print(f"   ✅ 成功读取文件")
    print(f"   列名：{list(df_id.columns)}")
    
    # 检查列是否存在
    if person_id_column not in df_id.columns:
        print(f"   ❌ 错误：找不到列 '{person_id_column}'")
        print(f"   可用的列名：{list(df_id.columns)}")
        exit()
    if person_name_column not in df_id.columns:
        print(f"   ❌ 错误：找不到列 '{person_name_column}'")
        print(f"   可用的列名：{list(df_id.columns)}")
        exit()
    
    person_mapping = {}
    for idx, row in df_id.iterrows():
        person_id = str(row[person_id_column]).strip().zfill(5)
        person_name = str(row[person_name_column]).strip()
        person_mapping[person_name] = person_id
    
    print(f"✅ 从编号文档读取到 {len(person_mapping)} 条人员编号")
except Exception as e:
    print(f"❌ 读取人员编号文档失败：{e}")
    exit()

# 步骤2：读取工资表，获取人员姓名和月考勤天数（以工资表为准）
print("\n📖 正在读取工资表...")
print(f"   文件路径：{excel_path}")
try:
    df_salary = pd.read_excel(excel_path, sheet_name=0)
    print(f"   ✅ 成功读取文件")
    print(f"   列名：{list(df_salary.columns)}")
    
    # 检查列是否存在
    if salary_name_column not in df_salary.columns:
        print(f"   ❌ 错误：找不到列 '{salary_name_column}'")
        print(f"   可用的列名：{list(df_salary.columns)}")
        print(f"\n💡 提示：请根据上面的列名修改配置中的 'salary_name_column' 变量")
        exit()
    
    if salary_attendance_column not in df_salary.columns:
        print(f"   ❌ 错误：找不到列 '{salary_attendance_column}'")
        print(f"   可用的列名：{list(df_salary.columns)}")
        print(f"\n💡 提示：请根据上面的列名修改配置中的 'salary_attendance_column' 变量")
        exit()
    
    # 提取姓名和月考勤列
    person_names = df_salary[salary_name_column].dropna().astype(str).str.strip().tolist()
    attendance_days = df_salary[salary_attendance_column].dropna().astype(int).tolist()
    
    # 创建人员信息列表（姓名 + 考勤天数）
    person_info = []
    for name, days in zip(person_names, attendance_days):
        person_info.append({
            'name': name,
            'attendance_days': days
        })
    
    print(f"✅ 从工资表读取到 {len(person_info)} 名人员")
    
    # 显示考勤天数分布
    days_distribution = {}
    for days in attendance_days:
        days_distribution[days] = days_distribution.get(days, 0) + 1
    print(f"   考勤天数分布：{dict(sorted(days_distribution.items()))}")
    
except Exception as e:
    print(f"❌ 读取工资表失败：{e}")
    exit()

# 步骤3：根据手动设置生成当月所有日期
all_dates_in_month = get_all_dates_in_month(year, month, total_days_in_month)
print(f"\n📅 当月信息：")
print(f"   年月：{year}年{month}月")
print(f"   总天数：{total_days_in_month} 天（手动设置）")
print(f"   日期范围：{all_dates_in_month[0].strftime('%Y-%m-%d')} 至 {all_dates_in_month[-1].strftime('%Y-%m-%d')}")

# 步骤4：匹配人员编号（以工资表为准，在编号文档中查找）
person_list = []  # 存储成功匹配的人员信息
missing_names = []  # 存储未找到编号的人员
error_days_names = []  # 存储考勤天数大于当月总天数的人员

print("\n🔍 正在匹配人员编号...")
for person in person_info:
    name = person['name']
    attendance = person['attendance_days']
    
    # 检查考勤天数是否大于当月总天数
    if attendance > total_days_in_month:
        error_days_names.append({
            'name': name,
            'attendance_days': attendance,
            'total_days': total_days_in_month
        })
        continue  # 跳过此人，不加入打卡列表
    
    if name in person_mapping:
        person_id = person_mapping[name]
        person_list.append({
            'name': name,
            'id': person_id,
            'attendance_days': attendance
        })
    else:
        missing_names.append({
            'name': name,
            'attendance_days': attendance
        })

# 打印考勤天数错误的人员（大于当月总天数）
if error_days_names:
    print(f"\n❌ 错误：以下 {len(error_days_names)} 人的考勤天数大于当月总天数（{total_days_in_month}天），请检查：")
    for person in error_days_names[:20]:
        print(f"   {person['name']}：考勤 {person['attendance_days']} 天 > 当月总天数 {person['total_days']} 天")
    if len(error_days_names) > 20:
        print(f"   ... 等共 {len(error_days_names)} 人")
    print(f"\n💡 提示：考勤天数不能大于当月总天数，请检查工资表数据或修改 total_days_in_month 配置！")

# 打印未找到编号的人员
if missing_names:
    print(f"\n⚠️ 警告：以下 {len(missing_names)} 人在编号文档中未找到，将跳过（不生成打卡记录）：")
    for person in missing_names[:20]:
        print(f"   {person['name']}（应出勤{person['attendance_days']}天）")
    if len(missing_names) > 20:
        print(f"   ... 等共 {len(missing_names)} 人")

print(f"\n✅ 成功匹配 {len(person_list)} 人")
print(f"   - 跳过（未找到编号）：{len(missing_names)} 人")
print(f"   - 跳过（天数大于总天数）：{len(error_days_names)} 人")

# 如果没有成功匹配的人员，退出
if len(person_list) == 0:
    print("\n❌ 错误：没有找到任何有效的人员，程序退出！")
    exit()

# 显示每个人的实际打卡天数
print(f"\n📊 打卡天数统计（前10人示例）：")
for i, person in enumerate(person_list[:10]):
    print(f"   {i+1}. {person['name']}：应出勤 {person['attendance_days']} 天")
if len(person_list) > 10:
    print(f"   ... 等共 {len(person_list)} 人")

# 时间段范围函数
def generate_time(time_range):
    start, end = time_range
    start_seconds = start.hour * 3600 + start.minute * 60
    end_seconds = end.hour * 3600 + end.minute * 60
    rand_seconds = random.randint(start_seconds, end_seconds)
    hour = rand_seconds // 3600
    minute = (rand_seconds % 3600) // 60
    return f"{hour:02d}:{minute:02d}"

# 步骤5：生成打卡数据（每个人根据自己的考勤天数随机生成）
print("\n🔄 正在生成打卡记录...")
records = []
total_expected_records = 0
generation_errors = []

for idx, person in enumerate(person_list, 1):
    # 根据个人的考勤天数随机选择打卡日期
    person_work_dates = select_random_dates(all_dates_in_month, person['attendance_days'])
    
    # 检查返回值是否为None（理论上这里不会发生，因为已经过滤过了）
    if person_work_dates is None:
        generation_errors.append(person['name'])
        continue
    
    used_times = set()
    for date in person_work_dates:
        # 上午打卡时间
        while True:
            morning_time = generate_time(morning_range)
            full_morning_time = f"{date.strftime('%Y-%m-%d')} {morning_time}"
            if full_morning_time not in used_times:
                used_times.add(full_morning_time)
                break

        # 下午打卡时间
        while True:
            evening_time = generate_time(evening_range)
            full_evening_time = f"{date.strftime('%Y-%m-%d')} {evening_time}"
            if full_evening_time not in used_times:
                used_times.add(full_evening_time)
                break

        # 添加两条记录
        records.append(f"{person['id']}{full_morning_time}{fixed_code}")
        records.append(f"{person['id']}{full_evening_time}{fixed_code}")
    
    total_expected_records += person['attendance_days'] * 2
    
    if idx % 20 == 0:
        print(f"   已处理 {idx}/{len(person_list)} 名人员")

# 如果有生成错误
if generation_errors:
    print(f"\n⚠️ 警告：以下 {len(generation_errors)} 人生成失败：")
    for name in generation_errors:
        print(f"   {name}")

# 写入 TXT 文件
with open(output_txt_path, "w", encoding="utf-8") as f:
    for record in records:
        f.write(record + "\n")

print(f"\n{'='*60}")
print(f"✅ 打卡记录生成完成！")
print(f"   - 工资表总人数：{len(person_info)} 人")
print(f"   - 成功匹配人数：{len(person_list)} 人")
print(f"   - 跳过（未找到编号）：{len(missing_names)} 人")
print(f"   - 跳过（天数大于总天数）：{len(error_days_names)} 人")
print(f"   - 当月总天数：{total_days_in_month} 天")
print(f"   - 每人每天：2 次打卡（上午+下午）")
print(f"   - 理论总条数：{total_expected_records} 条")
print(f"   - 实际总条数：{len(records)} 条")
print(f"   - 保存路径：{output_txt_path}")
print(f"{'='*60}")

# 显示考勤天数统计
if len(person_list) > 0:
    print(f"\n📊 考勤天数统计：")
    days_count = {}
    for person in person_list:
        days = person['attendance_days']
        days_count[days] = days_count.get(days, 0) + 1
    for days in sorted(days_count.keys()):
        print(f"   {days} 天：{days_count[days]} 人")

# 如果有错误，再次提醒
if error_days_names:
    print(f"\n❌ 错误提示：有 {len(error_days_names)} 人的考勤天数大于当月总天数，请检查后重新运行！")

if missing_names:
    print(f"\n📝 提示：共跳过 {len(missing_names)} 人（未找到编号），详细名单已在上方显示。")