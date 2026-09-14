import pandas as pd
import random
from datetime import datetime, timedelta

# ======== 配置区域 ========
excel_path = r"E:\考勤制作\2026年2月份工资表(1).xlsx"          # 工资表文件路径（以这里的人员为准）
person_id_path = r"E:\考勤制作\人员名单-2024(1).xlsx"           # 人员编号文档路径（用于匹配编号）
output_txt_path = r"E:\考勤制作\2026年2月打卡记录.TXT"        # 输出 TXT 文件路径
fixed_code = "3001"                              # 固定值

# 人员编号文档的列配置（根据实际文件修改）
person_id_column = "编号"     # 人员编号所在列名
person_name_column = "姓名"   # 人员姓名所在列名

# 工资表列名配置（如果找不到会自动提示）
salary_name_column = "姓名"     # 姓名列名，如果不对请修改
salary_attendance_column = "月考勤（以实际考勤天数为准）"  # 考勤列名，如果不对请修改

# 打卡日期范围
year = 2026
month = 2  # 修改为2月（因为工资表是2月份的）

# ===== 重要配置：自定义打卡时间段 =====
date_ranges_config = [
    (1, 7, True),      # 1号到7号：打卡
    (8, 25, False),    # 8号到25号：不打卡
    (26, 28, True),    # 26到28号：打卡
]

# 或者简单配置：指定具体哪些天打卡
simple_days_config = []  # 例如：[1,2,3,4,5,6,7,26,27,28]
# ====================================

# 时间段范围配置（打卡时间）
morning_range = (datetime(2026, 1, 1, 7, 30), datetime(2026, 1, 1, 8, 0))
evening_range = (datetime(2026, 1, 1, 17, 0), datetime(2026, 1, 1, 17, 30))
# ===========================

def get_work_dates_from_config(year, month, date_ranges, simple_days):
    """根据配置生成打卡日期列表"""
    # 获取当月总天数
    if month == 12:
        next_month = datetime(year+1, 1, 1)
    else:
        next_month = datetime(year, month+1, 1)
    last_day = (next_month - timedelta(days=1)).day
    
    # 方式1：使用简单天数配置
    if simple_days and len(simple_days) > 0:
        work_dates = []
        for day in simple_days:
            if 1 <= day <= last_day:
                work_dates.append(datetime(year, month, day))
        return sorted(work_dates)
    
    # 方式2：使用时间段配置
    work_dates = []
    for start_day, end_day, is_work in date_ranges:
        if is_work:
            for day in range(start_day, end_day + 1):
                if 1 <= day <= last_day:
                    work_dates.append(datetime(year, month, day))
    
    return sorted(work_dates)

def check_attendance_consistency(work_dates, salary_attendance_days):
    """检查生成的打卡天数与工资表月考勤天数是否一致"""
    generated_days = len(work_dates)
    
    # 获取工资表中唯一的月考勤天数
    unique_days = set(salary_attendance_days)
    
    print("\n" + "="*60)
    print("📊 打卡天数对比：")
    print(f"   配置生成的打卡天数：{generated_days} 天")
    print(f"   工资表记录：")
    for days in sorted(unique_days):
        count = salary_attendance_days.count(days)
        print(f"      {days} 天（{count} 人）")
    
    # 检查是否一致
    if len(unique_days) == 1:
        salary_days = list(unique_days)[0]
        if generated_days != salary_days:
            print(f"\n⚠️ 警告：配置打卡天数（{generated_days}天）与工资表月考勤天数（{salary_days}天）不一致！")
            print(f"   将以配置打卡天数（{generated_days}天）为准生成打卡记录。")
            return False
        else:
            print(f"\n✅ 配置打卡天数与工资表月考勤天数一致（均为{generated_days}天）")
            return True
    else:
        print(f"\n⚠️ 注意：工资表中存在多种月考勤天数：{sorted(unique_days)}")
        print(f"   将以配置打卡天数（{generated_days}天）为准统一生成打卡记录。")
        return False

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
    attendance_days = df_salary[salary_attendance_column].dropna().tolist()
    
    print(f"✅ 从工资表读取到 {len(person_names)} 名人员")
    print(f"   示例姓名：{person_names[:5]}")
    print(f"   考勤天数：{list(set(attendance_days))}")
    
except Exception as e:
    print(f"❌ 读取工资表失败：{e}")
    exit()

# 步骤3：根据配置生成打卡日期
work_dates = get_work_dates_from_config(year, month, date_ranges_config, simple_days_config)

print(f"\n📅 打卡日期配置：")
print(f"   年月：{year}年{month}月")
print(f"   总打卡天数：{len(work_dates)} 天")
print(f"   具体日期：")
# 分批显示日期
batch_size = 15
for i in range(0, len(work_dates), batch_size):
    batch = work_dates[i:i+batch_size]
    date_strs = [d.strftime('%m-%d') for d in batch]
    print(f"     {', '.join(date_strs)}")

# 步骤4：检查与工资表的一致性
check_attendance_consistency(work_dates, attendance_days)

# 步骤5：匹配人员编号（以工资表为准，在编号文档中查找）
person_list = []  # 存储成功匹配的人员 (姓名, 编号)
missing_names = []  # 存储未找到编号的人员

print("\n🔍 正在匹配人员编号...")
for idx, name in enumerate(person_names):
    if name in person_mapping:
        person_id = person_mapping[name]
        person_list.append({
            'name': name,
            'id': person_id,
            'index': idx + 1  # 序号
        })
    else:
        missing_names.append({
            'name': name,
            'index': idx + 1
        })

# 打印未找到编号的人员
if missing_names:
    print(f"\n⚠️ 警告：以下 {len(missing_names)} 人在编号文档中未找到，将跳过（不生成打卡记录）：")
    for person in missing_names[:20]:  # 显示前20个
        print(f"   序号 {person['index']}: {person['name']}")
    if len(missing_names) > 20:
        print(f"   ... 等共 {len(missing_names)} 人")
else:
    print(f"\n✅ 所有人员在编号文档中均找到匹配")

print(f"\n✅ 成功匹配 {len(person_list)} 人，跳过 {len(missing_names)} 人")

# 如果没有成功匹配的人员，退出
if len(person_list) == 0:
    print("\n❌ 错误：没有找到任何有效的人员编号，程序退出！")
    exit()

# 时间段范围函数
def generate_time(time_range):
    start, end = time_range
    start_seconds = start.hour * 3600 + start.minute * 60
    end_seconds = end.hour * 3600 + end.minute * 60
    rand_seconds = random.randint(start_seconds, end_seconds)
    hour = rand_seconds // 3600
    minute = (rand_seconds % 3600) // 60
    return f"{hour:02d}:{minute:02d}"

# 步骤6：生成打卡数据
print("\n🔄 正在生成打卡记录...")
records = []

for idx, person in enumerate(person_list, 1):
    used_times = set()
    for date in work_dates:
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
    
    if idx % 20 == 0:
        print(f"   已处理 {idx}/{len(person_list)} 名人员")

# 写入 TXT 文件
with open(output_txt_path, "w", encoding="utf-8") as f:
    for record in records:
        f.write(record + "\n")

print(f"\n{'='*60}")
print(f"✅ 打卡记录生成完成！")
print(f"   - 工资表总人数：{len(person_names)} 人")
print(f"   - 成功匹配人数：{len(person_list)} 人")
print(f"   - 跳过人数：{len(missing_names)} 人（未找到编号）")
print(f"   - 打卡天数：{len(work_dates)} 天")
if len(work_dates) > 0:
    print(f"   - 打卡日期：{work_dates[0].strftime('%Y-%m-%d')} 至 {work_dates[-1].strftime('%Y-%m-%d')}")
print(f"   - 每人每天：2 次打卡（上午+下午）")
print(f"   - 总计条数：{len(person_list)} × {len(work_dates)} × 2 = {len(records)} 条")
print(f"   - 保存路径：{output_txt_path}")
print(f"{'='*60}")

# 如果有跳过的人员，再次提醒
if missing_names:
    print(f"\n📝 提示：共跳过 {len(missing_names)} 人，详细名单已在上方显示。")