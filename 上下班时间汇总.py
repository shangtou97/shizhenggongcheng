import pandas as pd

input_file = r"E:\考勤制作\File260903104252.xlsx"# 修改成你的路径
output_file = r"E:\考勤制作\File260903104251112.xlsx"   # 修改成你的路径

try:
    df = pd.read_excel(input_file)
except Exception as e:
    print(f"读取文件失败: {e}")
    exit(1)

required_cols = ['姓名', '刷卡日期', '刷卡时间']
for col in required_cols:
    if col not in df.columns:
        print(f"错误：找不到列 {col}")
        exit(1)

df['刷卡时间'] = df['刷卡时间'].astype(str)

try:
    df['刷卡日期'] = pd.to_datetime(df['刷卡日期'])
except Exception as e:
    print(f"刷卡日期转换失败: {e}")
    exit(1)

try:
    df['Time_obj'] = pd.to_datetime(df['刷卡时间'], format='%H:%M', errors='coerce').dt.time
except Exception as e:
    print(f"刷卡时间转换失败: {e}")
    exit(1)

daily_records = []

try:
    grouped = df.groupby(['姓名', '刷卡日期'])
    for (name, date), group in grouped:
        times = group['Time_obj'].dropna().tolist()
        if len(times) != 2:
            daily_records.append({
                '姓名': name,
                '日期': date.strftime('%Y-%m-%d'),
                '分钟数': 0,
                '错误': f'时间记录异常：有 {len(times)} 条有效时间'
            })
            continue

        start_time = min(times)
        end_time = max(times)
        start_dt = pd.Timestamp.combine(date, start_time)
        end_dt = pd.Timestamp.combine(date, end_time)
        minutes = int((end_dt - start_dt).total_seconds() / 60)

        if minutes < 0:
            daily_records.append({
                '姓名': name,
                '日期': date.strftime('%Y-%m-%d'),
                '分钟数': 0,
                '错误': '下班时间早于上班时间，疑似跨天或数据错误'
            })
        else:
            daily_records.append({
                '姓名': name,
                '日期': date.strftime('%Y-%m-%d'),
                '分钟数': minutes,
                '错误': None
            })
except Exception as e:
    print(f"处理分组异常: {e}")

daily_df = pd.DataFrame(daily_records)

if daily_df.empty:
    print("警告：daily_df为空，可能没有有效考勤数据")
    daily_df = pd.DataFrame(columns=['姓名', '日期', '分钟数', '错误'])


# ======================================================
# ⭐ 新增逻辑：统计每个人的上班天数（分钟数 > 0 且错误为空）
# ======================================================
try:
    work_days = (
        daily_df[(daily_df['分钟数'] > 0) & (daily_df['错误'].isnull())]
        .groupby('姓名')['日期']
        .count()
        .reset_index()
        .rename(columns={'日期': '上班天数'})
    )
except Exception as e:
    print(f"统计上班天数失败: {e}")
    work_days = pd.DataFrame(columns=['姓名', '上班天数'])
# ======================================================


try:
    total_work = daily_df.groupby('姓名')['分钟数'].sum().reset_index()
except Exception as e:
    print(f"统计总分钟数失败: {e}")
    total_work = pd.DataFrame(columns=['姓名', '分钟数'])

try:
    error_records = {}
    for name, group in daily_df[daily_df['错误'].notnull()].groupby('姓名'):
        errors = '; '.join(f"{row['日期']}->{row['错误']}" for _, row in group.iterrows())
        error_records[name] = errors

    if error_records:
        error_df = pd.DataFrame([
            {'姓名': name, '错误详情': msg} for name, msg in error_records.items()
        ])
    else:
        error_df = pd.DataFrame(columns=['姓名', '错误详情'])
except Exception as e:
    print(f"统计错误信息失败: {e}")
    error_df = pd.DataFrame(columns=['姓名', '错误详情'])

# 确认合并数据的列存在且非空
if '姓名' not in total_work.columns or total_work.empty:
    print("错误：total_work没有有效的'姓名'列或数据为空，无法合并。")
    exit(1)

if '姓名' not in error_df.columns:
    print("警告：error_df没有'姓名'列，创建空错误详情表")
    error_df = pd.DataFrame({'姓名': [], '错误详情': []})

try:
    # 合并总分钟数
    result = pd.merge(total_work, work_days, on='姓名', how='left')  # ←★ 合并上班天数
    result = pd.merge(result, error_df, on='姓名', how='left')
    result['错误详情'] = result['错误详情'].fillna('')
    result['上班天数'] = result['上班天数'].fillna(0).astype(int)

    result.to_excel(output_file, index=False)
except Exception as e:
    print(f"写入文件失败: {e}")
    exit(1)

print(f"处理完成，结果已保存到 {output_file}")
