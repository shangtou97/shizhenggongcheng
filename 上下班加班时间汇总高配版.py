import pandas as pd
import datetime

# === 输入/输出文件路径 ===
input_file = r"E:\考勤制作\三江.xlsx" # 修改为你的路径
output_file = r"E:\考勤制作\三江_output.xlsx" # 修改为你的路径

# === 读取 Excel ===
try:
    df = pd.read_excel(input_file)
except Exception as e:
    print(f"读取文件失败: {e}")
    exit(1)

# === 必须列检查 ===
required_cols = ['姓名', '刷卡日期', '刷卡时间']
for col in required_cols:
    if col not in df.columns:
        print(f"错误：找不到列 {col}")
        exit(1)

# === 数据预处理 ===
df['刷卡日期'] = pd.to_datetime(df['刷卡日期'], errors='coerce')
df['刷卡时间'] = df['刷卡时间'].astype(str).str.strip()

def parse_time(x):
    try:
        return pd.to_datetime(x, format='%H:%M', errors='coerce').time()
    except:
        return None

df['Time_obj'] = df['刷卡时间'].apply(parse_time)

# === 按人员 + 刷卡日期 + 刷卡时间排序 ===
df = df.sort_values(by=['姓名', '刷卡日期', 'Time_obj'])

daily_records = []

# === 按人员遍历 ===
for name, group in df.groupby('姓名'):
    # 按日期分组
    for date, date_group in group.groupby('刷卡日期'):
        times = date_group[['刷卡日期', 'Time_obj']].dropna().values.tolist()
        
        # 如果该天打卡次数少于2次
        if len(times) < 2:
            daily_records.append({
                '姓名': name,
                '日期': date.strftime('%Y-%m-%d'),
                '上午分钟数': 0,
                '下午分钟数': 0,
                '当天总分钟数': 0,
                '错误': '打卡次数少于2次',
                '当天打卡时间': ', '.join(t[1].strftime("%H:%M") for t in times),
                '是否满8小时': '否'
            })
            continue
        
        # 如果打卡次数为奇数，标记错误但继续处理
        error_odd = len(times) % 2 != 0
        
        # ======================================================
        # ⭐ 核心修改：将打卡记录分为上午和下午两段
        #   上午：第1条(上班) -> 第2条(下班)
        #   下午：第3条(上班) -> 第4条(下班)
        # ======================================================
        morning_minutes = 0
        afternoon_minutes = 0
        morning_time_str = ""
        afternoon_time_str = ""
        error_msgs = []
        
        # 处理上午（第1、2条）
        if len(times) >= 2:
            start_date, start_time = times[0]
            end_date, end_time = times[1]
            
            if start_time is not None and end_time is not None:
                start_dt = pd.Timestamp.combine(start_date, start_time)
                end_dt = pd.Timestamp.combine(end_date, end_time)
                if end_dt <= start_dt:
                    end_dt += pd.Timedelta(days=1)
                morning_minutes = int((end_dt - start_dt).total_seconds() / 60)
                morning_time_str = f"{start_time.strftime('%H:%M')}-{end_time.strftime('%H:%M')}"
            else:
                error_msgs.append("上午打卡时间缺失")
        
        # 处理下午（第3、4条）
        if len(times) >= 4:
            start_date, start_time = times[2]
            end_date, end_time = times[3]
            
            if start_time is not None and end_time is not None:
                start_dt = pd.Timestamp.combine(start_date, start_time)
                end_dt = pd.Timestamp.combine(end_date, end_time)
                if end_dt <= start_dt:
                    end_dt += pd.Timedelta(days=1)
                afternoon_minutes = int((end_dt - start_dt).total_seconds() / 60)
                afternoon_time_str = f"{start_time.strftime('%H:%M')}-{end_time.strftime('%H:%M')}"
            else:
                error_msgs.append("下午打卡时间缺失")
        elif len(times) == 3:
            # 只有3次打卡（有第3次但没有第4次）
            error_msgs.append("下午只有上班打卡，缺少下班打卡")
            # 仍记录第3次打卡时间
            if times[2][1] is not None:
                afternoon_time_str = f"{times[2][1].strftime('%H:%M')}-??:??"
        
        # 计算当天总分钟数
        total_minutes = morning_minutes + afternoon_minutes
        
        # 判断是否满8小时（480分钟）
        is_full_8h = '是' if total_minutes >= 480 else '否'
        
        # 合并错误信息
        if error_odd:
            error_msgs.append("打卡次数为奇数")
        error_msg = '; '.join(error_msgs) if error_msgs else None
        
        # 组合当天打卡时间字符串
        time_parts = []
        if morning_time_str:
            time_parts.append(f"上午:{morning_time_str}")
        if afternoon_time_str:
            time_parts.append(f"下午:{afternoon_time_str}")
        if not time_parts:
            time_parts = [', '.join(t[1].strftime("%H:%M") for t in times)]
        
        daily_records.append({
            '姓名': name,
            '日期': date.strftime('%Y-%m-%d'),
            '上午分钟数': morning_minutes,
            '下午分钟数': afternoon_minutes,
            '当天总分钟数': total_minutes,
            '错误': error_msg,
            '当天打卡时间': ' | '.join(time_parts),
            '是否满8小时': is_full_8h
        })

# === 构建 DataFrame ===
daily_df = pd.DataFrame(daily_records)

# --- 每人总分钟数 ---
total_work = daily_df.groupby('姓名')['当天总分钟数'].sum().reset_index()
total_work.rename(columns={'当天总分钟数': '总分钟数'}, inplace=True)

# --- 统计每个人的上班天数（当天总分钟数 > 0 且错误为空） ---
work_days = (
    daily_df[(daily_df['当天总分钟数'] > 0) & (daily_df['错误'].isnull())]
    .groupby('姓名')['日期']
    .count()
    .reset_index()
    .rename(columns={'日期': '上班天数'})
)

# --- 统计每个人满8小时的天数 ---
full_8h_days = (
    daily_df[(daily_df['是否满8小时'] == '是') & (daily_df['错误'].isnull())]
    .groupby('姓名')['日期']
    .count()
    .reset_index()
    .rename(columns={'日期': '满8小时天数'})
)

# --- 错误明细 ---
error_df = daily_df[daily_df['错误'].notnull()].copy()
error_df = error_df[['姓名', '日期', '当天打卡时间', '错误', '上午分钟数', '下午分钟数', '当天总分钟数', '是否满8小时']]

# --- 汇总错误描述 ---
if not error_df.empty:
    err_summary = error_df.groupby('姓名')['错误'].apply(lambda x: '; '.join(set(x))).reset_index()
    err_summary.rename(columns={'错误': '错误详情'}, inplace=True)
else:
    err_summary = pd.DataFrame(columns=['姓名', '错误详情'])

# --- 合并汇总表 ---
result = pd.merge(total_work, work_days, on='姓名', how='left')
result = pd.merge(result, full_8h_days, on='姓名', how='left')
result = pd.merge(result, err_summary, on='姓名', how='left').fillna('')
result['上班天数'] = result['上班天数'].replace('', 0).astype(int)
result['满8小时天数'] = result['满8小时天数'].replace('', 0).astype(int)

# --- 计算满8小时占比 ---
result['满8小时占比'] = result.apply(
    lambda row: f"{row['满8小时天数']}/{row['上班天数']}" if row['上班天数'] > 0 else "0/0",
    axis=1
)

# --- 按姓名排序 ---
result = result.sort_values('姓名').reset_index(drop=True)

# === 输出 Excel 多表单 ===
with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
    result.to_excel(writer, sheet_name='分钟数汇总', index=False)
    daily_df.to_excel(writer, sheet_name='每日详情', index=False)
    error_df.to_excel(writer, sheet_name='错误明细', index=False)

print(f"✅ 处理完成，结果已保存到 {output_file}")
print("📄 输出工作表：分钟数汇总 / 每日详情 / 错误明细")
print("\n📊 核心逻辑说明：")
print("  - 上午段：第1次打卡(上班) → 第2次打卡(下班)")
print("  - 下午段：第3次打卡(上班) → 第4次打卡(下班)")
print("  - 当天总分钟数 = 上午分钟数 + 下午分钟数")
print("  - 满8小时判断：当天总分钟数 ≥ 480分钟")
print("\n📊 汇总表字段说明：")
print("  - 总分钟数：该员工所有天数的分钟数之和")
print("  - 上班天数：有效打卡的天数（总分钟数>0且无错误）")
print("  - 满8小时天数：实际满8小时的天数")
print("  - 满8小时占比：满8小时天数 / 上班天数")