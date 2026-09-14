import pandas as pd

# 文件路径
register_file = r"E:\改后台数据\另一份人员登记号码表.xlsx"
attendance_file = r"E:\改后台数据\8月考勤表.xlsx"
output_file = r"E:\改后台数据\8月考勤结果.xlsx"

# 1. 读取登记表，强制登记号码为字符串
df_register = pd.read_excel(register_file, dtype=str)[["登记号码", "姓名"]]
df_register["姓名"] = df_register["姓名"].str.strip()

# 2. 读取考勤表
df_attendance = pd.read_excel(attendance_file, dtype=str)[["姓名", "天数"]]
df_attendance["姓名"] = df_attendance["姓名"].str.strip()
df_attendance["天数"] = df_attendance["天数"].astype(int)

# 3. 合并，按姓名匹配登记号码
df_merge = pd.merge(df_attendance, df_register, on="姓名", how="left")

# 4. 写入Excel，多sheet + 未匹配人员
with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    for days, group in df_merge.groupby("天数"):
        sheet_name = f"{days}天"
        group_out = group[["登记号码", "姓名"]].copy()
        group_out.to_excel(writer, sheet_name=sheet_name, index=False)
    
    # 未匹配人员
    unmatched = df_merge[df_merge["登记号码"].isna()][["姓名", "天数"]]
    if not unmatched.empty:
        unmatched.to_excel(writer, sheet_name="未匹配人员", index=False)

print(f"✅ 已生成文件: {output_file}")
