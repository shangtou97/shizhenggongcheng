import os
import re

# 目标文件夹路径
folder_path = r"E:\鄂州项目\管线视频按区块\E01-58\QV"

# 匹配 "评估报告-20240520" 或 "评估报告_20240520"
report_pattern = re.compile(r"oid*****_ossPtth", re.IGNORECASE)

# 匹配结尾的中英文括号（内容允许为空）
brackets_pattern = re.compile(r"[\(\（][^\)\）]*[\)\）]\s*$")

for filename in os.listdir(folder_path):
    file_path = os.path.join(folder_path, filename)

    if os.path.isfile(file_path):
        name, ext = os.path.splitext(filename)

        # 删除“评估报告-日期”
        name = re.sub(report_pattern, '', name).strip()

        # 多次删除末尾括号（包括空括号）
        while brackets_pattern.search(name):
            name = re.sub(brackets_pattern, '', name).strip()

        # 删除尾部连接符
        name = name.rstrip("-_ ")

        new_filename = name + ext

        if new_filename != filename:
            new_path = os.path.join(folder_path, new_filename)
            os.rename(file_path, new_path)
            print(f"✅ 重命名：{filename} → {new_filename}")

print("\n🏁 文件名中“？？？？”与结尾括号内容已批量删除完成。")
