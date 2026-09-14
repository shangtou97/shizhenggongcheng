import os
import re

# 目标文件夹路径
folder_path = r"E:\CAD数据\改图文件夹\补的报告6.20"

# 要添加的后缀
suffix_to_add = "-已标注"

# 匹配结尾的中英文括号（内容允许为空）
brackets_pattern = re.compile(r"[\(\（][^\)\）]*[\)\）]\s*$")

for filename in os.listdir(folder_path):
    file_path = os.path.join(folder_path, filename)

    if os.path.isfile(file_path):
        name, ext = os.path.splitext(filename)

        # 提取括号部分（如有）
        bracket_part = ''
        match = brackets_pattern.search(name)
        if match:
            bracket_part = match.group()
            name = name[:match.start()].rstrip("-_ ")

        # 避免重复添加相同后缀
        if not name.endswith(suffix_to_add):
            name += suffix_to_add

        # 拼接括号部分和扩展名
        new_filename = name + bracket_part + ext

        if new_filename != filename:
            new_path = os.path.join(folder_path, new_filename)
            os.rename(file_path, new_path)
            print(f"✅ 重命名：{filename} → {new_filename}")

print("\n🏁 所有文件已添加后缀完毕。")
