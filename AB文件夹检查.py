import os

# 修改为你的文件夹路径
folder_a = r"E:\检查井缺陷\检查井所有报告\小区各个流域检查井\汇总（有前缀）"
folder_b = r"E:\检查井缺陷\检查井所有报告\小区各个流域检查井\汇总有前缀的\汇总有前缀\汇总有前缀"

# 获取文件列表（不含子文件夹），只取文件名
files_a = set(os.listdir(folder_a))
files_b = set(os.listdir(folder_b))

# 找出差异
only_in_a = files_a - files_b
only_in_b = files_b - files_a

print("=== 只在 A 文件夹中的文件 ===")
for f in sorted(only_in_a):
    print(f)

print("\n=== 只在 B 文件夹中的文件 ===")
for f in sorted(only_in_b):
    print(f)

# 如果需要保存到文件
with open("文件差异结果.txt", "w", encoding="utf-8") as f:
    f.write("=== 只在 A 文件夹中的文件 ===\n")
    for name in sorted(only_in_a):
        f.write(name + "\n")

    f.write("\n=== 只在 B 文件夹中的文件 ===\n")
    for name in sorted(only_in_b):
        f.write(name + "\n")

print("\n结果已保存到 文件差异结果.txt")
