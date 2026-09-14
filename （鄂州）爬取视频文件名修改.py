import os
import re

# ================= 配置区 ================= #
# 请将这里改为你的目标文件夹路径
BASE_DIR = r"E:\鄂州项目\管线视频按区块"

def rename_files(root_dir):
    # 正则表达式解释：
    # ^(.*)         : 匹配文件名开头（例如 E01021111-E01021110）
    # _oid\d+       : 匹配你要删除的 _oid30199 部分
    # _(ossPath\d+) : 匹配后面的 _ossPath3 部分，并捕获 ossPath3
    # (\.MP4|\.mp4) : 匹配文件后缀
    pattern = re.compile(r"^(.*)_oid\d+_(ossPath\d+)(\.MP4|\.mp4)$")

    count = 0
    for root, dirs, files in os.walk(root_dir):
        for filename in files:
            match = pattern.match(filename)
            if match:
                # 提取组1（管段名）和组2（ossPathX）
                prefix = match.group(1)
                suffix = match.group(2)
                extension = match.group(3)
                
                # 提取路径数字，例如从 ossPath3 中提取 3
                path_number = suffix.replace("ossPath", "")
                
                # 构建新文件名：格式为 前缀_数字.MP4
                new_name = f"{prefix}_{path_number}{extension}"
                
                old_path = os.path.join(root, filename)
                new_path = os.path.join(root, new_name)
                
                try:
                    os.rename(old_path, new_path)
                    print(f"✅ 重命名: {filename} -> {new_name}")
                    count += 1
                except Exception as e:
                    print(f"❌ 错误: 无法重命名 {filename}, 原因: {e}")

    print(f"\n🎉 处理完成，共修改了 {count} 个文件。")

if __name__ == "__main__":
    if os.path.exists(BASE_DIR):
        confirm = input(f"即将处理文件夹 {BASE_DIR} 下的所有文件，确定继续吗? (y/n): ")
        if confirm.lower() == 'y':
            rename_files(BASE_DIR)
        else:
            print("操作已取消。")
    else:
        print("文件夹路径不存在，请检查路径设置。")