import os
import shutil

def sync_folders(source_dir, target_dir):
    """
    将源文件夹中的Excel文件同步（复制并覆盖）到目标文件夹，
    并打印出目标文件夹中未被同步的文件。
    """
    # 确保源文件夹和目标文件夹都存在
    if not os.path.isdir(source_dir):
        print(f"错误: 源文件夹 '{source_dir}' 不存在或不是一个目录。")
        return
    if not os.path.isdir(target_dir):
        print(f"错误: 目标文件夹 '{target_dir}' 不存在或不是一个目录。")
        return

    print("=" * 50)
    print("开始文件同步任务...")
    print(f"源文件夹 (A): {source_dir}")
    print(f"目标文件夹 (B): {target_dir}")
    print("=" * 50)

    excel_extensions = ('.xlsx', '.xls')

    # 读取A和B的Excel文件列表
    source_files = {f for f in os.listdir(source_dir)
                    if f.lower().endswith(excel_extensions) and os.path.isfile(os.path.join(source_dir, f))}
    target_files = {f for f in os.listdir(target_dir)
                    if f.lower().endswith(excel_extensions) and os.path.isfile(os.path.join(target_dir, f))}

    print(f"源文件夹 (A) Excel 文件数: {len(source_files)}")
    print(f"目标文件夹 (B) Excel 文件数: {len(target_files)}\n")

    updated_files = []

    # --- 同步过程 ---
    for filename in source_files:
        src = os.path.join(source_dir, filename)
        dst = os.path.join(target_dir, filename)

        if os.path.exists(dst):
            try:
                shutil.copy2(src, dst)
                updated_files.append(filename)
            except Exception as e:
                print(f"拷贝文件 '{filename}' 时发生错误: {e}")

    # --- 计算未同步的文件（B中有但A中没有）---
    unsynced_files = sorted(target_files - source_files)

    # --- 打印结果 ---
    print("\n" + "=" * 50)
    print("同步任务完成！")

    if updated_files:
        print(f"✅ 已成功更新 {len(updated_files)} 个文件：")
        for f in updated_files:
            print(f"  - {f}")
    else:
        print("⚠ 没有文件被更新。")

    if unsynced_files:
        print(f"\n❌ 以下 {len(unsynced_files)} 个文件未同步（B中存在但A中没有）：")
        for f in unsynced_files:
            print(f"  - {f}")
    else:
        print("\n所有目标文件都已在源文件夹中找到并同步。")

    print("=" * 50)


if __name__ == "__main__":
    # --- 配置路径 ---
    folder_A_path = r"E:\检查井所有报告\小区各个流域检查井\汇总（有前缀）备份"
    folder_B_path = r"E:\检查井所有报告\小区各个流域检查井\槠溪流域小区（有前缀）"
    # -----------------
    sync_folders(folder_A_path, folder_B_path)
