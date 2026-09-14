import os
import openpyxl
import glob

def modify_g1_cell_in_all_sheets(file_path):
    """
    打开一个Excel文件，并将其所有工作表的 G1 单元格内容修改为 "内部检查状况"。
    """
    try:
        # 加载工作簿
        workbook = openpyxl.load_workbook(file_path)
        print(f"  -> 正在打开文件: {os.path.basename(file_path)}")
        
        modified = False
        # 遍历工作簿中的所有工作表
        for sheet_name in workbook.sheetnames:
            sheet = workbook[sheet_name]
            
            # 直接访问 G1 单元格
            cell_g1 = sheet['G1']
            
            # 检查当前值是否已经是目标值，避免不必要的写入
            if cell_g1.value != "内部检查状况":
                # 修改单元格的值
                cell_g1.value = "内部检查状况"
                print(f"    - 在工作表 '{sheet_name}' 中修改了 G1 单元格。")
                modified = True
            else:
                 print(f"    - 工作表 '{sheet_name}' 中的 G1 单元格值无需修改。")
        
        # 只有在确实进行了修改时才保存文件
        # 这可以避免仅仅因为打开和关闭而改变文件的“最后修改日期”
        if modified:
            workbook.save(file_path)
            print(f"  -> 已保存修改: {os.path.basename(file_path)}")
        
    except Exception as e:
        print(f"  ❌ 处理文件 {os.path.basename(file_path)} 时出错: {e}")


def batch_modify_excel_files(folder_path):
    """
    批量处理文件夹下所有 .xlsx 文件。
    """
    print(f"--- 开始批量处理文件夹: {folder_path} ---")

    # 使用 glob 查找所有 .xlsx 文件，并排除临时文件 [!~$]
    search_pattern = os.path.join(folder_path, "[!~$]*.xlsx")
    excel_files = glob.glob(search_pattern)

    if not excel_files:
        print("文件夹中未找到任何 .xlsx 文件。")
        return
        
    print(f"找到 {len(excel_files)} 个 .xlsx 文件，准备开始处理...")

    for file_path in excel_files:
        modify_g1_cell_in_all_sheets(file_path)

    print("\n--- 所有文件处理完成！ ---")


if __name__ == "__main__":
    # ==================== 配置区 ====================
    # 请将这里的路径修改为您存放Excel文件的文件夹
    TARGET_FOLDER = r"E:\检查井缺陷\检查井所有报告\市政所有检查井最新报告备份"
    # ===============================================
    
    # 强烈建议在运行前备份您的数据！
    # input("警告：此脚本将直接修改原始文件。请确保您已备份数据。按 Enter 键继续...")

    if not os.path.isdir(TARGET_FOLDER):
        print(f"错误：文件夹 '{TARGET_FOLDER}' 不存在或不是一个有效的目录。")
    else:
        batch_modify_excel_files(TARGET_FOLDER)
    
    input("\n任务完成，请按任意键退出...")