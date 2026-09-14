import os
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import shutil

def copy_b_column(source_folder, target_folder, backup=True):
    """
    将源文件夹中所有Excel文件的B列复制到目标文件夹对应文件的B列
    
    Args:
        source_folder: 源文件夹路径（第一个文件夹）
        target_folder: 目标文件夹路径（第二个文件夹）
        backup: 是否备份目标文件夹
    """
    
    # 1. 如果需要，备份目标文件夹
    if backup:
        backup_folder = target_folder + "_备份"
        if os.path.exists(backup_folder):
            shutil.rmtree(backup_folder)
        shutil.copytree(target_folder, backup_folder)
        print(f"已备份目标文件夹到: {backup_folder}")
    
    # 2. 获取源文件夹中的所有Excel文件
    source_files = [f for f in os.listdir(source_folder) 
                   if f.endswith(('.xlsx', '.xls'))]
    
    if not source_files:
        print("源文件夹中没有找到Excel文件")
        return
    
    # 3. 处理每个文件
    processed_count = 0
    for filename in source_files:
        source_path = os.path.join(source_folder, filename)
        target_path = os.path.join(target_folder, filename)
        
        # 检查目标文件是否存在
        if not os.path.exists(target_path):
            print(f"警告：目标文件不存在 {filename}，跳过")
            continue
        
        try:
            # 4. 加载源文件和目标文件
            source_wb = load_workbook(source_path)
            target_wb = load_workbook(target_path)
            
            # 5. 处理每个工作表
            for sheet_name in source_wb.sheetnames:
                if sheet_name not in target_wb.sheetnames:
                    continue
                    
                source_ws = source_wb[sheet_name]
                target_ws = target_wb[sheet_name]
                
                # 6. 复制B列（第2列）数据
                for row in range(1, source_ws.max_row + 1):
                    source_cell = source_ws.cell(row=row, column=2)  # B列
                    target_cell = target_ws.cell(row=row, column=2)
                    
                    # 复制值
                    target_cell.value = source_cell.value
                    
                    # 可选：复制格式（如果需要）
                    # target_cell.font = copy(source_cell.font)
                    # target_cell.fill = copy(source_cell.fill)
                    # target_cell.border = copy(source_cell.border)
                    # target_cell.alignment = copy(source_cell.alignment)
                    # target_cell.number_format = source_cell.number_format
            
            # 7. 保存目标文件
            target_wb.save(target_path)
            print(f"已处理: {filename}")
            processed_count += 1
            
        except Exception as e:
            print(f"处理文件 {filename} 时出错: {str(e)}")
    
    print(f"\n处理完成！共处理 {processed_count} 个文件")

# 使用示例
if __name__ == "__main__":
    source_folder = r"E:\检查井缺陷\检查井所有报告\小区各个流域检查井\汇总（无前缀）"  # 替换为您的第一个文件夹路径
    target_folder = r"E:\检查井缺陷\检查井所有报告\小区各个流域检查井\汇总（有前缀）" # 替换为您的第二个文件夹路径
    
    copy_b_column(source_folder, target_folder)