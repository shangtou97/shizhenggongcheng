import os
import openpyxl

def replace_excel_content_smart(folder_path):
    """
    智能版本：更精确地处理文本删除
    """
    excel_extensions = ['.xlsx', '.xls', '.xlsm']
    processed_count = 0
    
    for filename in os.listdir(folder_path):
        file_path = os.path.join(folder_path, filename)
        
        if os.path.isfile(file_path) and any(filename.lower().endswith(ext) for ext in excel_extensions):
            try:
                print(f"正在处理文件: {filename}")
                
                workbook = openpyxl.load_workbook(file_path)
                modified = False
                
                for sheet_name in workbook.sheetnames:
                    worksheet = workbook[sheet_name]
                    
                    for row in worksheet.iter_rows():
                        for cell in row:
                            if cell.value is not None:
                                original_value = str(cell.value)
                                new_value = smart_remove_target_text(original_value)
                                
                                if new_value != original_value:
                                    cell.value = new_value
                                    modified = True
                
                if modified:
                    workbook.save(file_path)
                    processed_count += 1
                    print(f"文件 {filename} 处理完成")
                else:
                    print(f"文件 {filename} 无需修改")
                
            except Exception as e:
                print(f"处理文件 {filename} 时出错: {str(e)}")
    
    return processed_count

def smart_remove_target_text(cell_content):
    """
    智能删除目标文本，不清理标点符号
    """
    if not cell_content:
        return cell_content
    
    content_str = str(cell_content)
    
    # 定义要删除的目标文本
    target_texts = ["爬梯松动、锈蚀或缺损","井盖埋没","跳动和声响","链条或锁具"]
    
    # 逐个删除目标文本
    new_content = content_str
    for text in target_texts:
        new_content = new_content.replace(text, "")
    
    # 如果删除后内容为空，返回"/"
    if not new_content.strip():
        return "/"
    
    return new_content

if __name__ == "__main__":
    # 使用固定路径
    folder_path = r"E:\检查井缺陷\检查井所有报告\小区所有检查井最新报告"  # 请修改为您的实际路径
    
    if not os.path.exists(folder_path):
        print(f"错误：文件夹路径不存在 - {folder_path}")
    else:
        print(f"开始处理文件夹: {folder_path}")
        
        # 使用智能版本
        count = replace_excel_content_smart(folder_path)
        
        print(f"处理完成！共修改了 {count} 个文件")
        print("示例：")
        print("原内容：'爬梯松动、锈蚀或缺损，井底积泥、杂物'")
        print("处理后：'，井底积泥、杂物'")