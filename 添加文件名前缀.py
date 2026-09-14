import os
import glob

def add_prefix_to_files(folder_path, prefix):
    """
    给文件夹中的所有文件添加前缀
    
    参数:
    folder_path: 文件夹路径
    prefix: 要添加的前缀
    """
    # 获取文件夹中的所有文件（不包括子文件夹）
    files = glob.glob(os.path.join(folder_path, "*"))
    
    # 过滤掉文件夹，只保留文件
    files = [f for f in files if os.path.isfile(f)]
    
    if not files:
        print("文件夹中没有找到文件")
        return
    
    print(f"找到 {len(files)} 个文件")
    
    renamed_count = 0
    
    for file_path in files:
        # 获取文件名和目录
        directory = os.path.dirname(file_path)
        filename = os.path.basename(file_path)
        
        # 构建新的文件名
        new_filename = prefix + filename
        new_file_path = os.path.join(directory, new_filename)
        
        try:
            # 重命名文件
            os.rename(file_path, new_file_path)
            print(f"重命名: {filename} -> {new_filename}")
            renamed_count += 1
        except Exception as e:
            print(f"重命名 {filename} 时出错: {str(e)}")
    
    print(f"成功重命名 {renamed_count} 个文件")

def add_prefix_with_extension_filter(folder_path, prefix, extensions=None):
    """
    给指定类型的文件添加前缀
    
    参数:
    folder_path: 文件夹路径
    prefix: 要添加的前缀
    extensions: 文件扩展名列表，如 ['.txt', '.xlsx']，如果为None则处理所有文件
    """
    if extensions is None:
        # 处理所有文件
        files = glob.glob(os.path.join(folder_path, "*"))
    else:
        # 处理指定扩展名的文件
        files = []
        for ext in extensions:
            files.extend(glob.glob(os.path.join(folder_path, f"*{ext}")))
    
    # 过滤掉文件夹，只保留文件
    files = [f for f in files if os.path.isfile(f)]
    
    if not files:
        print("文件夹中没有找到符合条件的文件")
        return
    
    print(f"找到 {len(files)} 个符合条件的文件")
    
    renamed_count = 0
    
    for file_path in files:
        # 获取文件名和目录
        directory = os.path.dirname(file_path)
        filename = os.path.basename(file_path)
        
        # 构建新的文件名
        new_filename = prefix + filename
        new_file_path = os.path.join(directory, new_filename)
        
        try:
            # 重命名文件
            os.rename(file_path, new_file_path)
            print(f"重命名: {filename} -> {new_filename}")
            renamed_count += 1
        except Exception as e:
            print(f"重命名 {filename} 时出错: {str(e)}")
    
    print(f"成功重命名 {renamed_count} 个文件")

def preview_rename(folder_path, prefix, extensions=None):
    """
    预览重命名效果，不实际执行重命名操作
    
    参数:
    folder_path: 文件夹路径
    prefix: 要添加的前缀
    extensions: 文件扩展名列表
    """
    if extensions is None:
        files = glob.glob(os.path.join(folder_path, "*"))
    else:
        files = []
        for ext in extensions:
            files.extend(glob.glob(os.path.join(folder_path, f"*{ext}")))
    
    files = [f for f in files if os.path.isfile(f)]
    
    if not files:
        print("文件夹中没有找到文件")
        return
    
    print("预览重命名效果:")
    print("-" * 50)
    
    for file_path in files:
        filename = os.path.basename(file_path)
        new_filename = prefix + filename
        print(f"{filename} -> {new_filename}")
    
    print("-" * 50)
    print(f"总共将重命名 {len(files)} 个文件")
    
    # 询问是否执行重命名
    response = input("是否执行重命名？(y/n): ").lower()
    if response == 'y':
        add_prefix_with_extension_filter(folder_path, prefix, extensions)

def batch_add_prefix_with_pattern(folder_path, prefix_pattern, start_number=1, extensions=None):
    """
    批量添加前缀，可以按数字顺序添加
    
    参数:
    folder_path: 文件夹路径
    prefix_pattern: 前缀模式，使用{}作为数字占位符，如"文件{}_"
    start_number: 起始数字
    extensions: 文件扩展名列表
    """
    if extensions is None:
        files = glob.glob(os.path.join(folder_path, "*"))
    else:
        files = []
        for ext in extensions:
            files.extend(glob.glob(os.path.join(folder_path, f"*{ext}")))
    
    files = [f for f in files if os.path.isfile(f)]
    
    if not files:
        print("文件夹中没有找到文件")
        return
    
    # 按文件名排序
    files.sort()
    
    print(f"找到 {len(files)} 个文件")
    
    renamed_count = 0
    current_number = start_number
    
    for file_path in files:
        # 获取文件名和目录
        directory = os.path.dirname(file_path)
        filename = os.path.basename(file_path)
        
        # 构建新的文件名
        new_filename = prefix_pattern.format(current_number) + filename
        new_file_path = os.path.join(directory, new_filename)
        
        try:
            # 重命名文件
            os.rename(file_path, new_file_path)
            print(f"重命名: {filename} -> {new_filename}")
            renamed_count += 1
            current_number += 1
        except Exception as e:
            print(f"重命名 {filename} 时出错: {str(e)}")
    
    print(f"成功重命名 {renamed_count} 个文件")

# 使用示例
if __name__ == "__main__":
    # 设置文件夹路径
    folder_path = r"E:\检查井缺陷\检查井所有报告\市政各个流域检查井\槠溪流域市政"  # 修改为你的文件夹路径
    
    # 方法1: 给所有文件添加简单前缀
    # prefix = "前缀_"
    # add_prefix_to_files(folder_path, prefix)
    
    # 方法2: 只给特定类型的文件添加前缀
    # prefix = "Excel_"
    # extensions = ['.xlsx', '.xls']
    # add_prefix_with_extension_filter(folder_path, prefix, extensions)
    
    # 方法3: 预览重命名效果
    prefix = "槠溪流域"
    extensions = ['.xlsx', '.xls', '.doc', '.docx', '.pdf']
    preview_rename(folder_path, prefix, extensions)
    
    # 方法4: 按数字顺序添加前缀
    # prefix_pattern = "文件{}_"  # {}会被替换为数字
    # batch_add_prefix_with_pattern(folder_path, prefix_pattern, start_number=1, extensions=['.xlsx', '.xls'])