import pandas as pd
import numpy as np

def update_addresses_safe(file1_path, file2_path, output_path=None):
    """
    安全的数据类型处理版本
    """
    
    # 读取文件
    df1 = pd.read_excel(file1_path, header=0)
    df2 = pd.read_excel(file2_path, header=0)
    
    # 创建映射字典（第一个文件：B列姓名 -> F列住址）
    address_map = {}
    for index, row in df1.iterrows():
        name = row.iloc[1]  # B列是第1列（从0开始）
        address = row.iloc[5]  # F列是第5列
        
        if pd.notna(name) and pd.notna(address):
            clean_name = str(name).strip()
            clean_address = str(address).strip()
            address_map[clean_name] = clean_address
    
    # 更新第二个文件（A列姓名 -> E列住址）
    updated_count = 0
    
    # 方法1：创建一个新的Series来替换整个列
    new_addresses = []
    for index, row in df2.iterrows():
        name = row.iloc[0]  # A列是第0列
        current_address = row.iloc[4]  # E列是第4列
        
        if pd.notna(name):
            name_str = str(name).strip()
            
            if name_str in address_map:
                new_addresses.append(address_map[name_str])
                updated_count += 1
            else:
                # 保留原始值，但确保是字符串类型
                new_addresses.append(str(current_address) if pd.notna(current_address) else '')
        else:
            new_addresses.append(str(current_address) if pd.notna(current_address) else '')
    
    # 用新的字符串列表替换整个列
    df2.iloc[:, 4] = new_addresses
    
    # 保存结果
    if output_path is None:
        output_path = file2_path
    
    df2.to_excel(output_path, index=False)
    print(f"更新完成！共更新了 {updated_count} 条记录")
    print(f"结果已保存到: {output_path}")

# 使用示例
if __name__ == "__main__":
    file1 = r"E:\改劳务合同\国控市政人员名单154人.xlsx"
    file2 = r"E:\改劳务合同\新增2.xlsx"
    output = r"E:\改劳务合同\处理新增2.xlsx"
    
    update_addresses_safe(file1, file2, output)