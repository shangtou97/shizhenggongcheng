import os
import pandas as pd
from pathlib import Path

def preview_and_rename(excel_path, folder_path):
    """
    根据Excel文件批量重命名文件
    表头结构：
    A列第一行：原文件名（完整的原文件名）
    B列第一行：匹配文件名（要替换的部分）
    C列第一行：修改匹配文件名（替换后的内容）
    """
    try:
        # 读取Excel，第一行作为表头
        df = pd.read_excel(excel_path, header=0)
        
        # 显示读取到的列名
        print("读取到的列名:")
        for col in df.columns:
            print(f"  {col}")
        print()
        
        # 重命名列以便于使用
        # 假设表头在A1、B1、C1单元格
        if len(df.columns) >= 3:
            # 如果表头有名称，直接使用
            original_col = df.columns[0]  # A列表头
            match_col = df.columns[1]     # B列表头
            replace_col = df.columns[2]    # C列表头
        else:
            # 如果没有表头或列数不足，使用默认名称
            print("警告：Excel列数不足3列，使用默认列名")
            original_col = '原文件名'
            match_col = '匹配文件名'
            replace_col = '修改匹配文件名'
            
            # 如果列数不足，添加空列
            while len(df.columns) < 3:
                df[f'Column_{len(df.columns)}'] = ''
        
        print(f"将使用以下列进行重命名:")
        print(f"  A列（原文件名）: {original_col}")
        print(f"  B列（匹配文件名）: {match_col}")
        print(f"  C列（修改匹配文件名）: {replace_col}")
        print()
        
    except Exception as e:
        print(f"读取Excel文件时出错: {e}")
        return
    
    # 获取文件夹路径
    folder = Path(folder_path)
    if not folder.exists():
        print(f"文件夹不存在: {folder_path}")
        return
    
    # 第一步：预览重命名效果
    print("=== 重命名预览 ===")
    changes = []
    no_match_files = []
    
    # 遍历Excel中的每一行数据（从第二行开始）
    for index, row in df.iterrows():
        # 获取原文件名
        original_filename = str(row[original_col]).strip()
        if not original_filename or original_filename == 'nan':
            continue
            
        # 获取要匹配的部分
        match_part = str(row[match_col]).strip()
        if not match_part or match_part == 'nan':
            print(f"第{index+2}行：B列（匹配文件名）为空，跳过")
            no_match_files.append((original_filename, "B列为空"))
            continue
            
        # 获取替换后的部分
        replace_part = str(row[replace_col]).strip()
        if not replace_part or replace_part == 'nan':
            print(f"第{index+2}行：C列（修改匹配文件名）为空，跳过")
            no_match_files.append((original_filename, "C列为空"))
            continue
        
        # 检查原文件是否存在
        original_path = folder / original_filename
        if not original_path.exists():
            print(f"文件不存在: {original_filename}")
            no_match_files.append((original_filename, "文件不存在"))
            continue
        
        # 检查匹配部分是否在原文件名中
        if match_part not in original_filename:
            print(f"匹配部分不在文件名中: {original_filename} 中不包含 {match_part}")
            no_match_files.append((original_filename, f"不包含匹配内容: {match_part}"))
            continue
        
        # 构建新文件名
        new_filename = original_filename.replace(match_part, replace_part)
        
        # 检查新文件名是否与原文件名相同
        if new_filename == original_filename:
            print(f"新文件名与原文件名相同: {original_filename}")
            no_match_files.append((original_filename, "新文件名相同"))
            continue
        
        # 检查新文件名是否已存在
        new_path = folder / new_filename
        if new_path.exists():
            print(f"警告：新文件名已存在: {new_filename}")
            # 可以选择跳过或添加后缀
            base_name, ext = os.path.splitext(new_filename)
            counter = 1
            while new_path.exists():
                new_filename = f"{base_name}_{counter}{ext}"
                new_path = folder / new_filename
                counter += 1
            print(f"  将使用新名称: {new_filename}")
        
        changes.append({
            'original': original_filename,
            'match': match_part,
            'replace': replace_part,
            'new': new_filename,
            'old_path': str(original_path),
            'new_path': str(new_path)
        })
        
        print(f"{original_filename}")
        print(f"  匹配: '{match_part}' -> '{replace_part}'")
        print(f"  新名: {new_filename}")
        print("-" * 50)
    
    if not changes:
        print("未找到需要重命名的文件")
        if no_match_files:
            print("\n跳过的文件:")
            for file, reason in no_match_files:
                print(f"  {file}: {reason}")
        return
    
    # 第二步：确认执行
    print(f"\n总计 {len(changes)} 个文件需要重命名")
    if no_match_files:
        print(f"跳过了 {len(no_match_files)} 个文件")
    
    confirm = input("\n确认执行重命名？(y/n): ")
    
    if confirm.lower() == 'y':
        # 执行重命名
        success = 0
        failed = []
        
        print("\n=== 正在重命名文件 ===")
        for change in changes:
            try:
                os.rename(change['old_path'], change['new_path'])
                success += 1
                print(f"✓ {change['original']} -> {change['new']}")
            except Exception as e:
                print(f"✗ 重命名失败 {change['original']}: {str(e)}")
                failed.append((change['original'], str(e)))
        
        # 输出结果
        print(f"\n=== 重命名完成 ===")
        print(f"成功重命名: {success}/{len(changes)} 个文件")
        
        if failed:
            print(f"失败的文件:")
            for file, error in failed:
                print(f"  {file}: {error}")
        
        if no_match_files:
            print(f"\n跳过的文件:")
            for file, reason in no_match_files:
                print(f"  {file}: {reason}")
        
        # 保存重命名记录到CSV
        try:
            record_df = pd.DataFrame(changes)
            record_file = folder / "重命名记录.csv"
            record_df.to_csv(record_file, index=False, encoding='utf-8-sig')
            print(f"\n重命名记录已保存到: {record_file}")
        except Exception as e:
            print(f"\n保存重命名记录失败: {e}")
    else:
        print("操作已取消")

# 使用示例
if __name__ == "__main__":
    # 配置参数
    excel_path = input("请输入Excel文件路径: ").strip('"\'')
    folder_path = input("请输入文件夹路径: ").strip('"\'')
    
    # 如果路径包含空格，确保正确处理
    if not os.path.exists(excel_path):
        print(f"Excel文件不存在: {excel_path}")
    elif not os.path.exists(folder_path):
        print(f"文件夹不存在: {folder_path}")
    else:
        preview_and_rename(excel_path, folder_path)
    
    input("\n按Enter键退出...")