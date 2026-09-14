import os
import pandas as pd
from datetime import datetime
import argparse

def extract_filenames_to_excel(folder_path, output_excel=None, include_subfolders=False, include_metadata=False):
    """
    提取文件夹中所有文件名并保存到Excel
    
    参数:
    folder_path: 文件夹路径
    output_excel: 输出Excel文件名（可选，可以包含路径）
    include_subfolders: 是否包含子文件夹中的文件
    include_metadata: 是否包含文件大小和修改时间等元数据
    """
    
    if not os.path.exists(folder_path):
        print(f"错误：文件夹 '{folder_path}' 不存在！")
        return
    
    # 确保folder_path是绝对路径
    folder_path = os.path.abspath(folder_path)
    
    # 如果没有指定输出文件名，使用默认名称
    if output_excel is None:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        folder_name = os.path.basename(folder_path) or "files"
        excel_name = f"{folder_name}_文件列表_{timestamp}.xlsx"
        # 将Excel文件保存到源文件夹的同一目录
        output_excel = os.path.join(os.path.dirname(folder_path), excel_name)
    else:
        # 如果指定了输出文件名，检查是否包含路径
        if not os.path.isabs(output_excel):
            # 如果是相对路径，保存到源文件夹的同一目录
            output_excel = os.path.join(os.path.dirname(folder_path), output_excel)
    
    file_data = []
    
    # 根据是否包含子文件夹选择遍历方式
    if include_subfolders:
        walk_method = os.walk(folder_path)
    else:
        # 只遍历当前文件夹
        try:
            files = os.listdir(folder_path)
            walk_method = [(folder_path, [], files)]
        except Exception as e:
            print(f"无法访问文件夹: {folder_path} - {e}")
            return
    
    for root, dirs, files in walk_method:
        for file in files:
            file_path = os.path.join(root, file)
            
            # 跳过可能的权限问题文件
            if not os.path.isfile(file_path):
                continue
            
            # 计算相对路径
            try:
                rel_path = os.path.relpath(root, folder_path)
                if rel_path == ".":
                    rel_path = ""
            except:
                rel_path = ""
            
            if include_metadata:
                try:
                    file_size = os.path.getsize(file_path)
                    modified_time = datetime.fromtimestamp(os.path.getmtime(file_path))
                    created_time = datetime.fromtimestamp(os.path.getctime(file_path))
                    
                    # 获取文件扩展名
                    file_ext = os.path.splitext(file)[1]
                    
                    file_data.append({
                        "序号": len(file_data) + 1,
                        "文件名": file,
                        "文件类型": file_ext,
                        "所在文件夹": rel_path,
                        "完整路径": file_path,
                        "文件大小(bytes)": file_size,
                        "文件大小(KB)": round(file_size / 1024, 2),
                        "文件大小(MB)": round(file_size / (1024 * 1024), 3),
                        "修改时间": modified_time.strftime("%Y-%m-%d %H:%M:%S"),
                        "创建时间": created_time.strftime("%Y-%m-%d %H:%M:%S")
                    })
                except Exception as e:
                    print(f"无法读取文件信息: {file_path} - {e}")
            else:
                file_ext = os.path.splitext(file)[1]
                file_data.append({
                    "序号": len(file_data) + 1,
                    "文件名": file,
                    "文件类型": file_ext,
                    "所在文件夹": rel_path,
                    "完整路径": file_path
                })
    
    if not file_data:
        print("文件夹中没有找到任何文件！")
        return
    
    # 创建DataFrame
    df = pd.DataFrame(file_data)
    
    # 保存到Excel
    try:
        # 确保输出目录存在
        output_dir = os.path.dirname(output_excel)
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)
        
        # 使用openpyxl引擎保存
        with pd.ExcelWriter(output_excel, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='文件列表')
            
            # 自动调整列宽
            worksheet = writer.sheets['文件列表']
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)  # 最大宽度限制为50
                worksheet.column_dimensions[column_letter].width = adjusted_width
        
        print(f"成功提取 {len(file_data)} 个文件信息")
        print(f"Excel文件已保存到: {output_excel}")
        print(f"文件路径: {os.path.abspath(output_excel)}")
        
        # 在Windows中，可以尝试打开文件所在文件夹
        try:
            if os.name == 'nt':  # Windows系统
                os.startfile(os.path.dirname(output_excel))
        except:
            pass
            
        return output_excel
    except Exception as e:
        print(f"保存Excel文件时出错: {e}")
        return None

def main():
    parser = argparse.ArgumentParser(description="提取文件夹中所有文件名到Excel")
    parser.add_argument("folder_path", help="要处理的文件夹路径")
    parser.add_argument("-o", "--output", help="输出Excel文件名（可选）")
    parser.add_argument("-s", "--subfolders", action="store_true", help="包含子文件夹中的文件")
    parser.add_argument("-m", "--metadata", action="store_true", help="包含文件大小和修改时间等元数据")
    
    args = parser.parse_args()
    
    extract_filenames_to_excel(
        args.folder_path,
        args.output,
        args.subfolders,
        args.metadata
    )

if __name__ == "__main__":
    # 方法1：直接指定文件夹路径（最简单）
    folder_path = r"E:\BaiduNetdiskDownload\新建文件夹"
    
    # 调用函数，生成的文件会自动保存到源文件夹的同一目录
    extract_filenames_to_excel(
        folder_path=folder_path,
        include_subfolders=True,  # 包含子文件夹
        include_metadata=True     # 包含详细信息
    )
    
    # 方法2：如果想手动输入路径，取消下面的注释
    # folder = input("请输入文件夹路径：").strip()
    # if folder:
    #     extract_filenames_to_excel(folder, include_subfolders=True, include_metadata=True)
    # else:
    #     print("路径不能为空！")
    
    # 方法3：如果想指定输出文件名（仍在同一目录）
    # extract_filenames_to_excel(
    #     folder_path=folder_path,
    #     output_excel="我的文件列表.xlsx",  # 会自动保存到源文件夹同一目录
    #     include_subfolders=True,
    #     include_metadata=True
    # )