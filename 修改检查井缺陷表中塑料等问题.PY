import os
from openpyxl import load_workbook

# === 设置你的文件夹路径 ===
folder_path = r"E:\检查井所有报告\小区各个流域检查井\汇总（有前缀）备份"

# === 询问用户是否启用C列条件判断 ===
print("请选择操作模式：")
print("1. 无条件修改所有匹配的行")
print("2. 只修改C列为特定值的行")
choice = input("请输入选择（1或2）：").strip()

ENABLE_C_COLUMN_CHECK = (choice == "2")

if ENABLE_C_COLUMN_CHECK:
    C_COLUMN_VALUES = input("请输入C列允许的值（多个值用逗号分隔，例如：化粪池,检查井）：").strip().split(",")
    C_COLUMN_VALUES = [value.strip() for value in C_COLUMN_VALUES]  # 去除空格
    print(f"将只修改C列为以下值的行：{C_COLUMN_VALUES}")
else:
    C_COLUMN_VALUES = []
    print("将无条件修改所有匹配的行")

total_modified = 0
total_skipped = 0
files_processed = 0

for filename in os.listdir(folder_path):
    if filename.lower().endswith(".xlsx"):
        file_path = os.path.join(folder_path, filename)
        print(f"\n处理文件：{file_path}")
        files_processed += 1

        try:
            # 打开工作簿（保持格式）
            wb = load_workbook(file_path)
            file_modified = False

            # 遍历所有工作表
            for ws in wb.worksheets:
                modified_count = 0
                skipped_count = 0
                c_value_samples = set()  # 用于收集C列的样本值，帮助调试
                
                # 获取工作表的最大行数
                max_row = ws.max_row
                
                # 遍历每一行
                for row_num in range(1, max_row + 1):
                    # 获取D列单元格（第4列）- 修改这里：从第5列(E列)改为第4列(D列)
                    d_cell = ws.cell(row=row_num, column=4)
                    
                    # 检查D列是否为"塑料"（考虑可能的空格）
                    d_value = str(d_cell.value).strip() if d_cell.value else ""
                    
                    if d_value == "塑料":
                        # 获取C列单元格（第3列）用于调试
                        c_cell = ws.cell(row=row_num, column=3)
                        c_value_raw = c_cell.value
                        
                        # 处理C列值：转换为字符串并去除空格
                        if c_value_raw is None:
                            c_value_processed = ""
                        else:
                            # 如果是数字，转换为字符串
                            c_value_processed = str(c_value_raw).strip()
                        
                        # 收集C列样本值（用于调试）
                        if c_value_processed and len(c_value_samples) < 10:
                            c_value_samples.add(c_value_processed)
                        
                        # 检查C列条件
                        should_modify = True
                        
                        if ENABLE_C_COLUMN_CHECK:
                            # 检查C列值是否在允许的列表中
                            if c_value_processed not in C_COLUMN_VALUES:
                                should_modify = False
                                skipped_count += 1
                                # 打印一些示例帮助调试（只打印前几个）
                                if skipped_count <= 5:
                                    print(f"    第{row_num}行：C列值为'{c_value_processed}'，不在允许列表中")
                        
                        if should_modify:
                            d_cell.value = "砖砌"  # 修改D列的值为"砖砌"
                            modified_count += 1
                            file_modified = True
                
                if ENABLE_C_COLUMN_CHECK:
                    print(f"  工作表 '{ws.title}': 修改了 {modified_count} 个单元格，跳过了 {skipped_count} 个")
                    if c_value_samples and modified_count == 0 and skipped_count > 0:
                        print(f"    此工作表中C列的样本值: {sorted(c_value_samples)}")
                else:
                    print(f"  工作表 '{ws.title}': 修改了 {modified_count} 个单元格")
                
                total_modified += modified_count
                total_skipped += skipped_count

            # 只有在有修改时才保存文件
            if file_modified:
                wb.save(file_path)
                print(f"  ✅ 文件已保存")
            else:
                print(f"  ⚠️  文件没有修改（没有找到匹配的单元格）")
                
        except Exception as e:
            print(f"  ❌ 处理文件时出错：{e}")

if files_processed == 0:
    print(f"\n⚠️  在文件夹 {folder_path} 中没有找到.xlsx文件")
else:
    print(f"\n✅ 处理完成！")
    print(f"总共处理了 {files_processed} 个文件")
    print(f"总共修改了 {total_modified} 个单元格")
    if ENABLE_C_COLUMN_CHECK:
        print(f"总共跳过了 {total_skipped} 个单元格（C列条件不匹配）")
        print(f"注：只修改了C列为以下值的行：{C_COLUMN_VALUES}")
    else:
        print("注：无条件修改了所有匹配的行")