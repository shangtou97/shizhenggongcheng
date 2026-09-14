import openpyxl
import pandas as pd
import numpy as np
import os

# ================= 用户可修改的路径配置 =================
source_file = r"E:\测试文件\新建 XLSX 工作表.xlsx"  # 源数据文件路径
target_file = r"E:\测试文件\缺陷图片汇总.xlsx"  # 需要更新的目标文件路径
# 分隔符 - 用于分隔多个缺陷描述和建议
SEPARATOR = "；"  # 可以使用分号或其他符号，建议使用中文分号
# ====================================================

def clean_pipe_id(pipe_id):
    """清理管段编号：转为字符串并去除空格"""
    return str(pipe_id).strip().replace(' ', '') if pipe_id else ""

def process_source_file(file_path):
    """处理源文件，正确处理合并单元格并返回映射字典"""
    print(f"正在处理源文件: {file_path}")
    
    wb = openpyxl.load_workbook(file_path)
    ws = wb.active
    
    # 获取所有合并单元格
    merged_ranges = list(ws.merged_cells.ranges)
    
    # 创建字典存储管段编号映射
    pipe_id_map = {}
    
    # 首先处理合并单元格的管段编号
    for merged_range in merged_ranges:
        # 只处理B列（索引2）的合并单元格
        if merged_range.min_col == 2 and merged_range.max_col == 2:
            top_left_value = ws.cell(merged_range.min_row, 2).value
            cleaned_value = clean_pipe_id(top_left_value)
            
            # 填充合并区域的所有单元格
            for row in range(merged_range.min_row, merged_range.max_row + 1):
                pipe_id_map[row] = cleaned_value
    
    # 收集所有数据
    data = []
    for row_idx in range(2, ws.max_row + 1):  # 从第2行开始（跳过标题行）
        # 获取管段编号（优先从合并单元格映射中获取）
        if row_idx in pipe_id_map:
            pipe_id = pipe_id_map[row_idx]
        else:
            pipe_id = clean_pipe_id(ws.cell(row_idx, 2).value)  # B列
        
        # 获取缺陷描述和修复建议
        defect_desc = ws.cell(row_idx, 11).value  # K列
        repair_advice = ws.cell(row_idx, 12).value  # L列
        
        if pipe_id:  # 只处理有管段编号的行
            data.append({
                'pipe_id': pipe_id,
                'defect_desc': str(defect_desc) if defect_desc else "",
                'repair_advice': str(repair_advice) if repair_advice else ""
            })
    
    print(f"成功读取 {len(data)} 行数据")
    
    # 按管段分组，合并多个缺陷描述和修复建议
    grouped_data = {}
    for item in data:
        pipe_id = item['pipe_id']
        if pipe_id not in grouped_data:
            grouped_data[pipe_id] = {
                'defect_descs': [],
                'repair_advices': []
            }
        
        if item['defect_desc']:
            grouped_data[pipe_id]['defect_descs'].append(item['defect_desc'])
        if item['repair_advice']:
            grouped_data[pipe_id]['repair_advices'].append(item['repair_advice'])
    
    # 创建最终映射字典
    pipe_mapping = {}
    for pipe_id, values in grouped_data.items():
        defect_desc = SEPARATOR.join(values['defect_descs'])
        repair_advice = SEPARATOR.join(values['repair_advices'])
        
        pipe_mapping[pipe_id] = {
            'defect_desc': defect_desc,
            'repair_advice': repair_advice
        }
    
    print(f"成功处理 {len(pipe_mapping)} 个管段")
    return pipe_mapping

try:
    # 处理源文件并获取映射
    pipe_mapping = process_source_file(source_file)
    
    print("正在更新目标文件...")
    # 使用openpyxl打开目标文件（保留所有格式）
    wb = openpyxl.load_workbook(target_file)
    ws = wb.active
    
    # 定义列位置（基于Excel列字母）
    pipe_col = 'C'  # 管段编号列 (C列)
    defect_col = 'H'  # 缺陷描述列 (H列)
    repair_col = 'I'  # 修复建议列 (I列)
    
    updated_count = 0
    
    # 从第2行开始遍历（假设第1行是标题）
    for row_idx in range(2, ws.max_row + 1):
        # 获取管段编号
        pipe_cell = ws[f"{pipe_col}{row_idx}"]
        pipe_id = clean_pipe_id(pipe_cell.value)
        
        if pipe_id and pipe_id in pipe_mapping:
            # 获取映射数据
            data = pipe_mapping[pipe_id]
            
            # 更新缺陷描述单元格
            ws[f"{defect_col}{row_idx}"].value = data['defect_desc']
            
            # 更新修复建议单元格
            ws[f"{repair_col}{row_idx}"].value = data['repair_advice']
            
            updated_count += 1
    
    print(f"成功更新 {updated_count} 条记录")
    
    # 保存文件（保留所有格式）
    wb.save(target_file)
    print(f"文件已成功更新并保存: {target_file}")
    print("所有格式、图片和样式均被保留")
    print(f"多个缺陷使用 '{SEPARATOR}' 分隔")

except FileNotFoundError:
    print(f"错误: 文件未找到，请检查路径是否正确")
    print(f"源文件路径: {source_file}")
    print(f"目标文件路径: {target_file}")
except Exception as e:
    print(f"处理过程中出错: {str(e)}")
    import traceback
    traceback.print_exc()