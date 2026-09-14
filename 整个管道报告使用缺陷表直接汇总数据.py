# -*- coding: utf-8 -*-
import os
import pandas as pd
import re
import math

def count_defects(text, level):
    if pd.isna(text) or not isinstance(text, str): 
        return 0
    normalized_text = str(text).replace('０','0').replace('１','1').replace('２','2').replace('３','3').replace('４','4')
    return normalized_text.count(f'{level}级')

def classify_pipe_type_v19(pipe_code):
    if pd.isna(pipe_code) or not str(pipe_code).strip():
        return '未识别', "输入为空"
    
    original_code = str(pipe_code)
    code_sanitized = re.sub(r'\s+','',original_code.upper())
    code_sanitized = re.sub(r'[～~—─]+','-',code_sanitized)
    
    # 方法1：原有的识别逻辑
    has_w = "W" in code_sanitized
    has_y = "Y" in code_sanitized
    has_yw = "YW" in code_sanitized
    has_ws = "WS" in code_sanitized
    has_ys = "YS" in code_sanitized
    
    if (has_ws and has_ys) or (has_ws and has_y) or (has_w and has_ys) or has_yw:
        return '雨污混流', code_sanitized
    if has_ws or has_w:
        return '污水', code_sanitized
    if has_ys or has_y:
        return '雨水', code_sanitized
    
    # 方法2：新增的井号识别逻辑
    # 查找数字前的两个字符来判断类型
    # 匹配模式：任意字符 + 数字（如：SGYYYS1~SGYYYS2 中的 YS1）
    pattern = r'([A-Z]{2})(\d+[A-Z]*\d*)'
    matches = re.findall(pattern, code_sanitized)
    
    for match in matches:
        prefix = match[0]  # 获取数字前的两个字符
        if prefix in ['YS', 'Y']:
            return '雨水', f"{code_sanitized}(YS/Y识别)"
        elif prefix in ['WS', 'W']:
            return '污水', f"{code_sanitized}(WS/W识别)"
        elif prefix == 'YW':
            return '雨污混流', f"{code_sanitized}(YW识别)"
    
    # 方法3：尝试从井号中提取类型信息
    # 匹配井号中的类型标识，如 SGYYYS1 中的 YYS
    type_patterns = [
        (r'YS\d', '雨水'),  # 包含YS+数字
        (r'WS\d', '污水'),  # 包含WS+数字
        (r'YW\d', '雨污混流'),  # 包含YW+数字
        (r'Y\d+[A-Z]*', '雨水'),  # Y开头+数字
        (r'W\d+[A-Z]*', '污水')   # W开头+数字
    ]
    
    for pattern, pipe_type in type_patterns:
        if re.search(pattern, code_sanitized):
            return pipe_type, f"{code_sanitized}(模式识别:{pattern})"
    
    return '未识别', code_sanitized

def init_result():
    types=['雨水','污水','雨污混流','未识别']
    cats=['结构','功能']
    levels=[1,2,3,4]
    return {f'{t}_{c}_{l}级':0 for t in types for c in cats for l in levels}

def init_pipe_counts():
    return {
        '雨水管段数量':0,'污水管段数量':0,'雨污混流管段数量':0,'未识别管段数量':0,
        '雨水管段长度(米)':0.0,'污水管段长度(米)':0.0,'雨污混流管段长度(米)':0.0,'未识别管段长度(米)':0.0,
        '雨水检测长度(米)':0.0,'污水检测长度(米)':0.0,'雨污混流检测长度(米)':0.0,'未识别检测长度(米)':0.0
    }

def extract_defect_descriptions(text):
    if pd.isna(text) or not isinstance(text,str): return []
    normalized=str(text).replace('０','0').replace('１','1').replace('２','2').replace('３','3').replace('４','4')
    return re.findall(r'(\d级(?:,?[\u4e00-\u9fa5A-Za-z]+)+)',normalized)

def process_single_excel_file(file_path):
    """处理单个EXCEL文件，按文件名分组统计"""
    print(f'⚙️ 正在处理文件: {os.path.basename(file_path)}')
    
    try:
        # 读取EXCEL文件
        df = pd.read_excel(file_path)
        
        # 检查必要的列是否存在
        required_columns = ['文件名', '管段编号', '管径', '管材', '管段长度', '检测长度', '结构性缺陷', '功能性缺陷']
        missing_columns = [col for col in required_columns if col not in df.columns]
        if missing_columns:
            print(f'❌ 文件缺少必要列: {missing_columns}')
            return [], [], [], []
            
    except Exception as e:
        print(f'❌ 无法读取文件: {e}')
        return [], [], [], []

    # 按文件名分组处理
    file_summaries = []
    specific_defect_summaries = []
    all_diameter_data = {}
    all_unrecognized_records = []
    
    # 获取所有唯一的文件名
    unique_filenames = df['文件名'].unique()
    
    for filename in unique_filenames:
        print(f'  📄 处理文件名: {filename}')
        
        # 筛选当前文件名的数据
        file_data = df[df['文件名'] == filename]
        
        result, counts, defect_counter = init_result(), init_pipe_counts(), {}
        total_pipe_length, total_inspect_length, file_defect_total = 0, 0, 0
        specific_defects = {
            "结构性缺陷（破裂）":0,"结构性缺陷（变形）":0,"结构性缺陷（腐蚀）":0,"结构性缺陷（其他）":0,
            "功能性缺陷（沉积）":0,"功能性缺陷（树根）":0,"功能性缺陷（障碍物）":0,"功能性缺陷（其他）":0
        }
        
        # 当前文件的管径数据
        diameter_data = {}
        unrecognized_records = []

        for _, row in file_data.iterrows():
            code = row['管段编号']
            diameter = row['管径']
            material = row['管材']
            pipe_len = pd.to_numeric(row['管段长度'], errors='coerce') or 0
            inspect_len = pd.to_numeric(row['检测长度'], errors='coerce') or 0
            struct_defects = str(row['结构性缺陷']) if pd.notna(row['结构性缺陷']) else ''
            func_defects = str(row['功能性缺陷']) if pd.notna(row['功能性缺陷']) else ''
            
            # 分类管道类型
            ptype, sanitized = classify_pipe_type_v19(code)
            
            # 按照要求：未识别管段放入雨水管段数据中统计
            if ptype == '未识别':
                ptype_for_count = '雨水'
                if pd.notna(code):
                    unrecognized_records.append({
                        '文件名': filename,
                        '原始管段编号': code,
                        '净化后字符串': sanitized,
                        '处理方式': '归入雨水统计'
                    })
            else:
                ptype_for_count = ptype
            
            # 统计管段数量和长度
            counts[f'{ptype_for_count}管段数量'] += 1
            counts[f'{ptype_for_count}管段长度(米)'] += pipe_len
            counts[f'{ptype_for_count}检测长度(米)'] += inspect_len
            
            total_pipe_length += pipe_len
            total_inspect_length += inspect_len
            
            # 统计缺陷
            file_defect_total += len(re.findall(r'\d级', struct_defects)) + len(re.findall(r'\d级', func_defects))
            for lvl in range(1,5):
                result[f'{ptype_for_count}_结构_{lvl}级'] += count_defects(struct_defects, lvl)
                result[f'{ptype_for_count}_功能_{lvl}级'] += count_defects(func_defects, lvl)
            
            # 统计特定缺陷
            struct_break, struct_deform, struct_corr = struct_defects.count('破裂'), struct_defects.count('变形'), struct_defects.count('腐蚀')
            total_struct = len(re.findall(r'\d级', struct_defects))
            func_dep, func_root, func_obs = func_defects.count('沉积'), func_defects.count('树根'), func_defects.count('障碍物')
            total_func = len(re.findall(r'\d级', func_defects))
            
            specific_defects["结构性缺陷（破裂）"] += struct_break
            specific_defects["结构性缺陷（变形）"] += struct_deform
            specific_defects["结构性缺陷（腐蚀）"] += struct_corr
            specific_defects["结构性缺陷（其他）"] += total_struct - (struct_break + struct_deform + struct_corr)
            specific_defects["功能性缺陷（沉积）"] += func_dep
            specific_defects["功能性缺陷（树根）"] += func_root
            specific_defects["功能性缺陷（障碍物）"] += func_obs
            specific_defects["功能性缺陷（其他）"] += total_func - (func_dep + func_root + func_obs)

            # 按管径统计
            diameter_key = f"{filename}_{ptype_for_count}_{diameter}"
            if diameter_key not in diameter_data:
                diameter_data[diameter_key] = {
                    '文件名': filename,
                    '类型': ptype_for_count,
                    '管径': diameter,
                    '管段长度(米)': 0,
                    '检测长度(米)': 0,
                    '结构性缺陷总数': 0,
                    '功能性缺陷总数': 0
                }
            
            diameter_data[diameter_key]['管段长度(米)'] += pipe_len
            diameter_data[diameter_key]['检测长度(米)'] += inspect_len
            diameter_data[diameter_key]['结构性缺陷总数'] += total_struct
            diameter_data[diameter_key]['功能性缺陷总数'] += total_func

            # 缺陷描述统计
            for d in extract_defect_descriptions(struct_defects + func_defects):
                k = re.sub(r'^\d+级,?', '', d).strip()
                if k:
                    defect_counter[k] = defect_counter.get(k, 0) + 1

        # 准备文件汇总数据
        file_summary = {
            '文件名': filename,
            **counts,
            **result,
            '最高频缺陷(本文件)': max(defect_counter.items(), key=lambda i:i[1])[0] if defect_counter else '',
            '最高频缺陷次数': max(defect_counter.values()) if defect_counter else 0,
            '缺陷总数(本文件)': file_defect_total,
            '总管段长度(米)': round(total_pipe_length, 2),
            '总检测长度(米)': round(total_inspect_length, 2)
        }
        
        specific_defect_summary = {
            '文件名': filename,
            '管道总长度(米)': round(total_pipe_length, 2),
            **specific_defects
        }
        
        file_summaries.append(file_summary)
        specific_defect_summaries.append(specific_defect_summary)
        all_unrecognized_records.extend(unrecognized_records)
        
        # 合并管径数据
        for key, data in diameter_data.items():
            all_diameter_data[key] = data

    return file_summaries, specific_defect_summaries, all_diameter_data, all_unrecognized_records

def process_excel_files(folder_path):
    """处理文件夹中的所有EXCEL文件"""
    all_summaries = []
    all_specific_defects = []
    all_diameter_data = {}
    all_unrecognized = []
    
    total_defect_summary = {}

    for fn in os.listdir(folder_path):
        if not fn.lower().endswith(('.xls', '.xlsx')) or fn.startswith('~'):
            continue
            
        file_path = os.path.join(folder_path, fn)
        file_summaries, specific_defects, diameter_data, unrecognized = process_single_excel_file(file_path)
        
        all_summaries.extend(file_summaries)
        all_specific_defects.extend(specific_defects)
        all_unrecognized.extend(unrecognized)
        
        # 合并管径数据
        for key, data in diameter_data.items():
            all_diameter_data[key] = data

    # 创建DataFrame
    df_sum = pd.DataFrame(all_summaries)
    df_specific = pd.DataFrame(all_specific_defects)
    df_unrec = pd.DataFrame(all_unrecognized, columns=['文件名','原始管段编号','净化后字符串','处理方式'])
    
    # 管径统计DataFrame
    diameter_records = []
    for key, data in all_diameter_data.items():
        diameter_records.append({
            '文件名': data['文件名'],
            '类型': data['类型'],
            '管径': data['管径'],
            '管段长度(米)': round(data['管段长度(米)'], 2),
            '检测长度(米)': round(data['检测长度(米)'], 2),
            '结构性缺陷总数': data['结构性缺陷总数'],
            '功能性缺陷总数': data['功能性缺陷总数']
        })
    df_diameter = pd.DataFrame(diameter_records)
    
    # 按文件名、类型和管径排序
    df_diameter = df_diameter.sort_values(['文件名', '类型', '管径'])

    # 输出文件
    out = os.path.join(folder_path, '管道缺陷汇总统计.xlsx')
    with pd.ExcelWriter(out, engine='openpyxl') as w:
        df_sum.to_excel(w, sheet_name='各文件缺陷统计', index=False)
        df_specific.to_excel(w, sheet_name='特定缺陷汇总', index=False)
        df_diameter.to_excel(w, sheet_name='管径分类统计', index=False)
        df_unrec.to_excel(w, sheet_name='未识别管段', index=False)

    print(f'📊 汇总表已生成：{out}')
    print(f'📁 共处理 {len(all_summaries)} 个文件名')
    print(f'📏 管径分类统计: {len(df_diameter)} 条记录')
    print(f'🔍 未识别管段数量: {len(df_unrec)} 条')

if __name__ == '__main__':
    folder = r"E:\管道报告3\所有市政管道报告\市政管道报告按流域区分\清溪流域"
    process_excel_files(folder)