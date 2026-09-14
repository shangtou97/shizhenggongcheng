# -*- coding: utf-8 -*-
import os
import pandas as pd
import re
import math

# ★★★ V32.3：新增“道路缺陷级别汇总”Sheet + 修正编号识别 + HS 识别 ★★★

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
    
    has_w = "W" in code_sanitized
    has_y = "Y" in code_sanitized
    has_yw = "YW" in code_sanitized
    has_wy = "WY" in code_sanitized
    has_hs = "HS" in code_sanitized
    has_ws = "WS" in code_sanitized
    has_ys = "YS" in code_sanitized
    
    if (has_ws and has_ys) or (has_ws and has_y) or (has_w and has_ys) or has_yw or has_wy or has_hs:
        return '雨污混流', code_sanitized
    if has_ws or has_w:
        return '污水', code_sanitized
    if has_ys or has_y:
        return '雨水', code_sanitized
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

def calculate_silt_volume(pipe_diameter, pipe_length):
    if pd.isna(pipe_diameter) or pd.isna(pipe_length) or pipe_length <= 0:
        return 0.0
    diameter_str = str(pipe_diameter).strip().upper()
    length = float(pipe_length)
    if '×' in diameter_str or '*' in diameter_str:
        sep = '×' if '×' in diameter_str else '*'
        parts = diameter_str.split(sep)
        if len(parts) == 2:
            try:
                w, h = float(parts[0])/1000, float(parts[1])/1000
                return round(0.2 * w * h * length, 6)
            except: return 0.0
        return 0.0
    else:
        try:
            d = float(diameter_str)
            coeff = 0.3 if d > 300 else 0.2
            return round(coeff * 3.14 * (d/2*0.001)**2 * length, 6)
        except: return 0.0

def process_excel_files(folder_path):
    summary, unrec_records, total_defect_summary, specific_defect_summary = [], [], {}, []
    pipe_diameter_summary = {pt: {} for pt in ['雨水','污水','雨污混流','未识别']}
    road_diameter_summary = []
    material_summary = {}
    # 新增：用于存储每条道路（文件）的级别汇总
    road_level_summary = []

    for fn in os.listdir(folder_path):
        if not fn.lower().endswith(('.xls','.xlsx')) or fn.startswith('~'): continue
        path = os.path.join(folder_path, fn)
        print(f'⚙️ 正在处理: {fn}')
        try:
            xls = pd.ExcelFile(path)
            sheet_to_read = next((s for s in xls.sheet_names if 'cctv' in s.lower() or '缺陷' in s), xls.sheet_names[0])
            df_probe = pd.read_excel(path, sheet_name=sheet_to_read, header=None, nrows=5)
            header_row = 0
            for i, v in df_probe[0].items():
                if pd.notna(v) and '序号' in str(v): 
                    header_row = i; break
            
            df = pd.read_excel(path, sheet_name=sheet_to_read, header=header_row)
            header = [str(h) for h in df.columns]

            # --- 强化版字段识别逻辑 ---
            pipe_code_col = next((c for c in header if ('编号' in c or '管段' in c) and '材质' not in c and '长度' not in c and '管径' not in c), '管段编号')
            mat_col = next((c for c in header if '材质' in c), None)
            if not mat_col and len(header) > 3: mat_col = header[3]
            
            col_map = {
                'pipe_code': pipe_code_col,
                'pipe_length': next((c for c in header if '管段长度' in c), None),
                'detect_length': next((c for c in header if '检测长度' in c), None),
                'struct': next((c for c in header if '结构' in c), '结构性缺陷'),
                'func': next((c for c in header if '功能' in c), '功能性缺陷'),
                'pipe_diameter': next((c for c in header if '管径' in c), None),
                'material': mat_col
            }
            print(f"  -> 识别到编号列: [{col_map['pipe_code']}], 材质列: [{col_map['material']}]")
            
        except Exception as e:
            print(f'❌ 读取失败 {fn}: {e}'); continue

        result, counts, defect_counter = init_result(), init_pipe_counts(), {}
        total_p_len, total_d_len, file_def_total = 0, 0, 0
        spec_def = {k: 0 for k in ["结构性缺陷（破裂）","结构性缺陷（变形）","结构性缺陷（腐蚀）","结构性缺陷（其他）",
                                   "功能性缺陷（沉积）","功能性缺陷（树根）","功能性缺陷（障碍物）","功能性缺陷（其他）"]}
        
        # 新增：初始化本文件的级别统计（不分雨污）
        current_road_levels = {
            '道路名称': fn,
            '1级结构性缺陷': 0, '2级结构性缺陷': 0, '3级结构性缺陷': 0, '4级结构性缺陷': 0,
            '1级功能性缺陷': 0, '2级功能性缺陷': 0, '3级功能性缺陷': 0, '4级功能性缺陷': 0
        }

        for _, row in df.iterrows():
            code = row.get(col_map['pipe_code'])
            ptype, sanitized = classify_pipe_type_v19(code)
            counts[f'{ptype}管段数量'] += 1
            if ptype == '未识别' and pd.notna(code):
                unrec_records.append({'文件名':fn, '原始管段编号':code, '净化后字符串':sanitized})
            
            p_len = pd.to_numeric(row.get(col_map['pipe_length']), errors='coerce') or 0
            d_len = pd.to_numeric(row.get(col_map['detect_length']), errors='coerce') or 0
            total_p_len += p_len; total_d_len += d_len
            counts[f'{ptype}管段长度(米)'] += p_len
            counts[f'{ptype}检测长度(米)'] += d_len
            
            used_len = d_len if d_len > 0 else p_len
            mat_val = str(row.get(col_map['material'])).strip() if pd.notna(row.get(col_map['material'])) else "未识别"
            
            if mat_val != "未识别":
                material_summary.setdefault(mat_val, {'数量':0, '管段长度(米)':0.0, '检测长度(米)':0.0, '淤泥量(立方)':0.0})
                material_summary[mat_val]['数量'] += 1
                material_summary[mat_val]['管段长度(米)'] += p_len
                material_summary[mat_val]['检测长度(米)'] += d_len

            if used_len > 0 and col_map['pipe_diameter'] and pd.notna(row.get(col_map['pipe_diameter'])):
                dia = str(row.get(col_map['pipe_diameter'])).strip()
                sv = calculate_silt_volume(dia, used_len)
                if mat_val in material_summary: material_summary[mat_val]['淤泥量(立方)'] += sv
                pipe_diameter_summary[ptype].setdefault(dia, {}).setdefault(mat_val, {'长度(米)': 0.0, '淤泥量(立方)': 0.0})
                pipe_diameter_summary[ptype][dia][mat_val]['长度(米)'] += used_len
                pipe_diameter_summary[ptype][dia][mat_val]['淤泥量(立方)'] += sv
                road_diameter_summary.append({'文件名':fn, '类型':ptype, '管径':dia, '材质':mat_val, '长度(米)':round(used_len,2), '淤泥量(立方)':round(sv,6)})

            struct, func = str(row.get(col_map['struct']) or ''), str(row.get(col_map['func']) or '')
            for lvl in range(1,5):
                s_count = count_defects(struct, lvl)
                f_count = count_defects(func, lvl)
                # 原逻辑统计（分雨污）
                result[f'{ptype}_结构_{lvl}级'] += s_count
                result[f'{ptype}_功能_{lvl}级'] += f_count
                # 新逻辑统计（按道路汇总级别）
                current_road_levels[f'{lvl}级结构性缺陷'] += s_count
                current_road_levels[f'{lvl}级功能性缺陷'] += f_count
            
            s_brk, s_def, s_cor = struct.count('破裂'), struct.count('变形'), struct.count('腐蚀')
            s_all = len(re.findall(r'\d级', struct))
            f_dep, f_rt, f_obs = func.count('沉积'), func.count('树根'), func.count('障碍物')
            f_all = len(re.findall(r'\d级', func))
            
            spec_def["结构性缺陷（破裂）"]+=s_brk; spec_def["结构性缺陷（变形）"]+=s_def; spec_def["结构性缺陷（腐蚀）"]+=s_cor
            spec_def["结构性缺陷（其他）"]+=s_all-(s_brk+s_def+s_cor)
            spec_def["功能性缺陷（沉积）"]+=f_dep; spec_def["功能性缺陷（树根）"]+=f_rt; spec_def["功能性缺陷（障碍物）"]+=f_obs
            spec_def["功能性缺陷（其他）"]+=f_all-(f_dep+f_rt+f_obs)
            file_def_total += (s_all + f_all)

            for d in re.findall(r'(\d级(?:,?[\u4e00-\u9fa5A-Za-z]+)+)', struct+func):
                k = re.sub(r'^\d+级,?','',d).strip()
                if k:
                    defect_counter[k] = defect_counter.get(k,0)+1
                    total_defect_summary.setdefault(k,{"total_count":0,"files":set()})
                    total_defect_summary[k]["total_count"]+=1; total_defect_summary[k]["files"].add(fn)

        desc, cnt = max(defect_counter.items(), key=lambda i:i[1]) if defect_counter else ('',0)
        summary.append({'文件名':fn, **counts, **result, '最高频缺陷(本文件)':desc, '最高频缺陷次数':cnt, '缺陷总数(本文件)':file_def_total, '总管段长度(米)':round(total_p_len,2), '总检测长度(米)':round(total_d_len,2)})
        specific_defect_summary.append({'文件名':fn, '管道总长度(米)':round(total_p_len,2), **spec_def})
        road_level_summary.append(current_road_levels)
        print(f'✅ 处理完成: {fn}')

    # 输出结果
    df_sum = pd.DataFrame(summary)
    df_unrec = pd.DataFrame(unrec_records)
    df_total_defects = pd.DataFrame([{"缺陷类型":k,"总出现次数":v["total_count"],"涉及文件数":len(v["files"])} for k,v in total_defect_summary.items()]).sort_values(by=['总出现次数','涉及文件数'],ascending=False) if total_defect_summary else pd.DataFrame(columns=["缺陷类型","总出现次数","涉及文件数"])
    df_diameter = pd.DataFrame([{'类型':pt, '管径':dia, '材质':mat, '长度(米)':round(v['长度(米)'],2), '淤泥量(立方)':round(v['淤泥量(立方)'],6)} for pt, d_data in pipe_diameter_summary.items() for dia, m_data in d_data.items() for mat, v in m_data.items()])
    if not df_diameter.empty: df_diameter.sort_values(by=['类型', '管径', '材质'], inplace=True)
    df_road = pd.DataFrame(road_diameter_summary).groupby(['文件名','类型','管径','材质']).agg({'长度(米)':'sum', '淤泥量(立方)':'sum'}).reset_index() if road_diameter_summary else pd.DataFrame(columns=['文件名','类型','管径','材质','长度(米)','淤泥量(立方)'])
    df_material = pd.DataFrame([{'材质名称':k, **v} for k,v in material_summary.items()]).sort_values(by='管段长度(米)', ascending=False) if material_summary else pd.DataFrame(columns=['材质名称','数量','管段长度(米)','检测长度(米)','淤泥量(立方)'])
    
    # 新增：道路级别汇总数据框
    df_road_levels = pd.DataFrame(road_level_summary)

    out = os.path.join(folder_path, '缺陷汇总表_v32.3_新增道路级别汇总.xlsx')
    with pd.ExcelWriter(out, engine='openpyxl') as w:
        df_sum.to_excel(w, sheet_name='各文件缺陷统计', index=False)
        df_road_levels.to_excel(w, sheet_name='道路缺陷级别汇总', index=False) # 新Sheet
        pd.DataFrame(specific_defect_summary).to_excel(w, sheet_name='特定缺陷汇总', index=False)
        df_total_defects.to_excel(w, sheet_name='所有文件缺陷排名', index=False)
        df_unrec.to_excel(w, sheet_name='未识别管段(诊断)', index=False)
        df_diameter.to_excel(w, sheet_name='管径长度统计', index=False)
        df_road.to_excel(w, sheet_name='道路管径长度统计', index=False)
        df_material.to_excel(w, sheet_name='管段材质统计', index=False)
    print(f'📊 汇总表已生成：{out}')

if __name__ == '__main__':
    # 请根据实际情况修改路径
    process_excel_files(r"E:\鹰潭报告\管段表统计管材管径米数市政\修改后")