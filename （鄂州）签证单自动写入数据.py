import os
import pandas as pd
from datetime import datetime
from copy import deepcopy
from decimal import Decimal, ROUND_DOWN
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_LINE_SPACING

def format_pipe_dia(dia, preserve_decimal=True):
    """格式化管径：纯数字加DN，保留原始小数格式"""
    if pd.isna(dia) or str(dia).strip() == "":
        return "未知管径"
    dia_str = str(dia).strip()
    if '*' in dia_str or '×' in dia_str:
        clean_dia = dia_str.replace('DN', '').replace('dn', '').strip()
        return f"DN{clean_dia}"
    else:
        clean_check = dia_str.replace('.', '', 1).replace('-', '', 1).replace('+', '', 1)
        if clean_check.isdigit():
            return f"DN{dia_str}"
        return dia_str

def safe_float_convert(val, row_idx=None, col_name=None, sheet_name=None, preserve_decimal=True):
    """安全地将数据转换为浮点数，用于数值累加计算"""
    if pd.isna(val) or str(val).strip() == "":
        return 0.0
    try:
        return float(str(val).strip())
    except ValueError:
        return 0.0

def format_length(value):
    """
    米数格式化逻辑：
    无论是整数还是小数，统一强制保留两位小数（如 30 -> 30.00，31.1 -> 31.10）。
    """
    if pd.isna(value) or value is None or str(value).strip() == "":
        return "0.00"
    try:
        val_float = float(value)
        return f"{val_float:.2f}"
    except (ValueError, TypeError):
        return str(value)

def format_silt(value):
    """
    淤泥量格式化逻辑：
    截断保留 3 位小数（不进行四舍五入，直接向下截断，如 0.1239 -> 0.123，31.1 -> 31.100）。
    """
    if pd.isna(value) or value is None or str(value).strip() == "":
        return "0.000"
    try:
        val_str = str(value).strip()
        # 转化为 Decimal 并使用 ROUND_DOWN 严格向零截断，避免浮点运算偏差
        d = Decimal(f"{float(val_str):.8f}")
        truncated = d.quantize(Decimal('0.001'), rounding=ROUND_DOWN)
        return f"{truncated:.3f}"
    except Exception:
        return "0.000"

def format_fullness(value):
    """充满度格式化逻辑：保持 2 位小数"""
    if pd.isna(value) or value is None or str(value).strip() == "":
        return "0.00"
    try:
        val_float = float(value)
        return f"{val_float:.2f}"
    except (ValueError, TypeError):
        return str(value)

def filter_by_date_mode(df, date_mode, single_date, start_date, end_date):
    """根据用户选择的日期模式，过滤 DataFrame 数据"""
    df['日期'] = pd.to_datetime(df['日期'], errors='coerce')
    df['日期_str'] = df['日期'].dt.strftime('%Y-%m-%d')
    if date_mode == "ALL":
        return df
    elif date_mode == "SINGLE":
        target_date = pd.to_datetime(single_date).strftime('%Y-%m-%d')
        return df[df['日期_str'] == target_date]
    elif date_mode == "RANGE":
        t_start = pd.to_datetime(start_date).strftime('%Y-%m-%d')
        t_end = pd.to_datetime(end_date).strftime('%Y-%m-%d')
        return df[(df['日期_str'] >= t_start) & (df['日期_str'] <= t_end)]
    return df

def update_cell_text_keep_format(cell, new_text):
    """更新单元格文本：严格单管段写入，保留原有字体和格式"""
    font_name = None
    font_size = None
    bold = None
    
    if cell.paragraphs and cell.paragraphs[0].runs:
        first_run = cell.paragraphs[0].runs[0]
        font_name = first_run.font.name
        font_size = first_run.font.size
        bold = first_run.bold
    
    cell.text = ""
    p = cell.paragraphs[0]
    run = p.add_run(new_text)
    
    if font_name:
        run.font.name = font_name
    if font_size:
        run.font.size = font_size
    if bold is not None:
        run.bold = bold

def append_second_page_content(template_doc, target_doc):
    """复制模板文档中第二页的所有内容，避免表格粘连问题"""
    template_body = template_doc._body._element
    tables = template_doc.tables
    if len(tables) < 2:
        return None
    
    second_table = tables[1]
    second_table_element = second_table._tbl
    
    body_elements = list(template_body)
    start_index = -1
    for i, element in enumerate(body_elements):
        if element is second_table_element:
            start_index = i
            break
    
    if start_index == -1:
        return None
    
    elements_to_copy = body_elements[start_index:]
    for element in elements_to_copy:
        new_element = deepcopy(element)
        target_doc._body._element.append(new_element)
    
    return target_doc.tables[len(tables):] if len(target_doc.tables) > len(tables) else []

def get_target_cell(table, row_idx, col_idx):
    """智能获取单元格：避开由于 Word 合并单元格导致的索引错位，确保第三列准确定位"""
    try:
        row = table.rows[row_idx]
        unique_cells = []
        for c in row.cells:
            if not unique_cells or c._tc is not unique_cells[-1]._tc:
                unique_cells.append(c)
        
        if col_idx < len(unique_cells):
            return unique_cells[col_idx]
        else:
            return row.cells[col_idx]
    except Exception:
        return table.cell(row_idx, col_idx)

def generate_visas_from_all_sheets(excel_path, template_path, output_dir, date_mode, single_date, start_date, end_date):
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
        print(f"📁 已确认输出目录: {output_dir}\n")
    
    try:
        excel_file = pd.ExcelFile(excel_path, engine='openpyxl')
    except Exception:
        excel_file = pd.ExcelFile(excel_path)
        
    all_sheets = excel_file.sheet_names
    base_required_columns = ['日期', '起始井管段编号', '终止井管段编号']
    total_files_generated = 0
    
    for sheet_name in all_sheets:
        print(f"\n==================================================")
        print(f"⏳ 正在扫描检查工作表 -> [{sheet_name}]")
        
        df = pd.read_excel(excel_path, sheet_name=sheet_name, dtype=str, keep_default_na=False)
        
        # 检查是否包含施工班组列
        team_col = None
        location_col = None
        
        # 查找施工班组列
        if '施工班组' in df.columns:
            team_col = '施工班组'
        elif '施工队伍' in df.columns:
            team_col = '施工队伍'
        
        # 查找位置列
        if '市政道路' in df.columns:
            location_col = '市政道路'
        elif '小区地块' in df.columns:
            location_col = '小区地块'
        
        if not location_col:
            print(f"⏩ 跳过工作表 [{sheet_name}]: 未找到位置列头。")
            continue
        
        if not team_col:
            print(f"⏩ 跳过工作表 [{sheet_name}]: 未找到施工班组列（施工班组/施工队伍）。")
            continue
            
        missing_cols = [col for col in base_required_columns if col not in df.columns]
        if missing_cols:
            print(f"⏩ 跳过工作表 [{sheet_name}]: 缺少关键共有列 {missing_cols}")
            continue
            
        valid_df = df.dropna(subset=['日期', location_col, team_col]).copy()
        valid_df = filter_by_date_mode(valid_df, date_mode, single_date, start_date, end_date)

        if '备注' in valid_df.columns:
            valid_df = valid_df[~valid_df['备注'].astype(str).str.contains('未做', na=False)]

        if valid_df.empty:
            print(f"⏩ 跳过工作表 [{sheet_name}]: 日期筛选后无有效数据。")
            continue
            
        # 按日期和施工班组分组
        groups = valid_df.groupby(['日期_str', team_col])
        print(f"📊 验证通过！[{sheet_name}] 使用表头 '{location_col}' 和 '{team_col}'，需生成 {len(groups)} 组记录：")
        
        for (date_str, team_name), group_df in groups:
            dt = datetime.strptime(date_str, '%Y-%m-%d')
            date_zh = dt.strftime('%Y年%m月%d日')
            date_short_zh = f"{dt.year}年{dt.month}月{dt.day}日"
            
            # 先遍历所有数据，筛选出有淤泥量的行
            temp_valid_rows = []
            for idx in group_df.index:
                excel_row_num = idx + 2 
                row_series = group_df.loc[idx]
                
                raw_silt = str(row_series.get('管段淤泥量(m³)', '')).strip()
                silt_vol = safe_float_convert(raw_silt, excel_row_num, '管段淤泥量(m³)', sheet_name)
                
                # 只保留有淤泥量的数据
                if silt_vol <= 0:
                    continue
                
                start_w = str(row_series.get('起始井管段编号', '未知井')).strip()
                end_w = str(row_series.get('终止井管段编号', '未知井')).strip()
                raw_dia = str(row_series.get('管径(mm)', '')).strip()
                raw_fullness = str(row_series.get('管段淤泥充满度(%)', '')).strip()
                raw_length = str(row_series.get('管长(m)', '')).strip()
                loc = str(row_series.get(location_col, '')).strip()
                
                dia = format_pipe_dia(raw_dia)
                fullness = safe_float_convert(raw_fullness, excel_row_num, '管段淤泥充满度(%)', sheet_name)
                length = safe_float_convert(raw_length, excel_row_num, '管长(m)', sheet_name)
                
                temp_valid_rows.append({
                    'start_w': start_w,
                    'end_w': end_w,
                    'dia': dia,
                    'fullness': fullness,
                    'length': length,
                    'silt_vol': silt_vol,
                    'location': loc
                })
            
            # 如果没有有淤泥量的数据，跳过该组
            if not temp_valid_rows:
                print(f"  ⏩ 跳过 [{date_str}] {team_name}: 无有效淤泥量数据")
                continue
            
            # 根据实际有淤泥量的数据，获取实际有淤泥量的位置列表（去重）
            valid_locations = list(set([r['location'] for r in temp_valid_rows if r['location']]))
            valid_locations = sorted(valid_locations)
            location_names = "、".join(valid_locations) if valid_locations else "未知位置"
            
            # 重新整理数据，只保留有淤泥量的
            valid_rows_data = temp_valid_rows
            
            total_silt = sum([r['silt_vol'] for r in valid_rows_data])
            total_length = sum([r['length'] for r in valid_rows_data])

            wells_start = [r['start_w'] for r in valid_rows_data]
            wells_end = [r['end_w'] for r in valid_rows_data]
            unique_wells = sorted(list(set(wells_start + wells_end)))
            wells_text = "，".join(unique_wells) + f"，共计：{len(unique_wells)}座井。"
            
            visa_content_lines = [f"签证内容：{date_short_zh}"]
            current_idx = 1
            visa_content_lines.append(f"{current_idx}.检查井检测内容：{wells_text}")
            
            for r_data in valid_rows_data:
                current_idx += 1
                start_w = r_data['start_w']
                end_w = r_data['end_w']
                dia = r_data['dia']
                fullness = r_data['fullness']
                length = r_data['length']
                silt_vol = r_data['silt_vol']
                loc = r_data['location']
                
                # 米数使用 format_length（强制两位小数 30.00）
                length_str = f"{format_length(length)}m"
                
                if fullness <= 0:
                    detail_str = f"{current_idx}.{loc}{start_w}-{end_w}清淤CCTV检测，管径{dia}，管段长度{length_str}，CCTV检测长度{length_str}。"
                else:
                    fullness_str = format_fullness(fullness)
                    # 淤泥量使用 format_silt（截断保留三位小数 0.000）
                    silt_str = f"{format_silt(silt_vol)}m³"
                    detail_str = f"{current_idx}.{loc}{start_w}-{end_w}清淤CCTV检测，管径{dia}，管内淤泥充满度为{fullness_str}%，管段长度{length_str}，CCTV检测长度{length_str}，淤泥量{silt_str}。"
                visa_content_lines.append(detail_str)
                
            # 汇总数据：米数保留 2 位小数，淤泥量截断保留 3 位小数
            total_length_str = format_length(total_length)
            total_silt_str = format_silt(total_silt)
            total_dump = total_silt * 1.25
            total_dump_str = format_silt(total_dump)
            
            visa_content_lines.extend([
                f"{current_idx + 1}.管道清淤检测共计{total_length_str}m，管道淤泥量总计{total_silt_str}m³。",
                f"{current_idx + 2}.有限空间作业1次。",
                f"{current_idx + 3}.安全投入：",
                f"  （1）交通疏导员：1名",
                f"  （2）安全导向牌（规格1.2m*0.5m）：2块",
                f"  （3）安全施工牌（规格1.2m*0.5m）：2块",
                f"  （4）锥型交通标：20个",
                f"  （5）锥型交通标拉杆：10个",
                f"  （6）有限空间作业设备1套（全身式安全带1套，长管式呼吸机1套，正压式呼吸器1套，安全三脚架1套，急救箱1套）",
                f"{current_idx + 4}.设备投入：轻型厢式货车1辆（5995*1880*2750mm），吸污车1台，面包车1台，潜水设备1套,",
                f"{current_idx + 5}.人员投入：管理1人，工人4人"
            ])
            final_visa_content_text = "\n".join(visa_content_lines)
            
            # --- 写入 Word 模板 ---
            doc = Document(template_path)
            
            for paragraph in doc.paragraphs:
                if "日  期：" in paragraph.text or "日  期" in paragraph.text:
                    label = "日  期：" if "日  期：" in paragraph.text else "日  期"
                    paragraph.text = ""
                    r = paragraph.add_run(label)
                    r2 = paragraph.add_run(f"\t{date_zh}")
            
            if doc.tables:
                first_table = doc.tables[0]
                for row in first_table.rows:
                    if len(row.cells) >= 2:
                        cell_label = row.cells[0].text.strip()
                        if "工程部位" in cell_label:
                            # 工程部位显示所有有淤泥量的位置名称
                            update_cell_text_keep_format(row.cells[1], f"（{location_names}）")
                        elif "签证内容" in cell_label:
                            update_cell_text_keep_format(row.cells[1], final_visa_content_text)

            if len(doc.tables) > 1:
                template_sub_table = doc.tables[1]
                
                all_text_items = []
                for r_item in valid_rows_data:
                    s_w = r_item['start_w']
                    e_w = r_item['end_w']
                    all_text_items.append(f"{s_w}-{e_w}清淤前")
                    all_text_items.append(f"{s_w}-{e_w}清淤后")
                    all_text_items.append(f"{e_w}-{s_w}清淤前")
                
                slots_per_table = [
                    (3, 1),
                    (3, 2),
                    (5, 1),
                    (5, 2)
                ]
                
                slots_count = len(slots_per_table)
                total_tables_needed = (len(all_text_items) + slots_count - 1) // slots_count
                
                template_doc = Document(template_path)
                
                while len(doc.tables) < total_tables_needed + 1:
                    append_second_page_content(template_doc, doc)
                
                for item_idx, text_val in enumerate(all_text_items):
                    table_idx = item_idx // slots_count + 1
                    slot_idx = item_idx % slots_count
                    
                    if table_idx < len(doc.tables):
                        current_table = doc.tables[table_idx]
                        r_idx, c_idx = slots_per_table[slot_idx]
                        target_cell = get_target_cell(current_table, r_idx, c_idx)
                        update_cell_text_keep_format(target_cell, text_val)

                for table_idx in range(1, len(doc.tables)):
                    current_table = doc.tables[table_idx]
                    for row in current_table.rows:
                        for cell in row.cells:
                            if "日  期" in cell.text and "日  期：" not in cell.text:
                                update_cell_text_keep_format(cell, f"日  期：{date_zh}")
                            elif "工程部位" in cell.text and len(row.cells) > 1:
                                update_cell_text_keep_format(row.cells[1], f"（{location_names}）")

            # 生成文件名：使用有淤泥量的位置名称组合，不包含施工班组
            clean_loc_name = str(location_names).replace('/', '_').replace('\\', '_')
            filename = f"[{sheet_name}]{date_str}_{clean_loc_name}_工程量签证单.docx"
            file_save_path = os.path.join(output_dir, filename)
            doc.save(file_save_path)
            total_files_generated += 1
            print(f"  ✅ 已生成: {filename}")

    print(f"\n==================================================")
    print(f"🎉 运行结束！本次共成功生成了 {total_files_generated} 份主表带精准附表的签证单。")

if __name__ == "__main__":
    EXCEL_FILE = r"E:\鄂州项目\鄂州清淤检测淤泥量单总计及信息9.12.xlsx"
    TEMPLATE_FILE = r"E:\鄂州项目\鄂州签证单\工程量签证单自动化模板.docx"
    OUTPUT_DIR = r"E:\鄂州项目\鄂州签证单\测试签证单"
    
    DATE_MODE = "SINGLE"  # ALL 所有  # SINGLE 单日  # RANGE 日期范围
    SINGLE_DATE_VAL = "2026-08-03"    
    START_DATE_VAL  = "2026-06-10"    
    END_DATE_VAL    = "2026-06-15"    
    
    generate_visas_from_all_sheets(
        EXCEL_FILE, TEMPLATE_FILE, OUTPUT_DIR, 
        date_mode=DATE_MODE, single_date=SINGLE_DATE_VAL, 
        start_date=START_DATE_VAL, end_date=END_DATE_VAL
    )