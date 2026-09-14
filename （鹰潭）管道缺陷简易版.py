# -*- coding: UTF-8 -*-
import os
import re
import openpyxl
import pandas as pd  # 引入 pandas 读取全量管线底账
import ezdxf
from ezdxf.math import Vec2
import glob

# --- 日志记录模块 ---
def log_info(msg):
    print(f"✅ {msg}")

def log_error(msg):
    print(f"❌ {msg}")

def log_debug(msg):
    print(f"🔍 {msg}")

def log_warning(msg):
    print(f"⚠️ {msg}")

# --- 数据处理模块 ---
def is_valid_defect(desc):
    desc_str = str(desc).strip() if desc else ""
    if desc_str in ["/", "\\", "", "--", "无异常"]:
        return False
    if not re.search(r'[\u4e00-\u9fa5a-zA-Z0-9]', desc_str):
        return False
    return True

def read_well_coordinates(excel_path):
    log_info("读取井号坐标...")
    try:
        wb = openpyxl.load_workbook(excel_path)
        ws = wb.active
        coords = {}
        for row in ws.iter_rows(min_row=2):
            try:
                x = float(row[0].value or 0)
                y = float(row[1].value or 0)
                well = str(row[3].value).strip().upper() if row[3].value else ""
                if well:
                    coords[well] = Vec2(x, y)
            except (ValueError, TypeError) as e:
                log_error(f"读取坐标行失败: {e} - 行数据: {[cell.value for cell in row]}")
        log_info(f"共加载 {len(coords)} 个井号坐标。")
        return coords
    except FileNotFoundError:
        log_error(f"坐标文件不存在: {excel_path}")
        return None
    except Exception as e:
        log_error(f"读取坐标文件时发生未知错误: {e}")
        return None

def load_all_design_lines(excel_path):
    """直接读取 _XYZ.xlsx 里的 LINE 账本，获取全量设计管线"""
    log_info("正在读取全量管线设计底账...")
    all_lines = []
    try:
        df_line = pd.read_excel(excel_path, sheet_name='LINE')
        s_col, e_col = df_line.columns[0], df_line.columns[1]
        for _, row in df_line.iterrows():
            sid = str(row[s_col]).strip().upper()
            eid = str(row[e_col]).strip().upper()
            if not sid or not eid or sid == 'NAN' or eid == 'NAN' or sid == eid:
                continue
            segment = tuple(sorted([sid, eid])) # 排序保证唯一性
            all_lines.append({
                "segment": segment,
                "material": str(row.get('管材', '未知')).strip(),
                "diameter": str(row.get('管径', '未知')).strip()
            })
        return all_lines
    except Exception as e:
        log_error(f"读取全量设计管线 LINE 失败: {e}")
        return []

def extract_multiple_defects(desc):
    defects = []
    if not desc:
        return defects

    parts = re.split(r"[。；;]", desc)
    for part in parts:
        part = part.strip()
        if not part:
            continue

        m_range = re.search(r'(\d+\.?\d*)\s*-\s*(\d+\.?\d*)\s*(?:m|米)?处?\s*(.*)', part)
        if m_range:
            d1 = float(m_range.group(1))
            d2 = float(m_range.group(2))
            dist = (d1 + d2) / 2
            core = m_range.group(3).strip()
            simplified = f"{d1}-{d2}m {core}"
            defects.append((dist, simplified))
            continue

        m_single = re.search(r'(\d+\.?\d*)\s*(?:m|米)?处?\s*(.*)', part)
        if m_single:
            dist = float(m_single.group(1))
            core = m_single.group(2).strip()
            simplified = f"{m_single.group(1)}m {core}"
            defects.append((dist, simplified))
            continue
            
        defects.append((-1, part))
    return defects

def read_pipe_defects_and_segments(excel_path):
    """读取管段信息和管段缺陷信息（第一张Sheet）"""
    log_info("正在读取管段信息...")
    try:
        wb = openpyxl.load_workbook(excel_path)
        ws = wb.worksheets[0]
        defects = []
        pipe_segments = set()
        multi_segments = []
        
        for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
            pair = str(row[1].value).strip().upper() if row[1].value else ""
            if "～" not in pair:
                continue
            
            wells = pair.split("～")
            if len(wells) > 2:
                multi_segments.append({
                    "full_connection": pair,
                    "wells": wells,
                    "row_index": row_idx
                })
                log_warning(f"第{row_idx}行发现多段连接: {pair}，已跳过检查")
                continue
            
            pair = pair.replace(" ", "")
            from_well, to_well = pair.split("～")
            segment = tuple(sorted([from_well, to_well]))
            pipe_segments.add(segment)

            structural_desc = str(row[6].value).strip() if row[6].value else ""
            functional_desc = str(row[7].value).strip() if row[7].value else ""
            remark_desc = str(row[8].value).strip() if len(row) > 8 and row[8].value else ""

            all_defects = []
            is_struct = is_valid_defect(structural_desc)
            is_func = is_valid_defect(functional_desc)

            if is_struct:
                all_defects += extract_multiple_defects(structural_desc)
            if is_func:
                all_defects += extract_multiple_defects(functional_desc)

            for dist, clean_desc in all_defects:
                if not clean_desc: 
                    continue
                defects.append({
                    "from": from_well,
                    "to": to_well,
                    "desc": clean_desc,
                    "distance": dist,
                    "is_remark": False
                })
            
            if is_valid_defect(remark_desc):
                defects.append({
                    "from": from_well,
                    "to": to_well,
                    "desc": remark_desc,
                    "distance": -1,
                    "is_remark": True
                })
        
        log_info(f"共提取 {len(defects)} 条管段有效标注信息")
        return defects, list(pipe_segments), multi_segments
    except Exception as e:
        log_error(f"读取管段缺陷时发生错误: {e}")
        return None, None, None

def read_well_defects(excel_path):
    """读取Sheet2中检查井的内外缺陷状态，并检查矛盾"""
    log_info("正在读取 Sheet2 检查井内外缺陷信息并校验内部状态...")
    well_defects = {}
    conflict_wells = []
    
    try:
        wb = openpyxl.load_workbook(excel_path)
        if len(wb.worksheets) < 2:
            log_warning("未发现 Sheet2，跳过读取井缺陷。")
            return well_defects, conflict_wells
        
        ws = wb.worksheets[1]
        for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
            if len(row) < 2 or not row[1].value:
                continue
                
            well_name = str(row[1].value).strip().upper()
            ext_desc = str(row[7].value).strip() if len(row) > 7 and row[7].value else ""
            int_desc = str(row[8].value).strip() if len(row) > 8 and row[8].value else ""
            
            clean_int_desc = int_desc.replace(" ", "")
            if "无异常" in clean_int_desc and len(clean_int_desc) > 3:
                log_error(f"第{row_idx}行井号【{well_name}】内部缺陷数据矛盾（已忽略此井标注）: '{int_desc}'")
                conflict_wells.append([well_name, row_idx, int_desc, "内部缺陷同时存在'无异常'与其他具体缺陷描述"])
                continue

            valid_parts = []
            if is_valid_defect(ext_desc):
                valid_parts.append(f"外部缺陷:{ext_desc}")
            if is_valid_defect(int_desc):
                valid_parts.append(f"内部缺陷:{int_desc}")
                
            if valid_parts:
                combined_desc = "  ".join(valid_parts)
                well_defects[well_name] = combined_desc
                
        log_info(f"从 Sheet2 共提取出 {len(well_defects)} 个检查井的有效缺陷描述，发现 {len(conflict_wells)} 个矛盾井。")
        return well_defects, conflict_wells
    except Exception as e:
        log_error(f"读取 Sheet2 检查井缺陷失败: {e}")
        return well_defects, conflict_wells

# --- 标注辅助工具 ---
def calculate_text_rect(pos, width, height):
    return (pos.x, pos.y - height, pos.x + width, pos.y)

def is_overlapping(rect, areas):
    x_min, y_min, x_max, y_max = rect
    for ax_min, ay_min, ax_max, ay_max in areas:
        if not (x_max < ax_min or x_min > ax_max or y_max < ay_min or y_min > ay_max):
            return True
    return False

def has_pipe_connection(msp, start, end, tolerance=0.8):
    for e in msp.query('LINE'):
        p1 = Vec2(e.dxf.start)
        p2 = Vec2(e.dxf.end)
        if (p1.isclose(start, abs_tol=tolerance) and p2.isclose(end, abs_tol=tolerance)) or \
           (p1.isclose(end, abs_tol=tolerance) and p2.isclose(start, abs_tol=tolerance)):
            return True
    return False

# --- 标注核心主控程序 ---
def annotate_pipe_defects(dxf_path, output_path, well_coords, defects, pipe_segments, well_defects, all_design_lines):
    if not os.path.exists(dxf_path):
        log_error(f"CAD 文件不存在: {dxf_path}")
        return [], [], []

    log_info(f"加载 CAD 文件: {dxf_path}")
    try:
        doc = ezdxf.readfile(dxf_path)
        msp = doc.modelspace()
    except Exception as e:
        log_error(f"加载CAD文件失败: {e}")
        return [], [], []

    font_name = "SimSun"
    if font_name not in doc.styles:
        try:
            doc.styles.new(font_name, dxfattribs={'font': 'simsun.ttf'})
        except Exception as e:
            log_error(f"加载字体失败: {e}")
            font_name = "Standard"

    used_text_areas = []
    results = []
    connection_results = []
    untested_results = [] 
    text_height = 0.5
    global_idx = 0

    # 【优化与修复】提取全量设计管线 Set 集合用于高效率的差集/包含校验
    design_set = {line["segment"] for line in all_design_lines}
    # 【优化】引入 CAD 连线缓存，避免大图纸重复遍历检索，提升运行效率
    cad_conn_cache = {}

    # ===== 1. 管段缺陷与I列备注标注 =====
    for defect in defects:
        f = defect["from"]
        t = defect["to"]
        desc_full = defect["desc"]
        dist = defect["distance"]
        is_remark = defect.get("is_remark", False)

        if f not in well_coords or t not in well_coords:
            results.append([f"线:{f}", t, desc_full, "图上无井号", ""])
            continue

        start, end = well_coords[f], well_coords[t]
        line_vec = end - start
        if line_vec.magnitude == 0:
            results.append([f"线:{f}", t, desc_full, "起点终点重合", ""])
            continue

        # 🔍【核心修复逻辑】判定该连接线是否属于“孤儿数据”
        seg_key = tuple(sorted([f, t]))
        if seg_key not in cad_conn_cache:
            cad_conn_cache[seg_key] = has_pipe_connection(msp, start, end)
        
        has_cad_line = cad_conn_cache[seg_key]
        in_design_ledger = seg_key in design_set

        # 如果图纸上没连线，同时设计底账里也没有这段设计，直接拒绝标注并记录原因
        if not has_cad_line and not in_design_ledger:
            results.append([f, t, desc_full, "未标注", "图纸无连接线且底账无设计管线"])
            continue

        if is_remark:
            layer_name = "特殊情况"
            color = 7
            defect_point = start + line_vec.normalize() * (line_vec.magnitude / 2)
            text = desc_full 
        else:
            well_flag = (f + t).upper()
            if "YS" in well_flag:
                layer_name = "雨水缺陷（小区）"
                color = 5
            elif "WS" in well_flag:
                layer_name = "污水缺陷（小区）"
                color = 1
            else:
                layer_name = "未分类缺陷"
                color = 7

            if dist < 0 or dist > line_vec.magnitude:
                defect_point = start + line_vec.normalize() * (line_vec.magnitude / 2)
            else:
                defect_point = start + line_vec.normalize() * dist
            
            text = f"{f}～{t}  {desc_full}"

        char_width = text_height * 0.3
        text_len = len(text.encode('gbk')) * char_width / 2

        base_length, max_extension, step = 2, 10, 1.5
        final_p2, final_p3, final_text_pos = None, None, None

        for extra in [0.0] + [i * step for i in range(1, int((max_extension - base_length) / step) + 1)]:
            length = base_length + extra
            p2 = defect_point + Vec2(1, 1).normalize() * length
            p3 = Vec2(p2.x + max(4, text_len), p2.y)
            text_pos = Vec2(p2.x, p2.y + text_height * 1.5)
            rect = calculate_text_rect(text_pos, text_len, text_height)
            final_p2, final_p3, final_text_pos = p2, p3, text_pos
            if not is_overlapping(rect, used_text_areas):
                used_text_areas.append(rect)
                break

        unique_block_name = f"缺陷_线_{f}～{t}_{global_idx:04d}"
        global_idx += 1
        
        block = doc.blocks.new(name=unique_block_name)
        block.add_line(Vec2(0, 0), final_p2 - defect_point, dxfattribs={'layer': layer_name, 'color': color})
        block.add_line(final_p2 - defect_point, final_p3 - defect_point, dxfattribs={'layer': layer_name, 'color': color})
        block.add_blockref(unique_block_name, defect_point, dxfattribs={'layer': layer_name, 'color': color})
        block.add_mtext(text, dxfattribs={
            'insert': final_text_pos - defect_point,
            'char_height': text_height,
            'style': font_name,
            'layer': layer_name,
            'color': color,
            'attachment_point': 1
        })
        msp.add_blockref(unique_block_name, defect_point, dxfattribs={'layer': layer_name, 'color': color})
        results.append([f, t, desc_full, "已标注", "I列备注" if is_remark else f"图层:{layer_name}"])

    # ===== 2. Sheet2 检查井内外缺陷标注 =====
    for well_name, well_desc in well_defects.items():
        if well_name not in well_coords:
            results.append([well_name, "", well_desc, "图上无井号", "Sheet2井缺陷"])
            continue
            
        defect_point = well_coords[well_name]
        layer_name = "特殊情况"
        color = 7
        
        text = f"{well_name}  {well_desc}"
        char_width = text_height * 0.3
        text_len = len(text.encode('gbk')) * char_width / 2
        
        base_length, max_extension, step = 2, 10, 1.5
        final_p2, final_p3, final_text_pos = None, None, None

        for extra in [0.0] + [i * step for i in range(1, int((max_extension - base_length) / step) + 1)]:
            length = base_length + extra
            p2 = defect_point + Vec2(-1, 1).normalize() * length
            p3 = Vec2(p2.x + max(4, text_len), p2.y)
            text_pos = Vec2(p2.x, p2.y + text_height * 1.5)
            rect = calculate_text_rect(text_pos, text_len, text_height)
            final_p2, final_p3, final_text_pos = p2, p3, text_pos
            if not is_overlapping(rect, used_text_areas):
                used_text_areas.append(rect)
                break

        unique_block_name = f"缺陷_井_{well_name}"
        if unique_block_name in doc.blocks:
            unique_block_name = f"缺陷_井_{well_name}_{global_idx:04d}"
            global_idx += 1

        block = doc.blocks.new(name=unique_block_name)
        block.add_line(Vec2(0, 0), final_p2 - defect_point, dxfattribs={'layer': layer_name, 'color': color})
        block.add_line(final_p2 - defect_point, final_p3 - defect_point, dxfattribs={'layer': layer_name, 'color': color})
        block.add_mtext(text, dxfattribs={
            'insert': final_text_pos - defect_point,
            'char_height': text_height,
            'style': font_name,
            'layer': layer_name,
            'color': color,
            'attachment_point': 1
        })
        msp.add_blockref(unique_block_name, defect_point, dxfattribs={'layer': layer_name, 'color': color})
        results.append([well_name, "检查井", well_desc, "已标注", "来自Sheet2井缺陷"])

    # ===== 3. 连接关系检查 =====
    log_info("开始检查标准管段连接关系...")
    DETECTED_LAYER = "已检测管段"
    DETECTED_COLOR = 1
    if DETECTED_LAYER not in doc.layers:
        doc.layers.new(name=DETECTED_LAYER, dxfattribs={'color': DETECTED_COLOR})

    detected_set = set(pipe_segments)

    for segment in pipe_segments:
        well1, well2 = segment
        if well1 not in well_coords or well2 not in well_coords:
            connection_results.append([well1, well2, "跳过", "井号坐标缺失"])
            continue

        start = well_coords[well1]
        end = well_coords[well2]
        
        # 【优化】直接复用前方的 CAD 缓存数据，大幅缩减运行耗时
        if segment in cad_conn_cache:
            has_conn = cad_conn_cache[segment]
        else:
            has_conn = has_pipe_connection(msp, start, end)
            cad_conn_cache[segment] = has_conn

        if not has_conn:
            connection_results.append([well1, well2, "缺失", "CAD图纸上未找到连接线"])
        else:
            connection_results.append([well1, well2, "正常", ""])
            msp.add_line(start, end, dxfattribs={'layer': DETECTED_LAYER, 'color': DETECTED_COLOR})

    # ===== 4. 纯数据求差集，寻找未检测管段 =====
    for line_info in all_design_lines:
        seg = line_info["segment"]
        if seg not in detected_set:
            untested_results.append([seg[0], seg[1], line_info["material"], line_info["diameter"], "图纸上有此设计管线，但无检测数据"])

    doc.saveas(output_path)
    return results, connection_results, untested_results

# --- 报告生成模块 ---
def generate_report(results, connection_results, multi_segments, conflict_wells, untested_results, output_path):
    wb = openpyxl.Workbook()
    
    ws1 = wb.active
    ws1.title = "缺陷标注报告"
    ws1.append(["起始井/井号", "结束井", "缺陷描述", "标注状态", "备注"])
    for r in results:
        ws1.append(r)
    
    ws2 = wb.create_sheet("管段连接报告")
    ws2.append(["井号1", "井号2", "连接状态", "备注"])
    for r in connection_results:
        ws2.append(r)
        
    ws_un = wb.create_sheet("未检测管线清单")
    ws_un.append(["起始井号", "结束井号", "设计管材", "设计管径", "状态判定"])
    for r in untested_results:
        ws_un.append(r)
    ws_un.sheet_properties.tabColor = "FF1493"
    
    ws3 = wb.create_sheet("多段线未检查管段")
    ws3.append(["完整连接", "井号数量", "井号列表", "Excel行号", "备注"])
    for seg in multi_segments:
        wells_list = "、".join(seg["wells"])
        ws3.append([
            seg["full_connection"],
            len(seg["wells"]),
            wells_list,
            seg["row_index"],
            "多段连接，跳过检查"
        ])
    
    ws4 = wb.create_sheet("井内部状态矛盾报告")
    ws4.append(["矛盾井号", "Excel行号", "填写的矛盾内容", "异常问题说明"])
    for cw in conflict_wells:
        ws4.append(cw)
    
    wb.save(output_path)

# --- 主控入口 ---
def main():
    INPUT_FOLDER  = r"E:\鹰潭项目\图纸"

    for dxf_path in glob.glob(os.path.join(INPUT_FOLDER, "*.dxf")):
        if "_标注" in dxf_path:
            continue
            
        base_name = os.path.splitext(os.path.basename(dxf_path))[0]
        project_folder = os.path.dirname(dxf_path)

        coords_path  = os.path.join(project_folder, f"{base_name}_提取的井号与坐标_XYZ.xlsx")
        defects_path = os.path.join(project_folder, f"{base_name}_提取.xlsx")

        if not all(os.path.exists(p) for p in [coords_path, defects_path, dxf_path]):
            continue

        log_info(f"========= 开始处理项目: {base_name} =========")

        coords = read_well_coordinates(coords_path)
        all_design_lines = load_all_design_lines(coords_path)
        defects, pipe_segments, multi_segments = read_pipe_defects_and_segments(defects_path)
        well_defects, conflict_wells = read_well_defects(defects_path)

        out_dxf = os.path.join(project_folder, f"{base_name}_标注.dxf")
        out_xlsx = os.path.join(project_folder, f"{base_name}_标注报告.xlsx")

        # 保持纯净的 CAD 标注，不传入及标注矛盾井
        results, conn_results, untested_results = annotate_pipe_defects(
            dxf_path, out_dxf, coords, defects, pipe_segments, well_defects, all_design_lines
        )
        
        # 矛盾井仍然会输出在 Excel 报告的最后一页（ws4）备份，不影响查看最终账本数据
        generate_report(results, conn_results, multi_segments, conflict_wells, untested_results, out_xlsx)

if __name__ == "__main__":
    main()