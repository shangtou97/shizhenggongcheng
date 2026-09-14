# -*- coding: UTF-8 -*-
import os
import re
import openpyxl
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
    if desc_str in ["/", "\\", "", "--"]:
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

def extract_multiple_defects(desc):
    defects = []
    if not desc:
        return defects

    # 按句号拆分多个缺陷
    parts = re.split(r"[。；;]", desc)

    for part in parts:
        part = part.strip()
        if not part:
            continue

        # ---- 区间形式：9.5-13.4处 ----
        m_range = re.search(
            r'(\d+\.?\d*)\s*-\s*(\d+\.?\d*)\s*(?:m|米)?处.*?([0-9]+级[^，。]*)',
            part
        )
        if m_range:
            d1 = float(m_range.group(1))
            d2 = float(m_range.group(2))
            dist = (d1 + d2) / 2  # 取区间中点
            core = m_range.group(3)
            simplified = f"{d1}-{d2}m{core}"
            defects.append((dist, simplified))
            continue

        # ---- 单点形式：1.5m处 ----
        m_single = re.search(
            r'(\d+\.?\d*)\s*(?:m|米)?处.*?([0-9]+级[^，。]*)',
            part
        )
        if m_single:
            dist = float(m_single.group(1))
            core = m_single.group(2)
            simplified = f"{m_single.group(1)}m{core}"
            defects.append((dist, simplified))

    return defects

def read_pipe_defects_and_segments(excel_path):
    """读取管段信息和缺陷信息
    
    返回值:
        defects: 缺陷列表
        pipe_segments: 标准两段连接管段列表（用于连接检查）
        multi_segments: 多段连接管段列表（不进行检查）
    """
    log_info("正在读取管段信息（包含所有管段）...")
    try:
        wb = openpyxl.load_workbook(excel_path)
        ws = wb.active
        defects = []
        pipe_segments = set()  # 标准的两段连接
        multi_segments = []    # 多段连接（井号~井号~井号）
        
        for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
            pair = str(row[1].value).strip().upper() if row[1].value else ""
            if "～" not in pair:
                continue
            
            # 检查是否为多段连接
            wells = pair.split("～")
            if len(wells) > 2:
                # 多段连接，直接跳过检查
                multi_segments.append({
                    "full_connection": pair,
                    "wells": wells,
                    "row_index": row_idx
                })
                log_warning(f"第{row_idx}行发现多段连接: {pair}，已跳过检查")
                continue
            
            # 标准的两段连接
            pair = pair.replace(" ", "")
            from_well, to_well = pair.split("～")
            segment = tuple(sorted([from_well, to_well]))
            pipe_segments.add(segment)

            structural_desc = str(row[6].value).strip() if row[6].value else ""
            functional_desc = str(row[7].value).strip() if row[7].value else ""

            all_defects = []
            is_struct = is_valid_defect(structural_desc)
            is_func = is_valid_defect(functional_desc)

            if is_struct:
                all_defects += extract_multiple_defects(structural_desc)
            if is_func:
                all_defects += extract_multiple_defects(functional_desc)

            for dist, clean_desc in all_defects:
                defects.append({
                    "from": from_well,
                    "to": to_well,
                    "desc": clean_desc,
                    "distance": dist,
                    "is_struct": is_struct,
                    "is_func": is_func
                })
        
        log_info(f"共提取 {len(defects)} 条有效缺陷")
        log_info(f"共发现 {len(pipe_segments)} 个标准管段（两段连接）")
        log_info(f"共发现 {len(multi_segments)} 个多段连接管段（跳过检查）")
        
        return defects, list(pipe_segments), multi_segments
    except FileNotFoundError:
        log_error(f"缺陷文件不存在: {excel_path}")
        return None, None, None
    except Exception as e:
        log_error(f"读取缺陷文件时发生未知错误: {e}")
        return None, None, None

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

STRUCTURAL_TYPES = ["支管暗接", "变形", "错口", "异物穿入", "腐蚀", "破裂", "起伏", "渗漏", "脱节", "接口材料脱落"]
FUNCTIONAL_TYPES = ["沉积", "残墙、坝根", "浮渣", "结垢", "树根", "障碍物"]

def extract_level(desc):
    match = re.search(r"([1-4])级", desc)
    if match:
        return int(match.group(1))
    return 1

def annotate_pipe_defects(dxf_path, output_path, well_coords, defects, pipe_segments):
    if not os.path.exists(dxf_path):
        log_error(f"CAD 文件不存在: {dxf_path}")
        return [], []

    log_info(f"加载 CAD 文件: {dxf_path}")
    try:
        doc = ezdxf.readfile(dxf_path)
        msp = doc.modelspace()
    except Exception as e:
        log_error(f"加载CAD文件失败: {e}")
        return [], []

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

    BLOCK_NAME_BASE = "管道缺陷信息"

    # ===== 缺陷标注 =====
    for defect_idx, defect in enumerate(defects):
        f = defect["from"]
        t = defect["to"]
        desc_full = defect["desc"]
        dist = defect["distance"]

        if f not in well_coords or t not in well_coords:
            results.append([f, t, desc_full, "图上无井号", ""])
            continue

        level = extract_level(desc_full)
        layer_name = None
        color = None
        matched_type = None

        for ttype in STRUCTURAL_TYPES:
            if ttype in desc_full:
                matched_type = ttype
                layer_name = f"结构性{level}级缺陷"
                color = 1
                break

        if not matched_type:
            for ftype in FUNCTIONAL_TYPES:
                if ftype in desc_full:
                    matched_type = ftype
                    layer_name = f"功能性{level}级缺陷"
                    color = 3
                    break

        if not layer_name:
            results.append([f, t, desc_full, "跳过", "无法识别结构性或功能性类型"])
            continue

        start, end = well_coords[f], well_coords[t]
        line_vec = end - start
        if line_vec.magnitude == 0:
            results.append([f, t, desc_full, "起点终点重合", ""])
            continue

        defect_point = start + line_vec.normalize() * dist
        text = f"{f}～{t}  {desc_full}"

        text_height = 0.5
        char_width = text_height * 0.5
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

        unique_block_name = f"{BLOCK_NAME_BASE}_{defect_idx:04d}"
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

        results.append([f, t, desc_full, "已标注", ""])

    # ================= 连接关系检查（仅检查标准两段连接）=================
    log_info("开始检查标准管段连接关系（仅两段连接）...")

    DETECTED_LAYER = "已检测管段"
    DETECTED_COLOR = 1
    if DETECTED_LAYER not in doc.layers:
        doc.layers.new(name=DETECTED_LAYER, dxfattribs={'color': DETECTED_COLOR})

    for segment in pipe_segments:
        well1, well2 = segment

        if well1 not in well_coords or well2 not in well_coords:
            connection_results.append([well1, well2, "跳过", "井号坐标缺失"])
            continue

        start = well_coords[well1]
        end = well_coords[well2]
        has_conn = has_pipe_connection(msp, start, end)

        if not has_conn:
            connection_results.append([well1, well2, "缺失", "CAD图纸上未找到连接线"])
        else:
            connection_results.append([well1, well2, "正常", ""])
            msp.add_line(start, end, dxfattribs={'layer': DETECTED_LAYER, 'color': DETECTED_COLOR})

    doc.saveas(output_path)
    return results, connection_results

def generate_report(results, connection_results, multi_segments, output_path):
    """生成完整的报告，包含多段连接信息"""
    wb = openpyxl.Workbook()
    
    # Sheet 1: 缺陷标注报告
    ws1 = wb.active
    ws1.title = "缺陷标注报告"
    ws1.append(["起始井", "结束井", "缺陷描述", "标注状态", "备注"])
    for r in results:
        ws1.append(r)
    
    # Sheet 2: 管段连接报告（仅标准两段连接）
    ws2 = wb.create_sheet("管段连接报告")
    ws2.append(["井号1", "井号2", "连接状态", "备注"])
    for r in connection_results:
        ws2.append(r)
    
    # Sheet 3: 多段线未检查管段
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
    
    wb.save(output_path)

def main():
    INPUT_FOLDER  = r"E:\鹰潭项目\A4报告\图纸核查\输出\五湖路（已生成）"

    for dxf_path in glob.glob(os.path.join(INPUT_FOLDER, "*.dxf")):
        base_name = os.path.splitext(os.path.basename(dxf_path))[0]
        project_folder = os.path.dirname(dxf_path)

        coords_path  = os.path.join(project_folder, f"{base_name}_提取的井号与坐标_XYZ.xlsx")
        defects_path = os.path.join(project_folder, f"{base_name}_提取.xlsx")

        if not all(os.path.exists(p) for p in [coords_path, defects_path, dxf_path]):
            continue

        coords = read_well_coordinates(coords_path)
        defects, pipe_segments, multi_segments = read_pipe_defects_and_segments(defects_path)

        out_dxf = os.path.join(project_folder, f"{base_name}_标注.dxf")
        out_xlsx = os.path.join(project_folder, f"{base_name}_标注报告.xlsx")

        results, conn_results = annotate_pipe_defects(
            dxf_path, out_dxf, coords, defects, pipe_segments
        )
        generate_report(results, conn_results, multi_segments, out_xlsx)

if __name__ == "__main__":
    main()