# -*- coding: UTF-8 -*-
import os
import re
import openpyxl
import pandas as pd
import ezdxf
from ezdxf.math import Vec2
import glob
import math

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
    """
    读取 _XYZ.xlsx 中的 LINE 表，获取全量设计管线，并读取F列流向信息。
    返回列表，每个元素包含：
        segment: 排序后的井号元组 (井A, 井B)
        design_from: LINE表中的起点井
        design_to: LINE表中的终点井
        forward: True表示设计流向为 design_from -> design_to，False表示反向
        material, diameter
    """
    log_info("正在读取全量管线设计底账...")
    all_lines = []
    try:
        df_line = pd.read_excel(excel_path, sheet_name='LINE')
        s_col, e_col = df_line.columns[0], df_line.columns[1]
        flow_col = df_line.columns[5] if len(df_line.columns) > 5 else None

        for idx, row in df_line.iterrows():
            sid = str(row[s_col]).strip().upper()
            eid = str(row[e_col]).strip().upper()
            if not sid or not eid or sid == 'NAN' or eid == 'NAN' or sid == eid:
                continue
            segment = tuple(sorted([sid, eid]))

            forward = True
            flow_raw = ""
            if flow_col is not None and pd.notna(row[flow_col]):
                flow_raw = str(row[flow_col]).strip()
                flow_lower = flow_raw.lower()
                if any(kw in flow_lower for kw in ["反向", "逆", "reverse", "back", "r"]):
                    forward = False

            log_debug(f"LINE第{idx+2}行: {sid}→{eid}, 流向原始值='{flow_raw}', 判断结果={'反向' if not forward else '正向'}")

            all_lines.append({
                "segment": segment,
                "design_from": sid,
                "design_to": eid,
                "forward": forward,
                "material": str(row.get('管材', '未知')).strip(),
                "diameter": str(row.get('管径', '未知')).strip()
            })
        return all_lines
    except Exception as e:
        log_error(f"读取全量设计管线 LINE 失败: {e}")
        return []

STRUCTURAL_TYPES = ["支管暗接", "变形", "错口", "异物穿入", "腐蚀", "破裂", "起伏", "渗漏", "脱节", "接口材料脱落"]
FUNCTIONAL_TYPES = ["沉积", "残墙、坝根", "浮渣", "结垢", "树根", "障碍物"]

def extract_multiple_defects(desc):
    defects = []
    if not desc:
        return defects

    parts = re.split(r"[。；;]", desc)
    for part in parts:
        part = part.strip()
        if not part:
            continue

        m_range = re.search(
            r'(\d+\.?\d*)\s*-\s*(\d+\.?\d*)\s*(?:m|米)?处?\s*(.*)',
            part
        )
        if m_range:
            d1 = float(m_range.group(1))
            d2 = float(m_range.group(2))
            core = m_range.group(3).strip()
            level_match = re.search(r'(\d+)级', core)
            if not level_match:
                continue
            level = int(level_match.group(1))
            type_part = re.sub(r'\d+级', '', core).strip()
            is_struct = False
            type_name = type_part
            for t in STRUCTURAL_TYPES:
                if t in type_part:
                    type_name = t
                    is_struct = True
                    break
            if not is_struct:
                for t in FUNCTIONAL_TYPES:
                    if t in type_part:
                        type_name = t
                        is_struct = False
                        break
            defects.append((d1, d2, level, type_name, is_struct))
            continue

        m_single = re.search(
            r'(\d+\.?\d*)\s*(?:m|米)?处?\s*(.*)',
            part
        )
        if m_single:
            dist = float(m_single.group(1))
            core = m_single.group(2).strip()
            level_match = re.search(r'(\d+)级', core)
            if not level_match:
                continue
            level = int(level_match.group(1))
            type_part = re.sub(r'\d+级', '', core).strip()
            is_struct = False
            type_name = type_part
            for t in STRUCTURAL_TYPES:
                if t in type_part:
                    type_name = t
                    is_struct = True
                    break
            if not is_struct:
                for t in FUNCTIONAL_TYPES:
                    if t in type_part:
                        type_name = t
                        is_struct = False
                        break
            defects.append((dist, dist, level, type_name, is_struct))
            continue

    return defects

def determine_pipe_type(well1, well2):
    combined = (well1.upper() + well2.upper())
    if "WS" in combined:
        return "污水"
    elif "YS" in combined:
        return "雨水"
    else:
        return "雨水"

def read_pipe_defects_and_segments(excel_path):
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
                pipe_type = determine_pipe_type(wells[0], wells[-1])
                multi_segments.append({
                    "full_connection": pair,
                    "wells": wells,
                    "row_index": row_idx,
                    "pipe_type": pipe_type
                })
                log_warning(f"第{row_idx}行发现多段连接: {pair}，已跳过检查")
                continue

            pair = pair.replace(" ", "")
            from_well, to_well = wells[0], wells[1]
            segment = tuple(sorted([from_well, to_well]))
            pipe_segments.add(segment)

            pipe_type = determine_pipe_type(from_well, to_well)

            structural_desc = str(row[6].value).strip() if row[6].value else ""
            functional_desc = str(row[7].value).strip() if row[7].value else ""
            remark_desc = str(row[8].value).strip() if len(row) > 8 and row[8].value else ""

            if is_valid_defect(structural_desc):
                extracted = extract_multiple_defects(structural_desc)
                for d1, d2, level, tname, is_struct in extracted:
                    defects.append({
                        "from": from_well,
                        "to": to_well,
                        "pipe_type": pipe_type,
                        "start_dist": d1,
                        "end_dist": d2,
                        "level": level,
                        "type_name": tname,
                        "is_struct": is_struct,
                        "is_func": False,
                        "is_remark": False,
                        "raw_desc": structural_desc
                    })
            if is_valid_defect(functional_desc):
                extracted = extract_multiple_defects(functional_desc)
                for d1, d2, level, tname, is_struct in extracted:
                    defects.append({
                        "from": from_well,
                        "to": to_well,
                        "pipe_type": pipe_type,
                        "start_dist": d1,
                        "end_dist": d2,
                        "level": level,
                        "type_name": tname,
                        "is_struct": False,
                        "is_func": True,
                        "is_remark": False,
                        "raw_desc": functional_desc
                    })
            if is_valid_defect(remark_desc):
                defects.append({
                    "from": from_well,
                    "to": to_well,
                    "pipe_type": pipe_type,
                    "start_dist": -1,
                    "end_dist": -1,
                    "level": 0,
                    "type_name": "",
                    "is_struct": False,
                    "is_func": False,
                    "is_remark": True,
                    "raw_desc": remark_desc
                })

        log_info(f"共提取 {len(defects)} 条管段有效标注信息")
        return defects, list(pipe_segments), multi_segments
    except Exception as e:
        log_error(f"读取管段缺陷时发生错误: {e}")
        return None, None, None

def read_well_defects(excel_path):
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
def has_pipe_connection(msp, start, end, tolerance=0.8):
    for e in msp.query('LINE'):
        p1 = Vec2(e.dxf.start)
        p2 = Vec2(e.dxf.end)
        if (p1.isclose(start, abs_tol=tolerance) and p2.isclose(end, abs_tol=tolerance)) or \
           (p1.isclose(end, abs_tol=tolerance) and p2.isclose(start, abs_tol=tolerance)):
            return True
    return False

# ---------- 文字宽度估算（可调系数） ----------
def calc_text_width(text, text_height):
    """
    根据字符类型估算文字宽度（单位与 text_height 一致）。
    若实际显示仍偏差，请调整以下三个系数（增大使线变长，减小使线变短）。
    """
    # 可调系数（根据实际渲染效果微调）
    CHN_RATIO = 1.51   # 中文字符
    ENG_RATIO = 1.0   # 英文字母/数字
    SYM_RATIO = 0.8   # 其他符号（标点等）

    width = 0.0
    for ch in text:
        if '\u4e00' <= ch <= '\u9fff':  # 常用汉字
            width += text_height * CHN_RATIO
        elif ch.isalpha() or ch.isdigit():
            width += text_height * ENG_RATIO
        else:
            width += text_height * SYM_RATIO
    return width

# --- 标注核心主控程序（四斜向避让） ---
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

    # ---- 创建字体样式 IOS-25 ----
    font_name = "IOS-25"
    if font_name not in doc.styles:
        try:
            doc.styles.new(font_name, dxfattribs={'font': 'ios25.shx'})
            log_info("字体样式 IOS-25 创建成功")
        except Exception as e:
            log_warning(f"创建 IOS-25 字体失败，回退到 Standard: {e}")
            font_name = "Standard"
    else:
        log_info("字体样式 IOS-25 已存在")

    results = []
    connection_results = []
    untested_results = []
    text_height = 0.5
    global_idx = 0

    design_set = {line["segment"] for line in all_design_lines}
    design_dict = {}
    for line in all_design_lines:
        seg = line["segment"]
        design_dict[seg] = {
            "design_from": line["design_from"],
            "design_to": line["design_to"],
            "forward": line["forward"]
        }

    cad_conn_cache = {}

    # ===== 1. 收集图纸中已有的文本和块参照区域 =====
    log_info("正在采集已有图形占位区域...")
    existing_areas = []
    # 收集所有 TEXT 和 MTEXT
    for text_entity in msp.query('TEXT MTEXT'):
        try:
            if text_entity.dxftype() == 'TEXT':
                insert = Vec2(text_entity.dxf.insert)
                height = text_entity.dxf.height
                content = text_entity.dxf.text if hasattr(text_entity.dxf, 'text') else ""
                width = len(content) * height * 0.3
            else:  # MTEXT
                insert = Vec2(text_entity.dxf.insert)
                height = text_entity.dxf.char_height if hasattr(text_entity.dxf, 'char_height') else 0.5
                width = text_entity.dxf.width if hasattr(text_entity.dxf, 'width') else len(text_entity.text) * height * 0.3
            margin = 1.0
            rect = (insert.x - margin, insert.y - height - margin, insert.x + width + margin, insert.y + margin)
            existing_areas.append(rect)
        except:
            pass

    # 收集所有块参照 (INSERT)
    for insert_entity in msp.query('INSERT'):
        try:
            pos = Vec2(insert_entity.dxf.insert)
            size = 2.0
            margin = 1.0
            rect = (pos.x - size/2 - margin, pos.y - size/2 - margin, pos.x + size/2 + margin, pos.y + size/2 + margin)
            existing_areas.append(rect)
        except:
            pass

    log_info(f"已采集 {len(existing_areas)} 个已有图形占位区域")

    # 合并已有区域和将要添加的区域
    all_obstacles = existing_areas.copy()

    # ---- 避让参数：仅4个斜方向（45°、135°、225°、315°） ----
    DIRECTIONS = [
        Vec2(1, 1).normalize(),
        Vec2(-1, 1).normalize(),
        Vec2(-1, -1).normalize(),
        Vec2(1, -1).normalize()
    ]
    BASE_LEN = 2.0
    MAX_LEN = 20.0  # 最大20米，避免引线过长
    STEP = 1.0

    def is_rect_overlapping(rect, rect_list):
        x1, y1, x2, y2 = rect
        for ox1, oy1, ox2, oy2 in rect_list:
            if not (x2 < ox1 or x1 > ox2 or y2 < oy1 or y1 > oy2):
                return True
        return False

    def find_best_leader(defect_point, text_len, obstacles):
        """尝试四个斜方向和长度，返回 (p2, p3, text_pos) 或 None"""
        best = None
        best_len = float('inf')
        for dir_vec in DIRECTIONS:
            length = BASE_LEN
            while length <= MAX_LEN:
                p2 = defect_point + dir_vec * length
                # 水平线长度直接等于 text_len（已按字符宽度估算）
                p3 = Vec2(p2.x + text_len, p2.y)
                text_pos = Vec2(p2.x, p2.y + text_height * 1.5)
                margin = 0.5
                rect = (text_pos.x - margin, text_pos.y - text_height - margin,
                        text_pos.x + text_len + margin, text_pos.y + margin)
                if not is_rect_overlapping(rect, obstacles):
                    return (p2, p3, text_pos)
                length += STEP
            # 记录该方向最短长度作为后备
            if best is None or length < best_len:
                best_len = length
                p2 = defect_point + dir_vec * length
                p3 = Vec2(p2.x + text_len, p2.y)
                text_pos = Vec2(p2.x, p2.y + text_height * 1.5)
                best = (p2, p3, text_pos)
        return best  # 可能仍重叠，但已是最优

    # ===== 2. 管段缺陷标注 =====
    for defect in defects:
        f = defect["from"]
        t = defect["to"]
        pipe_type = defect["pipe_type"]
        start_dist = defect["start_dist"]
        end_dist = defect["end_dist"]
        level = defect["level"]
        type_name = defect["type_name"]
        is_struct = defect["is_struct"]
        is_func = defect["is_func"]
        is_remark = defect["is_remark"]
        raw_desc = defect["raw_desc"]

        if f not in well_coords or t not in well_coords:
            results.append([f"线:{f}", t, raw_desc, "图上无井号", ""])
            continue

        start, end = well_coords[f], well_coords[t]
        line_vec = end - start
        total_len = line_vec.magnitude
        if total_len == 0:
            results.append([f"线:{f}", t, raw_desc, "起点终点重合", ""])
            continue

        seg_key = tuple(sorted([f, t]))
        if seg_key not in cad_conn_cache:
            cad_conn_cache[seg_key] = has_pipe_connection(msp, start, end)
        has_cad_line = cad_conn_cache[seg_key]
        in_design_ledger = seg_key in design_set

        if not has_cad_line and not in_design_ledger:
            results.append([f, t, raw_desc, "未标注", "图纸无连接线且底账无设计管线"])
            continue

        is_special = is_remark or (not is_struct and not is_func)

        if is_special:
            defect_point = start + line_vec.normalize() * (total_len / 2)
            layer_name = "特殊情况"
            color = 7
            text = raw_desc
            block_prefix = "特殊情况"
        else:
            category = "结构性" if is_struct else "功能性"
            layer_name = f"{pipe_type}_{category}{level}级"
            if pipe_type == "污水":
                color = 1 if is_struct else 5
            else:
                color = 3 if is_struct else 2

            if layer_name not in doc.layers:
                doc.layers.new(name=layer_name, dxfattribs={'color': color})

            if start_dist < 0 or start_dist > total_len:
                defect_point = start + line_vec.normalize() * (total_len / 2)
                ref_dist = total_len / 2
            else:
                defect_point = start + line_vec.normalize() * start_dist
                ref_dist = start_dist

            length = end_dist - start_dist if end_dist > start_dist else 0.1
            text = f"{level}级_距离{t}/{ref_dist:.1f}m/{type_name}/纵向{length:.1f}m"
            block_prefix = "缺陷_线"

        # 使用新的宽度计算
        text_len = calc_text_width(text, text_height)

        leader = find_best_leader(defect_point, text_len, all_obstacles)
        if leader is None:
            # 极端情况使用默认方向（右上）
            default_dir = Vec2(1, 1).normalize()
            length = BASE_LEN
            p2 = defect_point + default_dir * length
            p3 = Vec2(p2.x + text_len, p2.y)
            text_pos = Vec2(p2.x, p2.y + text_height * 1.5)
        else:
            p2, p3, text_pos = leader

        # 将本标注文本区域加入障碍列表
        margin = 0.5
        rect = (text_pos.x - margin, text_pos.y - text_height - margin,
                text_pos.x + text_len + margin, text_pos.y + margin)
        all_obstacles.append(rect)

        unique_block_name = f"{block_prefix}_{f}～{t}_{global_idx:04d}"
        global_idx += 1

        block = doc.blocks.new(name=unique_block_name)
        block.add_line(Vec2(0, 0), p2 - defect_point, dxfattribs={'layer': layer_name, 'color': color})
        block.add_line(p2 - defect_point, p3 - defect_point, dxfattribs={'layer': layer_name, 'color': color})
        block.add_mtext(text, dxfattribs={
            'insert': text_pos - defect_point,
            'char_height': text_height,
            'style': font_name,
            'layer': layer_name,
            'color': color,
            'attachment_point': 1
        })
        msp.add_blockref(unique_block_name, defect_point, dxfattribs={'layer': layer_name, 'color': color})

        results.append([f, t, text, "已标注", f"图层:{layer_name}"])

    # ===== 3. Sheet2 检查井缺陷标注 =====
    WELL_LAYER = "井室缺陷"
    WELL_COLOR = 40
    if WELL_LAYER not in doc.layers:
        doc.layers.new(name=WELL_LAYER, dxfattribs={'color': WELL_COLOR})

    for well_name, well_desc in well_defects.items():
        if well_name not in well_coords:
            results.append([well_name, "", well_desc, "图上无井号", "Sheet2井缺陷"])
            continue

        defect_point = well_coords[well_name]
        layer_name = WELL_LAYER
        color = WELL_COLOR
        text = f"{well_name}  {well_desc}"
        text_len = calc_text_width(text, text_height)

        leader = find_best_leader(defect_point, text_len, all_obstacles)
        if leader is None:
            default_dir = Vec2(-1, 1).normalize()
            length = BASE_LEN
            p2 = defect_point + default_dir * length
            p3 = Vec2(p2.x + text_len, p2.y)
            text_pos = Vec2(p2.x, p2.y + text_height * 1.5)
        else:
            p2, p3, text_pos = leader

        margin = 0.5
        rect = (text_pos.x - margin, text_pos.y - text_height - margin,
                text_pos.x + text_len + margin, text_pos.y + margin)
        all_obstacles.append(rect)

        unique_block_name = f"缺陷_井_{well_name}_{global_idx:04d}"
        global_idx += 1

        block = doc.blocks.new(name=unique_block_name)
        block.add_line(Vec2(0, 0), p2 - defect_point, dxfattribs={'layer': layer_name, 'color': color})
        block.add_line(p2 - defect_point, p3 - defect_point, dxfattribs={'layer': layer_name, 'color': color})
        block.add_mtext(text, dxfattribs={
            'insert': text_pos - defect_point,
            'char_height': text_height,
            'style': font_name,
            'layer': layer_name,
            'color': color,
            'attachment_point': 1
        })
        msp.add_blockref(unique_block_name, defect_point, dxfattribs={'layer': layer_name, 'color': color})
        results.append([well_name, "检查井", well_desc, "已标注", "来自Sheet2井缺陷"])

    # ===== 4. 连接关系检查 =====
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

    # ===== 5. 未检测管段 =====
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
    ws3.append(["完整连接", "井号数量", "井号列表", "管道类型", "Excel行号", "备注"])
    for seg in multi_segments:
        wells_list = "、".join(seg["wells"])
        ws3.append([
            seg["full_connection"],
            len(seg["wells"]),
            wells_list,
            seg.get("pipe_type", "未知"),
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
    INPUT_FOLDER = r"E:\安徽项目\新建文件夹"

    for dxf_path in glob.glob(os.path.join(INPUT_FOLDER, "*.dxf")):
        if "_标注" in dxf_path:
            continue

        base_name = os.path.splitext(os.path.basename(dxf_path))[0]
        project_folder = os.path.dirname(dxf_path)

        coords_path = os.path.join(project_folder, f"{base_name}_提取的井号与坐标_XYZ.xlsx")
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

        results, conn_results, untested_results = annotate_pipe_defects(
            dxf_path, out_dxf, coords, defects, pipe_segments, well_defects, all_design_lines
        )

        generate_report(results, conn_results, multi_segments, conflict_wells, untested_results, out_xlsx)

if __name__ == "__main__":
    main()