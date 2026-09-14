import os
import math
import re
import random
import datetime
from openpyxl import load_workbook
from decimal import Decimal, ROUND_HALF_UP
import pandas as pd

# ⬇️⬇️⬇️ 【自定义配置区】 ⬇️⬇️⬇️

# 1. 基础逻辑：是否保留原表已有数据（若保留，也会被强制修正到合法区间）
KEEP_EXISTING_HEIGHTS = True

# 2. 圆形管阈值逻辑
ENABLE_CIRCULAR_THRESHOLD_LOGIC = True
CIRCULAR_DIAMETER_THRESHOLD = 600

# 3. 小管径圆形管强制无淤泥
ENABLE_SMALL_CIRCULAR_ZERO_LOGIC = True
SMALL_CIRCULAR_DIAMETER_THRESHOLD = 300

# 4. 自定义管径范围
ENABLE_CUSTOM_DIAMETER_RANGE = True
CUSTOM_DIAMETER_RANGES = {300: (0, 0)}
WRITE_CUSTOM_HEIGHT_TO_EXCEL = True

# 5. 充满度上限
MAX_FULLNESS_PERCENT = 66.0

# 6. 拓补图配置
ENABLE_TOPOLOGY_LOGIC = True
PIPE_TABLE_PATH = r"E:\鄂州项目\管网测绘排查管线数据.xlsx"
POINT_TABLE_PATH = r"E:\鄂州项目\管网测绘排查管点数据.xlsx"

# 7. 大管径判定阈值
LARGE_PIPE_THRESHOLD = 1000

# 8. 淤泥量范围配置（用于初始高度生成）
LARGE_PIPE_SILT_RANGE = {
    "upstream": (8, 12),
    "middle": (12, 18),
    "downstream": (18, 25)
}

SMALL_PIPE_SILT_RANGE = {
    "upstream": (0, 8),
    "middle": (8, 15),
    "downstream": (15, 18)
}

# 9. 出口前两段管道配置
EXIT_PIPE_POSITION_OFFSET = 2

# 10. 每公里淤泥量控制（只对小管径生效）
SILT_VOLUME_PER_KM = {
    "市政道路": {"min": 20.0, "max": 25.0},
    "小区地块": {"min": 20.0, "max": 23.0}
}
ENABLE_VOLUME_PER_KM_CONTROL = True

# 11. 文件路径配置
TARGET_FILE = r"E:\鄂州项目\测试鄂州清淤检测淤泥量单总计及信息.xlsx"
NEW_FILE_PATH = r"E:\鄂州项目\鄂州清淤检测淤泥量单总计及信息_重新生成分配111.xlsx"

# 12. 矩形管道不做淤泥的面积阈值（宽*高 mm²）
RECTANGLE_NO_SILT_AREA_THRESHOLD = 400 * 600  # 240000

# 13. 上游允许不做淤泥的最大管径（mm）
UPSTREAM_ALLOW_ZERO_MAX_DIAMETER = 500

# ⬆️⬆️⬆️ ========================== ⬆️⬆️⬆️


def round_three_decimals(value):
    if value is None:
        return 0.0
    return float(Decimal(str(value)).quantize(Decimal('0.001'), rounding=ROUND_HALF_UP))

def round_two_decimals(value):
    if value is None:
        return 0.0
    return float(Decimal(str(value)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))

def round_one_decimal(value):
    if value is None:
        return 0.0
    return float(Decimal(str(value)).quantize(Decimal('0.1'), rounding=ROUND_HALF_UP))

def get_circle_segment_area(h, r):
    if h <= 0: return 0.0
    if h >= 2 * r: return math.pi * (r ** 2)
    cos_val = (r - h) / r
    cos_val = max(-1.0, min(1.0, cos_val))
    theta = 2 * math.acos(cos_val)
    return 0.5 * (r ** 2) * (theta - math.sin(theta))


def get_max_height_for_fullness(dia_str, max_fullness_pct):
    dia_str = str(dia_str).strip()
    if '*' in dia_str or 'x' in dia_str.lower() or '×' in dia_str:
        dims = [float(d) for d in re.findall(r'\d+\.?\d*', dia_str)]
        if len(dims) >= 2:
            H_mm = dims[1]
            return round(H_mm * max_fullness_pct / 1000.0, 1)
    else:
        dims = [float(d) for d in re.findall(r'\d+\.?\d*', dia_str)]
        if len(dims) >= 1:
            D_mm = dims[0]
            return round(D_mm * max_fullness_pct / 1000.0, 1)
    return None


def is_fullness_integer(fullness):
    if fullness is None:
        return False
    rounded = round_three_decimals(fullness)
    return abs(rounded - round(rounded)) < 1e-6


def avoid_boundary_fullness_for_height(h_cm, dia_str, max_fullness_pct=MAX_FULLNESS_PERCENT):
    """
    仅做上限裁剪和微调整数充满度，不涉及区间排斥（强制修正会最后兜底）
    """
    if h_cm is None:
        return h_cm
    try:
        h_cm = float(h_cm)
    except (ValueError, TypeError):
        return h_cm

    dia_str = str(dia_str).strip()
    if '*' in dia_str or 'x' in dia_str.lower() or '×' in dia_str:
        dims = [float(d) for d in re.findall(r'\d+\.?\d*', dia_str)]
        if len(dims) >= 2:
            H_cm = dims[1] / 10.0
            if H_cm <= 0:
                return h_cm
            original_max = H_cm
        else:
            return h_cm
    else:
        dims = [float(d) for d in re.findall(r'\d+\.?\d*', dia_str)]
        if len(dims) >= 1:
            D_cm = dims[0] / 10.0
            if D_cm <= 0:
                return h_cm
            original_max = D_cm
        else:
            return h_cm

    max_allowed = original_max * (max_fullness_pct / 100.0)
    min_allowed = 0.0

    def calc_fullness(h):
        if original_max == 0:
            return 0.0
        return (h / original_max) * 100.0

    fullness = calc_fullness(h_cm)

    # 1. 上限裁剪
    if fullness > max_fullness_pct:
        h_cm = max_allowed
        fullness = calc_fullness(h_cm)

    # 2. 若充满度为整数且大于0，轻微偏移
    if is_fullness_integer(fullness) and fullness > 0:
        for delta in [0.1, -0.1, 0.2, -0.2]:
            new_h = h_cm + delta
            if new_h < min_allowed or new_h > max_allowed:
                continue
            if not is_fullness_integer(calc_fullness(new_h)):
                h_cm = new_h
                break

    return round_one_decimal(h_cm)


def adjust_start_end_heights(start_cm, end_cm, dia_str, max_fullness_pct=MAX_FULLNESS_PERCENT):
    """
    调整起止高度，确保最大值不超过上限，并保持差值
    """
    if start_cm is None or end_cm is None:
        return start_cm, end_cm

    h_max = max(start_cm, end_cm)
    diff = round(abs(start_cm - end_cm), 1)

    new_max = avoid_boundary_fullness_for_height(h_max, dia_str, max_fullness_pct)

    if start_cm >= end_cm:
        new_start = new_max
        new_end = max(0.0, new_max - diff)
    else:
        new_end = new_max
        new_start = max(0.0, new_max - diff)

    max_h = get_max_height_for_fullness(dia_str, max_fullness_pct)
    if max_h is not None:
        new_start = min(new_start, max_h)
        new_end = min(new_end, max_h)

    # 再次调用avoid确保边界安全
    new_start = avoid_boundary_fullness_for_height(new_start, dia_str, max_fullness_pct)
    new_end = avoid_boundary_fullness_for_height(new_end, dia_str, max_fullness_pct)

    return round_one_decimal(new_start), round_one_decimal(new_end)


# ==================== 【核心：强制充满度区间】 ====================
# 只允许这三个区间（含边界）
ALLOWED_FULLNESS_INTERVALS = [(10, 16), (22, 25), (62, 66)]

def get_pipe_max_height_cm(dia_str):
    """获取管道最大高度（cm）"""
    dia_str = str(dia_str).strip()
    if '*' in dia_str or 'x' in dia_str.lower() or '×' in dia_str:
        dims = [float(d) for d in re.findall(r'\d+\.?\d*', dia_str)]
        if len(dims) >= 2:
            return dims[1] / 10.0
    else:
        dims = [float(d) for d in re.findall(r'\d+\.?\d*', dia_str)]
        if len(dims) >= 1:
            return dims[0] / 10.0
    return None

def calc_avg_fullness(start_cm, end_cm, dia_str):
    if start_cm is None or end_cm is None:
        return 0.0
    max_h = get_pipe_max_height_cm(dia_str)
    if max_h is None or max_h <= 0:
        return 0.0
    avg_h = (start_cm + end_cm) / 2.0
    return (avg_h / max_h) * 100.0

def enforce_fullness_intervals(start_cm, end_cm, dia_str, max_fullness_pct=MAX_FULLNESS_PERCENT):
    """
    强制平均充满度落在 ALLOWED_FULLNESS_INTERVALS 之一。
    若已符合，则保留并微调差值；否则调整到最近的区间边界。
    最后调用 adjust 进行边界处理，并二次校验。
    """
    if start_cm is None or end_cm is None:
        return start_cm, end_cm
    try:
        start_cm = float(start_cm)
        end_cm = float(end_cm)
    except:
        return start_cm, end_cm

    # 若高度均为0，直接返回0
    if start_cm == 0.0 and end_cm == 0.0:
        return 0.0, 0.0

    max_h = get_pipe_max_height_cm(dia_str)
    if max_h is None or max_h <= 0:
        return start_cm, end_cm

    # 当前平均高度和充满度
    avg_h = (start_cm + end_cm) / 2.0
    current_fullness = (avg_h / max_h) * 100.0

    # 检查是否已在合法区间内（允许微小误差）
    in_allowed = False
    for low, high in ALLOWED_FULLNESS_INTERVALS:
        if low - 0.01 <= current_fullness <= high + 0.01:
            in_allowed = True
            break

    if in_allowed:
        # 已在区间内，只需确保不超过上限
        max_allowed_h = max_h * max_fullness_pct / 100.0
        if avg_h > max_allowed_h:
            avg_h = max_allowed_h
        diff = abs(start_cm - end_cm)
        if start_cm >= end_cm:
            start_cm = avg_h + diff/2
            end_cm = avg_h - diff/2
        else:
            start_cm = avg_h - diff/2
            end_cm = avg_h + diff/2
        start_cm = max(0.0, min(start_cm, max_h))
        end_cm = max(0.0, min(end_cm, max_h))
        start_cm, end_cm = adjust_start_end_heights(start_cm, end_cm, dia_str, max_fullness_pct)
        # 二次校验，若因adjust导致偏离，则强制修正
        final_f = calc_avg_fullness(start_cm, end_cm, dia_str)
        for low, high in ALLOWED_FULLNESS_INTERVALS:
            if low - 0.01 <= final_f <= high + 0.01:
                return round_one_decimal(start_cm), round_one_decimal(end_cm)
        # 若偏离，则继续下面的修正流程

    # 不在任何区间，选择最近的区间
    best_interval = None
    best_distance = float('inf')
    for low, high in ALLOWED_FULLNESS_INTERVALS:
        if current_fullness < low:
            dist = low - current_fullness
        elif current_fullness > high:
            dist = current_fullness - high
        else:
            dist = 0
        if dist < best_distance:
            best_distance = dist
            best_interval = (low, high)

    if best_interval is None:
        best_interval = ALLOWED_FULLNESS_INTERVALS[0]

    low, high = best_interval
    # 目标充满度：取最近的边界
    if current_fullness < low:
        target_fullness = low
    elif current_fullness > high:
        target_fullness = high
    else:
        target_fullness = current_fullness  # 不会发生

    target_avg_h = target_fullness / 100.0 * max_h
    max_allowed_h = max_h * max_fullness_pct / 100.0
    if target_avg_h > max_allowed_h:
        target_avg_h = max_allowed_h

    # 保持差值，但限制差值不要太大
    diff = abs(start_cm - end_cm)
    if diff > max_h * 0.4:
        diff = max_h * 0.3
    if start_cm >= end_cm:
        new_start = target_avg_h + diff/2
        new_end = target_avg_h - diff/2
    else:
        new_start = target_avg_h - diff/2
        new_end = target_avg_h + diff/2

    new_start = max(0.0, min(new_start, max_h))
    new_end = max(0.0, min(new_end, max_h))

    new_start, new_end = adjust_start_end_heights(new_start, new_end, dia_str, max_fullness_pct)

    # 最终二次校验，如果仍然不在区间，强制设为区间中点
    final_f = calc_avg_fullness(new_start, new_end, dia_str)
    in_allowed_final = False
    for low, high in ALLOWED_FULLNESS_INTERVALS:
        if low - 0.01 <= final_f <= high + 0.01:
            in_allowed_final = True
            break
    if not in_allowed_final and (new_start > 0 or new_end > 0):
        # 强制设定为中点（取区间中值）
        # 选择最近的区间
        best_mid = None
        best_dist = float('inf')
        for low, high in ALLOWED_FULLNESS_INTERVALS:
            mid = (low + high) / 2.0
            dist = abs(final_f - mid)
            if dist < best_dist:
                best_dist = dist
                best_mid = mid
        if best_mid is not None:
            target_avg_h = best_mid / 100.0 * max_h
            if target_avg_h > max_allowed_h:
                target_avg_h = max_allowed_h
            diff = abs(new_start - new_end)
            if diff > max_h * 0.4:
                diff = max_h * 0.3
            if new_start >= new_end:
                new_start = target_avg_h + diff/2
                new_end = target_avg_h - diff/2
            else:
                new_start = target_avg_h - diff/2
                new_end = target_avg_h + diff/2
            new_start = max(0.0, min(new_start, max_h))
            new_end = max(0.0, min(new_end, max_h))
            new_start, new_end = adjust_start_end_heights(new_start, new_end, dia_str, max_fullness_pct)

    return round_one_decimal(new_start), round_one_decimal(new_end)


# ==================== 【拓补图相关函数】 ====================
def clean_well_name(name):
    if not name or pd.isna(name):
        return ""
    name_str = str(name).strip().upper()
    cleaned = re.sub(r'^(WS|YS|HS|污|雨|合)[-_—－]?\s*', '', name_str)
    return cleaned

def get_effective_diameter(dia_str):
    dia_str = str(dia_str).strip()
    if '*' in dia_str or 'x' in dia_str.lower() or '×' in dia_str:
        dims = [float(d) for d in re.findall(r'\d+\.?\d*', dia_str)]
        if len(dims) >= 2:
            return sum(dims[:2]) / 2.0
    else:
        dims = [float(d) for d in re.findall(r'\d+\.?\d*', dia_str)]
        if len(dims) >= 1:
            return dims[0]
    return 0.0

def is_large_pipe(dia_str):
    eff_dia = get_effective_diameter(dia_str)
    return eff_dia >= LARGE_PIPE_THRESHOLD, eff_dia

def get_position_category(position, total_pipes):
    if total_pipes <= 1:
        return "middle"
    ratio = position / (total_pipes - 1) if total_pipes > 1 else 0
    if ratio < 0.30:
        return "upstream"
    elif ratio < 0.70:
        return "middle"
    else:
        return "downstream"

def load_pipe_topology(pipe_table_path, point_table_path):
    print("  📊 正在加载拓补图数据...")
    
    well_coords = {}
    try:
        df_points = pd.read_excel(point_table_path, header=0)
        for idx, row in df_points.iterrows():
            well_id = clean_well_name(row.get('surveyNo'))
            if not well_id:
                continue
            try:
                x_val = float(row.get('pointX'))
                y_val = float(row.get('pointY'))
                if pd.notna(x_val) and pd.notna(y_val):
                    well_coords[well_id] = (x_val, y_val)
            except (TypeError, ValueError):
                continue
        print(f"    从管点表提取到 {len(well_coords)} 个井号坐标")
    except Exception as e:
        print(f"    ⚠️ 读取管点表失败: {e}")
        return {}, {}, []
    
    pipe_network = {}
    well_connections = {}
    
    try:
        df_pipes = pd.read_excel(pipe_table_path, header=0)
        for idx, row in df_pipes.iterrows():
            start_well = clean_well_name(row.get('startNo'))
            end_well = clean_well_name(row.get('endNo'))
            if not start_well or not end_well or start_well == end_well:
                continue
            try:
                diameter = float(row.get('diameter', 0))
                length = float(row.get('length', 0))
            except (TypeError, ValueError):
                continue
            if diameter <= 0 or length <= 0:
                continue
            if start_well not in well_coords or end_well not in well_coords:
                continue
            pipe_key = tuple(sorted([start_well, end_well]))
            pipe_network[pipe_key] = {
                'start': start_well,
                'end': end_well,
                'diameter': diameter,
                'length': length,
                'start_coords': well_coords[start_well],
                'end_coords': well_coords[end_well]
            }
            if start_well not in well_connections:
                well_connections[start_well] = []
            if end_well not in well_connections:
                well_connections[end_well] = []
            well_connections[start_well].append(pipe_key)
            well_connections[end_well].append(pipe_key)
        print(f"    从管线表提取到 {len(pipe_network)} 条管道连接")
    except Exception as e:
        print(f"    ⚠️ 读取管线表失败: {e}")
        return {}, {}, []
    
    upstream_order = []
    node_degree = {well: len(conns) for well, conns in well_connections.items()}
    
    if well_connections:
        min_degree = min(node_degree.values())
        start_wells = [w for w, d in node_degree.items() if d == min_degree and d > 0]
        if not start_wells:
            start_wells = [list(well_connections.keys())[0]]
        visited_pipes = set()
        for start_well in start_wells:
            queue = [start_well]
            visited_wells = set([start_well])
            while queue:
                current_well = queue.pop(0)
                for pipe_key in well_connections.get(current_well, []):
                    if pipe_key in visited_pipes:
                        continue
                    visited_pipes.add(pipe_key)
                    if pipe_key not in upstream_order:
                        upstream_order.append(pipe_key)
                    pipe_info = pipe_network[pipe_key]
                    next_well = pipe_info['end'] if pipe_info['start'] == current_well else pipe_info['start']
                    if next_well not in visited_wells:
                        visited_wells.add(next_well)
                        queue.append(next_well)
        print(f"    计算拓补顺序完成，共 {len(upstream_order)} 条管道排序")
    
    return pipe_network, well_connections, upstream_order


def calculate_actual_volume_for_rows(rows, sheet, col_indices):
    total_volume = 0.0
    for r_item in rows:
        h1 = sheet.cell(row=r_item["row"], column=col_indices["起始井管段淤泥高度（cm）"]).value
        h2 = sheet.cell(row=r_item["row"], column=col_indices["终止井管段淤泥高度(cm)"]).value
        if h1 is not None and h2 is not None:
            try:
                avg_h = (float(h1) + float(h2)) / 2 / 100
                dia_str = r_item["dia"]
                if '*' in dia_str or 'x' in dia_str.lower() or '×' in dia_str:
                    dims = [float(d) for d in re.findall(r'\d+\.?\d*', dia_str)]
                    if len(dims) >= 2:
                        B_m = dims[0] / 1000.0
                        volume = B_m * avg_h * r_item["len"]
                        total_volume += volume
                else:
                    dims = [float(d) for d in re.findall(r'\d+\.?\d*', dia_str)]
                    if len(dims) >= 1:
                        D_m = dims[0] / 1000.0
                        R_m = D_m / 2.0
                        h_m = min(avg_h, D_m)
                        area = get_circle_segment_area(h_m, R_m)
                        volume = area * r_item["len"]
                        total_volume += volume
            except:
                pass
    return total_volume


def scale_heights_to_target(rows, sheet, col_indices, target_volume, max_scale=1.5, min_scale=0.5):
    if not rows:
        return
    current_volume = calculate_actual_volume_for_rows(rows, sheet, col_indices)
    if current_volume <= 0:
        return
    scale = target_volume / current_volume
    scale = max(min_scale, min(max_scale, scale))
    for r_item in rows:
        h1 = sheet.cell(row=r_item["row"], column=col_indices["起始井管段淤泥高度（cm）"]).value
        h2 = sheet.cell(row=r_item["row"], column=col_indices["终止井管段淤泥高度(cm)"]).value
        if h1 is not None and h2 is not None:
            try:
                new_h1 = float(h1) * math.sqrt(scale)
                new_h2 = float(h2) * math.sqrt(scale)
                if float(h1) == 0 and float(h2) == 0:
                    continue
                if new_h1 > 0 and new_h1 < 8:
                    new_h1 = 8.0
                if new_h2 > 0 and new_h2 < 8:
                    new_h2 = 8.0
                if r_item["max_h_cm"] is not None:
                    new_h1 = min(new_h1, r_item["max_h_cm"] * 0.85)
                    new_h2 = min(new_h2, r_item["max_h_cm"] * 0.85)
                new_h1 = avoid_boundary_fullness_for_height(new_h1, r_item["dia"], MAX_FULLNESS_PERCENT)
                new_h2 = avoid_boundary_fullness_for_height(new_h2, r_item["dia"], MAX_FULLNESS_PERCENT)
                # 强制修正
                new_h1, new_h2 = enforce_fullness_intervals(new_h1, new_h2, r_item["dia"], MAX_FULLNESS_PERCENT)
                sheet.cell(row=r_item["row"], column=col_indices["起始井管段淤泥高度（cm）"]).value = round_one_decimal(new_h1)
                sheet.cell(row=r_item["row"], column=col_indices["终止井管段淤泥高度(cm)"]).value = round_one_decimal(new_h2)
            except:
                pass


# ==================== 【清淤单价配置表】 ====================
PRICE_CONFIG = {
    "<=600": {
        "<20%": {"ex_tax": 17.02, "inc_tax": 18.55},
        "20%-60%": {"ex_tax": 29.77, "inc_tax": 32.45},
        ">60%": {"ex_tax": 43.12, "inc_tax": 47.00}
    },
    "600-800": {
        "<20%": {"ex_tax": 20.64, "inc_tax": 22.50},
        "20%-60%": {"ex_tax": 38.63, "inc_tax": 42.11},
        ">60%": {"ex_tax": 56.50, "inc_tax": 61.58}
    },
    "800-1000": {
        "<20%": {"ex_tax": 28.45, "inc_tax": 31.01},
        "20%-60%": {"ex_tax": 62.39, "inc_tax": 68.01},
        ">60%": {"ex_tax": 95.09, "inc_tax": 103.65}
    },
    "1000-1200": {
        "<20%": {"ex_tax": 39.59, "inc_tax": 43.15},
        "20%-60%": {"ex_tax": 100.46, "inc_tax": 109.50},
        ">60%": {"ex_tax": 166.06, "inc_tax": 181.00}
    },
    "1200-1500": {
        "<=60%": {"ex_tax": 152.29, "inc_tax": 166.00},
        ">60%": {"ex_tax": 237.61, "inc_tax": 259.00}
    },
    "1500-1800": {
        "<=60%": {"ex_tax": 243.30, "inc_tax": 265.20},
        ">60%": {"ex_tax": 327.98, "inc_tax": 357.50}
    },
    "1800-2000": {
        "<20%": {"ex_tax": 92.94, "inc_tax": 101.30},
        ">=20%": {"ex_tax": 92.94, "inc_tax": 101.30}
    }
}

AIRBAG_PRICE_CONFIG = {
    "气囊封堵的安装与拆除直径300mm": {"ex_tax": 600.00, "inc_tax": 654.00},
    "气囊封堵的安装与拆除直径400mm": {"ex_tax": 600.00, "inc_tax": 654.00},
    "气囊封堵的安装与拆除直径500mm": {"ex_tax": 600.00, "inc_tax": 654.00},
    "气囊封堵的安装与拆除直径600mm": {"ex_tax": 980.73, "inc_tax": 1069.00},
    "气囊封堵的安装与拆除直径800mm": {"ex_tax": 1684.40, "inc_tax": 1836.00},
    "气囊封堵的安装与拆除直径1000mm": {"ex_tax": 1684.40, "inc_tax": 1836.00},
    "气囊封堵的安装与拆除直径1200mm": {"ex_tax": 2317.25, "inc_tax": 2525.80},
    "气囊封堵的安装与拆除直径1500mm": {"ex_tax": 2317.25, "inc_tax": 2525.80},
    "气囊封堵的安装与拆除直径1800mm": {"ex_tax": 0.00, "inc_tax": 0.00},
    "气囊封堵的安装与拆除直径2000mm": {"ex_tax": 0.00, "inc_tax": 0.00}
}

def get_price(diameter, fullness):
    if diameter <= 600:
        group = "<=600"
        fullness_group = "<20%" if fullness < 20 else ("20%-60%" if fullness <= 60 else ">60%")
    elif diameter <= 800:
        group = "600-800"
        fullness_group = "<20%" if fullness < 20 else ("20%-60%" if fullness <= 60 else ">60%")
    elif diameter <= 1000:
        group = "800-1000"
        fullness_group = "<20%" if fullness < 20 else ("20%-60%" if fullness <= 60 else ">60%")
    elif diameter <= 1200:
        group = "1000-1200"
        fullness_group = "<20%" if fullness < 20 else ("20%-60%" if fullness <= 60 else ">60%")
    elif diameter <= 1500:
        group = "1200-1500"
        fullness_group = "<=60%" if fullness <= 60 else ">60%"
    elif diameter <= 1800:
        group = "1500-1800"
        fullness_group = "<=60%" if fullness <= 60 else ">60%"
    else:
        group = "1800-2000"
        fullness_group = "<20%" if fullness < 20 else ">=20%"
    try:
        prices = PRICE_CONFIG[group][fullness_group]
        return prices["ex_tax"], prices["inc_tax"]
    except KeyError:
        return 0.0, 0.0


def calculate_airbag_amounts_by_date(wb, sheet_names):
    date_summary = {}
    for sheet_name in sheet_names:
        if sheet_name not in wb.sheetnames:
            continue
        sheet = wb[sheet_name]
        header = [cell.value for cell in sheet[1]]
        date_col_idx = None
        for idx, col_name in enumerate(header):
            if col_name and ("日期" in str(col_name) or "时间" in str(col_name)):
                date_col_idx = idx + 1
                break
        if date_col_idx is None:
            continue
        airbag_cols = {}
        for col_name in AIRBAG_PRICE_CONFIG.keys():
            if col_name in header:
                airbag_cols[col_name] = header.index(col_name) + 1
        if not airbag_cols:
            continue
        for row in range(2, sheet.max_row + 1):
            date_val = sheet.cell(row=row, column=date_col_idx).value
            if date_val is None:
                continue
            if isinstance(date_val, datetime.datetime):
                date_str = date_val.strftime('%Y-%m-%d')
            else:
                date_str = str(date_val).strip()
            if not date_str:
                continue
            if date_str not in date_summary:
                date_summary[date_str] = {
                    "detail_counts": {k: 0.0 for k in AIRBAG_PRICE_CONFIG.keys()},
                    "total_ex_tax": 0.0,
                    "total_inc_tax": 0.0
                }
            for col_name, col_idx in airbag_cols.items():
                val = sheet.cell(row=row, column=col_idx).value
                if val is not None:
                    try:
                        qty = float(val)
                        if qty > 0:
                            date_summary[date_str]["detail_counts"][col_name] += qty
                            date_summary[date_str]["total_ex_tax"] += qty * AIRBAG_PRICE_CONFIG[col_name]["ex_tax"]
                            date_summary[date_str]["total_inc_tax"] += qty * AIRBAG_PRICE_CONFIG[col_name]["inc_tax"]
                    except ValueError:
                        pass
    return date_summary


def process_excel(file_path, output_path, generate_mode=False):
    if not os.path.exists(file_path):
        print(f"❌ 未找到文件: {file_path}，请检查路径！")
        return None

    wb = load_workbook(file_path, keep_vba=True)
    target_sheets = ["市政道路", "小区地块"]
    
    mode_desc = "【生成并写入新数据模式】" if generate_mode else "【计算并更新原执行文件】"
    print(f"\n🔄 正在运行: {mode_desc}...")

    topology_data = None
    upstream_order = []
    
    if generate_mode and globals().get('ENABLE_TOPOLOGY_LOGIC', False):
        try:
            pipe_network, well_connections, upstream_order = load_pipe_topology(
                PIPE_TABLE_PATH, POINT_TABLE_PATH
            )
            topology_data = {
                'pipe_network': pipe_network,
                'well_connections': well_connections,
                'upstream_order': upstream_order
            }
            print(f"    拓补图加载成功，共 {len(upstream_order)} 条管道排序")
        except Exception as e:
            print(f"    ⚠️ 拓补图加载失败: {e}，将使用原有逻辑")
            topology_data = None

    silt_summary = {}

    for sheet_name in target_sheets:
        if sheet_name not in wb.sheetnames:
            continue
            
        sheet = wb[sheet_name]
        header = [cell.value for cell in sheet[1]]
        
        required_headers = {
            "起始井管段编号": "起始井管段编号",
            "终止井管段编号": "终止井管段编号",
            "管径(mm)": "管径(mm)",
            "起始井管段淤泥高度（cm）": "起始井管段淤泥高度（cm）",
            "终止井管段淤泥高度(cm)": "终止井管段淤泥高度(cm)",
            "管长(m)": "管长(m)",
            "管段淤泥充满度(%)": "管段淤泥充满度(%)",
            "管段淤泥量(m³)": "管段淤泥量(m³)",
            "占比范围": "占比范围",  
        }

        col_indices = {}
        for key, name in required_headers.items():
            if name in header:
                col_indices[key] = header.index(name) + 1
            else:
                new_col_idx = len(header) + 1
                sheet.cell(row=1, column=new_col_idx).value = name
                header.append(name)
                col_indices[key] = new_col_idx

        custom_heights_cache = {}

        if generate_mode:
            print(f"  👉 正在分配 {sheet_name} 淤泥量...")
            
            keep_existing = globals().get('KEEP_EXISTING_HEIGHTS', False)
            enable_threshold = globals().get('ENABLE_CIRCULAR_THRESHOLD_LOGIC', False)
            threshold_val = globals().get('CIRCULAR_DIAMETER_THRESHOLD', 600)
            enable_small_zero = globals().get('ENABLE_SMALL_CIRCULAR_ZERO_LOGIC', False)
            small_threshold = globals().get('SMALL_CIRCULAR_DIAMETER_THRESHOLD', 300)
            enable_custom_range = globals().get('ENABLE_CUSTOM_DIAMETER_RANGE', False)
            custom_ranges = globals().get('CUSTOM_DIAMETER_RANGES', {})
            write_custom_height = globals().get('WRITE_CUSTOM_HEIGHT_TO_EXCEL', False)
            enable_topology = globals().get('ENABLE_TOPOLOGY_LOGIC', False) and topology_data is not None
            
            if enable_threshold:
                print(f"     [提示] 已开启管径阈值逻辑：圆形管 >= {threshold_val}mm 且已有高度则引用")
            if enable_small_zero:
                print(f"     [提示] 小管径圆形管 <= {small_threshold}mm 淤泥高度设为0")
            if enable_topology:
                print(f"     [提示] 已开启拓补图逻辑")
                print(f"            上游(前30%): 淤泥少，可做可不做（仅限管径≤{UPSTREAM_ALLOW_ZERO_MAX_DIAMETER}mm）")
                print(f"            中游(30%-70%): 淤泥正常")
                print(f"            下游(70%-100%): 淤泥多")
                print(f"     [提示] 🔴 大管径阈值: ≥{LARGE_PIPE_THRESHOLD}mm")
                print(f"            大管径上游: {LARGE_PIPE_SILT_RANGE['upstream'][0]}-{LARGE_PIPE_SILT_RANGE['upstream'][1]}cm")
                print(f"            大管径中游: {LARGE_PIPE_SILT_RANGE['middle'][0]}-{LARGE_PIPE_SILT_RANGE['middle'][1]}cm")
                print(f"            大管径下游: {LARGE_PIPE_SILT_RANGE['downstream'][0]}-{LARGE_PIPE_SILT_RANGE['downstream'][1]}cm")
                print(f"            小管径上游: {SMALL_PIPE_SILT_RANGE['upstream'][0]}-{SMALL_PIPE_SILT_RANGE['upstream'][1]}cm")
                print(f"            小管径中游: {SMALL_PIPE_SILT_RANGE['middle'][0]}-{SMALL_PIPE_SILT_RANGE['middle'][1]}cm")
                print(f"            小管径下游: {SMALL_PIPE_SILT_RANGE['downstream'][0]}-{SMALL_PIPE_SILT_RANGE['downstream'][1]}cm")
            print(f"     [提示] 矩形管道面积 <= {RECTANGLE_NO_SILT_AREA_THRESHOLD} mm² 不做淤泥")
            print(f"     [提示] 上游允许不做淤泥的最大管径: {UPSTREAM_ALLOW_ZERO_MAX_DIAMETER}mm")

            date_col_idx = None
            for idx, col_name in enumerate(header):
                if col_name and ("日期" in str(col_name) or "时间" in str(col_name)):
                    date_col_idx = idx + 1
                    break
            
            # 收集所有有效行
            valid_rows = []
            for row in range(2, sheet.max_row + 1):
                v_len = sheet.cell(row=row, column=col_indices["管长(m)"]).value
                v_dia = sheet.cell(row=row, column=col_indices["管径(mm)"]).value
                if v_len is not None and v_dia is not None:
                    try:
                        f_len = float(v_len)
                        if f_len > 0:
                            dia_str = str(v_dia).strip()
                            is_circular = False
                            eval_dia = 0.0
                            rect_area = None  # 矩形面积（mm²）
                            # 检查是否为矩形
                            if '*' in dia_str or 'x' in dia_str.lower() or '×' in dia_str:
                                dims = [float(d) for d in re.findall(r'\d+\.?\d*', dia_str)]
                                if len(dims) >= 2:
                                    # 计算面积
                                    rect_area = dims[0] * dims[1]
                                    is_circular = False
                                    eval_dia = sum(dims[:2]) / 2.0  # 等效直径
                                else:
                                    # 格式异常，视为非矩形
                                    is_circular = True  # 当作圆形处理？但实际不含分隔符，按圆形
                                    dims = [float(d) for d in re.findall(r'\d+\.?\d*', dia_str)]
                                    if len(dims) >= 1:
                                        eval_dia = dims[0]
                            else:
                                # 圆形
                                dims = [float(d) for d in re.findall(r'\d+\.?\d*', dia_str)]
                                if len(dims) >= 1:
                                    eval_dia = dims[0]
                                    is_circular = True
                            
                            v_start = sheet.cell(row=row, column=col_indices["起始井管段编号"]).value
                            v_end = sheet.cell(row=row, column=col_indices["终止井管段编号"]).value
                            start_well = clean_well_name(str(v_start)) if v_start else ""
                            end_well = clean_well_name(str(v_end)) if v_end else ""
                            date_val = sheet.cell(row=row, column=date_col_idx).value if date_col_idx else ""
                            if isinstance(date_val, datetime.datetime):
                                date_val = date_val.strftime('%Y-%m-%d')
                            max_h = get_max_height_for_fullness(dia_str, MAX_FULLNESS_PERCENT)
                            is_large, eff_dia = is_large_pipe(dia_str)
                            valid_rows.append({
                                "row": row,
                                "date": str(date_val) if date_val else "",
                                "len": f_len,
                                "dia": dia_str,
                                "dia_raw": v_dia,
                                "max_h_cm": max_h,
                                "start_well": start_well,
                                "end_well": end_well,
                                "is_circular": is_circular,
                                "eval_dia": eval_dia,
                                "is_large": is_large,
                                "eff_dia": eff_dia,
                                "rect_area": rect_area,
                                "v_h1": sheet.cell(row=row, column=col_indices["起始井管段淤泥高度（cm）"]).value,
                                "v_h2": sheet.cell(row=row, column=col_indices["终止井管段淤泥高度(cm)"]).value
                            })
                    except ValueError:
                        pass

            # 根据拓补图排序
            if enable_topology and topology_data:
                for r_item in valid_rows:
                    if r_item["start_well"] and r_item["end_well"]:
                        pipe_key = tuple(sorted([r_item["start_well"], r_item["end_well"]]))
                        if pipe_key in upstream_order:
                            r_item["topology_pos"] = upstream_order.index(pipe_key)
                        else:
                            r_item["topology_pos"] = -1
                    else:
                        r_item["topology_pos"] = -1
                date_groups = {}
                for r_item in valid_rows:
                    date_key = r_item["date"]
                    if date_key not in date_groups:
                        date_groups[date_key] = []
                    date_groups[date_key].append(r_item)
                for date_key in date_groups:
                    date_groups[date_key].sort(key=lambda x: x["topology_pos"] if x["topology_pos"] >= 0 else 999)
                valid_rows = []
                for date_key in sorted(date_groups.keys()):
                    valid_rows.extend(date_groups[date_key])
                print(f"    已按拓扑顺序排序 {len(valid_rows)} 条管道")
            
            large_pipe_rows = [r for r in valid_rows if r["is_large"]]
            small_pipe_rows = [r for r in valid_rows if not r["is_large"]]
            print(f"    🔴 大管径管道 (≥{LARGE_PIPE_THRESHOLD}mm): {len(large_pipe_rows)} 条")
            print(f"    🔵 小管径管道 (<{LARGE_PIPE_THRESHOLD}mm): {len(small_pipe_rows)} 条")
            
            total_length_km = sum(r["len"] for r in valid_rows) / 1000.0
            large_length_km = sum(r["len"] for r in large_pipe_rows) / 1000.0
            small_length_km = sum(r["len"] for r in small_pipe_rows) / 1000.0
            print(f"    总长度: {total_length_km:.3f} km")
            print(f"    大管径长度: {large_length_km:.3f} km")
            print(f"    小管径长度: {small_length_km:.3f} km")
            
            if ENABLE_VOLUME_PER_KM_CONTROL and sheet_name in SILT_VOLUME_PER_KM:
                vol_range = SILT_VOLUME_PER_KM[sheet_name]
                vol_per_km = random.uniform(vol_range["min"], vol_range["max"])
                small_target_volume = vol_per_km * small_length_km
                print(f"    🔵 小管径每公里目标: {vol_per_km:.2f} m³/km")
                print(f"    🔵 小管径目标总体积: {small_target_volume:.2f} m³")
            else:
                small_target_volume = random.uniform(18.0, 25.0) * small_length_km
            print(f"    🔴 大管径不参与每公里控制，按位置分配")
            
            date_groups = {}
            for r_item in valid_rows:
                date_key = r_item["date"]
                if date_key not in date_groups:
                    date_groups[date_key] = []
                date_groups[date_key].append(r_item)
            
            total_processed = 0
            
            # ===== 第一步：处理所有管道 =====
            for date_key, rows_in_date in date_groups.items():
                total_in_date = len(rows_in_date)
                if total_in_date == 0:
                    continue
                rows_sorted = sorted(rows_in_date, key=lambda x: (not x["is_large"], x["topology_pos"] if x["topology_pos"] >= 0 else 999))
                prev_height = None
                for idx, r_item in enumerate(rows_sorted):
                    # ----- 新增：矩形管道面积阈值判断 -----
                    if not r_item["is_circular"] and r_item["rect_area"] is not None and r_item["rect_area"] <= RECTANGLE_NO_SILT_AREA_THRESHOLD:
                        # 设置为0
                        sheet.cell(row=r_item["row"], column=col_indices["起始井管段淤泥高度（cm）"]).value = 0.0
                        sheet.cell(row=r_item["row"], column=col_indices["终止井管段淤泥高度(cm)"]).value = 0.0
                        prev_height = 0.0
                        continue
                    
                    # 检查是否已有数据且需要保留（保留也会被强制修正）
                    has_existing_data = (r_item["v_h1"] is not None and str(r_item["v_h1"]).strip() != '') or \
                                       (r_item["v_h2"] is not None and str(r_item["v_h2"]).strip() != '')
                    use_existing = False
                    if enable_threshold and r_item["is_circular"]:
                        if r_item["eval_dia"] >= threshold_val and has_existing_data:
                            use_existing = True
                    
                    if use_existing:
                        # 保留已有数据，但必须强制修正到合法区间
                        h1 = sheet.cell(row=r_item["row"], column=col_indices["起始井管段淤泥高度（cm）"]).value
                        h2 = sheet.cell(row=r_item["row"], column=col_indices["终止井管段淤泥高度(cm)"]).value
                        if h1 is not None and h2 is not None:
                            new_h1, new_h2 = enforce_fullness_intervals(float(h1), float(h2), r_item["dia"], MAX_FULLNESS_PERCENT)
                            sheet.cell(row=r_item["row"], column=col_indices["起始井管段淤泥高度（cm）"]).value = new_h1
                            sheet.cell(row=r_item["row"], column=col_indices["终止井管段淤泥高度(cm)"]).value = new_h2
                        prev_height = (float(h1) + float(h2)) / 2 if h1 and h2 else None
                        continue
                    
                    # 自定义管径范围（仅对圆形管）
                    if enable_custom_range and r_item["is_circular"] and int(r_item["eval_dia"]) in custom_ranges:
                        min_h, max_h = custom_ranges[int(r_item["eval_dia"])]
                        rand_h = round_one_decimal(random.uniform(min_h, max_h))
                        rand_h = avoid_boundary_fullness_for_height(rand_h, r_item["dia"], MAX_FULLNESS_PERCENT)
                        custom_heights_cache[r_item["row"]] = rand_h
                        if write_custom_height:
                            h1 = rand_h
                            h2 = rand_h
                            h1, h2 = enforce_fullness_intervals(h1, h2, r_item["dia"], MAX_FULLNESS_PERCENT)
                            sheet.cell(row=r_item["row"], column=col_indices["起始井管段淤泥高度（cm）"]).value = h1
                            sheet.cell(row=r_item["row"], column=col_indices["终止井管段淤泥高度(cm)"]).value = h2
                        prev_height = rand_h
                        continue
                    
                    # 小管径圆形管设为0
                    if enable_small_zero and r_item["is_circular"] and r_item["eval_dia"] <= small_threshold:
                        sheet.cell(row=r_item["row"], column=col_indices["起始井管段淤泥高度（cm）"]).value = 0.0
                        sheet.cell(row=r_item["row"], column=col_indices["终止井管段淤泥高度(cm)"]).value = 0.0
                        prev_height = 0.0
                        continue
                    
                    # 获取位置分类
                    total_pipes = len([r for r in rows_in_date if r["topology_pos"] >= 0])
                    if enable_topology and r_item["topology_pos"] >= 0 and total_pipes > 0:
                        position_category = get_position_category(r_item["topology_pos"], total_pipes)
                    else:
                        position_category = "middle"
                    is_exit_pipe = False
                    if enable_topology and r_item["topology_pos"] >= 0 and total_pipes > 0:
                        if r_item["topology_pos"] >= total_pipes - EXIT_PIPE_POSITION_OFFSET:
                            is_exit_pipe = True
                            position_category = "downstream"
                    
                    # ===== 生成初始高度（cm） =====
                    # 先确定范围
                    if r_item["is_large"]:
                        if is_exit_pipe:
                            silt_range = (max(LARGE_PIPE_SILT_RANGE["downstream"][0], 25), 
                                         min(LARGE_PIPE_SILT_RANGE["downstream"][1], 45))
                        else:
                            silt_range = LARGE_PIPE_SILT_RANGE[position_category]
                    else:
                        if is_exit_pipe:
                            silt_range = (max(SMALL_PIPE_SILT_RANGE["downstream"][0], 12), 
                                         SMALL_PIPE_SILT_RANGE["downstream"][1])
                        else:
                            silt_range = SMALL_PIPE_SILT_RANGE[position_category]
                    
                    # 判断是否允许设为0
                    allow_zero = False
                    # 只有在 upstream 位置且管径（等效直径） <= 500mm 时允许概率性设为0
                    if position_category == "upstream" and r_item["eff_dia"] <= UPSTREAM_ALLOW_ZERO_MAX_DIAMETER:
                        allow_zero = True
                    
                    # 生成高度
                    if allow_zero:
                        # 根据大/小管径设置不同的概率
                        if r_item["is_large"]:
                            zero_prob = 0.2  # 大管径上游允许0的概率（但限制≤500，实际上大管径>1000不会进入，但保留）
                        else:
                            zero_prob = 0.4  # 小管径上游允许0的概率（≤500）
                        if random.random() < zero_prob:
                            height = 0.0
                        else:
                            # 从范围中随机取一个非零值
                            # 注意：对于上游小管径，范围可能包含0，但我们要取大于0的值
                            if silt_range[0] == 0:
                                # 范围从0开始，则从0.1到上限
                                low = 0.1
                            else:
                                low = silt_range[0]
                            height = round_one_decimal(random.uniform(max(low, 0.1), silt_range[1]))
                    else:
                        # 不允许为0，必须生成非零高度
                        if silt_range[0] == 0:
                            low = 0.1  # 至少0.1cm
                        else:
                            low = silt_range[0]
                        height = round_one_decimal(random.uniform(max(low, 0.1), silt_range[1]))
                        # 但也要考虑中游、下游的随机0概率（保留原逻辑，但只有允许0的才可能为0）
                        # 我们可以在非上游位置也保留原逻辑中的一些随机0，但需要符合管径限制
                        # 为了完全遵守“只有≤500上游可为0”，我们把中游和下游的0概率去掉
                        # 原代码中中游有15%概率0，下游没有，但我们现在统一：只有上游且≤500可0
                        # 所以不在这里加额外0概率
                    
                    # 后续约束
                    if r_item["max_h_cm"] is not None and height > 0:
                        height = min(height, r_item["max_h_cm"] * 0.85)
                    max_allowed = 45 if r_item["is_large"] else 25
                    if height > 0:
                        height = min(height, max_allowed)
                    if height > 0 and height < 8 and r_item["is_large"]:
                        height = 8.0
                    height = avoid_boundary_fullness_for_height(height, r_item["dia"], MAX_FULLNESS_PERCENT)
                    
                    if height > 0:
                        diff = round(random.uniform(1.0, 4.0), 1)
                        if random.random() < 0.5:
                            start_cm = height
                            end_cm = min(height + diff, height + 5)
                            if r_item["is_large"]:
                                end_cm = min(end_cm, 45)
                            else:
                                end_cm = min(end_cm, 25)
                        else:
                            end_cm = height
                            start_cm = min(height + diff, height + 5)
                            if r_item["is_large"]:
                                start_cm = min(start_cm, 45)
                            else:
                                start_cm = min(start_cm, 25)
                        start_cm, end_cm = adjust_start_end_heights(start_cm, end_cm, r_item["dia"], MAX_FULLNESS_PERCENT)
                    else:
                        start_cm, end_cm = 0.0, 0.0
                    
                    # 强制修正
                    start_cm, end_cm = enforce_fullness_intervals(start_cm, end_cm, r_item["dia"], MAX_FULLNESS_PERCENT)
                    
                    sheet.cell(row=r_item["row"], column=col_indices["起始井管段淤泥高度（cm）"]).value = start_cm
                    sheet.cell(row=r_item["row"], column=col_indices["终止井管段淤泥高度(cm)"]).value = end_cm
                    
                    if start_cm > 0 or end_cm > 0:
                        prev_height = (start_cm + end_cm) / 2
                    else:
                        prev_height = 0.0
                    total_processed += 1
            
            # ===== 第二步：只对小管径进行体积缩放 =====
            if ENABLE_VOLUME_PER_KM_CONTROL and small_target_volume > 0 and len(small_pipe_rows) > 0 and small_length_km > 0:
                print(f"    🔵 正在进行小管径体积调整...")
                current_small_volume = calculate_actual_volume_for_rows(small_pipe_rows, sheet, col_indices)
                print(f"    调整前小管径体积: {current_small_volume:.2f} m³")
                if current_small_volume > 0:
                    deviation = abs(current_small_volume - small_target_volume) / small_target_volume
                    if deviation > 0.1:
                        small_date_groups = {}
                        for r_item in small_pipe_rows:
                            date_key = r_item["date"]
                            if date_key not in small_date_groups:
                                small_date_groups[date_key] = []
                            small_date_groups[date_key].append(r_item)
                        for date_key, rows_in_date in small_date_groups.items():
                            if len(rows_in_date) == 0:
                                continue
                            date_length_km = sum(r["len"] for r in rows_in_date) / 1000.0
                            if small_length_km > 0:
                                date_target_volume = small_target_volume * (date_length_km / small_length_km)
                            else:
                                date_target_volume = 0
                            if date_target_volume > 0:
                                scale_heights_to_target(rows_in_date, sheet, col_indices, date_target_volume)
                        # 缩放后统一修正（scale_heights_to_target内部已修正，但再修一遍确保）
                        for r_item in small_pipe_rows:
                            h1 = sheet.cell(row=r_item["row"], column=col_indices["起始井管段淤泥高度（cm）"]).value
                            h2 = sheet.cell(row=r_item["row"], column=col_indices["终止井管段淤泥高度(cm)"]).value
                            if h1 is not None and h2 is not None and (h1 > 0 or h2 > 0):
                                new_h1, new_h2 = enforce_fullness_intervals(h1, h2, r_item["dia"], MAX_FULLNESS_PERCENT)
                                sheet.cell(row=r_item["row"], column=col_indices["起始井管段淤泥高度（cm）"]).value = new_h1
                                sheet.cell(row=r_item["row"], column=col_indices["终止井管段淤泥高度(cm)"]).value = new_h2
                        adjusted_small_volume = calculate_actual_volume_for_rows(small_pipe_rows, sheet, col_indices)
                        print(f"    调整后小管径体积: {adjusted_small_volume:.2f} m³")
                        print(f"    小管径实际每公里: {adjusted_small_volume / small_length_km:.2f} m³/km")
            
            # 计算并打印最终体积
            large_volume = calculate_actual_volume_for_rows(large_pipe_rows, sheet, col_indices)
            final_small_volume = calculate_actual_volume_for_rows(small_pipe_rows, sheet, col_indices)
            final_total_volume = large_volume + final_small_volume
            print(f"    🔴 大管径管段体积: {large_volume:.2f} m³ (不参与每公里控制)")
            print(f"    🔵 小管径管段体积: {final_small_volume:.2f} m³")
            print(f"    📊 总体积: {final_total_volume:.2f} m³")
            print(f"    📊 总每公里: {final_total_volume / total_length_km:.2f} m³/km" if total_length_km > 0 else "")
            print(f"    处理完成，共分配 {total_processed} 条管道")

        # ==================== 核心计算逻辑（含二次修正） ====================
        sheet_silt_ex_tax = 0.0
        sheet_silt_inc_tax = 0.0
        sheet_silt_volume = 0.0

        for row in range(2, sheet.max_row + 1):
            v_dia = sheet.cell(row=row, column=col_indices["管径(mm)"]).value
            v_h1 = sheet.cell(row=row, column=col_indices["起始井管段淤泥高度（cm）"]).value
            v_h2 = sheet.cell(row=row, column=col_indices["终止井管段淤泥高度(cm)"]).value
            v_len = sheet.cell(row=row, column=col_indices["管长(m)"]).value

            if v_dia is None or v_h1 is None or v_h2 is None or v_len is None:
                continue

            # 如果生成模式且自定义范围缓存，可能已修正，但再次确保
            if generate_mode and globals().get('ENABLE_CUSTOM_DIAMETER_RANGE', False) and (row in custom_heights_cache):
                v_h1 = custom_heights_cache[row]
                v_h2 = custom_heights_cache[row]

            try:
                # 先修正当前行的高度（确保符合区间）
                dia_str = str(v_dia).strip()
                if float(v_h1) > 0 or float(v_h2) > 0:
                    new_h1, new_h2 = enforce_fullness_intervals(float(v_h1), float(v_h2), dia_str, MAX_FULLNESS_PERCENT)
                    if new_h1 != float(v_h1) or new_h2 != float(v_h2):
                        sheet.cell(row=row, column=col_indices["起始井管段淤泥高度（cm）"]).value = new_h1
                        sheet.cell(row=row, column=col_indices["终止井管段淤泥高度(cm)"]).value = new_h2
                        v_h1 = new_h1
                        v_h2 = new_h2
                else:
                    # 若均为0，保持0
                    pass

                h1_m = float(v_h1) / 100.0
                h2_m = float(v_h2) / 100.0
                L_m = float(v_len)
                if L_m <= 0: continue

                avg_h_m = (h1_m + h2_m) / 2.0
                h_m = avg_h_m
                eval_diameter = 0.0

                if '*' in dia_str or 'x' in dia_str.lower() or '×' in dia_str:
                    dims = [float(d) for d in re.findall(r'\d+\.?\d*', dia_str)]
                    if len(dims) < 2: continue
                    B_m = dims[0] / 1000.0  
                    H_m = dims[1] / 1000.0  
                    eval_diameter = sum(dims[:2]) / 2.0  
                    h_m = min(h_m, H_m)
                    raw_fullness = (h_m / H_m) * 100
                    raw_volume = B_m * h_m * L_m
                else:
                    dims = [float(d) for d in re.findall(r'\d+\.?\d*', dia_str)]
                    if len(dims) < 1: continue
                    D_m = dims[0] / 1000.0
                    R_m = D_m / 2.0
                    eval_diameter = dims[0]
                    h_m = min(h_m, D_m)
                    A_silt = get_circle_segment_area(h_m, R_m)
                    raw_fullness = (h_m / D_m) * 100
                    raw_volume = A_silt * L_m

                final_fullness = round_three_decimals(raw_fullness)
                final_volume = round_three_decimals(raw_volume)

                # 再次检查充满度是否合法（若非法则强制修正并重新计算）
                if final_fullness > 0:
                    in_allowed = False
                    for low, high in ALLOWED_FULLNESS_INTERVALS:
                        if low - 0.01 <= final_fullness <= high + 0.01:
                            in_allowed = True
                            break
                    if not in_allowed:
                        # 强制修正高度
                        new_h1, new_h2 = enforce_fullness_intervals(float(v_h1), float(v_h2), dia_str, MAX_FULLNESS_PERCENT)
                        sheet.cell(row=row, column=col_indices["起始井管段淤泥高度（cm）"]).value = new_h1
                        sheet.cell(row=row, column=col_indices["终止井管段淤泥高度(cm)"]).value = new_h2
                        # 重新计算
                        v_h1 = new_h1
                        v_h2 = new_h2
                        h1_m = float(v_h1) / 100.0
                        h2_m = float(v_h2) / 100.0
                        avg_h_m = (h1_m + h2_m) / 2.0
                        h_m = avg_h_m
                        if '*' in dia_str or 'x' in dia_str.lower() or '×' in dia_str:
                            h_m = min(h_m, H_m)
                            raw_fullness = (h_m / H_m) * 100
                            raw_volume = B_m * h_m * L_m
                        else:
                            h_m = min(h_m, D_m)
                            A_silt = get_circle_segment_area(h_m, R_m)
                            raw_fullness = (h_m / D_m) * 100
                            raw_volume = A_silt * L_m
                        final_fullness = round_three_decimals(raw_fullness)
                        final_volume = round_three_decimals(raw_volume)

                if final_fullness < (20.0 - 1e-9): range_label = "1/5以内"
                elif final_fullness <= (60.0 + 1e-9): range_label = "3/5以内"
                else: range_label = "3/5以外"

                price_ex_tax, price_inc_tax = get_price(eval_diameter, final_fullness)
                if price_ex_tax == 0.0 and price_inc_tax == 0.0: continue

                total_ex_tax = price_ex_tax * L_m
                total_inc_tax = price_inc_tax * L_m

                final_total_ex_tax = round_two_decimals(total_ex_tax)
                final_total_inc_tax = round_two_decimals(total_inc_tax)

                sheet_silt_volume += final_volume
                sheet_silt_ex_tax += final_total_ex_tax
                sheet_silt_inc_tax += final_total_inc_tax

                sheet.cell(row=row, column=col_indices["管段淤泥充满度(%)"]).value = final_fullness
                sheet.cell(row=row, column=col_indices["管段淤泥量(m³)"]).value = final_volume
                sheet.cell(row=row, column=col_indices["占比范围"]).value = range_label  
                sheet.cell(row=row, column=col_indices["淤泥量单价/元（不含税）"]).value = price_ex_tax
                sheet.cell(row=row, column=col_indices["淤泥量单价/元（9%增值税）"]).value = price_inc_tax
                sheet.cell(row=row, column=col_indices["淤泥量总价/元（不含税）"]).value = final_total_ex_tax
                sheet.cell(row=row, column=col_indices["淤泥量总价/元（9%增值税）"]).value = final_total_inc_tax

            except Exception:
                continue

        silt_summary[sheet_name] = {
            "volume": round_three_decimals(sheet_silt_volume),
            "ex_tax": round_two_decimals(sheet_silt_ex_tax),
            "inc_tax": round_two_decimals(sheet_silt_inc_tax)
        }

    # 气囊封堵统计
    airbag_sheets = ["市政道路", "小区地块"]
    airbag_summary = calculate_airbag_amounts_by_date(wb, airbag_sheets)

    airbag_total_ex = sum(v["total_ex_tax"] for v in airbag_summary.values())
    airbag_total_inc = sum(v["total_inc_tax"] for v in airbag_summary.values())

    total_all_ex = sum(v["ex_tax"] for v in silt_summary.values()) + airbag_total_ex
    total_all_inc = sum(v["inc_tax"] for v in silt_summary.values()) + airbag_total_inc

    if output_path:
        try:
            wb.save(output_path)
            print(f"  💾 数据已保存至: {output_path}")
        except PermissionError:
            print(f"  ❌ 保存失败！请关闭Excel后重试。")

    return {
        "silt": silt_summary,
        "airbag": airbag_summary,
        "silt_total_ex": round_two_decimals(sum(v["ex_tax"] for v in silt_summary.values())),
        "silt_total_inc": round_two_decimals(sum(v["inc_tax"] for v in silt_summary.values())),
        "airbag_total_ex": round_two_decimals(airbag_total_ex),
        "airbag_total_inc": round_two_decimals(airbag_total_inc),
        "total_ex": round_two_decimals(total_all_ex),
        "total_inc": round_two_decimals(total_all_inc)
    }


# ==================== 【主程序入口】 ====================
if __name__ == "__main__":
    print("=" * 80)
    print("  鄂州清淤检测 - 淤泥量智能分配系统（拓补图 + 大管径优先 + 充满度区间强制 + 矩形小管不做 + 上游零淤限制）")
    print("=" * 80)
    print("\n📋 配置信息:")
    print(f"  • 输入文件: {TARGET_FILE}")
    print(f"  • 输出文件: {NEW_FILE_PATH}")
    print(f"  • 拓补图启用: {ENABLE_TOPOLOGY_LOGIC}")
    if ENABLE_TOPOLOGY_LOGIC:
        print(f"  • 管线表: {PIPE_TABLE_PATH}")
        print(f"  • 管点表: {POINT_TABLE_PATH}")
    print(f"  • 🔴 大管径阈值: ≥{LARGE_PIPE_THRESHOLD}mm")
    print(f"  • 🔴 大管径淤泥范围: 上游{LARGE_PIPE_SILT_RANGE['upstream'][0]}-{LARGE_PIPE_SILT_RANGE['upstream'][1]}cm, 中游{LARGE_PIPE_SILT_RANGE['middle'][0]}-{LARGE_PIPE_SILT_RANGE['middle'][1]}cm, 下游{LARGE_PIPE_SILT_RANGE['downstream'][0]}-{LARGE_PIPE_SILT_RANGE['downstream'][1]}cm")
    print(f"  • 🔵 小管径淤泥范围: 上游{SMALL_PIPE_SILT_RANGE['upstream'][0]}-{SMALL_PIPE_SILT_RANGE['upstream'][1]}cm, 中游{SMALL_PIPE_SILT_RANGE['middle'][0]}-{SMALL_PIPE_SILT_RANGE['middle'][1]}cm, 下游{SMALL_PIPE_SILT_RANGE['downstream'][0]}-{SMALL_PIPE_SILT_RANGE['downstream'][1]}cm")
    print(f"  • 每公里控制: {ENABLE_VOLUME_PER_KM_CONTROL} (仅对小管径生效)")
    if ENABLE_VOLUME_PER_KM_CONTROL:
        for sheet, vol_range in SILT_VOLUME_PER_KM.items():
            print(f"    - {sheet}: {vol_range['min']:.1f} ~ {vol_range['max']:.1f} m³/km")
    print(f"  • ✅ 强制充满度区间: {ALLOWED_FULLNESS_INTERVALS}")
    print(f"  • 🟧 矩形管道不做淤泥面积阈值: <= {RECTANGLE_NO_SILT_AREA_THRESHOLD} mm²")
    print(f"  • 🚫 上游允许不做淤泥的最大管径: {UPSTREAM_ALLOW_ZERO_MAX_DIAMETER} mm (超过此管径即使上游也必须有淤泥)")
    print("=" * 80)

    # 阶段一：分析并更新原执行文件
    print("\n🚀 [阶段一] 分析并更新【原执行文件】")
    print("-" * 80)
    original_data = process_excel(TARGET_FILE, output_path=TARGET_FILE, generate_mode=False)

    # 阶段二：生成新文件
    print("\n" + "=" * 80)
    print("🚀 [阶段二] 生成新文件")
    print("-" * 80)
    new_data = process_excel(TARGET_FILE, output_path=NEW_FILE_PATH, generate_mode=True)

    # 输出对比报告
    if original_data and new_data:
        print("\n" + "=" * 80)
        print("  📊 对比报告")
        print("=" * 80)
        
        print("\n【💰 执行原文件费用】")
        print(f"  清淤费用（不含税）：{original_data['silt_total_ex']:>12,.2f} 元")
        print(f"  清淤费用（含税）  ：{original_data['silt_total_inc']:>12,.2f} 元")
        print(f"  气囊费用（不含税）：{original_data['airbag_total_ex']:>12,.2f} 元")
        print(f"  气囊费用（含税）  ：{original_data['airbag_total_inc']:>12,.2f} 元")
        print(f"  总费用（不含税）  ：{original_data['total_ex']:>12,.2f} 元")
        print(f"  总费用（含税）    ：{original_data['total_inc']:>12,.2f} 元")
        
        print("\n【💰 生成新文件费用】")
        print(f"  清淤费用（不含税）：{new_data['silt_total_ex']:>12,.2f} 元")
        print(f"  清淤费用（含税）  ：{new_data['silt_total_inc']:>12,.2f} 元")
        print(f"  气囊费用（不含税）：{new_data['airbag_total_ex']:>12,.2f} 元")
        print(f"  气囊费用（含税）  ：{new_data['airbag_total_inc']:>12,.2f} 元")
        print(f"  总费用（不含税）  ：{new_data['total_ex']:>12,.2f} 元")
        print(f"  总费用（含税）    ：{new_data['total_inc']:>12,.2f} 元")

        print("\n【 📏 清淤体积对比 】")
        for sheet in original_data['silt'].keys():
            v_orig = original_data['silt'][sheet]['volume']
            v_new = new_data['silt'].get(sheet, {}).get('volume', 0.0)
            diff = round(v_new - v_orig, 3)
            trend = "📈增加" if diff > 0 else ("📉减少" if diff < 0 else "持平")
            print(f" 🔸 {sheet}: 原体积 {v_orig:>8} m³  ➜  新体积 {v_new:>8} m³   (差异: {diff:>7} m³ {trend})")
            
        print("\n【 💲 清淤单项费用对比 (含税) 】")
        for sheet in original_data['silt'].keys():
            c_orig = original_data['silt'][sheet]['inc_tax']
            c_new = new_data['silt'].get(sheet, {}).get('inc_tax', 0.0)
            diff_c = round(c_new - c_orig, 2)
            trend_c = "📈增加" if diff_c > 0 else ("📉减少" if diff_c < 0 else "持平")
            print(f" 🔹 {sheet}: 原费用 {c_orig:>10} 元 ➜  新费用 {c_new:>10} 元  (差异: {diff_c:>9} 元 {trend_c})")

        if new_data['airbag']:
            print("\n【📅 新文件每日气囊封堵统计】")
            for date_str in sorted(new_data['airbag'].keys()):
                info = new_data['airbag'][date_str]
                print(f"  📆 {date_str}:")
                for name, qty in info['detail_counts'].items():
                    if qty > 0:
                        print(f"      {name}: {qty} 处")
                print(f"      合计不含税: {info['total_ex_tax']:.2f} 元")
                print(f"      合计含税:   {info['total_inc_tax']:.2f} 元")

        print("\n" + "=" * 80)
        print("✨ 所有任务处理完毕！")
        print("=" * 80)