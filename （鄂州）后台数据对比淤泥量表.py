import pandas as pd
import networkx as nx
import os
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Font
import re

# ==================== 配置区 ====================
POINT_TABLE_PATH = r"E:\鄂州项目\管网测绘排查管点数据.csv"
PIPE_TABLE_PATH = r"E:\鄂州项目\管网测绘排查管线数据.csv"
SEDIMENT_TABLE_PATH = r"E:\鄂州项目\测试鄂州清淤检测淤泥量单总计及信息9.13.xlsx"

PROPERTY_TO_PREFIX = {"污": "WS", "雨": "YS", "合流": "HS"}

ATTR_NORMALIZE = {
    "污": "污", "污水": "污", "污水渠": "污",
    "雨": "雨", "雨水": "雨", "雨水渠": "雨",
    "合流": "合流", "合流管": "合流", "合流渠": "合流"
}

def normalize_attr(attr_str):
    if pd.isna(attr_str) or str(attr_str).strip() == "":
        return ""
    s = str(attr_str).strip()
    if s in ATTR_NORMALIZE:
        return ATTR_NORMALIZE[s]
    if "污" in s:
        return "污"
    if "雨" in s:
        return "雨"
    if "合流" in s:
        return "合流"
    return s

def strip_prefix(well_str):
    if pd.isna(well_str):
        return ""
    s = str(well_str).strip()
    s = re.sub(r'^(WS|YS|HS|污水|雨水|合流)[_\-]*', '', s, flags=re.IGNORECASE)
    return s

def clean_val(val):
    if pd.isna(val):
        return None
    s = str(val).strip().replace(",", "")
    if s.lower() in ("", "0", "0.0", "0.00", "none", "nan", "null", "undefined"):
        return None
    return s

def parse_numeric(val):
    s = clean_val(val)
    if not s:
        return None
    try:
        v = float(s)
        if v <= 0:
            return None
        if v < 10:
            v *= 1000
        return v
    except:
        nums = re.findall(r'\d+\.?\d*', s)
        if nums:
            v = float(nums[0])
            if v > 0:
                if v < 10:
                    v *= 1000
                return v
        return None

def normalize_value(val):
    if val is None:
        return ""
    if pd.isna(val):
        return ""
    s = ''.join(str(val).split())
    if s.lower() in ("", "none", "nan", "null", "undefined"):
        return ""
    if re.match(r'^-?\d+\.0$', s):
        s = s[:-2]
    return s.lower()

def normalize_diameter(val):
    if val is None or pd.isna(val):
        return ""
    s = str(val).strip()
    s = ''.join(s.split())
    if s.lower() in ("", "none", "nan", "null", "undefined", "未定义"):
        return ""
    nums = re.findall(r'\d+\.?\d*', s)
    if nums:
        return nums[0]
    return s.lower()

def compare_diameter(v1, v2):
    norm1 = normalize_diameter(v1)
    norm2 = normalize_diameter(v2)
    if norm1 == "" and norm2 == "":
        return True
    return norm1 == norm2

# 核心判定：是否为红字
def is_red_font(cell):
    if not cell.font or not cell.font.color:
        return False
    color = cell.font.color
    if isinstance(color, str):
        return color.lower() in ('ff0000', 'red', 'ffff0000')
    elif hasattr(color, 'rgb'):
        if color.rgb:
            rgb_str = str(color.rgb).lower()
            if len(rgb_str) == 8: # 处理 FFFF0000 (带有透明度) 的情况
                rgb_str = rgb_str[2:]
            return rgb_str in ('ff0000', 'red')
        elif color.indexed is not None:
            return color.indexed == 2
    return False

def is_gray_font(cell):
    if cell.font and cell.font.color:
        color = cell.font.color
        if isinstance(color, str):
            return color.lower() in ('808080', 'gray', 'grey', 'c0c0c0', 'a0a0a0', '999999', 'd3d3d3')
        elif hasattr(color, 'rgb'):
            if color.rgb:
                rgb_str = str(color.rgb).lower()
                if len(rgb_str) == 8 and rgb_str.startswith('ff'):
                    rgb_str = rgb_str[2:]
                gray_values = ('808080', 'gray', 'grey', 'c0c0c0', 'a0a0a0', '999999', 'd3d3d3', 'e8e8e8', 'b0b0b0')
                return rgb_str in gray_values
            elif color.indexed is not None:
                return color.indexed == 16
    return False

def is_blue_font(cell):
    if cell.font and cell.font.color:
        color = cell.font.color
        if isinstance(color, str):
            return color.lower() in ('0000ff', 'blue')
        elif hasattr(color, 'rgb'):
            if color.rgb:
                rgb_str = str(color.rgb).lower()
                if len(rgb_str) == 8 and rgb_str.startswith('ff'):
                    rgb_str = rgb_str[2:]
                return rgb_str in ('0000ff', 'blue')
            elif color.indexed is not None:
                return color.indexed == 12
    return False

def set_row_font_color(ws, row_idx, color_hex, start_col=1, end_col=12):
    font_color = Font(color=color_hex)
    for col_idx in range(start_col, end_col + 1):
        cell = ws.cell(row=row_idx, column=col_idx)
        try:
            cell.font = font_color
        except:
            pass

def is_match_success(match_status, correct_diam):
    if not match_status:
        return False
    if any(err in match_status for err in ["未在图网络中找到", "无连通路径", "无有效", "直接相邻但无有效尺寸数据"]):
        return False
    if correct_diam == "未定义" or not correct_diam:
        return False
    if "成功匹配" in match_status:
        return True
    return False

# ==================== 拓扑与匹配 ====================
def get_pipe_info_all_paths(well_b, well_c, G, edge_attrs):
    base_b = strip_prefix(well_b)
    base_c = strip_prefix(well_c)

    if base_b not in G:
        return "", "未定义", "", f"未在图网络中找到: 起点节点[{base_b}]不存在"
    if base_c not in G:
        return "", "未定义", "", f"未在图网络中找到: 终点节点[{base_c}]不存在"

    def extract_pipe_from_attrs(attrs, edge_label):
        subtype = attrs.get('subtype', "")
        w_raw = attrs.get('conduitWidth') or attrs.get('width') or attrs.get('宽')
        h_raw = attrs.get('conduitHeight') or attrs.get('height') or attrs.get('高')
        circ_raw = attrs.get('pipeDiameter') or attrs.get('diameter') or attrs.get('管径')
        material = attrs.get('pipeMaterial', "")
        w_val = parse_numeric(w_raw)
        h_val = parse_numeric(h_raw)
        circ_val = parse_numeric(circ_raw) if circ_raw else None

        rect_item = None
        circ_item = None
        has_rect_data = (w_val is not None and h_val is not None)
        has_circ_data = (circ_val is not None and circ_val > 0)

        if has_rect_data:
            w_str = str(int(w_val)) if w_val.is_integer() else str(w_val)
            h_str = str(int(h_val)) if h_val.is_integer() else str(h_val)
            rect_str = f"{w_str}*{h_str}"
            max_dim = max(w_val, h_val)
            is_large_circle = has_circ_data and (circ_val >= 1000)
            if not has_circ_data or not is_large_circle:
                rect_item = {'type': 'rect', 'str': rect_str, 'max_val': max_dim, 'edge': edge_label, 'material': material}
            else:
                if w_val > 1000 and h_val > 1000:
                    rect_item = {'type': 'rect', 'str': rect_str, 'max_val': max_dim, 'edge': edge_label, 'material': material}

        if has_circ_data:
            circ_str = str(int(circ_val)) if circ_val.is_integer() else str(circ_val)
            circ_item = {'type': 'circ', 'str': circ_str, 'max_val': circ_val, 'edge': edge_label, 'material': material}

        return rect_item, circ_item, subtype, material

    if G.has_edge(base_b, base_c):
        key = frozenset({base_b, base_c})
        if key in edge_attrs:
            attrs = edge_attrs[key]
            rect_i, circ_i, subtype, material = extract_pipe_from_attrs(attrs, f"{base_b}-{base_c}")
            if rect_i:
                return subtype, rect_i['str'], material, "成功匹配(直接相邻-矩形)"
            elif circ_i:
                return subtype, circ_i['str'], material, "成功匹配(直接相邻-圆形)"
            else:
                return subtype, "未定义", material, "直接相邻但无有效尺寸数据"
        else:
            return "", "未定义", "", f"未在图网络中找到: 节点{base_b}和{base_c}之间有边但无有效数据"

    correct_attr = ""
    correct_material = ""
    all_candidate_pipes = []
    first_pipe = None
    paths = []
    try:
        paths = list(nx.all_simple_paths(G, source=base_b, target=base_c, cutoff=5))
    except:
        pass

    if not paths:
        return "", "未定义", "", f"未在图网络中找到: 节点{base_b}和{base_c}之间无连通路径"
    else:
        for path_idx, path in enumerate(paths):
            for i in range(len(path) - 1):
                u, v = path[i], path[i+1]
                key = frozenset({u, v})
                if key not in edge_attrs:
                    continue
                edge_label = f"{u}-{v}"
                rect_i, circ_i, sub, mat = extract_pipe_from_attrs(edge_attrs[key], edge_label)
                if not correct_attr and sub:
                    correct_attr = sub
                if not correct_material and mat:
                    correct_material = mat
                if rect_i:
                    all_candidate_pipes.append(rect_i)
                    if path_idx == 0 and i == 0 and first_pipe is None:
                        first_pipe = rect_i
                if circ_i:
                    all_candidate_pipes.append(circ_i)
                    if path_idx == 0 and i == 0 and first_pipe is None:
                        first_pipe = circ_i

        valid_rects = [c for c in all_candidate_pipes if c['type'] == 'rect']
        circles = [c for c in all_candidate_pipes if c['type'] == 'circ']

        if valid_rects:
            best = max(valid_rects, key=lambda x: x['max_val'])
            if best.get('material'):
                correct_material = best['material']
            return correct_attr, best['str'], correct_material, "成功匹配(多路径-矩形)"
        if circles:
            best = max(circles, key=lambda x: x['max_val'])
            if best.get('material'):
                correct_material = best['material']
            return correct_attr, best['str'], correct_material, "成功匹配(多路径-圆形)"
        if first_pipe:
            if first_pipe.get('material'):
                correct_material = first_pipe['material']
            return correct_attr, first_pipe['str'], correct_material, "成功匹配(首选候选)"
        return "", "未定义", "", f"未在图网络中找到: 节点{base_b}和{base_c}之间无有效管道数据"

# ==================== 数据加载 ====================
def load_point_table(file_path):
    # 按列位置读取管点表：I列(索引8)=surveyNo，L列(索引11)=pointProperty
    df = pd.read_csv(file_path, header=None, low_memory=False, dtype=str)
    df = df.rename(columns={8: 'surveyNo', 11: 'pointProperty'})
    df = df[['surveyNo', 'pointProperty']]
    df = df.dropna(subset=['surveyNo', 'pointProperty'])
    df['clean_no'] = df['surveyNo'].astype(str).str.strip().apply(strip_prefix)
    df['clean_prop'] = df['pointProperty'].astype(str).str.strip()
    return dict(zip(df['clean_no'], df['clean_prop']))

def build_topology_from_pipe(file_path):
    df = pd.read_csv(file_path, low_memory=False)
    df = df.dropna(subset=['fromSurveyNo', 'toSurveyNo'])
    df['fromSurveyNo'] = df['fromSurveyNo'].astype(str).str.strip()
    df['toSurveyNo'] = df['toSurveyNo'].astype(str).str.strip()
    df['from_clean'] = df['fromSurveyNo'].apply(strip_prefix)
    df['to_clean'] = df['toSurveyNo'].apply(strip_prefix)

    G = nx.Graph()
    edge_attrs = {}
    for idx, row in df.iterrows():
        u = row['from_clean']
        v = row['to_clean']
        if u == v or u == "": continue
        G.add_edge(u, v)
        key = frozenset({u, v})

        w_raw = row.get('conduitWidth') or row.get('width') or row.get('宽')
        h_raw = row.get('conduitHeight') or row.get('height') or row.get('高')
        w_val = parse_numeric(w_raw)
        h_val = parse_numeric(h_raw)
        curr_max = max(w_val, h_val) if (w_val and h_val) else 0

        pipe_material_raw = row.get('pipeMaterial') or row.get('material') or row.get('管材')
        pipe_material = str(pipe_material_raw).strip() if pd.notna(pipe_material_raw) else ""

        if key in edge_attrs:
            existing = edge_attrs[key]
            ex_w = parse_numeric(existing.get('conduitWidth'))
            ex_h = parse_numeric(existing.get('conduitHeight'))
            ex_max = max(ex_w, ex_h) if (ex_w and ex_h) else 0
            if curr_max <= ex_max: continue

        edge_attrs[key] = {
            'subtype': str(row.get('subtype', '')).strip() if pd.notna(row.get('subtype', '')) else "",
            'pipeDiameter': row.get('pipeDiameter'),
            'conduitWidth': row.get('conduitWidth'),
            'conduitHeight': row.get('conduitHeight'),
            'width': row.get('宽') if '宽' in row else None,
            'height': row.get('高') if '高' in row else None,
            'diameter': row.get('管径') if '管径' in row else None,
            'pipeMaterial': pipe_material
        }
    print(f"✅ 管线表加载成功，节点数: {G.number_of_nodes()}, 有效边数: {G.number_of_edges()}")
    return G, edge_attrs

def set_cell_safe(ws, row_idx, col_idx, value):
    cell = ws.cell(row=row_idx, column=col_idx)
    if isinstance(cell, MergedCell):
        for range_ in ws.merged_cells.ranges:
            if cell.coordinate in range_:
                cell = ws.cell(row=range_.min_row, column=range_.min_col)
                break
    if normalize_value(cell.value) != normalize_value(value):
        cell.value = value
        return True
    return False

def get_prefixed_well(well_str, point_mapping):
    if not well_str: return well_str, "空"
    base_no = strip_prefix(well_str)
    if base_no in point_mapping:
        prop = point_mapping[base_no]
        prefix = PROPERTY_TO_PREFIX.get(prop, "")
        if prefix:
            prefixed = f"{prefix}{base_no}"
            if normalize_value(prefixed) == normalize_value(well_str):
                return well_str, f"已存在正确前缀({prop})"
            return prefixed, f"成功匹配属性({prop})"
    return well_str, "管点表中未找到该井号属性"

# ==================== 核心逻辑处理 ====================
def process_row(sheet_name, ws, row_idx, point_mapping, G, edge_attrs, audit_logs, stats):
    old_well_b = "" if ws.cell(row=row_idx, column=2).value is None else str(ws.cell(row=row_idx, column=2).value).strip()
    old_well_c = "" if ws.cell(row=row_idx, column=3).value is None else str(ws.cell(row=row_idx, column=3).value).strip()
    old_attr = ws.cell(row=row_idx, column=4).value
    old_diam = ws.cell(row=row_idx, column=5).value
    old_material = ws.cell(row=row_idx, column=10).value

    cell_b = ws.cell(row=row_idx, column=2)
    cell_c = ws.cell(row=row_idx, column=3)
    cell_len = ws.cell(row=row_idx, column=6)

    segment_is_gray = is_gray_font(cell_b) or is_gray_font(cell_c)
    len_is_blue = is_blue_font(cell_len)

    # 【重要逻辑修改】判断这行数据曾经是否为红字。如果是红字，代表上次处理过。
    row_is_red = is_red_font(cell_b) or is_red_font(ws.cell(row=row_idx, column=4))

    # 1. 灰色跳过逻辑
    if segment_is_gray and not len_is_blue:
        stats['gray_skipped'] += 1
        return

    # 2. 井号为空
    if not old_well_b or not old_well_c:
        stats['to_blue'] += 1
        set_row_font_color(ws, row_idx, "0000FF") # 变蓝
        return

    # 3. 正常匹配流程
    new_well_b, status_b = get_prefixed_well(old_well_b, point_mapping)
    new_well_c, status_c = get_prefixed_well(old_well_c, point_mapping)
    
    correct_attr, correct_diam, correct_material, match_status = get_pipe_info_all_paths(
        new_well_b, new_well_c, G, edge_attrs
    )
    
    matched = is_match_success(match_status, correct_diam)

    if not matched:
        # 未匹配成功：一律蓝色警告
        target_color = "0000FF"
        color_label = "蓝色"
        set_row_font_color(ws, row_idx, target_color)
        stats['to_blue'] += 1
        row_has_changes = False
    else:
        # 匹配成功：准备写入新数据
        old_attr_empty = (clean_val(old_attr) is None)
        old_diam_empty = (clean_val(old_diam) is None)
        old_material_empty = (clean_val(old_material) is None)

        attr_conflict = (not old_attr_empty and correct_attr != "" and normalize_value(correct_attr) != normalize_value(old_attr))
        diam_conflict = (not old_diam_empty and correct_diam != "未定义" and not compare_diameter(correct_diam, old_diam))
        material_conflict = (not old_material_empty and correct_material != "" and normalize_value(correct_material) != normalize_value(old_material))

        # 判断拿到的新数据和当前单元格里的数据是否有不同
        has_real_conflict = attr_conflict or diam_conflict or material_conflict

        # 写入正确的数据
        if correct_attr != "" and set_cell_safe(ws, row_idx, 4, correct_attr): pass
        if correct_diam != "未定义" and set_cell_safe(ws, row_idx, 5, correct_diam): pass
        if correct_material != "" and set_cell_safe(ws, row_idx, 10, correct_material): pass
        if set_cell_safe(ws, row_idx, 2, new_well_b): pass
        if set_cell_safe(ws, row_idx, 3, new_well_c): pass

        # 判定颜色！！！
        if row_is_red and has_real_conflict:
            # 只有满足【本身是红色】且【发生了数据冲突变化】时，才判定为紫色的二次查验纠错
            target_color = "800080" # 紫色
            color_label = "紫色"
            set_row_font_color(ws, row_idx, target_color)
            stats['to_purple'] += 1
            stats['total_modified'] += 1
            row_has_changes = True
        else:
            # 其它情况：比如黑色字体初次匹配成功，直接标记为红色。
            target_color = "FF0000" # 红色
            color_label = "红色"
            set_row_font_color(ws, row_idx, target_color)
            stats['to_red'] += 1
            row_has_changes = False

    audit_logs.append({
        "工作表": sheet_name, "行号": row_idx,
        "原起点": old_well_b, "新起点": new_well_b if matched else old_well_b,
        "原终点": old_well_c, "新终点": new_well_c if matched else old_well_c,
        "井号状态": f"B:{status_b}; C:{status_c}",
        "原性质": old_attr, "新性质": correct_attr if matched else old_attr, 
        "性质修改": "是" if (matched and normalize_value(old_attr) != normalize_value(correct_attr)) else "否",
        "原尺寸": old_diam, "新尺寸": correct_diam if matched else old_diam, 
        "尺寸修改": "是" if (matched and not compare_diameter(old_diam, correct_diam)) else "否",
        "原材料": old_material, "新材料": correct_material if matched else old_material, 
        "材料修改": "是" if (matched and normalize_value(old_material) != normalize_value(correct_material)) else "否",
        "匹配状态": match_status, 
        "有变更(纠错)": "是" if row_has_changes else "否",
        "颜色标记": color_label
    })

# ==================== 主控函数 ====================
def apply_corrections(sediment_path, point_mapping, G, edge_attrs, output_path, report_path):
    print("\n🔄 开始应用修正...")
    wb = load_workbook(sediment_path)

    audit_logs = []
    stats = {
        'total_modified': 0,
        'gray_skipped': 0,
        'to_blue': 0,
        'to_purple': 0,
        'to_red': 0
    }

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for row_idx in range(2, ws.max_row + 1):
            process_row(sheet_name, ws, row_idx, point_mapping, G, edge_attrs, audit_logs, stats)

    wb.save(output_path)
    df_audit = pd.DataFrame(audit_logs)
    df_audit.to_excel(report_path, index=False)

    print(f"\n✅ 修正完成！")
    print(f"  - 灰色跳过不查的行数: {stats['gray_skipped']}")
    print(f"  - 原本为【红字】查验有变化，纠正为紫色: {stats['to_purple']} 行")
    print(f"  - 黑字初次匹配成功(或无冲突重匹配)，标记为红色: {stats['to_red']} 行")
    print(f"  - 未匹配到图网络/无连接关系，标记为蓝色: {stats['to_blue']} 行")
    print(f"  - 输出文件: {output_path}")
    print(f"  - 明细报告: {report_path}")

def main():
    print("=" * 70)
    print("  淤泥量数据检查与修正工具（黑色字体匹配写数据并标红 修复版）")
    print("=" * 70)
    try:
        point_mapping = load_point_table(POINT_TABLE_PATH)
        G, edge_attrs = build_topology_from_pipe(PIPE_TABLE_PATH)

        fix_choice = input("\n是否生成修正后的淤泥量表及排查明细？(y/n): ").strip().lower()
        if fix_choice == 'y':
            dir_name = os.path.dirname(SEDIMENT_TABLE_PATH)
            base_name = os.path.splitext(os.path.basename(SEDIMENT_TABLE_PATH))[0]
            output_path = os.path.join(dir_name, f"{base_name}_彻底修正完成.xlsx")
            report_path = os.path.join(dir_name, f"{base_name}_排查明细.xlsx")
            apply_corrections(SEDIMENT_TABLE_PATH, point_mapping, G, edge_attrs, output_path, report_path)
    except Exception as e:
        print(f"❌ 程序异常: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()