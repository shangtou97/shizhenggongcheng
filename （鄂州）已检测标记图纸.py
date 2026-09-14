import os
import re
import math
from collections import defaultdict
from openpyxl import load_workbook
import pandas as pd
import ezdxf

# ==============================================================================
#                                用户配置区
# ==============================================================================
INPUT_DXF = r"E:\鄂州项目\dxf_ascii_2026-09-12-11-24.dxf"
DETECT_EXCEL = r"E:\鄂州项目\鄂州清淤检测淤泥量单总计及信息9.12.xlsx"  # 淤泥量表
DETECTED_PIPES_TABLE = r"E:\鄂州项目\E01_已检测管段清单_2026-9-11-15-40-29.xlsx"              # 已检测管段文件
PIPE_TABLE = r"E:\鄂州项目\管网测绘排查管线数据.csv"                  # 全量管线表
POINT_TABLE = r"E:\鄂州项目\管网测绘排查管点数据.csv"
OUTPUT_DXF = r"E:\鄂州项目\鄂州图纸9.12.dxf"
OUTPUT_FORCED_XLSX = r"E:\鄂州项目\强行补线管段核查表.xlsx"
# 差异对比导出表：后缀写 .xlsx 就导出 Excel，写 .csv 就导出 CSV（自动判断）
OUTPUT_DIFF_FILE = r"E:\鄂州项目\淤泥量与已检测管段差异对比表.csv"

DISTANCE_TOLERANCE = 20
GRID_SIZE = 50.0
REVIEW_COLUMN = "Unnamed: 9"
REVIEWED_VALUE = "已整改"
# ==============================================================================


def read_table_auto(file_path, header=0):
    """根据后缀自动选择 read_csv / read_excel，并处理常见中文编码"""
    if not os.path.exists(file_path):
        return None
    if file_path.lower().endswith('.csv'):
        for enc in ('utf-8-sig', 'utf-8', 'gbk', 'gb18030'):
            try:
                return pd.read_csv(file_path, header=header, encoding=enc, low_memory=False)
            except UnicodeDecodeError:
                continue
        # 最后兜底
        return pd.read_csv(file_path, header=header, encoding='gbk',
                           engine='python', low_memory=False)
    else:
        return pd.read_excel(file_path, header=header)


def save_table_auto(df, file_path, index=False):
    """根据后缀自动选择 to_excel / to_csv；CSV 用 utf-8-sig 便于 Excel 直接打开"""
    if file_path.lower().endswith('.csv'):
        df.to_csv(file_path, index=index, encoding='utf-8-sig')
    else:
        df.to_excel(file_path, index=index)


def clean_well_name(name):
    """精确定向清洗：仅剥离开头的 WS、YS、HS 前缀（忽略大小写），保留 E 开头等核心编号"""
    if not name or pd.isna(name):
        return ""
    name_str = str(name).strip()
    cleaned = re.sub(r'^(?:WS|YS|HS)[-_—－\s]*', '', name_str, flags=re.IGNORECASE)
    return cleaned.strip()


def get_distance(pt1, pt2):
    return math.sqrt((pt1[0] - pt2[0])**2 + (pt1[1] - pt2[1])**2)


def load_point_table(file_path):
    df = read_table_auto(file_path, header=0)
    if df is None:
        print(f" ❌ 找不到管点表文件: {file_path}")
        return {}
    well_coords = {}
    for idx, row in df.iterrows():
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
    print(f" » 从管点表提取到 {len(well_coords)} 个井号坐标")
    return well_coords


def load_detection_tasks(detect_excel):
    """读取淤泥量表"""
    wb = load_workbook(detect_excel, data_only=True)
    layer_detected = "已检测管段"
    layer_not_uploaded = "已检测未上传视频"
    detect_tasks = {}
    task_source_info = {}
    task_date_info = {}

    for sheet_name in wb.sheetnames[:2]:
        ws = wb[sheet_name]
        max_row = ws.max_row
        if max_row < 2:
            continue
        for row in range(2, max_row + 1):
            cell_b = ws.cell(row=row, column=2)
            cell_c = ws.cell(row=row, column=3)
            cell_p = ws.cell(row=row, column=16)

            raw_b = str(cell_b.value or '').strip()
            raw_c = str(cell_c.value or '').strip()
            w_start = clean_well_name(cell_b.value)
            w_end = clean_well_name(cell_c.value)

            date_val = cell_p.value
            date_str = str(date_val or '').strip() if not hasattr(date_val, 'strftime') else date_val.strftime('%Y-%m-%d')

            if not w_start or not w_end or w_start == 'NAN' or w_end == 'NAN':
                continue
            if any(kw in raw_b or kw in raw_c for kw in ["合计", "总计", "签字", "日期", "备注", "注:", "注：", "人员"]):
                continue
            if not any(char.isdigit() for char in w_start) or not any(char.isdigit() for char in w_end):
                continue

            is_red = False
            for cell in [cell_b, cell_c]:
                if cell.font and cell.font.color:
                    if str(cell.font.color.rgb) in ['FFFF0000', 'FF0000', '00FF0000']:
                        is_red = True
                        break

            target_layer = layer_not_uploaded if is_red else layer_detected
            pair_key = tuple(sorted([w_start, w_end]))
            detect_tasks[pair_key] = target_layer
            task_source_info[pair_key] = f"[{sheet_name}] 第 {row} 行 ({raw_b} -> {raw_c})"
            task_date_info[pair_key] = date_str

    print(f" » 从淤泥量表加载了 {len(detect_tasks)} 个任务（已去除WS/YS/HS）")
    return detect_tasks, task_source_info, task_date_info, layer_detected, layer_not_uploaded


def load_detected_pipes_table(file_path):
    """读取已检测管段文件（小管段表）"""
    df = read_table_auto(file_path, header=0)
    if df is None:
        return {}
    detected_pipes = {}
    has_named_cols = ('起点编号' in df.columns) and ('终点编号' in df.columns)

    for idx, row in df.iterrows():
        if has_named_cols:
            b_val = row.get('起点编号')
            c_val = row.get('终点编号')
        else:
            b_val = row.iloc[1] if len(row) > 1 else None
            c_val = row.iloc[3] if len(row) > 3 else None

        w_start = clean_well_name(b_val)
        w_end = clean_well_name(c_val)

        if w_start and w_end and w_start != 'NAN' and w_end != 'NAN':
            pair_key = tuple(sorted([w_start, w_end]))
            detected_pipes[pair_key] = {
                "start": w_start,
                "end": w_end
            }
    print(f" » 从已检测管段文件加载了 {len(detected_pipes)} 条现场小段记录")
    return detected_pipes


def load_pipe_table_topology(file_path, detected_pipes_dict):
    """【重构】双重保障构建拓扑：将'已检测小管段'也加入地图，确保长段寻路拆解能100%匹配现场"""
    graph = defaultdict(set)

    # 1. 优先把【已检测管段】里的小段连线加入地图
    for w1, w2 in detected_pipes_dict.keys():
        graph[w1].add(w2)
        graph[w2].add(w1)

    # 2. 从【全量管线表】读取主干拓扑补全
    df = read_table_auto(file_path, header=0)
    if df is not None:
        start_col, end_col = None, None

        for col in df.columns:
            c_str = str(col)
            if start_col is None and any(kw in c_str for kw in ['起', '物探', '开始']):
                start_col = col
            elif end_col is None and any(kw in c_str for kw in ['终', '连接', '结束']):
                end_col = col

        if not start_col or not end_col:
            start_col = df.columns[1] if len(df.columns) > 1 else None
            end_col = df.columns[3] if len(df.columns) > 3 else None

        if start_col and end_col:
            for idx, row in df.iterrows():
                w1 = clean_well_name(row.get(start_col))
                w2 = clean_well_name(row.get(end_col))
                if w1 and w2 and w1 != 'NAN' and w2 != 'NAN':
                    graph[w1].add(w2)
                    graph[w2].add(w1)

    final_graph = {k: list(v) for k, v in graph.items()}
    print(f" » 构建了包含 {sum(len(v) for v in final_graph.values())//2} 条连通关系的超级拓扑地图")
    return final_graph


def find_path_bfs(graph, start, end):
    """广度优先搜索（用于长管段自动拆分成多小段）"""
    if start not in graph or end not in graph:
        return None
    queue = [[start]]
    visited = {start}

    while queue:
        path = queue.pop(0)
        node = path[-1]

        if node == end:
            return path

        for neighbor in graph.get(node, []):
            if neighbor not in visited:
                visited.add(neighbor)
                new_path = list(path)
                new_path.append(neighbor)
                queue.append(new_path)
    return None


def load_existing_checklist(file_path):
    existing_records = {}
    review_col_found = REVIEW_COLUMN
    if not os.path.exists(file_path):
        return existing_records, review_col_found
    try:
        df = pd.read_excel(file_path)
        target_col = None
        for col in df.columns:
            if str(col) == REVIEW_COLUMN or 'Unnamed' in str(col):
                target_col = col
                break
        if not target_col and len(df.columns) > 9:
            target_col = df.columns[9]
        if target_col:
            review_col_found = target_col
        for idx, row in df.iterrows():
            w1 = clean_well_name(row.get('起始井号'))
            w2 = clean_well_name(row.get('结束井号'))
            if w1 and w2:
                existing_records[tuple(sorted([w1, w2]))] = row.to_dict()
        return existing_records, review_col_found
    except Exception:
        return {}, REVIEW_COLUMN


class SpatialGridIndex:
    def __init__(self, grid_size=GRID_SIZE):
        self.grid_size = grid_size
        self.grid = defaultdict(list)

    def _get_cell_coords(self, pt):
        return int(pt[0] // self.grid_size), int(pt[1] // self.grid_size)

    def add_segment(self, c_start, c_end):
        min_x, max_x = min(c_start[0], c_end[0]), max(c_start[0], c_end[0])
        min_y, max_y = min(c_start[1], c_end[1]), max(c_start[1], c_end[1])
        min_gx, min_gy = self._get_cell_coords((min_x, min_y))
        max_gx, max_gy = self._get_cell_coords((max_x, max_y))
        for gx in range(min_gx, max_gx + 1):
            for gy in range(min_gy, max_gy + 1):
                self.grid[(gx, gy)].append((c_start, c_end))

    def get_candidate_segments(self, t_pt1, t_pt2, tolerance):
        min_x, max_x = min(t_pt1[0], t_pt2[0]) - tolerance, max(t_pt1[0], t_pt2[0]) + tolerance
        min_y, max_y = min(t_pt1[1], t_pt2[1]) - tolerance, max(t_pt1[1], t_pt2[1]) + tolerance
        min_gx, min_gy = self._get_cell_coords((min_x, min_y))
        max_gx, max_gy = self._get_cell_coords((max_x, max_y))
        candidates = set()
        for gx in range(min_gx, max_gx + 1):
            for gy in range(min_gy, max_gy + 1):
                for seg in self.grid.get((gx, gy), []):
                    candidates.add(seg)
        return candidates


def main():
    print("\n【1/8】正在从管点表读取井号坐标...")
    well_coords = load_point_table(POINT_TABLE)

    print("\n【2/8】正在读取历史核查表...")
    existing_records, active_review_col = load_existing_checklist(OUTPUT_FORCED_XLSX)
    reviewed_pipes = {k for k, v in existing_records.items()
                      if REVIEWED_VALUE in str(v.get(active_review_col, '')).strip()
                      or "整改" in str(v.get(active_review_col, ''))}

    print("\n【3/8】正在读取淤泥量表与已检测管段文件...")
    detect_tasks, task_source_info, task_date_info, layer_detected, layer_not_uploaded = load_detection_tasks(DETECT_EXCEL)
    detected_pipes = load_detected_pipes_table(DETECTED_PIPES_TABLE)

    print("\n【4/8】正在加载底层拓扑网络（自动融合全量管线与已检测小段）...")
    full_pipe_graph = load_pipe_table_topology(PIPE_TABLE, detected_pipes)

    # --------------------------------------------------------------------------
    # CAD画图逻辑（完全保留您要求的正确逻辑：通过淤泥量表直接匹配坐标连线）
    # --------------------------------------------------------------------------
    coord_tasks_db = {}
    for (w1, w2), target_layer in detect_tasks.items():
        if w1 in well_coords and w2 in well_coords:
            coord_tasks_db[tuple(sorted([well_coords[w1], well_coords[w2]], key=lambda x: (x[0], x[1])))] = (target_layer, w1, w2)

    print(f"\n【5/8】正在载入 CAD 图纸...")
    try:
        doc = ezdxf.readfile(INPUT_DXF)
    except FileNotFoundError:
        print(f" ❌ 找不到CAD文件: {INPUT_DXF}")
        return
    msp = doc.modelspace()
    if layer_detected not in doc.layers:
        doc.layers.new(name=layer_detected, dxfattribs={'color': 3})
    if layer_not_uploaded not in doc.layers:
        doc.layers.new(name=layer_not_uploaded, dxfattribs={'color': 6})

    print("\n【6/8】正在执行 CAD 画图与比对（不改动原有画线逻辑）...")
    spatial_index = SpatialGridIndex(grid_size=GRID_SIZE)
    for entity in msp.query('LINE LWPOLYLINE POLYLINE'):
        dtype = entity.dxftype()
        if dtype == 'LINE':
            spatial_index.add_segment((entity.dxf.start.x, entity.dxf.start.y),
                                      (entity.dxf.end.x, entity.dxf.end.y))
        elif dtype == 'LWPOLYLINE':
            pts = list(entity.get_points())
            if len(pts) >= 2:
                spatial_index.add_segment((float(pts[0][0]), float(pts[0][1])),
                                          (float(pts[-1][0]), float(pts[-1][1])))
        elif dtype == 'POLYLINE':
            verts = list(entity.vertices())
            if len(verts) >= 2:
                spatial_index.add_segment((float(verts[0].dxf.location.x), float(verts[0].dxf.location.y)),
                                          (float(verts[-1].dxf.location.x), float(verts[-1].dxf.location.y)))

    matched_well_keys, forced_well_keys = set(), set()
    for coord_key, (target_layer, w1, w2) in coord_tasks_db.items():
        t_pt1, t_pt2 = coord_key
        best_match_line, min_avg_dist = None, float('inf')
        for c_start, c_end in spatial_index.get_candidate_segments(t_pt1, t_pt2, DISTANCE_TOLERANCE):
            if abs(t_pt1[0] - c_start[0]) > DISTANCE_TOLERANCE and abs(t_pt1[0] - c_end[0]) > DISTANCE_TOLERANCE:
                continue
            current_min = min((get_distance(t_pt1, c_start) + get_distance(t_pt2, c_end)) / 2,
                              (get_distance(t_pt1, c_end) + get_distance(t_pt2, c_start)) / 2)
            if current_min < min_avg_dist:
                min_avg_dist, best_match_line = current_min, (c_start, c_end)

        well_key = tuple(sorted([w1, w2]))
        if best_match_line and min_avg_dist <= DISTANCE_TOLERANCE:
            msp.add_line(start=best_match_line[0], end=best_match_line[1],
                         dxfattribs={'layer': target_layer,
                                     'color': 3 if target_layer == layer_detected else 6})
            matched_well_keys.add(well_key)
        elif well_key in reviewed_pipes and w1 in well_coords and w2 in well_coords:
            msp.add_line(start=well_coords[w1], end=well_coords[w2],
                         dxfattribs={'layer': target_layer, 'color': 3})
            forced_well_keys.add(well_key)

    # --------------------------------------------------------------------------
    # 差异对比逻辑（【彻底升级重构】：完美拆解 1-5，并与小段核对）
    # --------------------------------------------------------------------------
    print("\n【7/8】正在深入比对数据（执行长段智能拆分核查）...")

    all_silt_expanded_edges = set()
    silt_task_status = {}

    for sw_key, target_layer in detect_tasks.items():
        sw1, sw2 = sw_key
        # 情况1：淤泥量表里直接填的就是 1-2 这种小段，且在已检测里
        if sw_key in detected_pipes:
            all_silt_expanded_edges.add(sw_key)
            silt_task_status[sw_key] = "完全匹配"
            continue

        # 情况2：淤泥量表里是 1-5 这种长段，利用我们强化的拓扑地图把它拆成 1-2, 2-3...
        path = find_path_bfs(full_pipe_graph, sw1, sw2)
        if path:
            missing_sub_edges = []
            for i in range(len(path) - 1):
                sub_edge = tuple(sorted([path[i], path[i+1]]))
                all_silt_expanded_edges.add(sub_edge)  # 将拆解出来的小段收录
                if sub_edge not in detected_pipes:
                    missing_sub_edges.append(f"{path[i]}到{path[i+1]}")

            if not missing_sub_edges:
                silt_task_status[sw_key] = "通过多段路径拓扑拆解，与小管段表完全匹配"
            else:
                silt_task_status[sw_key] = f"该长管段拆解后发现部分缺失：小段 [{', '.join(missing_sub_edges)}] 不在已检测管段文件中！"
        else:
            silt_task_status[sw_key] = "孤立数据：在已检测表中未找到，且无法通过网络拓扑拆解连通。"

    diff_records = []

    # 核查方向1：【已检测管段表】里面，是不是有脱离了【淤泥量表】凭空冒出来的小段？
    for dw_key, info in detected_pipes.items():
        if dw_key not in all_silt_expanded_edges:
            diff_records.append({
                "差异类型": "存在于[已检测管段]，但未写入[淤泥量表]",
                "起始井号": info["start"], "结束井号": info["end"],
                "详细原因描述": "多余检测：该小管段不在【淤泥量表】任何一行长短任务的拆解覆盖范围内。"
            })

    # 核查方向2：【淤泥量表】里的任务，拆开后是不是在现场没检测全？
    for sw_key, status in silt_task_status.items():
        if "完全匹配" not in status:
            diff_records.append({
                "差异类型": "存在于[淤泥量表]，但[已检测管段]中没有或没测全",
                "起始井号": sw_key[0], "结束井号": sw_key[1],
                "详细原因描述": status
            })

    if diff_records:
        df_diff = pd.DataFrame(diff_records)
        save_table_auto(df_diff, OUTPUT_DIFF_FILE, index=False)
        print(f" » 发现 {len(diff_records)} 处不一致，已生成《差异对比表》供您详细核对。")
    else:
        print(" » 太棒了！经过多段拆解核查，淤泥量表与已检测管段文件完美契合。")

    print("\n【8/8】正在更新补线核查表并保存 CAD...")
    current_results = {}
    for coord_key, (target_layer, w1, w2) in coord_tasks_db.items():
        well_key = tuple(sorted([w1, w2]))
        pt1, pt2 = coord_key
        if well_key in forced_well_keys:
            status_desc, result_val = "已整改（强制绘制）", REVIEWED_VALUE
        elif well_key in matched_well_keys:
            status_desc, result_val = "匹配成功（原图有线条）", ""
        else:
            status_desc, result_val = "未匹配（CAD中无对应线条）", existing_records.get(well_key, {}).get(active_review_col, "")

        pair_key = tuple(sorted([w1, w2]))
        current_results[well_key] = {
            "检测日期": task_date_info.get(pair_key, ""), "起始井号": w1, "结束井号": w2,
            "核查状态描述": status_desc, "目标图层分类": target_layer,
            "检测大表来源位置": task_source_info.get(pair_key, "未知来源"),
            "连线形态描述": "已整改，强制绘制" if well_key in forced_well_keys else
                          ("CAD中已匹配" if well_key in matched_well_keys else "CAD未找到"),
            "起点坐标(X,Y)": f"({pt1[0]:.3f}, {pt1[1]:.3f})",
            "终点坐标(X,Y)": f"({pt2[0]:.3f}, {pt2[1]:.3f})",
            active_review_col: result_val
        }

    final_records = {k: v.copy() for k, v in existing_records.items()}
    for well_key, new_data in current_results.items():
        if well_key in final_records:
            old_val = final_records[well_key].get(active_review_col, "")
            final_records[well_key].update(new_data)
            if (well_key not in matched_well_keys and well_key not in forced_well_keys
                    and pd.notna(old_val) and str(old_val).strip() != ""):
                final_records[well_key][active_review_col] = old_val
        else:
            final_records[well_key] = new_data

    for k in matched_well_keys:
        if k in final_records:
            final_records[k][active_review_col] = ""
    for k in forced_well_keys:
        if k in final_records:
            final_records[k][active_review_col] = REVIEWED_VALUE

    if final_records:
        df_final = pd.DataFrame(list(final_records.values()))
        required_cols = ['检测日期', '起始井号', '结束井号', '核查状态描述', active_review_col,
                         '目标图层分类', '检测大表来源位置', '连线形态描述',
                         '起点坐标(X,Y)', '终点坐标(X,Y)']
        cols_order = [c for c in required_cols if c in df_final.columns] + \
                     [c for c in df_final.columns if c not in required_cols]
        df_final[cols_order].to_excel(OUTPUT_FORCED_XLSX, index=False)

    doc.saveas(OUTPUT_DXF)
    print(f"\n🏆 处理完成！")


if __name__ == "__main__":
    main()