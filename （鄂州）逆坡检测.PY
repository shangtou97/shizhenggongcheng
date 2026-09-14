import pandas as pd
import numpy as np
from collections import defaultdict
import math

# ==============================================================================
#                                用户配置区
# ==============================================================================
POINT_TABLE = r"E:\鄂州项目\管网测绘排查管点数据.xlsx"      # 管点表
PIPE_TABLE = r"E:\鄂州项目\管网测绘排查管线数据.xlsx"       # 管线表
OUTPUT_REPORT = r"E:\鄂州项目\管网异常检测报告.xlsx"        # 输出报告

MIN_SLOPE = 0.003          # 最小设计坡度（3‰）
DISTANCE_TOLERANCE = 1e-6      # 浮点数比较容差
BURY_MARGIN = 0.05         # 埋深调整余量（m）

# ==============================================================================
#                                数据加载
# ==============================================================================

def load_point_data(file_path):
    df = pd.read_excel(file_path, header=0)
    points = {}
    for _, row in df.iterrows():
        survey_no = str(row.get('surveyNo', '')).strip()
        if not survey_no:
            continue
        try:
            points[survey_no] = {
                'x': float(row.get('pointX', 0)),
                'y': float(row.get('pointY', 0)),
                'z': float(row.get('pointZ', 0)),
                'depth': float(row.get('pointDepth', 0))
            }
        except (TypeError, ValueError):
            continue
    print(f"✅ 加载管点: {len(points)} 个")
    return points

def load_pipe_data(file_path):
    """
    加载管线表，必须包含列：
    fromSurveyNo, toSurveyNo, fromBury, toBury, length, fromCode, toCode,
    pipeDiameter, conduitWidth, conduitHeight
    区块仅取 fromCode（第一个区块）
    """
    df = pd.read_excel(file_path, header=0)
    pipes = []
    for idx, row in df.iterrows():
        from_no = str(row.get('fromSurveyNo', '')).strip()
        to_no = str(row.get('toSurveyNo', '')).strip()
        if not from_no or not to_no:
            continue
        try:
            length = float(row.get('length', 0))
            if length <= 0:
                length = 0.001
            from_code = str(row.get('fromCode', '')).strip()
            to_code = str(row.get('toCode', '')).strip()
            block = from_code if from_code else to_code

            # 读取管径信息（仅保留，本版本不使用）
            pipe_diam = row.get('pipeDiameter')
            if pd.isna(pipe_diam):
                pipe_diam = None
            else:
                pipe_diam = float(pipe_diam)

            width = row.get('conduitWidth')
            if pd.isna(width):
                width = None
            else:
                width = float(width)

            height = row.get('conduitHeight')
            if pd.isna(height):
                height = None
            else:
                height = float(height)

            if pipe_diam is not None:
                effective_diameter = pipe_diam
            elif width is not None and height is not None:
                effective_diameter = max(width, height)
            elif width is not None:
                effective_diameter = width
            elif height is not None:
                effective_diameter = height
            else:
                effective_diameter = 0

            pipes.append({
                'from': from_no,
                'to': to_no,
                'from_bury': float(row.get('fromBury', 0)),
                'to_bury': float(row.get('toBury', 0)),
                'length': length,
                'from_code': from_code,
                'to_code': to_code,
                'block': block,
                'effective_diameter': effective_diameter
            })
        except (TypeError, ValueError):
            continue
    print(f"✅ 加载管段: {len(pipes)} 条")
    return pipes

def build_well_topology(pipes):
    well_to_pipes = defaultdict(list)
    for idx, pipe in enumerate(pipes):
        well_to_pipes[pipe['from']].append({'pipe_idx': idx, 'role': 'start'})
        well_to_pipes[pipe['to']].append({'pipe_idx': idx, 'role': 'end'})
    return well_to_pipes

def calculate_pipe_inverts(points, pipes):
    pipe_infos = []
    for idx, pipe in enumerate(pipes):
        from_pt = points.get(pipe['from'])
        to_pt = points.get(pipe['to'])
        if not from_pt or not to_pt:
            print(f"⚠️ 警告: 管段 {pipe['from']}→{pipe['to']} 缺少管点坐标，跳过")
            continue
        from_invert = from_pt['z'] - pipe['from_bury']
        to_invert = to_pt['z'] - pipe['to_bury']
        pipe_infos.append({
            'idx': idx,
            'from': pipe['from'],
            'to': pipe['to'],
            'from_bury': pipe['from_bury'],
            'to_bury': pipe['to_bury'],
            'length': pipe['length'],
            'from_z': from_pt['z'],
            'to_z': to_pt['z'],
            'from_depth': from_pt['depth'],
            'to_depth': to_pt['depth'],
            'from_invert': from_invert,
            'to_invert': to_invert,
            'from_code': pipe['from_code'],
            'to_code': pipe['to_code'],
            'block': pipe['block'],
            'effective_diameter': pipe['effective_diameter']
        })
    return pipe_infos

def detect_anomalies(points, pipes):
    """
    执行异常检测：仅保留埋深>井深、管段逆坡、坡度不足
    """
    pipe_infos = calculate_pipe_inverts(points, pipes)
    if not pipe_infos:
        print("❌ 没有有效的管段数据，检测终止")
        return {}, {}

    results = {
        'bury_exceeds_depth': [],
        'pipe_reverse_slope': [],
        'pipe_slope_too_low': []
    }

    # ---- 规则1: 埋深 > 井深 ----
    for p in pipe_infos:
        if p['from_bury'] > p['from_depth'] + DISTANCE_TOLERANCE:
            results['bury_exceeds_depth'].append({
                '区块': p['block'],
                '管段': f"{p['from']}→{p['to']}",
                '问题端': '起点',
                '问题井号': p['from'],
                '埋深': round(p['from_bury'], 3),
                '井深': round(p['from_depth'], 3),
                '差值': round(p['from_bury'] - p['from_depth'], 3),
                'from_pipe_info': p
            })
        if p['to_bury'] > p['to_depth'] + DISTANCE_TOLERANCE:
            results['bury_exceeds_depth'].append({
                '区块': p['block'],
                '管段': f"{p['from']}→{p['to']}",
                '问题端': '终点',
                '问题井号': p['to'],
                '埋深': round(p['to_bury'], 3),
                '井深': round(p['to_depth'], 3),
                '差值': round(p['to_bury'] - p['to_depth'], 3),
                'to_pipe_info': p
            })

    # ---- 规则2: 管段逆坡（起点管底标高 <= 终点管底标高） ----
    for p in pipe_infos:
        invert_diff = p['from_invert'] - p['to_invert']
        if invert_diff <= 0:
            results['pipe_reverse_slope'].append({
                '区块': p['block'],
                '管段': f"{p['from']}→{p['to']}",
                '起点管底标高': round(p['from_invert'], 3),
                '终点管底标高': round(p['to_invert'], 3),
                '高差': round(invert_diff, 3),
                'pipe_info': p
            })

    # ---- 规则3: 坡度不足（坡度 > 0 但 < 最小设计坡度） ----
    for p in pipe_infos:
        invert_diff = p['from_invert'] - p['to_invert']
        if invert_diff > 0:
            slope = invert_diff / p['length']
            if slope < MIN_SLOPE:
                results['pipe_slope_too_low'].append({
                    '区块': p['block'],
                    '管段': f"{p['from']}→{p['to']}",
                    '坡度': round(slope, 6),
                    '最小要求': MIN_SLOPE,
                    '长度': round(p['length'], 3),
                    '高差': round(invert_diff, 3),
                    'pipe_info': p
                })

    well_topology = build_well_topology(pipes)
    return results, well_topology

def generate_detailed_suggestions(results, points, pipes, well_topology):
    """
    根据异常检测结果生成修改建议，并附加连锁调整
    """
    pipe_infos = calculate_pipe_inverts(points, pipes)
    pipe_dict = {p['idx']: p for p in pipe_infos}

    suggestions = []

    # 1. 埋深 > 井深
    for item in results.get('bury_exceeds_depth', []):
        well = item['问题井号']
        current_bury = item['埋深']
        well_depth = item['井深']
        suggested_bury = well_depth - BURY_MARGIN
        if suggested_bury < 0:
            suggested_bury = 0.0
        modify_end = 'start' if item['问题端'] == '起点' else 'end'
        suggestions.append({
            '区块': item['区块'],
            '位置': f"管段 {item['管段']} 的 {item['问题端']}",
            '异常类型': '埋深大于井深',
            '问题简述': f"{item['问题端']}埋深 {current_bury}m > 井深 {well_depth}m",
            '修改对象': f"井 {well} 的管段 {item['问题端']} 埋深",
            '当前值': f"{current_bury}m",
            '建议修改值': f"{suggested_bury:.3f}m",
            '修改方式': f"将井 {well} 对应的管段{item['问题端']}埋深由 {current_bury}m 降低至 {suggested_bury:.3f}m（建议略小于井深 {well_depth}m）",
            '备注': '若调整后影响上游/下游管段，需同步核查',
            'modify_well': well,
            'modify_end': modify_end,
            'suggested_bury': suggested_bury
        })

    # 2. 管段逆坡
    for item in results.get('pipe_reverse_slope', []):
        p = item['pipe_info']
        from_invert = p['from_invert']
        suggested_to_invert = from_invert - 0.01
        suggested_to_bury = p['to_z'] - suggested_to_invert
        if suggested_to_bury > p['to_depth']:
            suggested_from_invert = p['to_invert'] + 0.01
            suggested_from_bury = p['from_z'] - suggested_from_invert
            suggestions.append({
                '区块': item['区块'],
                '位置': f"管段 {item['管段']}",
                '异常类型': '管段逆坡',
                '问题简述': f"起点管底 {item['起点管底标高']}m ≥ 终点管底 {item['终点管底标高']}m",
                '修改对象': f"管段 {item['管段']} 的起点（井 {p['from']}）",
                '当前值': f"起点埋深 {p['from_bury']}m",
                '建议修改值': f"{suggested_from_bury:.3f}m",
                '修改方式': f"将井 {p['from']} 的管段起点埋深由 {p['from_bury']}m 减小至 {suggested_from_bury:.3f}m（抬高起点管底至 {suggested_from_invert:.3f}m），使坡度顺坡",
                '备注': '若调整后影响上游管段，需同步核查',
                'modify_well': p['from'],
                'modify_end': 'start',
                'suggested_bury': suggested_from_bury
            })
        else:
            suggestions.append({
                '区块': item['区块'],
                '位置': f"管段 {item['管段']}",
                '异常类型': '管段逆坡',
                '问题简述': f"起点管底 {item['起点管底标高']}m ≥ 终点管底 {item['终点管底标高']}m",
                '修改对象': f"管段 {item['管段']} 的终点（井 {p['to']}）",
                '当前值': f"终点埋深 {p['to_bury']}m",
                '建议修改值': f"{suggested_to_bury:.3f}m",
                '修改方式': f"将井 {p['to']} 的管段终点埋深由 {p['to_bury']}m 增大至 {suggested_to_bury:.3f}m（降低终点管底至 {suggested_to_invert:.3f}m），使坡度顺坡",
                '备注': '若调整后影响下游管段，需同步核查',
                'modify_well': p['to'],
                'modify_end': 'end',
                'suggested_bury': suggested_to_bury
            })

    # 3. 坡度不足
    for item in results.get('pipe_slope_too_low', []):
        p = item['pipe_info']
        suggested_to_invert = p['from_invert'] - MIN_SLOPE * p['length']
        suggested_to_bury = p['to_z'] - suggested_to_invert
        if suggested_to_bury > p['to_depth']:
            suggested_from_invert = p['to_invert'] + MIN_SLOPE * p['length']
            suggested_from_bury = p['from_z'] - suggested_from_invert
            suggestions.append({
                '区块': item['区块'],
                '位置': f"管段 {item['管段']}",
                '异常类型': '坡度小于最小设计坡度',
                '问题简述': f"坡度 {item['坡度']} < {MIN_SLOPE}",
                '修改对象': f"管段 {item['管段']} 的起点（井 {p['from']}）",
                '当前值': f"起点埋深 {p['from_bury']}m",
                '建议修改值': f"{suggested_from_bury:.3f}m",
                '修改方式': f"将井 {p['from']} 的管段起点埋深由 {p['from_bury']}m 减小至 {suggested_from_bury:.3f}m（抬高起点管底至 {suggested_from_invert:.3f}m），使坡度达到 {MIN_SLOPE}",
                '备注': '若调整后影响上游管段，需同步核查',
                'modify_well': p['from'],
                'modify_end': 'start',
                'suggested_bury': suggested_from_bury
            })
        else:
            suggestions.append({
                '区块': item['区块'],
                '位置': f"管段 {item['管段']}",
                '异常类型': '坡度小于最小设计坡度',
                '问题简述': f"坡度 {item['坡度']} < {MIN_SLOPE}",
                '修改对象': f"管段 {item['管段']} 的终点（井 {p['to']}）",
                '当前值': f"终点埋深 {p['to_bury']}m",
                '建议修改值': f"{suggested_to_bury:.3f}m",
                '修改方式': f"将井 {p['to']} 的管段终点埋深由 {p['to_bury']}m 增大至 {suggested_to_bury:.3f}m（降低终点管底至 {suggested_to_invert:.3f}m），使坡度达到 {MIN_SLOPE}",
                '备注': '若调整后影响下游管段，需同步核查',
                'modify_well': p['to'],
                'modify_end': 'end',
                'suggested_bury': suggested_to_bury
            })

    # ---- 连锁调整建议（为每条建议添加相邻管段调整指引） ----
    for sugg in suggestions:
        well = sugg['modify_well']
        end = sugg['modify_end']
        suggested_bury = sugg['suggested_bury']
        well_z = points.get(well, {}).get('z')
        if well_z is None:
            sugg['连锁调整建议'] = '（无法获取井地面标高，无法计算连锁调整）'
            continue

        new_invert = well_z - suggested_bury

        if end == 'start':
            target_role = 'end'
            adjust_end = 'end'
        else:
            target_role = 'start'
            adjust_end = 'start'

        connections = well_topology.get(well, [])
        affected_pipes = []
        for conn in connections:
            if conn['role'] == target_role:
                pipe_idx = conn['pipe_idx']
                pipe_info = pipe_dict.get(pipe_idx)
                if pipe_info is not None:
                    affected_pipes.append(pipe_info)

        if not affected_pipes:
            sugg['连锁调整建议'] = '（无相邻管段需要调整）'
            continue

        adjust_texts = []
        for p in affected_pipes:
            if adjust_end == 'end':
                current_bury = p['to_bury']
                pipe_label = f"{p['from']}→{p['to']}"
                end_label = "终点"
            else:
                current_bury = p['from_bury']
                pipe_label = f"{p['from']}→{p['to']}"
                end_label = "起点"

            suggested_new_bury = well_z - new_invert
            adjust_texts.append(
                f"管段 {pipe_label} 的 {end_label}埋深由 {current_bury:.3f}m 调整为 {suggested_new_bury:.3f}m（即管底标高调整为 {new_invert:.3f}m）"
            )

        sugg['连锁调整建议'] = "建议同步调整以下管段：\n" + "\n".join(adjust_texts)

    # 移除辅助字段
    for sugg in suggestions:
        sugg.pop('modify_well', None)
        sugg.pop('modify_end', None)
        sugg.pop('suggested_bury', None)

    return suggestions

def main():
    print("\n" + "="*60)
    print("        市政管网数据异常自动检测系统（埋深/逆坡/坡度）")
    print("="*60 + "\n")

    print("【1/4】加载管点数据...")
    points = load_point_data(POINT_TABLE)

    print("\n【2/4】加载管线数据...")
    pipes = load_pipe_data(PIPE_TABLE)

    if not points or not pipes:
        print("❌ 数据加载失败，请检查文件路径和列名。")
        return

    print("\n【3/4】执行异常检测...")
    results, well_topology = detect_anomalies(points, pipes)

    print("\n========== 检测结果汇总 ==========")
    print(f"① 埋深>井深异常: {len(results.get('bury_exceeds_depth', []))} 处")
    print(f"② 管段逆坡:     {len(results.get('pipe_reverse_slope', []))} 处")
    print(f"③ 坡度不足:     {len(results.get('pipe_slope_too_low', []))} 处（< {MIN_SLOPE}）")
    print("===================================\n")

    print("【4/4】生成详细修改建议（含连锁调整）...")
    suggestions = generate_detailed_suggestions(results, points, pipes, well_topology)

    if suggestions:
        with pd.ExcelWriter(OUTPUT_REPORT, engine='openpyxl') as writer:
            df_suggest = pd.DataFrame(suggestions)
            cols_order = ['区块', '位置', '异常类型', '问题简述', '修改对象', '当前值', '建议修改值', '修改方式', '连锁调整建议', '备注']
            for col in cols_order:
                if col not in df_suggest.columns:
                    df_suggest[col] = ''
            df_suggest = df_suggest[cols_order]
            df_suggest.to_excel(writer, sheet_name='详细修改建议', index=False)

            # 异常明细工作表
            for key, items in results.items():
                if items:
                    clean_items = []
                    for it in items:
                        clean_it = {k: v for k, v in it.items() if not k.endswith('_pipe_info') and not k.endswith('_pipe')}
                        clean_items.append(clean_it)
                    df = pd.DataFrame(clean_items)
                    if '区块' in df.columns:
                        cols = ['区块'] + [c for c in df.columns if c != '区块']
                        df = df[cols]
                    df.to_excel(writer, sheet_name=key, index=False)

        print(f"\n✅ 已生成详细整改报告: {OUTPUT_REPORT}")
        print(f"   共 {len(suggestions)} 条修改建议，每条均包含连锁调整指引。")
        print("\n建议字段说明：")
        print("  - 修改对象：明确指出需要调整的管点（井）或管段")
        print("  - 当前值：现有数据")
        print("  - 建议修改值：建议调整后的数值")
        print("  - 修改方式：具体的操作描述")
        print("  - 连锁调整建议：受影响的相邻管段及具体调整数值（含管段标识）")
        print("  - 备注：提示可能涉及的连锁影响")
    else:
        print("\n🎉 未发现任何异常，管网数据良好！")

if __name__ == "__main__":
    main()