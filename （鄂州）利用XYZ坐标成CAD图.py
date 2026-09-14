import os
import math
import pandas as pd
import ezdxf

def process_single_file(excel_path, output_dxf):
    """
    处理单个 Excel 文件并生成对应的 DXF 图纸
    """
    # 1. 读取数据
    try:
        df_point = pd.read_excel(excel_path, sheet_name='POINT')
        df_line = pd.read_excel(excel_path, sheet_name='LINE') 
        print(f"👉 正在处理: {os.path.basename(excel_path)}")
        print(f"   数据读取成功！正在初始化专业图层与符号块...")
    except Exception as e:
        print(f"❌ 读取 Excel 出错 [{os.path.basename(excel_path)}]: {e}")
        return

    # 2. 初始化 CAD 并配置环境
    doc = ezdxf.new('R2010')
    
    if 'DASHED' not in doc.linetypes:
        doc.linetypes.new(name='DASHED', dxfattribs={
            'description': 'Dashed __ __ __ __ __ __ __ __ __ __ __ __ __ _',
            'pattern': [0.6, 0.4, -0.2]
        })

    doc.styles.new('SURVEY_ST', dxfattribs={'font': 'simsun.ttf', 'width': 0.7})
    doc.header['$ANGBASE'] = 0.0  
    doc.header['$ANGDIR'] = 0    
    msp = doc.modelspace()

    # --- 3. 建立专业图层配置 ---
    layers_config = {
        'YS_WELL':       {'color': 4},  # 青色
        'WS_WELL':       {'color': 2},  # 黄色
        'HS_WELL':       {'color': 10}, # 红色
        'YS_GRATE':      {'color': 4},  
        'WS_GRATE':      {'color': 2},  
        'HS_GRATE':      {'color': 10}, 
        'YS_FEATURE':    {'color': 4},  
        'YS_RISER':      {'color': 4},  
        'WS_RISER':      {'color': 2},  
        'HS_RISER':      {'color': 10}, 
        'SEPTIC_TANK':   {'color': 2},  
        'YS_LINE':       {'color': 4},  
        'WS_LINE':       {'color': 2},  
        'HS_LINE':       {'color': 10}, 
        'OTHER_LINE':    {'color': 7},  
    }
    
    for layer_name, l_info in layers_config.items():
        if layer_name not in doc.layers:
            doc.layers.new(name=layer_name, dxfattribs={'color': l_info['color']})

    # --- 4. 定义专业符号块 ---
    well_block = doc.blocks.new(name='WELL_SYMBOL')
    well_block.add_circle((0, 0), radius=0.3, dxfattribs={'color': 256}) 
    well_block.add_line((0, -0.3), (0, 0.3), dxfattribs={'color': 256})
    well_block.add_line((-0.3, 0), (0.3, 0), dxfattribs={'color': 256})

    grate_block = doc.blocks.new(name='GRATE_SYMBOL')
    grate_block.add_lwpolyline([(-0.3, -0.2), (0.3, -0.2), (0.3, 0.2), (-0.3, 0.2)], close=True, dxfattribs={'color': 256})
    grate_block.add_line((-0.1, -0.2), (-0.1, 0.2), dxfattribs={'color': 256})
    grate_block.add_line((0.1, -0.2), (0.1, 0.2), dxfattribs={'color': 256})

    riser_block = doc.blocks.new(name='RISER_SYMBOL')
    riser_block.add_circle((0, 0), radius=0.08, dxfattribs={'color': 256}) 
    riser_block.add_line((0, 0), (1.0, 0), dxfattribs={'color': 256, 'linetype': 'DASHED'})

    septic_block = doc.blocks.new(name='SEPTIC_SYMBOL')
    septic_block.add_lwpolyline([(-1.0, -0.6), (1.0, -0.6), (1.0, 0.6), (-1.0, 0.6)], close=True, dxfattribs={'color': 256}) 
    septic_block.add_circle((0, 0), radius=0.35, dxfattribs={'color': 256}) 

    # --- 5. 全局扫描与清洗 ---
    wells_with_valid_coord = set()
    potential_missing_wells = set()

    for _, row in df_point.iterrows():
        pid = str(row['井号']).strip().upper()
        if not pid or pid == 'NAN': 
            continue
        
        x_val = row.get('X坐标')
        y_val = row.get('Y坐标')
        has_coord = pd.notna(x_val) and pd.notna(y_val) and str(x_val).lower() != 'nan' and str(y_val).lower() != 'nan'
        
        if has_coord:
            wells_with_valid_coord.add(pid)
        else:
            potential_missing_wells.add(pid)

    final_missing_coord_wells = potential_missing_wells - wells_with_valid_coord

    # --- 6. 坐标点数据索引 ---
    points_dict = {}
    for _, row in df_point.iterrows():
        try:
            pid = str(row['井号']).strip().upper()
            if not pid or pid == 'NAN': 
                continue
            
            x_val = row.get('X坐标')
            y_val = row.get('Y坐标')
            has_coord = pd.notna(x_val) and pd.notna(y_val) and str(x_val).lower() != 'nan' and str(y_val).lower() != 'nan'

            if not has_coord:
                continue
            
            ptype = str(row.get('类型（中文表示）', '')).strip()
            z_val = float(row['Z坐标']) if pd.notna(row.get('Z坐标')) and str(row.get('Z坐标')).lower() != 'nan' else 0.0
            pos = (float(x_val), float(y_val), z_val)
            points_dict[pid] = {'pos': pos, 'type': ptype}
        except: 
            continue

    # 7. 绘制管点
    for pid, info in points_dict.items():
        pos, ptype = info['pos'], info['type']
        
        is_ys = "YS" in pid
        is_ws = "WS" in pid
        is_hs = "HS" in pid or "合流" in ptype

        if is_hs:
            target_layer = 'HS_WELL'
        elif is_ys:
            target_layer = 'YS_FEATURE'
        else:
            target_layer = 'WS_WELL'
            
        block_name = None

        if "化粪池" in ptype:
            target_layer = 'SEPTIC_TANK'
            block_name = 'SEPTIC_SYMBOL'
        elif "立管" in ptype:
            target_layer = 'HS_RISER' if is_hs else ('YS_RISER' if is_ys else 'WS_RISER')
            block_name = 'RISER_SYMBOL'
        elif any(x in ptype for x in ["雨篦", "雨箅", "污水箅", "污水篦", "水口", "篦子", "箅子", "合流箅", "合流篦"]):
            target_layer = 'HS_GRATE' if is_hs else ('YS_GRATE' if (is_ys or "雨" in ptype) else 'WS_GRATE')
            block_name = 'GRATE_SYMBOL'
        elif any(x in ptype for x in ["井", "窨井", "检查井"]):
            target_layer = 'HS_WELL' if (is_hs or "合流" in ptype) else ('YS_WELL' if (is_ys or "雨" in ptype) else 'WS_WELL')
            block_name = 'WELL_SYMBOL'
        else:
            target_layer = 'HS_WELL' if is_hs else ('YS_FEATURE' if is_ys else 'WS_WELL')

        if block_name:
            msp.add_blockref(block_name, pos[:2], dxfattribs={'layer': target_layer, 'color': 256})
        else:
            msp.add_circle(pos[:2], radius=0.1, dxfattribs={'layer': target_layer, 'color': 256})

        mt = msp.add_mtext(pid, dxfattribs={
            'style': 'SURVEY_ST', 
            'char_height': 0.5, 
            'layer': target_layer,
            'color': 256  
        })
        mt.dxf.insert = (pos[0] + 0.4, pos[1] + 0.4, 0)

    # 8. 绘制管线
    s_col, e_col = df_line.columns[0], df_line.columns[1]
    for _, row in df_line.iterrows():
        sid = str(row[s_col]).strip().upper()
        eid = str(row[e_col]).strip().upper()
        
        if not sid or not eid or sid == 'NAN' or eid == 'NAN' or sid == eid:
            continue

        flow = str(row.get('流向', '正向')).strip()
        material = str(row.get('管材', '')).strip()
        diameter = str(row.get('管径', '')).strip()

        if sid in points_dict and eid in points_dict:
            p_s, p_e = points_dict[sid]['pos'], points_dict[eid]['pos']
            dx, dy = p_e[0] - p_s[0], p_e[1] - p_s[1]
            
            if abs(dx) < 1e-4 and abs(dy) < 1e-4:
                continue
            
            if "HS" in sid:
                line_layer = 'HS_LINE'
            elif "YS" in sid:
                line_layer = 'YS_LINE'
            elif "WS" in sid:
                line_layer = 'WS_LINE'
            else:
                line_layer = 'OTHER_LINE'
                
            msp.add_line(p_s, p_e, dxfattribs={'layer': line_layer, 'color': 256})
            
            mid_p = ((p_s[0] + p_e[0]) / 2, (p_s[1] + p_e[1]) / 2)
            base_angle_rad = math.atan2(dy, dx)
            
            if "反" in flow or "逆" in flow:
                arrow_angle_rad = base_angle_rad + math.pi
            else:
                arrow_angle_rad = base_angle_rad

            L, A = 0.5, math.radians(25)
            v1 = (mid_p[0] - L * math.cos(arrow_angle_rad + A), mid_p[1] - L * math.sin(arrow_angle_rad + A))
            v2 = (mid_p[0] - L * math.cos(arrow_angle_rad - A), mid_p[1] - L * math.sin(arrow_angle_rad - A))
            msp.add_lwpolyline([v1, mid_p, v2], close=False, dxfattribs={'layer': line_layer, 'color': 256})

            if material and material.lower() != 'nan':
                label_text = f"{material} DN{diameter}" if diameter and diameter.lower() != 'nan' else material
                text_angle_deg = math.degrees(arrow_angle_rad) % 360
                
                offset_dist = 0.45
                off_x = -math.sin(arrow_angle_rad) * offset_dist
                off_y = math.cos(arrow_angle_rad) * offset_dist
                
                if 90 < text_angle_deg <= 270:
                    text_angle_deg += 180  
                    txt_pos = (mid_p[0] - off_x, mid_p[1] - off_y)
                else:
                    txt_pos = (mid_p[0] + off_x, mid_p[1] + off_y)

                msp.add_mtext(label_text, dxfattribs={
                    'style': 'SURVEY_ST',
                    'char_height': 0.4,
                    'layer': line_layer,
                    'color': 256,
                    'rotation': text_angle_deg,
                    'attachment_point': 5  
                }).dxf.insert = txt_pos

    # 9. 保存文件
    doc.saveas(output_dxf)
    print(f"✅ 图纸已成功写入: {os.path.basename(output_dxf)}")

    # 异常数据报告
    if final_missing_coord_wells:
        print(f"⚠️  【数据清洗报告】以下井号彻底缺失 XY 坐标（已自动跳过）：")
        print(f"   {', '.join(sorted(final_missing_coord_wells))}")
    print("-" * 50)


def batch_generate_cad(folder_path):
    """
    遍历指定文件夹下的所有 Excel 文件并批量转换
    """
    if not os.path.exists(folder_path):
        print(f"❌ 错误：找不到指定的文件夹路径 '{folder_path}'")
        return

    # 筛选出所有的 xlsx 和 xls 文件
    excel_files = [f for f in os.listdir(folder_path) if f.endswith(('.xlsx', '.xls')) and not f.startswith('~$')]
    
    if not excel_files:
        print(f"ℹ️  在目标文件夹中没有找到任何有效的 Excel 文件。")
        return

    print(f"🚀 开始批量处理，共发现 {len(excel_files)} 个 Excel 文件...\n" + "="*60)
    
    for file_name in excel_files:
        # 构建完整的输入 Excel 路径
        excel_path = os.path.join(folder_path, file_name)
        
        # 获取不带后缀的文件名
        base_name, _ = os.path.splitext(file_name)
        # 构建同名的 DXF 输出路径
        output_dxf_name = f"{base_name}.dxf"
        output_dxf_path = os.path.join(folder_path, output_dxf_name)
        
        # 执行单个文件转换
        process_single_file(excel_path, output_dxf_path)
        
    print("====== 🎉 所有文件处理完毕！ ======")


if __name__ == "__main__":
    # 只需要配置你存放所有 Excel 文件的目标文件夹路径即可
    target_folder = r"E:\鹰潭报告\小区图纸"
    
    batch_generate_cad(target_folder)