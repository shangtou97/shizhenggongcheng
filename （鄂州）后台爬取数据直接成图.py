import pandas as pd
import math
import ezdxf

def generate_pro_cad_v48_8(point_excel_path, line_excel_path, filter_excel_path, output_dxf, point_sheet=0, line_sheet=0, filter_sheet=0):
    """
    全要素纯几何避让过滤版 V48.8：
    1. 引入第三个过滤Excel文件（包含“起点编号”和“终点编号”）。
    2. 严格按过滤表中的起点与终点配对，仅渲染该表中存在的管段及其相关管点，其余全部忽略。
    """
    
    def clean_sys_text(text):
        t = str(text).strip()
        if "雨" in t or "YS" in t.upper(): return "雨水"
        elif "合" in t or "HS" in t.upper(): return "合流"
        return "污水" 

    # --- 1. 读取数据 ---
    try:
        df_point = pd.read_excel(point_excel_path, sheet_name=point_sheet)
        df_line = pd.read_excel(line_excel_path, sheet_name=line_sheet) 
        df_filter = pd.read_excel(filter_excel_path, sheet_name=filter_sheet)
        print("📊 Excel 数据及过滤表读取成功，开始注入 V48.8 过滤拓扑成图网络...")
    except Exception as e:
        print(f"❌ 读取 Excel 出错: {e}")
        return

    # --- 1.1 解析过滤表（另外一个表）中的目标管段集合 ---
    target_segments = set()
    for i in range(len(df_filter)):
        try:
            row = df_filter.iloc[i]
            s_raw, e_raw = None, None
            if "起点编号" in df_filter.columns and "终点编号" in df_filter.columns:
                s_raw = str(row["起点编号"]).strip().upper()
                e_raw = str(row["终点编号"]).strip().upper()
            else:
                # 兼容直接按列位置取值：B列为索引1，D列为索引3
                if len(row) > 3:
                    s_raw = str(row.iloc[1]).strip().upper()
                    e_raw = str(row.iloc[3]).strip().upper()
            
            if s_raw and e_raw and s_raw != 'NAN' and e_raw != 'NAN':
                target_segments.add((s_raw, e_raw))
                target_segments.add((e_raw, s_raw)) # 双向兼容正反向
        except:
            continue

    print(f"🔍 “另外一个表”中共加载了目标管段关系 {len(target_segments)//2} 组。")

    # --- 2. 初始化 CAD 环境 ---
    doc = ezdxf.new('R2010') 
    if 'DASHED' not in doc.linetypes:
        doc.linetypes.new(name='DASHED', dxfattribs={'description': 'Dashed __ __', 'pattern': [0.4, 0.2, -0.1]})
    doc.styles.new('SURVEY_ST', dxfattribs={'font': 'simsun.ttf', 'width': 0.7})
    msp = doc.modelspace()

    # --- 3. 图层矩阵配置 ---
    layers_config = {
        '01_雨水检查井':   {'color': 4},   '02_污水检查井':   {'color': 2},   '03_合流检查井':   {'color': 10},  
        '04_雨水箅子':     {'color': 140}, '05_生活洗手池':   {'color': 3},   '06_化粪池构筑物': {'color': 30},  
        '07_餐饮隔油池':   {'color': 52},  '08_预留口':       {'color': 212}, '09_雨水虚拟点':   {'color': 4},   
        '09_污水虚拟点':   {'color': 2},   '09_合流虚拟点':   {'color': 10},  '10_末端出水口':   {'color': 150}, 
        '11_排水立管':     {'color': 3},   '12_沉沙井':       {'color': 210}, '13_水封防臭井':   {'color': 130},  
        '14_高差跌水井':   {'color': 6},   '15_控制阀门':     {'color': 1},   '16_排气泄水阀':   {'color': 1},   
        '17_水表流量计':   {'color': 40},  '18_排水泵站':     {'color': 200}, '19_地下集水坑':   {'color': 61},  
        '20_排水明渠点':   {'color': 141},
        '雨水管线': {'color': 4}, '污水管线': {'color': 2}, '合流管线': {'color': 10}, '其他管线': {'color': 7},  
        '雨水管线标注': {'color': 7}, '污水管线标注': {'color': 7}, '合流管线标注': {'color': 7},  
    }
    for layer_name, l_info in layers_config.items():
        if layer_name not in doc.layers: doc.layers.new(name=layer_name, dxfattribs={'color': l_info['color']})

    # --- 4. 要素符号块群 ---
    b_well = doc.blocks.new(name='BLK_WELL') 
    b_well.add_circle((0, 0), radius=0.3, dxfattribs={'color': 256})
    b_well.add_line((0, -0.3), (0, 0.3), dxfattribs={'color': 256})
    b_well.add_line((-0.3, 0), (0.3, 0), dxfattribs={'color': 256})

    b_res = doc.blocks.new(name='BLK_RESERVED') 
    b_res.add_circle((0, 0), radius=0.1, dxfattribs={'color': 256})

    b_vir = doc.blocks.new(name='BLK_VIRTUAL') 
    b_vir.add_circle((0, 0), radius=0.06, dxfattribs={'color': 256})

    b_gt = doc.blocks.new(name='BLK_GRATE') 
    b_gt.add_lwpolyline([(-0.3, -0.18), (0.3, -0.18), (0.3, 0.18), (-0.3, 0.18)], close=True, dxfattribs={'color': 256})
    b_gt.add_line((-0.1, -0.18), (-0.1, 0.18), dxfattribs={'color': 256})
    b_gt.add_line((0.1, -0.18), (0.1, 0.18), dxfattribs={'color': 256})
    b_gt.add_line((-0.3, 0), (0.3, 0), dxfattribs={'color': 256})

    b_rs = doc.blocks.new(name='BLK_RISER') 
    b_rs.add_circle((0, 0), radius=0.12, dxfattribs={'color': 256})
    b_rs.add_circle((0, 0), radius=0.05, dxfattribs={'color': 256})

    b_sink = doc.blocks.new(name='BLK_SINK') 
    b_sink.add_ellipse((0, 0), major_axis=(0.25, 0), ratio=0.7, dxfattribs={'color': 256})
    b_sink.add_circle((0, 0.08), radius=0.02, dxfattribs={'color': 256})

    b_out = doc.blocks.new(name='BLK_OUTLET'); b_out.add_lwpolyline([(-0.2, 0.2), (0.2, 0.2), (0.2, 0.1), (-0.2, 0.1)], close=True, dxfattribs={'color': 256}); b_out.add_arc((0, 0.1), radius=0.2, start_angle=180, end_angle=360, dxfattribs={'color': 256})
    b_sep = doc.blocks.new(name='BLK_SEPTIC'); b_sep.add_lwpolyline([(-0.8, -0.4), (0.8, -0.4), (0.8, 0.4), (-0.8, 0.4)], close=True, dxfattribs={'color': 256}); b_sep.add_circle((0, 0), radius=0.12, dxfattribs={'color': 256})
    b_oil = doc.blocks.new(name='BLK_GREASE'); b_oil.add_lwpolyline([(-0.4, -0.3), (0.4, -0.3), (0.4, 0.3), (-0.4, 0.3)], close=True, dxfattribs={'color': 256}); b_oil.add_line((0, -0.3), (0, 0.3), dxfattribs={'color': 256})
    b_sd = doc.blocks.new(name='BLK_SUMP'); b_sd.add_circle((0, 0), radius=0.25, dxfattribs={'color': 256}); b_sd.add_circle((0, 0), radius=0.12, dxfattribs={'color': 256})
    b_sf = doc.blocks.new(name='BLK_WATER_SEAL'); b_sf.add_circle((0, 0), radius=0.25, dxfattribs={'color': 256}); b_sf.add_line((-0.25, 0), (0.25, 0), dxfattribs={'color': 256})
    b_dr = doc.blocks.new(name='BLK_DROP'); b_dr.add_circle((0, 0), radius=0.25, dxfattribs={'color': 256}); b_dr.add_lwpolyline([(-0.1, -0.08), (0.1, -0.08), (0, 0.12)], close=True, dxfattribs={'color': 256})
    b_vl = doc.blocks.new(name='BLK_VALVE'); b_vl.add_lwpolyline([(-0.2, 0.15), (0, 0), (-0.2, -0.15)], close=True, dxfattribs={'color': 256}); b_vl.add_lwpolyline([(0.2, 0.15), (0, 0), (0.2, -0.15)], close=True, dxfattribs={'color': 256})
    b_vt = doc.blocks.new(name='BLK_VENT'); b_vt.add_lwpolyline([(-0.15, 0.1), (0, 0), (-0.15, -0.1)], close=True, dxfattribs={'color': 256}); b_vt.add_lwpolyline([(0.15, 0.1), (0, 0), (0.15, -0.1)], close=True, dxfattribs={'color': 256}); b_vt.add_line((0, 0), (0, 0.2), dxfattribs={'color': 256})
    b_mt = doc.blocks.new(name='BLK_METER'); b_mt.add_lwpolyline([(-0.35, -0.2), (0.35, -0.2), (0.35, 0.2), (-0.35, 0.2)], close=True, dxfattribs={'color': 256}); b_mt.add_circle((0, 0), radius=0.12, dxfattribs={'color': 256})
    b_pump = doc.blocks.new(name='BLK_PUMP'); b_pump.add_circle((0, 0), radius=0.25, dxfattribs={'color': 256}); b_pump.add_line((-0.25, 0), (0.25, 0), dxfattribs={'color': 256})
    b_pit = doc.blocks.new(name='BLK_PIT'); b_pit.add_lwpolyline([(-0.35, -0.35), (0.35, -0.35), (0.35, 0.35), (-0.35, 0.35)], close=True, dxfattribs={'color': 256})
    b_ch = doc.blocks.new(name='BLK_CHANNEL'); b_ch.add_line((-0.25, -0.2), (-0.25, 0.2), dxfattribs={'color': 256}); b_ch.add_line((0.25, -0.2), (0.25, 0.2), dxfattribs={'color': 256})

    # --- 5. 构建多级全局智能索引矩阵 ---
    raw_to_prefix_mapping = {'雨水': {}, '污水': {}, '合流': {}}
    points_dict = {}
    point_connected_angles = {} 
    raw_id_to_pid_global = {} 

    for i in range(len(df_point)):
        try:
            raw_id = str(df_point.iloc[i, 4]).strip().upper()  
            if not raw_id or raw_id == 'NAN': continue
            
            p_sys_raw = df_point.iloc[i, 7]                    
            sys_key = clean_sys_text(p_sys_raw)
            prefix = "YS" if sys_key == "雨水" else ("HS" if sys_key == "合流" else "WS")
            pid = prefix + raw_id                               
            raw_to_prefix_mapping[sys_key][raw_id] = pid        

            x_val, y_val = df_point.iloc[i, 117], df_point.iloc[i, 118]  
            if pd.notna(x_val) and pd.notna(y_val) and str(x_val).lower() != 'nan':
                ptype = str(df_point.iloc[i, 6]).strip()       
                z_col_val = df_point.iloc[i, 119]              
                z_val = float(z_col_val) if pd.notna(z_col_val) and str(z_col_val).lower() != 'nan' else 0.0
                
                points_dict[pid] = {'pos': (float(x_val), float(y_val), z_val), 'type': ptype, 'sys_key': sys_key}
                point_connected_angles[pid] = []
                
                if raw_id not in raw_id_to_pid_global:
                    raw_id_to_pid_global[raw_id] = []
                raw_id_to_pid_global[raw_id].append(pid)
        except:
            continue

    def find_actual_pid(raw_id, line_sys_key):
        clean_id = str(raw_id).strip().upper()
        target_pid = raw_to_prefix_mapping.get(line_sys_key, {}).get(clean_id)
        if target_pid in points_dict: return target_pid
        if clean_id in raw_id_to_pid_global and len(raw_id_to_pid_global[clean_id]) > 0:
            return raw_id_to_pid_global[clean_id][0]
        for p_id in points_dict.keys():
            if clean_id in p_id[2:] or p_id[2:] in clean_id: return p_id
        return None

    # --- 6. 拓扑扫描矩阵（只允许“另外一个表”中的管段通过） ---
    lines_to_render = []
    rendered_pids = set()

    for i in range(len(df_line)):
        try:
            raw_sid = str(df_line.iloc[i, 4]).strip().upper()    
            raw_eid = str(df_line.iloc[i, 7]).strip().upper()    
            if not raw_sid or not raw_eid or raw_sid == 'NAN' or raw_eid == 'NAN' or raw_sid == raw_eid: continue

            # 🛑 核心硬过滤：不在另外一个表里的管段直接丢弃，绝对不生成
            if (raw_sid, raw_eid) not in target_segments and (raw_eid, raw_sid) not in target_segments:
                continue

            l_sys_raw = df_line.iloc[i, 11]                         
            lookup_key = clean_sys_text(l_sys_raw)
            direction = str(df_line.iloc[i, 9]).strip()          
            material = str(df_line.iloc[i, 116]).strip()         

            sid = find_actual_pid(raw_sid, lookup_key)
            eid = find_actual_pid(raw_eid, lookup_key)

            if not sid or not eid or sid not in points_dict or eid not in points_dict:
                print(f"⚠️ 拓扑未命中：({raw_sid} -> {raw_eid})，点表彻底缺此点坐标，已跳过。")
                continue

            # 只有命中的管段两端点才允许被渲染
            rendered_pids.add(sid)
            rendered_pids.add(eid)

            p_s, p_e = points_dict[sid]['pos'], points_dict[eid]['pos']
            ang = math.atan2(p_e[1] - p_s[1], p_e[0] - p_s[0])
            point_connected_angles[sid].append(ang)
            point_connected_angles[eid].append(ang + math.pi)

            lines_to_render.append({
                'sid': sid, 'eid': eid, 'lookup_key': lookup_key, 
                'direction': direction, 'material': material, 'df_idx': i
            })
        except:
            continue

    print(f"✅ 从另外一个表中成功筛选出目标管段共计: {len(lines_to_render)} 条，关联管点共计: {len(rendered_pids)} 个。")

    # --- 7. 渲染特征管点（仅绘制“另外一个表”关联的管点） ---
    print("🎨 正在绘制“另外一个表”指定的管点及符号...")
    for pid in rendered_pids:
        if pid not in points_dict: continue
        info = points_dict[pid]
        pos, ptype, sys_key = info['pos'], info['type'], info['sys_key']
        
        if sys_key == "合流": target_layer, blk_name = '03_合流检查井', 'BLK_WELL'
        elif sys_key == "雨水": target_layer, blk_name = '01_雨水检查井', 'BLK_WELL'
        else: target_layer, blk_name = '02_污水检查井', 'BLK_WELL'

        if any(x in ptype for x in ["箅", "篦", "算子", "水口", "网箅", "边沟", "明沟口", "雨水井("]):
            target_layer, blk_name = '04_雨水箅子', 'BLK_GRATE'
        elif any(x in ptype for x in ["预留", "预留口", "未知点"]):
            target_layer, blk_name = '08_预留口', 'BLK_RESERVED'  
        elif any(x in ptype for x in ["立管", "落水管", "出户管", "排水立管", "进户"]):
            target_layer, blk_name = '11_排水立管', 'BLK_RISER'
        elif any(x in ptype for x in ["洗手", "洗涤", "拖把", "面盆", "水槽", "水池"]):
            target_layer, blk_name = '05_生活洗手池', 'BLK_SINK'
        elif any(x in ptype for x in ["虚拟", "逻辑", "控制点", "接边", "变径", "断头"]):
            target_layer = '09_雨水虚拟点' if sys_key == "雨水" else ('09_合流虚拟点' if sys_key == "合流" else '09_污水虚拟点')
            blk_name = 'BLK_VIRTUAL'
        elif any(x in ptype for x in ["出水口", "排放口", "入河口"]):
            target_layer, blk_name = '10_末端出水口', 'BLK_OUTLET'
        elif "化粪池" in ptype:
            target_layer, blk_name = '06_化粪池构筑物', 'BLK_SEPTIC'
        elif "隔油" in ptype:
            target_layer, blk_name = '07_餐饮隔油池', 'BLK_GREASE'
        elif any(x in ptype for x in ["沉沙", "沉砂", "污泥井"]):
            target_layer, blk_name = '12_沉沙井', 'BLK_SUMP'
        elif any(x in ptype for x in ["水封", "防臭"]):
            target_layer, blk_name = '13_水封防臭井', 'BLK_WATER_SEAL'
        elif "跌水" in ptype:
            target_layer, blk_name = '14_高差跌水井', 'BLK_DROP'
        elif any(x in ptype for x in ["排气", "泄水", "排泥"]):
            target_layer, blk_name = '16_排气泄水阀', 'BLK_VENT'
        elif any(x in ptype for x in ["阀门", "闸阀"]):
            target_layer, blk_name = '15_控制阀门', 'BLK_VALVE'
        elif any(x in ptype for x in ["水表", "流量计"]):
            target_layer, blk_name = '17_水表流量计', 'BLK_METER'
        elif any(x in ptype for x in ["泵", "提升"]):
            target_layer, blk_name = '18_排水泵站', 'BLK_PUMP'
        elif any(x in ptype for x in ["集水坑", "集水井"]):
            target_layer, blk_name = '19_地下集水坑', 'BLK_PIT'
        elif any(x in ptype for x in ["明渠", "明沟"]):
            target_layer, blk_name = '20_排水明渠点', 'BLK_CHANNEL'

        msp.add_blockref(blk_name, pos[:2], dxfattribs={'layer': target_layer, 'color': 256})

        # 智能文字避让
        angles = point_connected_angles.get(pid, [])
        if len(angles) == 0: best_ang = math.radians(45) 
        elif len(angles) == 1: best_ang = angles[0] + math.pi 
        else:
            angles = sorted([a % (2 * math.pi) for a in angles])
            angles.append(angles[0] + 2 * math.pi)
            max_gap, best_ang = 0, math.radians(45)
            for k in range(len(angles) - 1):
                gap = angles[k+1] - angles[k]
                if gap > max_gap: max_gap, best_ang = gap, angles[k] + gap / 2
                    
        txt_dist = 0.45
        # 🎯 井号文字高度精调为 0.4
        mt = msp.add_mtext(pid, dxfattribs={'style': 'SURVEY_ST', 'char_height': 0.4, 'layer': target_layer, 'color': 256, 'attachment_point': 5})
        mt.dxf.insert = (pos[0] + txt_dist * math.cos(best_ang), pos[1] + txt_dist * math.sin(best_ang), 0)

    # --- 8. 绘制拓扑管网与流向 ---
    print("📈 正在链接物理管网...")
    for item in lines_to_render:
        try:
            sid, eid, lookup_key = item['sid'], item['eid'], item['lookup_key']
            direction, material, idx = item['direction'], item['material'], item['df_idx']

            if lookup_key == "雨水": line_layer, text_layer = '雨水管线', '雨水管线标注'
            elif lookup_key == "合流": line_layer, text_layer = '合流管线', '合流管线标注'
            else: line_layer, text_layer = '污水管线', '污水管线标注'

            p_s, p_e = points_dict[sid]['pos'], points_dict[eid]['pos']
            dx, dy = p_e[0] - p_s[0], p_e[1] - p_s[1]
            line_len = math.sqrt(dx*dx + dy*dy)
            if line_len < 1e-4: continue
            
            msp.add_line(p_s, p_e, dxfattribs={'layer': line_layer, 'color': 256})
            
            mid_p = ((p_s[0] + p_e[0]) / 2, (p_s[1] + p_e[1]) / 2)
            base_ang = math.atan2(dy, dx)
            
            if direction == '2' or "反" in direction or "逆" in direction:
                arrow_ang = base_ang + math.pi  
            else: arrow_ang = base_ang            
            
            L, A = 0.45, math.radians(25)
            v1 = (mid_p[0] - L * math.cos(arrow_ang + A), mid_p[1] - L * math.sin(arrow_ang + A))
            v2 = (mid_p[0] - L * math.cos(arrow_ang - A), mid_p[1] - L * math.sin(arrow_ang - A))
            msp.add_lwpolyline([v1, mid_p, v2], close=False, dxfattribs={'layer': line_layer, 'color': 256})

            # 管径规格
            s_val, t_val, u_val = df_line.iloc[idx, 18], df_line.iloc[idx, 19], df_line.iloc[idx, 20]
            if pd.notna(u_val) and str(u_val).lower() != 'nan' and pd.notna(t_val):
                diameter = f"{int(float(t_val))}x{int(float(u_val))}"  
            elif pd.notna(s_val) and str(s_val).lower() != 'nan':
                diameter = f"DN{int(float(s_val))}"                 
            else: diameter = ""

            if material and material.lower() != 'nan':
                label_text = f"{material} {diameter}".strip()
                text_ang_deg = math.degrees(arrow_ang) % 360
                txt_center_p = (p_s[0] + dx * 0.33, p_s[1] + dy * 0.33) if line_len < 4.0 else mid_p
                
                off_dist = 0.38
                off_x, off_y = -math.sin(arrow_ang) * off_dist, math.cos(arrow_ang) * off_dist
                if 90 < text_ang_deg <= 270:
                    text_ang_deg += 180
                    txt_pos = (txt_center_p[0] - off_x, txt_center_p[1] - off_y)
                else:
                    txt_pos = (txt_center_p[0] + off_x, txt_center_p[1] + off_y)

                # 🎯 材质与管径文字高度精调为 0.3
                mt_line = msp.add_mtext(label_text, dxfattribs={'style': 'SURVEY_ST', 'char_height': 0.3, 'layer': text_layer, 'color': 256, 'rotation': text_ang_deg, 'attachment_point': 5})
                mt_line.dxf.insert = txt_pos
        except:
            continue

    # --- 9. 保存输出 ---
    doc.saveas(output_dxf)
    print(f"\n🎉 运行成功！仅基于“另外一个表”生成的图纸已顺利导出：\n➡️ {output_dxf}")

if __name__ == "__main__":
    POINT_EXCEL  = r"E:\鄂州项目\管网测绘排查管点数据.xlsx"
    LINE_EXCEL   = r"E:\鄂州项目\管网测绘排查管线数据.xlsx"
    FILTER_EXCEL = r"E:\鄂州项目\E01__E01-55_未上传视频未上传缺陷管段表_2026-8-3-17-56-2.xlsx"  # 👈 请修改为你的另外一个表的路径
    OUTPUT_DXF   = r"E:\鄂州项目\鄂州图纸_未检测管段表图纸.dxf"
    
    generate_pro_cad_v48_8(POINT_EXCEL, LINE_EXCEL, FILTER_EXCEL, OUTPUT_DXF)