# -*- coding: utf-8 -*-
import os
import re
import sys
import openpyxl
import ezdxf
from ezdxf.math import Vec2


# =============== 第一段代码开始 =================== #
# 判断缺陷内容是否有效，有效则返回原始文本；无效则返回"无缺陷"
def get_defect_text(desc):
    desc_str = str(desc).strip() if desc else ""
    if desc_str in ["/", "/、/", "、", "-", "--"]:
        return "无缺陷"
    if not re.search(r'[\u4e00-\u9fa5a-zA-Z0-9]', desc_str):
        return "无缺陷"
    return desc_str

# 读取缺陷信息
def read_defects_from_excel(excel_path):
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active
    defects = {}
    for row in ws.iter_rows(min_row=2):
        well = str(row[1].value).strip().upper() if row[1].value else ""
        desc = get_defect_text(row[6].value)
        defects[well] = desc
    return defects

# 计算图中心点
def compute_map_center(points):
    xs = [p.x for p in points]
    ys = [p.y for p in points]
    return Vec2(sum(xs)/len(xs), sum(ys)/len(ys))

# 判断矩形是否重叠
def rects_intersect(a, b):
    return not (a[2] < b[0] or a[0] > b[2] or a[3] < b[1] or a[1] > b[3])

# 生成"上图情况"表格（缺陷）
def generate_new_excel_defect(excel_path, defect_wells, well_defects, output_folder):
    wb_old = openpyxl.load_workbook(excel_path)
    ws_old = wb_old.active

    wb_new = openpyxl.Workbook()
    ws_new = wb_new.active
    ws_new.append(["序号", "井号", "缺陷描述", "上图情况"])

    defect_set = {w.upper() for w in defect_wells}

    for i, row in enumerate(ws_old.iter_rows(min_row=2), start=1):
        well_cell = row[1].value
        if not well_cell:
            continue
        well = str(well_cell).strip().upper()
        desc_raw = well_defects.get(well, "无缺陷")
        has_defect = desc_raw != "无缺陷"
        in_cad = well in defect_set

        if in_cad and has_defect:
            status = "图上有井号，有缺陷已上"
        elif not in_cad and has_defect:
            status = "图上无井号，有缺陷未上"
        elif in_cad and not has_defect:
            status = "图上有井号，无缺陷已上"
        else:
            status = "图上无井号，无缺陷"

        ws_new.append([i, well, desc_raw, status])

    out_name = os.path.splitext(os.path.basename(excel_path))[0] + "上图情况.xlsx"
    new_path = os.path.join(output_folder, out_name)
    wb_new.save(new_path)
    print(f"✅ 生成统计表: {new_path}")

# 创建包含缺陷信息、材质信息和引线的块
def create_defect_block(doc, well, defect_desc, material_desc, base_point, defect_mid_pt, defect_end_pt, material_mid_pt, material_end_pt, sign, text_height=0.5):
    block_name = f"检查井缺陷信息_{well}"
    
    # 检查块是否已存在，如果存在则先删除所有引用再删除块
    if block_name in doc.blocks:
        # 查找并删除所有引用此块的实体
        msp = doc.modelspace()
        block_refs = msp.query(f'INSERT[name=="{block_name}"]')
        for block_ref in block_refs:
            msp.delete_entity(block_ref)
        # 现在可以安全删除块定义
        doc.blocks.delete_block(block_name)
    
    # 创建新块
    block = doc.blocks.new(name=block_name)
    
    # 计算文本宽度
    defect_width = len(defect_desc) * text_height * 0.6
    material_width = len(material_desc) * text_height * 0.6
    max_width = max(defect_width, material_width)
    
    # 在块内计算相对坐标（相对于块的插入点）
    # 块的插入点设为缺陷引线的终点
    block_insert_point = defect_end_pt
    
    # 计算相对坐标
    # ⭐⭐ 修改：增加缺陷文本和材质文本之间的间距 ⭐⭐
    defect_text_rel = Vec2(0, text_height * 2.0) if sign > 0 else Vec2(-max_width, text_height * 2.0)  # ⭐ 从1.2改为2.0
    material_text_rel = Vec2(0, 0) if sign > 0 else Vec2(-max_width, 0)
    
    # 计算引线在块内的相对坐标
    defect_base_rel = base_point - block_insert_point
    defect_mid_rel = defect_mid_pt - block_insert_point
    defect_end_rel = defect_end_pt - block_insert_point
    
    material_base_rel = base_point - block_insert_point
    material_mid_rel = material_mid_pt - block_insert_point
    material_end_rel = material_end_pt - block_insert_point
    
    # 添加缺陷引线到块内
    block.add_line(defect_base_rel, defect_mid_rel, dxfattribs={'layer': '缺陷引线'})
    block.add_line(defect_mid_rel, defect_end_rel, dxfattribs={'layer': '缺陷引线'})
    
    # 添加材质引线到块内
    block.add_line(material_base_rel, material_mid_rel, dxfattribs={'layer': '材质引线'})
    block.add_line(material_mid_rel, material_end_rel, dxfattribs={'layer': '材质引线'})
    
    # 添加缺陷描述文本
    block.add_mtext(
        defect_desc,
        dxfattribs={
            'insert': defect_text_rel,
            'char_height': text_height,
            'layer': '缺陷描述',
            'style': 'SimSun',
            'attachment_point': 9 if sign > 0 else 7
        }
    )
    
    # 添加材质描述文本
    block.add_mtext(
        material_desc,
        dxfattribs={
            'insert': material_text_rel,
            'char_height': text_height,
            'layer': '井体材质',
            'style': 'SimSun',
            'attachment_point': 9 if sign > 0 else 7
        }
    )
    
    return block_name

# 清理现有的缺陷标注
def cleanup_existing_defect_annotations(msp):
    # 删除现有的缺陷相关实体
    entities_to_delete = []
    for entity in msp:
        if entity.dxftype() == 'LINE' and entity.dxf.layer in ['缺陷引线', '材质引线']:
            entities_to_delete.append(entity)
        elif entity.dxftype() == 'MTEXT' and entity.dxf.layer in ['缺陷描述', '井体材质']:
            entities_to_delete.append(entity)
        elif entity.dxftype() == 'INSERT' and entity.dxf.name.startswith('检查井缺陷信息_'):
            entities_to_delete.append(entity)
    
    for entity in entities_to_delete:
        msp.delete_entity(entity)
    
    # 清理块定义
    doc = msp.doc
    blocks_to_delete = []
    for block in doc.blocks:
        if block.name.startswith('检查井缺陷信息_'):
            blocks_to_delete.append(block.name)
    
    for block_name in blocks_to_delete:
        try:
            doc.blocks.delete_block(block_name)
        except:
            # 如果块正在使用，先跳过
            pass

# 标注 CAD 图纸（缺陷）
def annotate_cad_defect(input_dxf, output_dxf, well_defects, excel_path, well_materials=None):
    if not os.path.exists(input_dxf):
        print(f"❌ CAD 文件不存在: {input_dxf}")
        return

    doc = ezdxf.readfile(input_dxf)
    msp = doc.modelspace()
    if 'SimSun' not in doc.styles:
        doc.styles.new('SimSun', dxfattribs={'font': 'simsun.ttf'})

    # 清理现有的缺陷标注
    cleanup_existing_defect_annotations(msp)

    first_dx, first_dy = 5.0, 5.0
    horiz_len, text_height = 8.0, 0.5
    vertical_slot = text_height * 2

    wells = []
    for ent in msp.query('TEXT MTEXT'):
        txt = (ent.plain_text() if ent.dxftype() == 'MTEXT' else ent.dxf.text).strip().upper()
        if txt in well_defects and hasattr(ent.dxf, 'insert'):
            x, y = ent.dxf.insert[0], ent.dxf.insert[1]
            wells.append((txt, Vec2(x, y)))

    if not wells:
        print("⚠️ 未找到匹配井号")
        return

    center = compute_map_center([pt for _, pt in wells])
    placed_boxes = []
    row_counts = {}

    for well, base in wells:
        defect_desc = well_defects[well]
        material_desc = well_materials.get(well, "无材质") if well_materials else "无材质"
        
        sign = 1 if base.x < center.x else -1
        row_key = round((base.y + first_dy) / vertical_slot) * vertical_slot
        idx = row_counts.get(row_key, 0)
        row_counts[row_key] = idx + 1
        dy1 = first_dy + idx * vertical_slot

        # 缺陷引线点
        defect_mid_pt = base + Vec2(sign * first_dx, dy1)
        defect_end_pt = Vec2(defect_mid_pt.x + sign * horiz_len, defect_mid_pt.y)

        # 材质引线点（稍微偏移，避免重叠）
        material_dy = dy1 + vertical_slot * 0.7  # ⭐ 从0.5改为1.2，增加垂直间距
        material_mid_pt = base + Vec2(sign * first_dx, material_dy)
        material_end_pt = Vec2(material_mid_pt.x + sign * horiz_len, material_mid_pt.y)

        # 计算块的总宽度
        total_width = max(len(defect_desc), len(material_desc)) * text_height * 0.6
        box = (defect_end_pt.x, defect_end_pt.y, defect_end_pt.x + total_width, material_end_pt.y + text_height * 2.4) if sign > 0 else (defect_end_pt.x - total_width, defect_end_pt.y, defect_end_pt.x, material_end_pt.y + text_height * 2.4)

        if any(rects_intersect(box, b) for b in placed_boxes):
            sign *= -1
            # 重新计算所有点
            defect_mid_pt = base + Vec2(sign * first_dx, dy1)
            defect_end_pt = Vec2(defect_mid_pt.x + sign * horiz_len, defect_mid_pt.y)
            material_mid_pt = base + Vec2(sign * first_dx, material_dy)
            material_end_pt = Vec2(material_mid_pt.x + sign * horiz_len, material_mid_pt.y)
            box = (defect_end_pt.x, defect_end_pt.y, defect_end_pt.x + total_width, material_end_pt.y + text_height * 2.4) if sign > 0 else (defect_end_pt.x - total_width, defect_end_pt.y, defect_end_pt.x, material_end_pt.y + text_height * 2.4)

        placed_boxes.append(box)

        # 创建块（包含文本信息和两条引线）
        block_name = create_defect_block(
            doc, well, defect_desc, material_desc, 
            base, defect_mid_pt, defect_end_pt, 
            material_mid_pt, material_end_pt, 
            sign, text_height
        )
        
        # 插入块引用（块的位置在缺陷引线终点）
        block_ref = msp.add_blockref(block_name, defect_end_pt, dxfattribs={
            'layer': '缺陷信息块',
            'xscale': 1.0,
            'yscale': 1.0
        })

    os.makedirs(os.path.dirname(output_dxf), exist_ok=True)
    doc.saveas(output_dxf)
    print(f"✅ 完成标注: {output_dxf}")

    generate_new_excel_defect(excel_path, [w for w, _ in wells], well_defects, os.path.dirname(output_dxf))

# 汇总所有情况的记录
def summarize_all_defect_cases(output_folder):
    wb_summary = openpyxl.Workbook()
    
    # 创建四个工作表分别存储四种情况
    ws_case1 = wb_summary.create_sheet("图上有井号有缺陷已上", 0)
    ws_case2 = wb_summary.create_sheet("图上无井号有缺陷未上", 1)
    ws_case3 = wb_summary.create_sheet("图上有井号无缺陷已上", 2)
    ws_case4 = wb_summary.create_sheet("图上无井号无缺陷", 3)
    
    # 设置表头
    headers = ["文件名", "井号", "缺陷描述", "上图情况"]
    ws_case1.append(headers)
    ws_case2.append(headers)
    ws_case3.append(headers)
    ws_case4.append(headers)
    
    # 统计每种情况的数量
    case1_count = 0
    case2_count = 0
    case3_count = 0
    case4_count = 0

    # 遍历所有上图情况文件
    for file in os.listdir(output_folder):
        if not file.endswith("上图情况.xlsx"):
            continue
        path = os.path.join(output_folder, file)
        wb = openpyxl.load_workbook(path)
        ws = wb.active
        
        for row in ws.iter_rows(min_row=2):
            well = row[1].value if row[1].value else ""
            defect_desc = row[2].value if row[2].value else ""
            status = str(row[3].value).strip() if row[3].value else ""
            
            if status == "图上有井号，有缺陷已上":
                ws_case1.append([file, well, defect_desc, status])
                case1_count += 1
            elif status == "图上无井号，有缺陷未上":
                ws_case2.append([file, well, defect_desc, status])
                case2_count += 1
            elif status == "图上有井号，无缺陷已上":
                ws_case3.append([file, well, defect_desc, status])
                case3_count += 1
            elif status == "图上无井号，无缺陷":
                ws_case4.append([file, well, defect_desc, status])
                case4_count += 1
    
    # 创建汇总统计表
    ws_stats = wb_summary.create_sheet("汇总统计", 4)
    ws_stats.append(["统计项目", "数量"])
    ws_stats.append(["图上有井号，有缺陷已上", case1_count])
    ws_stats.append(["图上无井号，有缺陷未上", case2_count])
    ws_stats.append(["图上有井号，无缺陷已上", case3_count])
    ws_stats.append(["图上无井号，无缺陷", case4_count])
    ws_stats.append(["总计", case1_count + case2_count + case3_count + case4_count])
    
    # 删除默认创建的空工作表
    if 'Sheet' in wb_summary.sheetnames:
        del wb_summary['Sheet']
    
    out_path = os.path.join(output_folder, "缺陷上图情况_完整汇总.xlsx")
    wb_summary.save(out_path)
    print(f"\n📊 已生成完整汇总表: {out_path}")
    print(f"📈 统计结果:")
    print(f"  - 图上有井号，有缺陷已上: {case1_count} 个")
    print(f"  - 图上无井号，有缺陷未上: {case2_count} 个")
    print(f"  - 图上有井号，无缺陷已上: {case3_count} 个")
    print(f"  - 图上无井号，无缺陷: {case4_count} 个")
    print(f"  - 总计: {case1_count + case2_count + case3_count + case4_count} 个")

# 批量处理（缺陷）
def process_batch_defect(excel_folder, dxf_folder, output_folder, material_data=None):
    for excel_file in os.listdir(excel_folder):
        if not excel_file.lower().endswith(".xlsx"):
            continue
        excel_path = os.path.join(excel_folder, excel_file)
        base_name = os.path.splitext(excel_file)[0]

        matched_dxf_files = [f for f in os.listdir(dxf_folder) if base_name in f and f.lower().endswith(".dxf")]

        if not matched_dxf_files:
            print(f"❌ 没有找到匹配的CAD文件: {base_name}")
            continue

        for matched_dxf_file in matched_dxf_files:
            dxf_path = os.path.join(dxf_folder, matched_dxf_file)
            output_dxf = os.path.join(output_folder, f"{base_name}-缺陷材质已标注.dxf")

            print(f"\n📌 正在处理: {base_name}")
            try:
                defects = read_defects_from_excel(excel_path)
                # 如果提供了材质数据，传入材质信息
                materials = material_data.get(base_name, {}) if material_data else None
                annotate_cad_defect(dxf_path, output_dxf, defects, excel_path, materials)
            except Exception as e:
                print(f"❌ 错误: {base_name} - {e}")

    summarize_all_defect_cases(output_folder)
    print("\n🎉 所有文件处理完成！")
    sys.stdout.flush()

# =============== 第一段代码结束 =================== #


# =============== 第二段代码开始 =================== #
# 获取材质文本
def get_material_text(desc):
    desc_str = str(desc).strip() if desc else ""
    if desc_str in ["/", "/、/", "、", "-", "--"]:
        return "无材质"
    if not re.search(r'[\u4e00-\u9fa5a-zA-Z0-9]', desc_str):
        return "无材质"
    return desc_str

# 读取 Excel 材质
def read_materials_from_excel(excel_path):
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active
    materials = {}
    for row in ws.iter_rows(min_row=2):
        well = str(row[1].value).strip().upper() if row[1].value else ""
        material = get_material_text(row[3].value)
        if well:
            materials[well] = material
    return materials

# 生成"上图情况"表格（材质）
def generate_new_excel_material(excel_path, cad_wells, well_materials, output_folder):
    wb_old = openpyxl.load_workbook(excel_path)
    ws_old = wb_old.active
    wb_new = openpyxl.Workbook()
    ws_new = wb_new.active
    ws_new.append(["序号", "井号", "井体材质", "上图情况"])
    for i, row in enumerate(ws_old.iter_rows(min_row=2), start=1):
        raw = row[1].value
        if not raw:
            continue
        well = str(raw).strip().upper()
        material = well_materials.get(well, "无材质")
        in_cad = well in cad_wells
        has_material = material != "无材质"
        if in_cad and has_material:
            status = "图上有井号，有材质已上"
        elif not in_cad and has_material:
            status = "图上无井号，有材质未上"
        elif in_cad and not has_material:
            status = "图上有井号，无材质"
        else:
            status = "图上无井号，无材质"
        ws_new.append([i, well, material, status])
    out_name = os.path.splitext(os.path.basename(excel_path))[0] + "_上图情况.xlsx"
    os.makedirs(output_folder, exist_ok=True)
    new_path = os.path.join(output_folder, out_name)
    wb_new.save(new_path)
    print(f"✅ 生成统计表: {new_path}")

# 标注 CAD：文字上方下划线效果（材质）
def annotate_cad_material(input_dxf, output_dxf, well_materials):
    if not os.path.exists(input_dxf):
        print(f"❌ CAD 文件不存在: {input_dxf}")
        return set()
    doc = ezdxf.readfile(input_dxf)
    msp = doc.modelspace()
    if 'SimSun' not in doc.styles:
        doc.styles.new('SimSun', dxfattribs={'font': 'simsun.ttf'})
    text_height = 0.5
    offset = 5.0
    dirs = [Vec2(1,1), Vec2(-1,1), Vec2(1,-1), Vec2(-1,-1)]
    cad_wells = set()
    for ent in msp.query('TEXT MTEXT'):
        txt = (ent.plain_text() if ent.dxftype()=='MTEXT' else ent.dxf.text).strip().upper()
        if txt in well_materials and hasattr(ent.dxf,'insert'):
            base = Vec2(ent.dxf.insert[0], ent.dxf.insert[1])
            cad_wells.add(txt)
            for vec in dirs:
                # ⭐⭐ 删除以下创建引线的代码 ⭐⭐
                # 第一段斜线
                # mid = base + vec.normalize() * offset
                # msp.add_line(base, mid, dxfattribs={'layer':'井体材质引线'})
                # 文字与下划线宽度
                material = well_materials[txt]
                w = len(material) * text_height * 0.6
                # ⭐⭐ 删除以下创建水平线的代码 ⭐⭐
                # 第二段下划线：水平
                # sign = 1 if vec.x >= 0 else -1
                # start = Vec2(mid.x, mid.y)
                # end = Vec2(mid.x + sign * w, mid.y)
                # msp.add_line(start, end, dxfattribs={'layer':'井体材质引线'})
                
                # ⭐ 只保留文字标注，修改文字位置
                mid = base + vec.normalize() * offset
                sign = 1 if vec.x >= 0 else -1
                # 文字放在斜线终点位置，稍微抬高
                insert = Vec2(mid.x, mid.y + text_height * 1.5)
                msp.add_mtext(
                    material,
                    dxfattribs={
                        'insert': insert,
                        'char_height': text_height,
                        'layer': '井体材质',
                        'style': 'SimSun',
                        'attachment_point': 1,  # 左上角对齐
                    }
                )
                break
    os.makedirs(os.path.dirname(output_dxf), exist_ok=True)
    doc.saveas(output_dxf)
    print(f"✅ 完成标注: {output_dxf}")
    return cad_wells

# 批处理入口（材质）
def process_batch_material(excel_folder, dxf_folder, output_folder):
    # 先收集所有材质数据，供缺陷处理使用
    material_data = {}
    for fname in os.listdir(excel_folder):
        if not fname.lower().endswith('.xlsx'):
            continue
        excel_path = os.path.join(excel_folder, fname)
        base = os.path.splitext(fname)[0]
        well_materials = read_materials_from_excel(excel_path)
        material_data[base] = well_materials
        
    for fname in os.listdir(excel_folder):
        if not fname.lower().endswith('.xlsx'):
            continue
        excel_path = os.path.join(excel_folder, fname)
        base = os.path.splitext(fname)[0]
        well_materials = material_data[base]
        for dxf_file in os.listdir(dxf_folder):
            if not dxf_file.lower().endswith(('.dxf', '.dwg')):
                continue
            if base not in dxf_file:
                continue
            in_dxf = os.path.join(dxf_folder, dxf_file)
            out_dxf = os.path.join(output_folder, base + '_材质已标注.dxf')
            print(f"📌 处理 CAD: {dxf_file}")
            cad_wells = annotate_cad_material(in_dxf, out_dxf, well_materials)
            generate_new_excel_material(excel_path, cad_wells, well_materials, output_folder)
    print("🎉 全部完成！")
    return material_data

# =============== 第二段代码结束 =================== #


# =============== 主程序入口 =================== #
if __name__ == '__main__':
    # 路径配置
    excel_folder_defect = r"E:\测试代码\检查井缺陷表1"
    dxf_folder_defect = r"E:\测试代码\CAD图纸1"
    output_folder_defect = r"E:\测试代码\CAD图纸1"

    excel_folder_material = r"E:\测试代码\检查井缺陷表1"
    dxf_folder_material = r"E:\测试代码\CAD图纸1"
    output_folder_material = r"E:\测试代码\CAD图纸1"

    # 第一步：先处理材质，收集材质数据
    print("🔍 开始处理材质信息...")
    material_data = process_batch_material(excel_folder_material, dxf_folder_material, output_folder_material)

    # 第二步：执行缺陷处理，传入材质数据
    print("🔍 开始处理缺陷信息...")
    process_batch_defect(excel_folder_defect, dxf_folder_defect, output_folder_defect, material_data)

    print("✅ 两个任务已完成，按顺序处理了缺陷和材质。")