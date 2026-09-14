import os
import math
import re
from openpyxl import load_workbook
from decimal import Decimal, ROUND_HALF_UP

def round_three_decimals(value):
    """严格四舍五入保留三位小数（对齐Excel的=ROUND(..., 3)）"""
    if value is None:
        return 0.0
    return float(Decimal(str(value)).quantize(Decimal('0.001'), rounding=ROUND_HALF_UP))

def round_two_decimals(value):
    """严格四舍五入保留两位小数（用于总价结算）"""
    if value is None:
        return 0.0
    return float(Decimal(str(value)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))

def get_circle_segment_area(h, r):
    """圆形管道截面的弓形淤泥面积"""
    if h <= 0: return 0.0
    if h >= 2 * r: return math.pi * (r ** 2)
    cos_val = (r - h) / r
    cos_val = max(-1.0, min(1.0, cos_val))
    theta = 2 * math.acos(cos_val)
    return 0.5 * (r ** 2) * (theta - math.sin(theta))

# ==================== 【1. 清淤单价配置表 (元/米)】 ====================
PRICE_CONFIG = {
    "<=600": {
        "<20%":    {"ex_tax": 17.02,  "inc_tax": 18.55},
        "20%-60%": {"ex_tax": 29.77,  "inc_tax": 32.45},
        ">60%":    {"ex_tax": 43.12,  "inc_tax": 47.00}
    },
    "600-800": {
        "<20%":    {"ex_tax": 20.64,  "inc_tax": 22.50},
        "20%-60%": {"ex_tax": 38.63,  "inc_tax": 42.11},
        ">60%":    {"ex_tax": 56.50,  "inc_tax": 61.58}
    },
    "800-1000": {
        "<20%":    {"ex_tax": 28.45,  "inc_tax": 31.01},
        "20%-60%": {"ex_tax": 62.39,  "inc_tax": 68.01},
        ">60%":    {"ex_tax": 95.09,  "inc_tax": 103.65}
    },
    "1000-1200": {
        "<20%":    {"ex_tax": 39.59,  "inc_tax": 43.15},
        "20%-60%": {"ex_tax": 100.46, "inc_tax": 109.50},
        ">60%":    {"ex_tax": 166.06, "inc_tax": 181.00}
    },
    "1200-1500": { 
        "<=60%":  {"ex_tax": 152.29, "inc_tax": 166.00},
        ">60%":    {"ex_tax": 237.61, "inc_tax": 259.00}
    },
    "1500-1800": { 
        "<=60%":  {"ex_tax": 243.30, "inc_tax": 265.20},
        ">60%":    {"ex_tax": 327.98, "inc_tax": 357.50}
    },
    "1800-2000": { 
        "<20%":    {"ex_tax": 92.94,  "inc_tax": 101.30},
        ">=20%":  {"ex_tax": 92.94,  "inc_tax": 101.30}
    }
}

# ==================== 【2. 纯气囊固化单价 (元/处)】 ====================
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

def calculate_airbag_amounts(wb, sheet_name):
    """
    从指定的工作表中读取气囊封堵数据，累计数量和金额。
    """
    if sheet_name not in wb.sheetnames:
        return None

    sheet = wb[sheet_name]
    header = [cell.value for cell in sheet[1]]
    
    col_indices = {}
    for col_name in AIRBAG_PRICE_CONFIG.keys():
        if col_name in header:
            col_indices[col_name] = header.index(col_name) + 1
            
    if not col_indices:
        return None

    total_ex_tax = 0.0
    total_inc_tax = 0.0
    detail_counts = {k: 0.0 for k in AIRBAG_PRICE_CONFIG.keys()}

    for row in range(2, sheet.max_row + 1):
        row_has_data = False
        for col_idx in col_indices.values():
            val = sheet.cell(row=row, column=col_idx).value
            if val is not None:
                row_has_data = True
                break
        if not row_has_data:
            continue
            
        for col_name, col_idx in col_indices.items():
            val = sheet.cell(row=row, column=col_idx).value
            if val is not None:
                try:
                    qty = float(val)
                    if qty > 0:
                        detail_counts[col_name] += qty
                        total_ex_tax += qty * AIRBAG_PRICE_CONFIG[col_name]["ex_tax"]
                        total_inc_tax += qty * AIRBAG_PRICE_CONFIG[col_name]["inc_tax"]
                except ValueError:
                    pass

    return {
        "detail_counts": detail_counts,
        "total_ex_tax": round_two_decimals(total_ex_tax),
        "total_inc_tax": round_two_decimals(total_inc_tax)
    }

def process_excel(file_path):
    if not os.path.exists(file_path):
        print(f"❌ 未找到文件: {file_path}，请检查路径！")
        return

    wb = load_workbook(file_path, keep_vba=True)
    target_sheets = ["市政道路", "小区地块"]
    
    print("=" * 80)
    print(f"📅 正在运行清淤费用与纯气囊封堵费用综合统计程序【按管长结算版】...")
    print("=" * 80)

    silt_summary = {}

    for sheet_name in target_sheets:
        if sheet_name not in wb.sheetnames:
            continue
            
        sheet = wb[sheet_name]
        print(f"\n🔄 正在处理工作表: [{sheet_name}] (清淤计算并写入)")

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

        updated_rows = 0
        error_rows = 0
        
        sheet_silt_ex_tax = 0.0
        sheet_silt_inc_tax = 0.0
        sheet_silt_volume = 0.0

        for row in range(2, sheet.max_row + 1):
            v_start = sheet.cell(row=row, column=col_indices["起始井管段编号"]).value
            v_end = sheet.cell(row=row, column=col_indices["终止井管段编号"]).value
            v_dia = sheet.cell(row=row, column=col_indices["管径(mm)"]).value
            v_h1 = sheet.cell(row=row, column=col_indices["起始井管段淤泥高度（cm）"]).value
            v_h2 = sheet.cell(row=row, column=col_indices["终止井管段淤泥高度(cm)"]).value
            v_len = sheet.cell(row=row, column=col_indices["管长(m)"]).value

            if v_start is None and v_end is None and v_dia is None and v_h1 is None and v_h2 is None and v_len is None:
                continue

            try:
                if v_dia is None or v_h1 is None or v_h2 is None or v_len is None:
                    print(f"   ⚠️ [数据缺失] 第 {row} 行: 管径={v_dia}, 起始高={v_h1}, 终止高={v_h2}, 管长={v_len}")
                    error_rows += 1
                    continue

                h1_m = float(v_h1) / 100.0
                h2_m = float(v_h2) / 100.0
                L_m = float(v_len)
                
                if L_m <= 0:
                    print(f"   ⚠️ [管长异常] 第 {row} 行: 管长为 {L_m} (必须大于0)")
                    error_rows += 1
                    continue

                # 使用起始和终止淤泥高度的平均值
                h_m = (h1_m + h2_m) / 2.0
                
                dia_str = str(v_dia).strip()
                eval_diameter = 0.0

                if '*' in dia_str or 'x' in dia_str.lower() or '×' in dia_str:
                    dims = [float(d) for d in re.findall(r'\d+\.?\d*', dia_str)]
                    if len(dims) < 2:
                        print(f"   ⚠️ [解析失败] 第 {row} 行: 矩形管径 '{dia_str}' 格式错误")
                        error_rows += 1
                        continue
                    B_m = dims[0] / 1000.0  
                    H_m = dims[1] / 1000.0  
                    eval_diameter = sum(dims[:2]) / 2.0  
                    h_m = min(h_m, H_m)
                    
                    # 修正充满度计算：淤泥平均高度 / 管道高度
                    raw_fullness = (h_m / H_m) * 100
                    raw_volume = B_m * h_m * L_m
                else:
                    dims = [float(d) for d in re.findall(r'\d+\.?\d*', dia_str)]
                    if len(dims) < 1:
                        print(f"   ⚠️ [解析失败] 第 {row} 行: 圆形管径 '{dia_str}' 格式错误")
                        error_rows += 1
                        continue
                    D_m = dims[0] / 1000.0
                    R_m = D_m / 2.0
                    eval_diameter = dims[0]
                    h_m = min(h_m, D_m)
                    A_silt = get_circle_segment_area(h_m, R_m)
                    
                    # 修正充满度计算：淤泥平均高度 / 管道直径
                    raw_fullness = (h_m / D_m) * 100
                    raw_volume = A_silt * L_m

                final_fullness = round_three_decimals(raw_fullness)
                final_volume = round_three_decimals(raw_volume)

                if final_fullness < (20.0 - 1e-9):
                    range_label = "1/5以内"
                elif final_fullness <= (60.0 + 1e-9):
                    range_label = "3/5以内"
                else:
                    range_label = "3/5以外"

                price_ex_tax, price_inc_tax = get_price(eval_diameter, final_fullness)
                
                if price_ex_tax == 0.0 and price_inc_tax == 0.0:
                    print(f"   ⚠️ [未匹配单价] 第 {row} 行: 管径 {eval_diameter}mm, 充满度 {final_fullness}% 超出预设价格区间")
                    error_rows += 1
                    continue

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

                updated_rows += 1
            except Exception as e:
                print(f"   💥 [未知崩溃] 第 {row} 行系统异常: {str(e)}")
                error_rows += 1
                continue

        print(f"   📊 [{sheet_name}] 处理结果: 成功写入 {updated_rows} 行 | 异常跳过 {error_rows} 行")
        silt_summary[sheet_name] = {
            "volume": round_three_decimals(sheet_silt_volume),
            "ex_tax": round_two_decimals(sheet_silt_ex_tax),
            "inc_tax": round_two_decimals(sheet_silt_inc_tax)
        }

    # ==================== 【3. 纯气囊数据统计】 ====================
    print("\n" + "=" * 25 + " 纯气囊数据内置单价统计 (仅终端打印) " + "=" * 25)
    airbag_sheets = ["市政道路", "小区地块"]
    airbag_summary = {}
    
    for s_name in airbag_sheets:
        res = calculate_airbag_amounts(wb, s_name)
        if res:
            airbag_summary[s_name] = res
            print(f"\n📂 工作表: [{s_name}] 纯气囊封堵工程量明细：")
            for item_name, qty in res["detail_counts"].items():
                if qty > 0:
                    print(f"   🔹 {item_name}: 累计数量 = {qty} 处")
            print(f"   💰 气囊小计 -> 不含税金额: {res['total_ex_tax']} 元 | 9%含税金额: {res['total_inc_tax']} 元")

    wb.save(file_path)
    
    # ==================== 【4. 最终终端核算大总表】 ====================
    print("\n" + "=" * 30 + " 📊 最终核算金额总报表 (清淤 + 纯气囊) " + "=" * 30)
    total_all_ex = 0.0
    total_all_inc = 0.0
    
    print("\n【一、管道清淤项目金额摘要（按管长结算）】")
    for s_name, data in silt_summary.items():
        print(f" 🟩 [{s_name}] -> 总清淤体积: {data['volume']} m³ | 不含税总价: {data['ex_tax']} 元 | 9%含税总价: {data['inc_tax']} 元")
        total_all_ex += data['ex_tax']
        total_all_inc += data['inc_tax']
        
    print("\n【二、纯气囊封堵项目摘要】")
    for s_name, data in airbag_summary.items():
        print(f" 🟦 [{s_name}] -> 不含税总价: {data['total_ex_tax']} 元 | 9%含税总价: {data['total_inc_tax']} 元")
        total_all_ex += data['total_ex_tax']
        total_all_inc += data['total_inc_tax']
        
    print("-" * 80)
    print(f" 🚀【全案合计核算结算总金额】")
    print(f" 🔹 总计结算金额（不含税）: {round_two_decimals(total_all_ex)} 元")
    print(f" 🔹 总计结算金额（含 9% 增值税）: {round_two_decimals(total_all_inc)} 元")
    print("=" * 80)
    print("✨ 数据已全部按照【管长 × 米单价】修正并写回，异常行提示如上所示！")

if __name__ == "__main__":
    TARGET_FILE = r"E:\鄂州项目\测试鄂州清淤检测淤泥量单总计及信息9.13.xlsx"
    process_excel(TARGET_FILE)