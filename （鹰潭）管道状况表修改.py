import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, Border, Side
import os
import traceback

def format_pipe_defects(input_file_path, output_file_path):
    """
    单个文件格式化逻辑 (保持原逻辑不变)
    """
    try:
        # 1. 加载数据并清洗列名
        df = pd.read_excel(input_file_path)
        df.columns = [str(col).strip() for col in df.columns]
        
        # 2. 缺陷列存在性防御检查
        for col in ['缺陷名称', '等级']:
            if col not in df.columns: df[col] = None
        if '位置（m）' not in df.columns: df['位置（m）'] = ""

        # 3. 基础列名自动映射
        name_map = {
            '管道编号': ['管道编号', '管段编号', '检测编号', '编号'],
            '管径（mm）': ['管径（mm）', '管径', '规格', 'DN'],
            '管段长度': ['管段长度', '管道长度(m)', '长度(m)', '长度'],
            '检测长度': ['检测长度', '检测长度（m）', '有效长度'],
            '管段材质': ['管段材质', '材质']
        }
        for target, variants in name_map.items():
            if target not in df.columns:
                for v in variants:
                    if v in df.columns:
                        df = df.rename(columns={v: target})
                        break

        # 4. 基础信息向下填充
        fill_targets = ['管道编号', '管径（mm）', '管段长度', '管段材质']
        for col in fill_targets:
            if col in df.columns:
                df[col] = df[col].ffill()

        # 5. 缺陷逻辑定义
        structural_list = ["支管暗接", "变形", "错口", "异物穿入", "腐蚀", "破裂", "起伏", "渗漏", "脱节", "接口材料脱落"]
        functional_list = ["沉积", "残墙、坝根", "浮渣", "结垢", "树根", "障碍物"]

        def process_row(row):
            name = str(row.get('缺陷名称', '')).strip()
            grade = row.get('等级', '')
            pos = str(row.get('位置（m）', '')).strip()
            
            if name in ["", "nan", "None", "/"] or pd.isna(grade):
                return "/", "/"

            pos_prefix = f"{pos}m处，" if pos and pos != "nan" else ""
            grade_label = f"{int(grade)}级" if isinstance(grade, (int, float)) else f"{grade}级"
            full_desc = f"{pos_prefix}存在{grade_label}{name}。"

            if name in functional_list:
                return "/", full_desc
            else:
                return full_desc, "/"

        # 6. 构造最终数据集
        formatted_data = []
        for _, row in df.iterrows():
            struct_val, func_val = process_row(row)
            formatted_data.append({
                '管道编号': row.get('管道编号', ''),
                '管径（mm）': row.get('管径（mm）', ''),
                '管段材质': row.get('管段材质', ''),
                '管段长度(m)': row.get('管段长度', ''),
                '检测长度(m)': row.get('检测长度', row.get('管段长度', '')),
                '结构性缺陷': struct_val,
                '功能性缺陷': func_val
            })

        result_df = pd.DataFrame(formatted_data)
        result_df.insert(0, '序号', range(1, len(result_df) + 1))

        # 7. 导出并美化
        result_df.to_excel(output_file_path, index=False)
        apply_pretty_styles(output_file_path)
        return True

    except Exception as e:
        print(f"处理文件 {os.path.basename(input_file_path)} 时出错: {e}")
        traceback.print_exc()
        return False

def apply_pretty_styles(file_path):
    """设置Excel表格外观样式"""
    wb = load_workbook(file_path)
    ws = wb.active
    widths = {'A': 8, 'B': 25, 'C': 12, 'D': 12, 'E': 12, 'F': 12, 'G': 45, 'H': 45}
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width

    thin_side = Side(style='thin')
    full_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    
    for row in ws.iter_rows():
        for cell in row:
            cell.border = full_border
            if cell.column_letter in ['G', 'H']:
                cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            if cell.row == 1:
                cell.font = Font(bold=True)
    wb.save(file_path)

def batch_process(input_folder, output_folder):
    """
    批量处理入口
    """
    # 如果输出文件夹不存在则创建
    if not os.path.exists(output_folder):
        os.makedirs(output_folder)
        print(f"创建输出目录: {output_folder}")

    # 获取所有xlsx文件
    files = [f for f in os.listdir(input_folder) if f.endswith('.xlsx') and not f.startswith('~$')]
    
    if not files:
        print("未在输入目录找到 Excel 文件。")
        return

    print(f"找到 {len(files)} 个文件，准备开始处理...")
    
    for filename in files:
        input_path = os.path.join(input_folder, filename)
        output_path = os.path.join(output_folder, f"{os.path.splitext(filename)[0]}_格式化.xlsx")
        
        print(f"正在处理: {filename}...", end=" ", flush=True)
        success = format_pipe_defects(input_path, output_path)
        if success:
            print("【成功】")
        else:
            print("【失败】")

# ================= 配置区域 =================
if __name__ == "__main__":
    # 在这里设置你的输入和输出文件夹路径
    input_dir = r"E:\鹰潭报告\管段表统计管材管径米数市政"
    output_dir = r"E:\鹰潭报告\管段表统计管材管径米数市政\修改后"

    batch_process(input_dir, output_dir)
    print("\n所有任务执行完毕！")