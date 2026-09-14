import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, Border, Side
import os
import glob

# ==========================================
# 核心处理函数
# ==========================================
def format_pipe_defects(input_file_path, output_file_path):
    """
    将管段缺陷文件格式化为标准格式
    改进点：相同管段如果存在一模一样的备注，只在第一行写入，后续行留空。
    """
    try:
        # 加载数据
        df = pd.read_excel(input_file_path)
        
        # 定义缺陷分类
        structural_defects = ["支管暗接", "变形", "错口", "异物穿入", "腐蚀", "破裂", 
                            "起伏", "渗漏", "脱节", "接口材料脱落"]
        functional_defects = ["沉积", "残墙、坝根", "浮渣", "结垢", "树根", "障碍物"]
        
        # 填充缺失的基础信息
        df['管段编号'] = df['管段编号'].ffill()
        df['管径（mm）'] = df['管径（mm）'].ffill()
        df['长度(m)'] = df['长度(m)'].ffill()
        df['缺陷名称'] = df['缺陷名称'].astype(str).str.strip()
        
        # 检查并处理备注列：如果不存在备注列，则自动创建空列以免报错
        if '备注' not in df.columns:
            df['备注'] = ""
        else:
            # 将 NaN 转换为标准空字符串，并去除首尾空格
            df['备注'] = df['备注'].fillna("").astype(str).str.strip()

        # 1. 规范化管段编号
        def normalize_pipe_id(pipe_id):
            if pd.isna(pipe_id): return pipe_id
            pid = str(pipe_id)
            symbols = ['~', '|', '/', '\\', '〜', '—', '－', '_']
            for s in symbols:
                pid = pid.replace(s, '～')
            return pid.strip()

        # 2. 格式化位置信息
        def format_position(pos):
            if pd.isna(pos) or str(pos).strip() == "": return ""
            pos_str = str(pos).strip().lower()
            if 'm' in pos_str: return pos_str # 已有单位则不处理
            try:
                return f"{float(pos_str)}m"
            except:
                return pos_str

        # 3. 生成缺陷描述文字
        def gen_description(row):
            pos = format_position(row['位置（m）'])
            name = str(row['缺陷名称'])
            grade = row['等级']
            if name in ["", "nan"] or pd.isna(grade): return ""
            
            g_str = f"{int(grade)}级" if isinstance(grade, (int, float)) else f"{grade}级"
            prefix = f"{pos}处，" if pos else ""
            return f"{prefix}存在{g_str}{name}。"

        df['管段编号'] = df['管段编号'].apply(normalize_pipe_id)
        df['描述暂存'] = df.apply(gen_description, axis=1)

        # 4. 构建结果数据集（增加备注去重逻辑）
        result_data = []
        
        # 用于追踪已经写入过备注的 (管段编号, 备注内容)
        # 结构示例：{ "管段A": {"已经写过的备注1", "已经写过的备注2"} }
        written_remarks = {}
        
        for _, row in df.iterrows():
            pipe_id = row['管段编号']
            raw_remark = row['备注']
            
            # 确定最终写入的备注内容
            final_remark = raw_remark
            if raw_remark != "":  # 只有当原始备注不为空时才需要判断去重
                if pipe_id not in written_remarks:
                    written_remarks[pipe_id] = set()
                
                if raw_remark in written_remarks[pipe_id]:
                    # 如果该管段已经写入过一模一样的备注，则当前行留空
                    final_remark = ""
                else:
                    # 如果是第一次出现，记录下来，保持原样写入
                    written_remarks[pipe_id].add(raw_remark)
            
            item = {
                '管段编号': pipe_id,
                '管径(mm)': row['管径（mm）'],
                '管段材质': '',
                '管段长度(m)': row['长度(m)'],
                '检测长度(m)': row['长度(m)'],
                '结构性缺陷': '/',
                '功能性缺陷': '/',
                '备注': final_remark  # 写入处理后的备注
            }
            
            desc = row['描述暂存']
            if desc:
                name = row['缺陷名称']
                if name in functional_defects:
                    item['功能性缺陷'] = desc
                else:
                    item['结构性缺陷'] = desc
            
            result_data.append(item)

        res_df = pd.DataFrame(result_data)
        # 重新整理序号
        res_df.insert(0, '序号', range(1, len(res_df) + 1))
        
        # 保存文件
        res_df.to_excel(output_file_path, index=False)
        
        # 5. 应用Excel样式
        apply_styles(output_file_path)
        return True

    except Exception as e:
        print(f"    [!] 内部错误: {e}")
        return False

def apply_styles(file_path):
    """应用表格样式：边框、对齐、自动换行"""
    wb = load_workbook(file_path)
    ws = wb.active
    thin = Side(style='thin')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    
    # 设置列宽（A到I列）
    widths = {'A': 8, 'B': 20, 'C': 12, 'D': 12, 'E': 12, 'F': 12, 'G': 40, 'H': 40, 'I': 20}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    for row in ws.iter_rows():
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical='center', wrap_text=True)
            if cell.row == 1:
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal='center', vertical='center')
    
    wb.save(file_path)

# ==========================================
# 批量执行引擎（执行入口与输出入口）
# ==========================================
def run_batch_process(input_path, output_path):
    # 创建输出文件夹
    if not os.path.exists(output_path):
        os.makedirs(output_path)
    
    # 查找所有xlsx文件，排除临时文件
    files = [f for f in os.listdir(input_path) if f.endswith('.xlsx') and not f.startswith('~$')]
    
    print(f"--- 任务开始：共 {len(files)} 个文件 ---")
    
    count = 0
    for filename in files:
        in_file = os.path.join(input_path, filename)
        out_file = os.path.join(output_path, f"格式化_{filename}")
        
        print(f"正在处理: {filename}...", end="")
        if format_pipe_defects(in_file, out_file):
            print(" [完成]")
            count += 1
        else:
            print(" [失败]")
            
    print(f"--- 任务结束：成功处理 {count} 个文件 ---")

# ==========================================
# 程序唯一入口
# ==========================================
if __name__ == "__main__":
    # 1. 设置执行入口（原始文件所在的文件夹）
    INPUT_DIR = r"E:\安徽项目\新建文件夹"
    
    # 2. 设置输出入口（处理后文件存放的文件夹）
    OUTPUT_DIR = r"E:\安徽项目\新建文件夹"
    
    run_batch_process(INPUT_DIR, OUTPUT_DIR)