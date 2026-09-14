import re
import openpyxl
from openpyxl.styles import Font

def is_gray_font(cell):
    """判断单元格字体是否为灰色"""
    if cell.font and cell.font.color:
        color = cell.font.color
        # 处理 RGB 颜色
        if hasattr(color, 'rgb') and color.rgb:
            rgb = str(color.rgb).upper()
            # 灰色系：808080, C0C0C0 等
            if '808080' in rgb or 'C0C0C0' in rgb:
                return True
        # 处理主题颜色（可能为灰色）
        if hasattr(color, 'theme') and color.theme is not None:
            # 主题颜色 1 通常为灰色系
            if color.theme == 1:
                return True
    return False

def update_pipe_length_strict(source_file, target_file, output_file):
    print("正在精准提取 Sheet3 数据...")
    wb_src = openpyxl.load_workbook(source_file, data_only=True)
    ws_src = wb_src['Sheet3']
    
    lookup_dict = {}
    
    # 严格匹配逻辑：
    # ^✅ 目标:   -> 必须以"✅ 目标:"开头
    # (.*?)_(.*?)  -> 捕获两个下划线分割的编号
    # \s\|\s       -> 匹配中间的 | 符号（前后带空格）
    # .*?总米数:\s -> 匹配总米数标签
    # (\d+\.?\d*)  -> 捕获数值
    pattern = re.compile(r"^✅ 目标: (.*?)-(.*?) \|.*?总米数: (\d+\.?\d*)")
    
    for row in ws_src.iter_rows(values_only=True):
        row_content = str(row[0]).strip()
        match = pattern.match(row_content)  # 使用 match 从行首开始匹配
        if match:
            node1, node2, length = match.groups()
            # 修改点：存储原始字符串，不转换为浮点数
            lookup_dict[(node1.strip(), node2.strip())] = length  # 直接存储字符串
    
    print(f"成功锁定 {len(lookup_dict)} 条有效管段记录。")
    
    print("正在更新目标文件...")
    wb = openpyxl.load_workbook(target_file)
    
    def get_clean_id(val):
        return re.sub(r'^(WS|YS)', '', str(val).strip())

    matched_count = 0  # 记录匹配成功的行数
    gray_matched_count = 0  # 记录灰色字体匹配的行数
    blue_count = 0  # 记录改为蓝色的行数

    for sheet_name in ['市政道路', '小区地块']:
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            for row_idx in range(2, ws.max_row + 1):
                start_val = ws.cell(row=row_idx, column=2).value
                end_val = ws.cell(row=row_idx, column=3).value
                
                if start_val and end_val:
                    s_clean = get_clean_id(start_val)
                    e_clean = get_clean_id(end_val)
                    
                    # 获取目标单元格
                    target_cell = ws.cell(row=row_idx, column=9)
                    
                    if (s_clean, e_clean) in lookup_dict:
                        new_value = lookup_dict[(s_clean, e_clean)]
                        target_cell.value = new_value
                        
                        # 判断是否为灰色字体
                        if is_gray_font(target_cell):
                            # 灰色字体：匹配后不修改颜色
                            gray_matched_count += 1
                        else:
                            # 非灰色字体：匹配后改为红色
                            target_cell.font = Font(color='FF0000')
                        matched_count += 1
                    else:
                        # 未匹配上的：改为蓝色
                        target_cell.font = Font(color='0000FF')
                        blue_count += 1
    
    print(f"成功匹配并写入米数的行数: {matched_count}")
    print(f"  - 其中灰色字体（保持原色）: {gray_matched_count}")
    print(f"  - 其中非灰色字体（改为红色）: {matched_count - gray_matched_count}")
    print(f"未匹配改为蓝色的行数: {blue_count}")
    wb.save(output_file)
    print(f"处理完成！文件已保存: {output_file}")

# --- 执行区 ---
if __name__ == "__main__":
    src = R"E:\鄂州项目\缺陷上传记录7.21.xlsx"
    tgt = R"E:\鄂州项目\测试鄂州清淤检测淤泥量单总计及信息9.13.xlsx"
    out = R"E:\鄂州项目\鄂州清淤检测淤泥量单总计及信息9.13_米数修正完成.xlsx"
    
    update_pipe_length_strict(src, tgt, out)