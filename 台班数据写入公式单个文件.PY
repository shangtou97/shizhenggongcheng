import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import numbers, Alignment, Border, Side

def add_time_columns_formula(file_path):
    """为已生成的文件添加M、N、O、P列数据（单个文件版本）"""
    wb = openpyxl.load_workbook(file_path)
    
    # 定义边框样式
    thin_border = Border(left=Side(style='thin'), 
                         right=Side(style='thin'), 
                         top=Side(style='thin'), 
                         bottom=Side(style='thin'))
    
    # 定义居中对齐样式
    center_alignment = Alignment(horizontal='center', vertical='center')
    
    for ws in wb.worksheets:
        print(f"处理工作表: {ws.title}")
        
        # 设置列宽
        ws.column_dimensions['M'].width = 11  # 开始时间
        ws.column_dimensions['N'].width = 11  # 结束时间
        ws.column_dimensions['O'].width = 11  # 施工时长
        ws.column_dimensions['P'].width = 42  # 换算时间公式
        
        row = 7
        valid_rows = []
        
        # 添加表头
        print("  添加表头...")
        headers = ["开始时间", "结束时间", "施工时长", "公式【整数时间+（分钟时间÷60）】=换算时间"]
        for col_idx, header in enumerate(headers, 13):  # 从M列开始
            cell = ws.cell(row=6, column=col_idx, value=header)
            cell.alignment = center_alignment
            cell.border = thin_border
        
        # 遍历有效数据行（A 列为数字、B 列非空）
        print("  查找有效数据行...")
        while True:
            a_val = ws[f"A{row}"].value
            b_val = ws[f"B{row}"].value
            if a_val is None or not str(a_val).strip().isdigit() or b_val is None or str(b_val).strip() == "":
                break
            valid_rows.append(row)
            row += 1

        if not valid_rows:
            print(f"  ⚠️ 工作表 {ws.title} 没有找到有效数据行")
            continue

        print(f"  找到 {len(valid_rows)} 行有效数据")
        
        # 为每行数据写入M、N、O、P列数据
        print("  填充数据行...")
        processed_count = 0
        for r in valid_rows:
            # 获取I列的时间数据（格式：07时50分至17时56分）
            time_str = ws[f"I{r}"].value
            if time_str and "至" in time_str:
                try:
                    # 解析时间字符串
                    start_end_str = time_str.split("至")
                    start_time_str = start_end_str[0]  # 07时50分
                    end_time_str = start_end_str[1]    # 17时56分
                    
                    # 解析开始时间
                    start_hour, start_minute = start_time_str.split("时")
                    start_minute = start_minute.replace("分", "").strip()
                    
                    # 解析结束时间
                    end_hour, end_minute = end_time_str.split("时")
                    end_minute = end_minute.replace("分", "").strip()
                    
                    # 写入M列：开始时间（Excel格式）
                    cell_m = ws.cell(row=r, column=13, value=f"{start_hour}:{start_minute}:00")
                    cell_m.alignment = center_alignment
                    cell_m.border = thin_border
                    
                    # 写入N列：结束时间（Excel格式）
                    cell_n = ws.cell(row=r, column=14, value=f"{end_hour}:{end_minute}:00")
                    cell_n.alignment = center_alignment
                    cell_n.border = thin_border
                    
                    # 写入O列：工时计算公式，并设置时间格式
                    cell_o = ws.cell(row=r, column=15, value=f"=N{r}-M{r}")
                    cell_o.number_format = '[h]:mm'
                    cell_o.alignment = center_alignment
                    cell_o.border = thin_border
                    
                    # 获取L列的工时数据用于P列
                    duration_str = ws[f"L{r}"].value
                    if duration_str and "时" in duration_str and "分" in duration_str:
                        h_part, m_part = duration_str.split("时")
                        m_part = m_part.replace("分", "").strip()
                        hours = int(h_part)
                        minutes = int(m_part)
                        # 写入P列：换算时间公式
                        cell_p = ws.cell(row=r, column=16, value=f"={hours}+({minutes}/60)")
                        cell_p.alignment = center_alignment
                        cell_p.border = thin_border
                    
                    processed_count += 1
                    
                except (ValueError, IndexError) as e:
                    print(f"  警告：第{r}行时间数据格式异常: {time_str}, 错误: {e}")
                    continue
        
        print(f"  已处理 {processed_count} 行数据")

        # 为总计行写入O列和P列公式
        if valid_rows:
            total_row = valid_rows[-1] + 1
            print(f"  添加总计行公式（第{total_row}行）...")
            
            # O列总计公式
            start_row = valid_rows[0]
            end_row = valid_rows[-1]
            cell_o_total = ws.cell(row=total_row, column=15, value=f"=SUM(O{start_row}:O{end_row})")
            cell_o_total.number_format = '[h]:mm'
            cell_o_total.alignment = center_alignment
            cell_o_total.border = thin_border
            
            # P列总计公式
            total_duration_str = ws[f"L{total_row}"].value
            if total_duration_str and "时" in total_duration_str and "分" in total_duration_str:
                try:
                    h_part, m_part = total_duration_str.split("时")
                    m_part = m_part.replace("分", "").strip()
                    total_hours = int(h_part)
                    total_minutes = int(m_part)
                    cell_p_total = ws.cell(row=total_row, column=16, value=f"={total_hours}+({total_minutes}/60)")
                    cell_p_total.alignment = center_alignment
                    cell_p_total.border = thin_border
                except (ValueError, IndexError):
                    print(f"  警告：总计行工时数据格式异常: {total_duration_str}")
            
            # 在P列总计行的下一个单元格写入备注
            remark_row = total_row + 1
            # 找到公式行的位置
            formula_row_found = False
            for r in range(remark_row, remark_row + 10):
                formula_cell = ws.cell(row=r, column=7).value
                if formula_cell and "/8*" in str(formula_cell):
                    # 在公式行写入备注
                    cell_remark = ws.cell(row=r+1, column=16, value="备注：金额计算均使用小数点后两位进行计算")
                    cell_remark.alignment = center_alignment
                    formula_row_found = True
                    break
            
            if not formula_row_found:
                # 如果没有找到公式行，在总计行后两行写入备注
                cell_remark = ws.cell(row=total_row+2, column=16, value="备注：金额计算均使用小数点后两位进行计算")
                cell_remark.alignment = center_alignment
            
            print(f"  ✅ 工作表 {ws.title} 处理完成")

    # 保存文件
    wb.save(file_path)
    print(f"\n✅ M、N、O、P列数据已添加到文件：{file_path}")

# === 使用示例 ===
if __name__ == "__main__":
    # 请修改为您的实际文件路径
    single_file = r"E:\台班修改\2025年3月4月\机械台班确认单小区疏通车- 2025.3月.xlsx"
    
    print("=" * 50)
    print("开始添加M、N、O、P列数据")
    print("=" * 50)
    
    try:
        add_time_columns_formula(single_file)
        print("\n🎉 处理完成！")
    except FileNotFoundError:
        print(f"❌ 找不到文件：{single_file}")
        print("请检查文件路径是否正确！")
    except Exception as e:
        print(f"❌ 处理过程中出现错误：{str(e)}")