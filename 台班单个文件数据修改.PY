import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl import load_workbook, Workbook
import random
from datetime import datetime, timedelta
import os

def random_time(start, end):
    """生成随机时间（精确到分钟，不包含秒）"""
    delta_minutes = int((end - start).total_seconds() // 60)
    rand_minute = random.randint(0, delta_minutes)
    return (start + timedelta(minutes=rand_minute)).replace(second=0, microsecond=0)

def format_time(dt):
    """时间格式化为 08时26分"""
    return f"{dt.hour:02d}时{dt.minute:02d}分"

def format_duration(start, end):
    """计算工时差值，返回（格式字符串, 小时数, 分钟数）"""
    # 确保秒数为0，避免浮点数计算误差
    start = start.replace(second=0, microsecond=0)
    end = end.replace(second=0, microsecond=0)
    
    diff = end - start
    total_minutes = diff.total_seconds() / 60  # 总分钟数
    hours = int(total_minutes // 60)
    minutes = int(total_minutes % 60)
    
    return f"{hours}时{minutes:02d}分", hours, minutes

def truncate_decimal(value, decimals=2):
    """截断小数到指定位数，不进行四舍五入"""
    factor = 10 ** decimals
    return int(value * factor) / factor

def generate_work_time_within_range():
    """
    生成开始时间和结束时间，确保工时在8-10小时之间
    保持原有开始时间范围（07:30-08:30）
    """
    # 保持原有的开始时间范围（只精确到分钟）
    start_time = random_time(
        datetime.strptime("07:30", "%H:%M"), 
        datetime.strptime("08:30", "%H:%M")
    )
    
    # 随机选择8-10之间的整数小时，确保只精确到分钟
    work_hours = random.randint(8, 9)  # 8或9小时
    work_minutes = work_hours * 60 + random.randint(0, 59)  # 加上0-59分钟
    
    # 确保总工时在8-10小时之间（480-600分钟）
    if work_minutes < 480:  # 如果小于8小时
        work_minutes = 480
    elif work_minutes > 600:  # 如果大于10小时
        work_minutes = 600
    
    # 计算结束时间（只精确到分钟）
    end_time = start_time + timedelta(minutes=work_minutes)
    end_time = end_time.replace(second=0, microsecond=0)
    
    return start_time, end_time

def process_single_file(file_path, pay_rate=1800):
    """
    处理单个文件，生成随机时间、每行工时、总工时，并写入 时间/8*1800 公式
    """
    wb = load_workbook(file_path)
    summary_data = []

    for ws in wb.worksheets:
        print(f"处理工作表: {ws.title}")
        
        # 从第7行开始查找有效数据行
        row = 7
        valid_rows = []

        while True:
            a_val = ws[f"A{row}"].value
            b_val = ws[f"B{row}"].value
            if a_val is None or not str(a_val).strip().isdigit() or b_val is None or str(b_val).strip() == "":
                break
            valid_rows.append(row)
            row += 1

        if not valid_rows:
            print(f"  工作表 {ws.title} 没有找到有效数据行")
            continue

        print(f"  找到 {len(valid_rows)} 行有效数据")
        
        # 初始化总工时统计（分钟数）
        total_minutes = 0
        individual_hours_list = []  # 记录每行的单独工时

        # 为每一行生成随机时间并计算工时
        for r in valid_rows:
            # 生成开始时间和结束时间（工时控制在8-10小时之间）
            start_time, end_time = generate_work_time_within_range()
            
            # 计算工时分钟数（避免浮点数误差）
            duration_minutes = int((end_time - start_time).total_seconds() / 60)
            work_hours_decimal = duration_minutes / 60.0
            individual_hours_list.append(work_hours_decimal)
            
            # 合并单元格并写入时间
            time_str = f"{format_time(start_time)}至{format_time(end_time)}"
            ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=11)
            ws.cell(row=r, column=9).value = time_str

            # 计算并写入工时
            duration_str, h, m = format_duration(start_time, end_time)
            ws[f"L{r}"] = duration_str
            
            # 累加总工时（分钟数）
            total_minutes += duration_minutes
            
            # 输出每行的工时信息
            print(f"    第{r-6}行：{format_time(start_time)} 到 {format_time(end_time)}，工时：{duration_str} ({work_hours_decimal:.2f}小时)")

        # 将总分钟数转换为小时和分钟（精确计算）
        total_hours = total_minutes // 60
        remaining_minutes = total_minutes % 60
        
        # 计算总工时（小数形式） - 使用精确的分钟转换
        total_hours_decimal = total_hours + (remaining_minutes / 60.0)
        total_hours_decimal_truncated = truncate_decimal(total_hours_decimal, 2)

        # 在最后一行后面写入总工时
        total_row = valid_rows[-1] + 1
        ws[f"L{total_row}"] = f"{total_hours}时{remaining_minutes:02d}分"
        
        # 显示工时统计信息
        if individual_hours_list:
            avg_hours = sum(individual_hours_list) / len(individual_hours_list)
            min_hours = min(individual_hours_list)
            max_hours = max(individual_hours_list)
            print(f"  总工时: {ws[f'L{total_row}'].value}")
            print(f"  平均单行工时: {avg_hours:.2f}小时")
            print(f"  最短单行工时: {min_hours:.2f}小时")
            print(f"  最长单行工时: {max_hours:.2f}小时")
            
            # 检查所有工时是否都在8-10小时范围内
            all_within_range = all(8 <= hours <= 10 for hours in individual_hours_list)
            if all_within_range:
                print(f"  ✅ 所有单行工时都在8-10小时范围内")
            else:
                out_of_range = [hours for hours in individual_hours_list if hours < 8 or hours > 10]
                print(f"  ⚠️  有{len(out_of_range)}行工时不在8-10小时范围内")

        # 在总工时下一行写入公式
        formula_row = total_row + 1
        ws.merge_cells(start_row=formula_row, start_column=7, end_row=formula_row, end_column=12)
        
        # 计算薪资（使用精确的分钟转换）
        minutes_decimal = remaining_minutes / 60.0  # 42分钟 = 0.7
        exact_total_hours = total_hours + minutes_decimal
        exact_total_hours_truncated = truncate_decimal(exact_total_hours, 2)
        
        calculated_pay = truncate_decimal(exact_total_hours_truncated / 8 * pay_rate, 2)
        
        # 写入公式文本
        formula_text = f"{exact_total_hours_truncated:.2f}/8*{pay_rate}={calculated_pay:.2f}元"
        ws.cell(row=formula_row, column=7).value = formula_text
        print(f"  计算公式: {formula_text}")
        print(f"  精确计算：{total_hours}小时 + {remaining_minutes}分钟 = {total_hours}.{int(remaining_minutes/60*100):02d}小时")

        # 添加到汇总数据
        summary_data.append((ws.title, exact_total_hours_truncated, calculated_pay))
        print(f"  {'='*40}")

    # 保存文件
    wb.save(file_path)
    print(f"\n✅ 文件处理完成并保存：{file_path}")
    return summary_data

def generate_summary(summary_data, pay_rate=1800, summary_path=None):
    """生成金额汇总表"""
    if summary_path is None:
        file_dir = os.path.dirname(os.path.abspath(__file__))
        summary_path = os.path.join(file_dir, "工资汇总.xlsx")
    
    summary_wb = Workbook()
    summary_ws = summary_wb.active
    summary_ws.title = f"{pay_rate}元汇总"
    
    headers = ["日期（Sheet名）", "总工时（小时）", f"{pay_rate}元计算结果"]
    summary_ws.append(headers)
    
    total_hours = 0
    total_pay = 0
    
    for sheet_name, hours, pay in summary_data:
        summary_ws.append([sheet_name, hours, pay])
        total_hours += hours
        total_pay += pay
    
    summary_ws.append(["总计", truncate_decimal(total_hours, 2), truncate_decimal(total_pay, 2)])
    
    column_widths = [25, 15, 20]
    for col, width in enumerate(column_widths, start=1):
        summary_ws.column_dimensions[get_column_letter(col)].width = width
    
    summary_wb.save(summary_path)
    print(f"\n✅ 汇总表已生成：{summary_path}")
    print(f"   总工时: {total_hours:.2f} 小时")
    print(f"   总金额: {total_pay:.2f} 元")
    
    return summary_path

def main():
    """主函数"""
    input_file = r"E:\台班修改\机械台班确认单小区工程车- 2025. 4月(6).xlsx"
    summary_file = r"E:\台班修改\台班汇总.xlsx"
    
    PAY_RATE = 1800
    
    print("=" * 60)
    print(f"开始处理文件: {input_file}")
    print(f"时薪标准: {PAY_RATE}元/8小时")
    print(f"单行工时范围: 8-10小时")
    print("=" * 60)
    
    try:
        summary_data = process_single_file(input_file, PAY_RATE)
        
        if summary_data:
            generate_summary(summary_data, PAY_RATE, summary_file)
            print("\n🎉 所有处理完成！")
        else:
            print("\n⚠️  没有找到有效数据进行处理")
            
    except FileNotFoundError:
        print(f"❌ 找不到文件：{input_file}")
        print("请检查文件路径是否正确！")
    except Exception as e:
        print(f"❌ 处理过程中出现错误：{str(e)}")

if __name__ == "__main__":
    main()