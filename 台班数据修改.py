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
    diff = end - start
    hours, remainder = divmod(diff.total_seconds(), 3600)
    minutes = remainder // 60
    return f"{int(hours)}时{int(minutes)}分", int(hours), int(minutes)

def truncate_decimal(value, decimals=2):
    """截断小数到指定位数，不进行四舍五入"""
    factor = 10 ** decimals
    return int(value * factor) / factor

def process_file_a(file_a_path):
    """处理文件 A，生成随机时间、每行工时、总工时，并写入 405 公式"""
    wb = load_workbook(file_a_path)
    summary_data = []

    for ws in wb.worksheets:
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
            continue

        total_hours = 0
        total_minutes = 0

        for r in valid_rows:
            start_time = random_time(datetime.strptime("07:30", "%H:%M"), datetime.strptime("08:30", "%H:%M"))
            end_time = random_time(datetime.strptime("17:00", "%H:%M"), datetime.strptime("18:15", "%H:%M"))

            time_str = f"{format_time(start_time)}至{format_time(end_time)}"
            ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=11)
            ws.cell(row=r, column=9).value = time_str

            duration_str, h, m = format_duration(start_time, end_time)
            ws[f"L{r}"] = duration_str
            total_hours += h
            total_minutes += m

        total_hours += total_minutes // 60
        remaining_minutes = total_minutes % 60
        total_hours_decimal = total_hours + remaining_minutes / 60
        total_hours_decimal_truncated = truncate_decimal(total_hours_decimal, 2)

        total_row = valid_rows[-1] + 1
        ws[f"L{total_row}"] = f"{total_hours}时{remaining_minutes:02d}分"

        formula_row = total_row + 1
        ws.merge_cells(start_row=formula_row, start_column=7, end_row=formula_row, end_column=12)
        pay_405 = truncate_decimal(total_hours_decimal_truncated / 8 * 405, 2)
        ws.cell(row=formula_row, column=7).value = f"{total_hours_decimal_truncated:.2f}/8*405={pay_405:.2f}元"

        # ★ 原 558 → 已统一改为 1800
        pay_1800 = truncate_decimal(total_hours_decimal_truncated / 8 * 1800, 2)
        summary_data.append((ws.title, total_hours_decimal_truncated, pay_405, pay_1800))

    wb.save(file_a_path)
    print(f"✅ 文件 A 处理完成并保存：{file_a_path}")
    return summary_data

def update_file_b_exact_times(file_a_path, file_b_path):
    """将文件 A 的每行时间和工时完全复制到文件 B，并写入 1800 公式"""
    wb_a = load_workbook(file_a_path)
    wb_b = load_workbook(file_b_path)

    for ws_a, ws_b in zip(wb_a.worksheets, wb_b.worksheets):
        row = 7
        valid_rows = []

        while True:
            a_val = ws_a[f"A{row}"].value
            b_val = ws_a[f"B{row}"].value
            if a_val is None or not str(a_val).strip().isdigit() or b_val is None or str(b_val).strip() == "":
                break
            valid_rows.append(row)
            row += 1

        if not valid_rows:
            continue

        for r in valid_rows:
            ws_b.cell(row=r, column=9).value = ws_a[f"I{r}"].value
            ws_b.merge_cells(start_row=r, start_column=9, end_row=r, end_column=11)

        for r in valid_rows:
            ws_b[f"L{r}"].value = ws_a[f"L{r}"].value

        total_row = valid_rows[-1] + 1
        ws_b[f"L{total_row}"].value = ws_a[f"L{total_row}"].value

        formula_row = total_row + 1
        ws_b.merge_cells(start_row=formula_row, start_column=7, end_row=formula_row, end_column=12)
        total_hours_str = ws_b[f"L{total_row}"].value
        h_part, m_part = total_hours_str.split("时")
        m_part = m_part.replace("分", "")
        total_hours_decimal = int(h_part) + int(m_part) / 60
        total_hours_decimal_truncated = truncate_decimal(total_hours_decimal, 2)

        # ★ 原 558 → 已统一改为 1800
        pay_1800 = truncate_decimal(total_hours_decimal_truncated / 8 * 1800, 2)
        ws_b.cell(row=formula_row, column=7).value = f"{total_hours_decimal_truncated:.2f}/8*1800={pay_1800:.2f}元"

    wb_b.save(file_b_path)
    print(f"✅ 文件 B 已更新并保存（完全复制时间 + 1800公式）：{file_b_path}")

def generate_summary(summary_data, summary_path=None):
    """生成金额汇总表"""
    summary_wb = Workbook()
    summary_ws = summary_wb.active
    summary_ws.title = "金额汇总"

    summary_ws.append(["日期（Sheet名）", "总工时（小时）", "405元计算结果", "1800元计算结果"])

    for sheet_name, total_hours, pay405, pay1800 in summary_data:
        summary_ws.append([sheet_name, total_hours, pay405, pay1800])

    for col in range(1, 5):
        summary_ws.column_dimensions[get_column_letter(col)].width = 20

    if summary_path is None:
        summary_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "工资汇总.xlsx")

    summary_wb.save(summary_path)
    print(f"✅ 汇总表已生成：{summary_path}")

if __name__ == "__main__":
    file_a = r"E:\台班修改\机械台班确认单工程车-(1)(1).xlsx"
    file_b = r"E:\台班修改\机械台班确认单光固化车-(3).xlsx"
    summary_file = r"E:\台班修改\汇总统计1.xlsx"

    summary_data = process_file_a(file_a)
    update_file_b_exact_times(file_a, file_b)
    generate_summary(summary_data, summary_file)
