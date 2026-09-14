import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl import load_workbook
from datetime import datetime
import re

def parse_time_string(time_str):
    """解析时间字符串，如 '08时15分至17时45分'"""
    try:
        match = re.match(r'(\d{2})时(\d{2})分至(\d{2})时(\d{2})分', time_str)
        if match:
            start_hour, start_minute, end_hour, end_minute = map(int, match.groups())
            start_time = datetime(2024, 1, 1, start_hour, start_minute)
            end_time = datetime(2024, 1, 1, end_hour, end_minute)
            return start_time, end_time
        return None, None
    except:
        return None, None

def parse_duration_string(duration_str):
    """解析工时字符串，如 '9时30分'"""
    try:
        match = re.match(r'(\d+)时(\d+)分', duration_str)
        if match:
            hours, minutes = map(int, match.groups())
            return hours, minutes
        return 0, 0
    except:
        return 0, 0

def truncate_decimal(value, decimals=2):
    """截断小数到指定位数，不进行四舍五入"""
    factor = 10 ** decimals
    return int(value * factor) / factor

def calculate_duration_from_times(start_time, end_time):
    """根据时间计算工时显示字符串和小时数"""
    if start_time and end_time:
        diff = end_time - start_time
        total_seconds = diff.total_seconds()
        hours = int(total_seconds // 3600)
        minutes = int((total_seconds % 3600) // 60)
        return f"{hours}时{minutes}分", hours, minutes
    return "0时0分", 0, 0

def check_sheet_calculations(ws, sheet_name, pay_rate=405):
    """检查单个工作表的计算错误（严格模式）"""
    errors = []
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
        return errors, 0

    total_calculated_hours = 0
    total_calculated_minutes = 0

    for r in valid_rows:
        time_cell = ws.cell(row=r, column=9)
        if not time_cell.value:
            errors.append(f"Sheet '{sheet_name}' 第 {r} 行: 时间单元格为空")
            continue

        start_time, end_time = parse_time_string(time_cell.value)
        if not start_time or not end_time:
            errors.append(f"Sheet '{sheet_name}' 第 {r} 行: 时间格式错误 '{time_cell.value}'")
            continue

        expected_duration_str, expected_hours, expected_minutes = calculate_duration_from_times(start_time, end_time)
        duration_cell = ws[f"L{r}"]

        if duration_cell.value != expected_duration_str:
            errors.append(
                f"Sheet '{sheet_name}' 第 {r} 行: 工时显示错误 "
                f"- 预期: '{expected_duration_str}', 实际: '{duration_cell.value}'"
            )

        total_calculated_hours += expected_hours
        total_calculated_minutes += expected_minutes

    total_row = valid_rows[-1] + 1
    total_hours_final = total_calculated_hours + total_calculated_minutes // 60
    total_minutes_final = total_calculated_minutes % 60
    total_hours_decimal = total_hours_final + total_minutes_final / 60
    total_hours_truncated = truncate_decimal(total_hours_decimal, 2)

    formula_row = total_row + 1
    formula_text = ws.cell(row=formula_row, column=7).value

    expected_pay = truncate_decimal(total_hours_truncated / 8 * pay_rate, 2)
    expected_formula = f"{total_hours_truncated:.2f}/8*{pay_rate}={expected_pay:.2f}元"

    if formula_text != expected_formula:
        errors.append(
            f"Sheet '{sheet_name}' 工资公式错误 "
            f"- 预期: '{expected_formula}', 实际: '{formula_text}'"
        )

    return errors, total_hours_truncated

def check_file_calculations(file_path, pay_rate, file_name):
    print(f"\n🔍 开始严格检查 {file_name}")
    wb = load_workbook(file_path)
    all_errors = {}
    totals = {}

    for ws in wb.worksheets:
        errors, total_hours = check_sheet_calculations(ws, ws.title, pay_rate)
        totals[ws.title] = total_hours
        if errors:
            all_errors[ws.title] = errors

    return all_errors, totals

def compare_files_total_hours(a_totals, b_totals):
    errors = []
    for sheet in a_totals:
        if sheet in b_totals and a_totals[sheet] != b_totals[sheet]:
            errors.append(
                f"Sheet '{sheet}': A({a_totals[sheet]:.2f}) ≠ B({b_totals[sheet]:.2f})"
            )
    return errors

def check_summary_file(summary_path, file_a_totals, file_b_totals):
    print("\n🔍 开始严格检查汇总文件")
    wb = load_workbook(summary_path)
    ws = wb.active
    errors = []

    expected_headers = ["日期（Sheet名）", "总工时（小时）", "405元计算结果", "990元计算结果"]
    if [c.value for c in ws[1]] != expected_headers:
        errors.append("汇总表表头错误")

    for row in range(2, ws.max_row + 1):
        sheet = ws[f"A{row}"].value
        hours = ws[f"B{row}"].value
        pay_405 = ws[f"C{row}"].value
        pay_990 = ws[f"D{row}"].value

        if sheet and hours is not None:
            if pay_405 != truncate_decimal(hours / 8 * 405, 2):
                errors.append(f"{sheet}: 405金额错误")
            if pay_990 != truncate_decimal(hours / 8 * 990, 2):
                errors.append(f"{sheet}: 990金额错误")
            if hours != file_a_totals.get(sheet) or hours != file_b_totals.get(sheet):
                errors.append(f"{sheet}: 汇总工时与AB不一致")

    return errors

def comprehensive_strict_check(file_a_path, file_b_path, summary_path):
    print("=" * 60)
    print("开始全面严格检查（405 / 990）")
    print("=" * 60)

    errors_a, totals_a = check_file_calculations(file_a_path, 405, "文件A")
    errors_b, totals_b = check_file_calculations(file_b_path, 990, "文件B")

    compare_errors = compare_files_total_hours(totals_a, totals_b)
    summary_errors = check_summary_file(summary_path, totals_a, totals_b)

    total_errors = (
        sum(len(v) for v in errors_a.values()) +
        sum(len(v) for v in errors_b.values()) +
        len(compare_errors) +
        len(summary_errors)
    )

    print("\n检查完成")
    print(f"总错误数: {total_errors}")

    if total_errors == 0:
        print("🎉 所有计算完全正确")
    else:
        print("❌ 发现计算错误")

if __name__ == "__main__":
    file_a = r"E:\台班修改\2025.7月\机械台班确认单小区工程车- 2025. 7月.xlsx"
    file_b = r"E:\台班修改\2025.7月\机械台班确认单小区疏通车- 2025. 7月.xlsx"
    summary_file = r"E:\台班修改\2025.7月\2025.7月汇总.xlsx"

    comprehensive_strict_check(file_a, file_b, summary_file)
