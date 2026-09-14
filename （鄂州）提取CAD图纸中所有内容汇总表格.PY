# -*- coding: utf-8 -*-
"""
独立汇总代码：
读取文件夹下所有 "*_修复数据统计.xlsx" 文件，汇总成一份总表。
Sheet1 汇总明细、Sheet2 汇总统计（含各文件出现次数列）、Sheet3 汇总分类明细、Sheet4 各文件修复统计。
"""
import os
import re
from collections import defaultdict
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# === 设置路径 ===
input_folder = r"E:\鄂州项目\管点缺陷"
output_folder = r"E:\鄂州项目\管点缺陷"
output_path = os.path.join(output_folder, "总汇总_修复数据统计.xlsx")

os.makedirs(output_folder, exist_ok=True)


def 规范化单位(单位):
    if not 单位:
        return ""
    单位 = str(单位).strip()
    单位映射 = {
        'm3': 'm³', 'M3': 'm³', '立方米': 'm³',
        'm2': 'm²', 'M2': 'm²', '平方米': 'm²',
        'm': 'm', 'M': 'm', '米': 'm',
    }
    return 单位映射.get(单位, 单位)


def 从文件读取修复明细(file_path):
    """
    从单个修复统计 Excel 的 "修复数据明细" sheet 读取数据。
    返回：list of dict，每项包含 文件名、图层、修复详情、管径、埋深、X坐标、Y坐标、句柄、原始文本
    """
    结果 = []
    文件名 = os.path.basename(file_path)
    # 去掉后缀作为纯文件名标识
    纯文件名 = os.path.splitext(文件名)[0]
    # 去掉 "_修复数据统计" 后缀
    纯文件名 = re.sub(r'_修复数据统计$', '', 纯文件名)

    try:
        wb = load_workbook(file_path, data_only=True, read_only=True)
    except Exception as e:
        print(f"❌ 读取失败 {file_path}: {e}")
        return 结果

    # 优先找 "修复数据明细" sheet
    target_sheet = None
    for name in wb.sheetnames:
        if "修复数据明细" in name or "明细" in name:
            target_sheet = name
            break
    if not target_sheet:
        target_sheet = wb.sheetnames[0]

    ws = wb[target_sheet]

    # 读表头
    headers = []
    for row in ws.iter_rows(min_row=1, max_row=1, values_only=True):
        headers = [str(h).strip() if h is not None else "" for h in row]
        break

    # 构建列索引
    def 找列(关键字列表):
        for i, h in enumerate(headers):
            for kw in 关键字列表:
                if kw in h:
                    return i
        return None

    列_图层 = 找列(["图层"])
    列_修复详情 = 找列(["修复详情", "修复"])
    列_管径 = 找列(["管径", "DN"])
    列_埋深 = 找列(["埋深"])
    列_X = 找列(["X坐标", "X"])
    列_Y = 找列(["Y坐标", "Y"])
    列_句柄 = 找列(["句柄"])
    列_原始 = 找列(["原始文本", "原文"])

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row is None or all(v is None or str(v).strip() == "" for v in row):
            continue

        def 取值(idx):
            if idx is None or idx >= len(row):
                return ""
            v = row[idx]
            if v is None:
                return ""
            return str(v).strip()

        修复详情文本 = 取值(列_修复详情)
        if not 修复详情文本:
            continue

        结果.append({
            "文件名": 纯文件名,
            "图层": 取值(列_图层),
            "修复详情": 修复详情文本,
            "管径": 取值(列_管径),
            "埋深": 取值(列_埋深),
            "X坐标": 取值(列_X),
            "Y坐标": 取值(列_Y),
            "句柄": 取值(列_句柄),
            "原始文本": 取值(列_原始),
        })

    wb.close()
    return 结果


def 拆分修复详情(修复详情文本):
    """
    将 "局部树脂固化修复:2处; 开挖换管:5m" 拆为 [(修复类型, 数量字符串), ...]
    """
    结果 = []
    if not 修复详情文本:
        return 结果
    # 按 ; 分割（可能中文分号或英文分号）
    parts = re.split(r'[;；]', 修复详情文本)
    for p in parts:
        p = p.strip()
        if not p:
            continue
        # 每项格式 "修复类型:数量" 或 "修复类型：数量"
        m = re.match(r'(.+?)\s*[:：]\s*(.*)$', p)
        if m:
            修复类型 = m.group(1).strip()
            数量字符串 = m.group(2).strip()
        else:
            修复类型 = p
            数量字符串 = ""
        if 修复类型:
            结果.append((修复类型, 数量字符串))
    return 结果


def 解析数量(数量字符串):
    """从数量字符串中提取数值和单位"""
    数值 = 0.0
    单位 = ""
    if not 数量字符串:
        return 数值, 单位
    m = re.search(r'(\d+\.?\d*)', 数量字符串)
    if m:
        数值 = float(m.group(1))
    m2 = re.search(r'(m³|m3|立方米|m²|m2|平方米|米|m\b|个|处|根|节|座|套|片|块|组)', 数量字符串, re.IGNORECASE)
    if m2:
        单位 = 规范化单位(m2.group(1))
    return 数值, 单位


def 保存汇总Excel(全局数据, 所有修复项, 输出路径):
    if not 全局数据:
        print("⚠️ 没有汇总数据")
        return

    # ========== 收集所有文件名（按字母排序） ==========
    所有文件名 = sorted(set(item["文件名"] for item in 全局数据))

    # ========== Sheet2 数据准备：按 (修复类型, 管径) 分组 ==========
    分组统计 = defaultdict(lambda: {
        "数量": 0.0,
        "单位": "",
        "次数": 0,
        "各文件次数": defaultdict(int),
        "明细": []
    })

    for item in 所有修复项:
        管径 = item["管径"]
        文件名 = item["文件名"]
        for 修复类型, 数量字符串 in item["修复详情列表"]:
            数值, 单位 = 解析数量(数量字符串)
            key = (修复类型, 管径)
            分组统计[key]["数量"] += 数值
            if not 分组统计[key]["单位"] and 单位:
                分组统计[key]["单位"] = 单位
            分组统计[key]["次数"] += 1
            分组统计[key]["各文件次数"][文件名] += 1
            分组统计[key]["明细"].append({
                "数量字符串": 数量字符串,
                "文件名": 文件名,
                "埋深": item.get("埋深", ""),
            })

    # ========== 文件分组统计（Sheet4 用） ==========
    文件分组统计 = defaultdict(lambda: defaultdict(lambda: {
        "总数量": 0.0, "单位": "", "次数": 0
    }))
    for item in 所有修复项:
        文件名 = item["文件名"]
        管径 = item["管径"]
        for 修复类型, 数量字符串 in item["修复详情列表"]:
            数值, 单位 = 解析数量(数量字符串)
            key = (修复类型, 管径)
            文件分组统计[文件名][key]["总数量"] += 数值
            文件分组统计[文件名][key]["次数"] += 1
            if not 文件分组统计[文件名][key]["单位"] and 单位:
                文件分组统计[文件名][key]["单位"] = 单位

    # ========== 样式 ==========
    wb = Workbook()
    标题字体 = Font(bold=True, size=11, color="FFFFFF")
    标题填充 = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    边框 = Border(left=Side(style='thin'), right=Side(style='thin'),
                  top=Side(style='thin'), bottom=Side(style='thin'))

    def 写表头(ws, headers):
        ws.append(headers)
        for col in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col)
            cell.font = 标题字体
            cell.fill = 标题填充
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = 边框

    def 设置宽度(ws, widths):
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

    # ========== Sheet1: 汇总明细 ==========
    ws1 = wb.active
    ws1.title = "汇总明细"
    headers1 = ["序号", "文件名", "图层", "修复详情", "管径", "埋深", "X坐标", "Y坐标", "句柄", "原始文本"]
    写表头(ws1, headers1)

    for idx, entry in enumerate(全局数据, 1):
        # 直接使用原始修复详情字符串
        修复详情文本 = entry.get("修复详情", "")
        ws1.append([
            idx,
            entry.get("文件名", ""),
            entry.get("图层", ""),
            修复详情文本,
            entry.get("管径", ""),
            entry.get("埋深", ""),
            entry.get("X坐标", ""),
            entry.get("Y坐标", ""),
            entry.get("句柄", ""),
            entry.get("原始文本", ""),
        ])

    设置宽度(ws1, [6, 20, 15, 35, 12, 15, 14, 14, 14, 50])
    for row in range(2, len(全局数据) + 2):
        for col in range(1, len(headers1) + 1):
            cell = ws1.cell(row=row, column=col)
            cell.border = 边框
            cell.alignment = Alignment(wrap_text=True, vertical='top')

    # ========== Sheet2: 汇总统计（新增各文件出现次数列） ==========
    ws2 = wb.create_sheet("汇总统计")
    headers2 = ["修复类型", "管径", "总数量", "单位", "出现次数"] + [f"{name}" for name in 所有文件名]
    写表头(ws2, headers2)

    sorted_keys = sorted(分组统计.keys(), key=lambda k: 分组统计[k]["数量"], reverse=True)
    for (修复类型, 管径) in sorted_keys:
        数据 = 分组统计[(修复类型, 管径)]
        row = [
            修复类型,
            管径 if 管径 else "无管径",
            数据["数量"],
            数据["单位"],
            数据["次数"],
        ]
        for name in 所有文件名:
            row.append(数据["各文件次数"].get(name, 0))
        ws2.append(row)

    widths2 = [30, 12, 15, 10, 12] + [14] * len(所有文件名)
    设置宽度(ws2, widths2)

    # ========== Sheet3: 汇总分类明细 ==========
    ws3 = wb.create_sheet("汇总分类明细")
    headers3 = ["修复类型", "管径", "数量字符串", "埋深", "文件名"]
    写表头(ws3, headers3)

    row_num = 2
    for (修复类型, 管径) in sorted_keys:
        数据 = 分组统计[(修复类型, 管径)]
        for detail in 数据["明细"]:
            ws3.cell(row=row_num, column=1, value=修复类型)
            ws3.cell(row=row_num, column=2, value=管径 if 管径 else "")
            ws3.cell(row=row_num, column=3, value=detail["数量字符串"])
            ws3.cell(row=row_num, column=4, value=detail.get("埋深", ""))
            ws3.cell(row=row_num, column=5, value=detail.get("文件名", ""))
            row_num += 1
    设置宽度(ws3, [30, 12, 20, 20, 20])

    # ========== Sheet4: 各文件修复统计 ==========
    ws4 = wb.create_sheet("各文件修复统计")
    headers4 = ["文件名", "修复类型", "管径", "总数量", "单位", "出现次数"]
    写表头(ws4, headers4)

    current_row = 2
    for idx, 文件名 in enumerate(所有文件名):
        if idx > 0:
            current_row += 2
        分组字典 = 文件分组统计[文件名]
        sorted_items = sorted(分组字典.items(), key=lambda x: x[1]["总数量"], reverse=True)
        for (修复类型, 管径), 数据 in sorted_items:
            ws4.cell(row=current_row, column=1, value=文件名)
            ws4.cell(row=current_row, column=2, value=修复类型)
            ws4.cell(row=current_row, column=3, value=管径 if 管径 else "无管径")
            ws4.cell(row=current_row, column=4, value=数据["总数量"])
            ws4.cell(row=current_row, column=5, value=数据["单位"])
            ws4.cell(row=current_row, column=6, value=数据["次数"])
            current_row += 1

    设置宽度(ws4, [30, 30, 12, 15, 10, 12])

    wb.save(输出路径)
    print(f"✅ 汇总Excel已保存: {输出路径}")


def 主流程():
    # 找到所有 "*_修复数据统计.xlsx" 文件（排除总汇总本身）
    文件列表 = []
    for f in os.listdir(input_folder):
        if not f.lower().endswith(".xlsx"):
            continue
        if "总汇总" in f:
            continue
        if "修复数据统计" not in f:
            continue
        文件列表.append(f)

    if not 文件列表:
        print("⚠️ 没有找到修复数据统计文件")
        return

    print(f"📁 找到 {len(文件列表)} 个修复数据统计文件")
    print("=" * 70)

    全局数据 = []
    所有修复项 = []

    for f in 文件列表:
        file_path = os.path.join(input_folder, f)
        明细 = 从文件读取修复明细(file_path)
        print(f"  ✅ {f}: 读取 {len(明细)} 条明细")
        for item in 明细:
            全局数据.append(item)
            所有修复项.append({
                "文件名": item["文件名"],
                "管径": item["管径"],
                "埋深": item["埋深"],
                "修复详情列表": 拆分修复详情(item["修复详情"]),
            })

    print("=" * 70)
    print(f"📊 总计 {len(全局数据)} 条明细，开始生成汇总...")
    保存汇总Excel(全局数据, 所有修复项, output_path)


if __name__ == "__main__":
    主流程()