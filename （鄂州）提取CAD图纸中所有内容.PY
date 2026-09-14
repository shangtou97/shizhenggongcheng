# -*- coding: utf-8 -*-
import ezdxf
import csv
import os
import re
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from concurrent.futures import ThreadPoolExecutor, as_completed
import threading

# === 设置路径 ===
input_folder = r"E:\鄂州项目\管点缺陷"
output_folder = r"E:\鄂州项目\管点缺陷"

os.makedirs(output_folder, exist_ok=True)

# 线程锁
全局锁 = threading.Lock()
全局修复数据列表 = []


# ============ 核心解析逻辑（重写） ============

# 修复动作关键词（用于识别修复类型）
修复动作词 = (
    r'开挖|换管|障碍物|清除|紫外光|固化|短管|置换|内衬|局部|整体|'
    r'疏通|注浆|井圈|加固|拆除|新建|安装|修复|补漏|封堵|'
    r'树脂|CIPP|cipp|喷涂|防腐|内衬|翻新|整修|改造'
)

# 单位关键词
单位模式 = re.compile(
    r'(\d+\.?\d*)\s*(m³|m3|立方米|m²|m2|平方米|米|m\b|个|处|根|节|座|套|片|块|组)',
    re.IGNORECASE
)

# 管径模式
管径模式 = re.compile(r'(?:DN|dn|D|d)\s*(\d{2,4})', re.IGNORECASE)

# 埋深模式
埋深模式 = re.compile(
    r'(?:埋深|深度|深)\s*[:：]?\s*(\d+\.?\d*\s*(?:m|米)?)',
    re.IGNORECASE
)


def 规范化单位(单位):
    """统一单位写法"""
    if not 单位:
        return ""
    单位 = 单位.strip()
    单位映射 = {
        'm3': 'm³', 'M3': 'm³', '立方米': 'm³',
        'm2': 'm²', 'M2': 'm²', '平方米': 'm²',
        'm': 'm', 'M': 'm', '米': 'm',
    }
    return 单位映射.get(单位, 单位)


def 是纯管径描述(text):
    """判断文本是否只是纯管径描述（如 DN300、DN300*2 等）"""
    # 去掉管径部分后，如果没有修复动作词，则视为纯管径
    去管径 = 管径模式.sub('', text).strip()
    去管径 = re.sub(r'[\s\*×xX,，、:：]+', '', 去管径)
    if not 去管径:
        return True
    if not re.search(修复动作词, 去管径):
        return True
    return False


def 提取管径(text):
    """从文本中提取管径"""
    if not text:
        return ""
    m = 管径模式.search(text)
    if m:
        return f"DN{m.group(1)}"
    return ""


def 提取埋深(text):
    """从文本中提取埋深描述"""
    if not text:
        return ""
    m = 埋深模式.search(text)
    if m:
        return m.group(0).strip()
    # 兜底：如果整段里包含"埋深"关键词
    if '埋深' in text:
        m2 = re.search(r'埋深[^\n\r]*', text)
        if m2:
            return m2.group(0).strip()
    return ""


def 分割修复项(text):
    """
    智能分割修复项。支持：
    - 换行
    - 中文/英文逗号、分号、顿号
    - 加号、斜杠
    但避免在数字内部（如 1.5m）或单位内部分割
    """
    if not text:
        return []
    # 先把换行替换为分隔符
    text = re.sub(r'[\r\n]+', '；', text)
    # 按分隔符切分（保留 DN 前面的数字不被误切）
    parts = re.split(r'[；;、，,＋+/]', text)
    result = []
    for p in parts:
        p = p.strip()
        if p:
            result.append(p)
    return result


def 解析单条修复项(text):
    """
    从单条文本中解析出 (修复类型, 数量数值, 数量字符串, 单位)
    支持格式：
      - 局部树脂固化修复，DN300
      - 开挖换管 DN300 5m
      - DN300 局部树脂固化 2处
      - 3m 开挖换管
      - 紫外光固化 12.5m
    返回列表，可能一条文本包含多个修复类型
    """
    结果 = []

    if not text or not text.strip():
        return 结果

    text = text.strip()

    # 提取所有"数量+单位"组合
    数量匹配列表 = []
    for m in 单位模式.finditer(text):
        数量匹配列表.append({
            '数值': float(m.group(1)),
            '原字符串': m.group(0),
            '单位': 规范化单位(m.group(2)),
            'start': m.start(),
            'end': m.end()
        })

    # 提取所有管径
    管径列表 = []
    for m in 管径模式.finditer(text):
        管径列表.append({
            '文本': f"DN{m.group(1)}",
            'start': m.start(),
            'end': m.end()
        })

    # 如果完全没有数量信息，尝试从纯数字中提取
    if not 数量匹配列表:
        # 找独立数字（前后不是字母或数字，避免匹配 DN300 里的 300）
        for m in re.finditer(r'(?<![A-Za-z0-9])(\d+\.?\d*)(?![A-Za-z0-9])', text):
            数量匹配列表.append({
                '数值': float(m.group(1)),
                '原字符串': m.group(1),
                '单位': '',
                'start': m.start(),
                'end': m.end()
            })

    # 移除所有数量、管径、埋深描述后的"修复类型文本"
    修复类型文本 = text
    # 移除数量部分
    for item in 数量匹配列表:
        修复类型文本 = 修复类型文本.replace(item['原字符串'], ' ', 1)
    # 移除管径部分
    for item in 管径列表:
        修复类型文本 = 修复类型文本.replace(item['文本'], ' ', 1)
    # 移除埋深描述
    修复类型文本 = 埋深模式.sub(' ', 修复类型文本)
    # 移除多余的符号
    修复类型文本 = re.sub(r'[\s，,、；;：:（）\(\)\[\]【】]+', ' ', 修复类型文本).strip()

    # 如果修复类型文本为空，则用整段文本作为修复类型
    if not 修复类型文本:
        修复类型文本 = text

    # 如果有多个数量匹配，可能对应多个修复项
    if len(数量匹配列表) > 1 and len(数量匹配列表) == len(分割修复项(text)):
        # 尝试按分割符逐个匹配
        sub_items = 分割修复项(text)
        # 数量匹配列表里每个数量，对应一个修复类型（取最近的文本）
        for idx, 数量项 in enumerate(数量匹配列表):
            # 找到包含该数量的子项
            matched_text = None
            for sub in sub_items:
                if 数量项['原字符串'] in sub:
                    matched_text = sub
                    break
            if matched_text:
                子类型文本 = matched_text
                for q in 数量匹配列表:
                    子类型文本 = 子类型文本.replace(q['原字符串'], ' ', 1)
                for d in 管径列表:
                    子类型文本 = 子类型文本.replace(d['文本'], ' ', 1)
                子类型文本 = 埋深模式.sub(' ', 子类型文本)
                子类型文本 = re.sub(r'[\s，,、；;：:（）\(\)\[\]【】]+', ' ', 子类型文本).strip()
                if not 子类型文本:
                    子类型文本 = matched_text
                结果.append({
                    '修复类型': 子类型文本,
                    '数量数值': 数量项['数值'],
                    '数量字符串': 数量项['原字符串'],
                    '单位': 数量项['单位']
                })
        if 结果:
            return 结果

    # 默认情况：一个修复类型 + 一个总数量
    if 数量匹配列表:
        总数量字符串 = " + ".join([q['原字符串'] for q in 数量匹配列表])
        总数值 = sum([q['数值'] for q in 数量匹配列表])
        单位 = 数量匹配列表[0]['单位'] if 数量匹配列表 else ""
        结果.append({
            '修复类型': 修复类型文本,
            '数量数值': 总数值,
            '数量字符串': 总数量字符串,
            '单位': 单位
        })
    else:
        # 没有数量，只有修复类型
        结果.append({
            '修复类型': 修复类型文本,
            '数量数值': 0.0,
            '数量字符串': '',
            '单位': ''
        })

    return 结果


def 解析修复数据(text):
    """
    从文本中提取修复信息，支持多种格式：
    1. 标准格式: 修复：局部树脂固化 数量：2处 缺陷：xxx
    2. 非标准格式: 局部树脂固化修复，DN300
    3. 混合格式: DN300 局部树脂固化 2处，开挖换管 5m
    """
    if not text or not isinstance(text, str):
        return None

    text = text.strip()
    if not text:
        return None

    # 判断是否含有"修复"关键词或修复动作词
    if '修复' not in text and not re.search(修复动作词, text):
        return None

    # 先尝试标准格式解析
    标准结果 = 尝试标准格式解析(text)
    if 标准结果:
        return 标准结果

    # 非标准格式解析
    return 尝试非标准格式解析(text)


def 尝试标准格式解析(text):
    """尝试解析标准格式：修复：xxx 数量：xxx 缺陷：xxx"""
    缺陷模式 = r'缺陷[：:]\s*([^\n\r]+?)(?=修复[：:]|数量[：:]|$)'
    缺陷匹配 = re.search(缺陷模式, text, re.DOTALL)
    缺陷内容 = 缺陷匹配.group(1).strip() if 缺陷匹配 else ""

    数量模式 = r'数量[：:]\s*([^\n\r]+?)(?=缺陷[：:]|修复[：:]|$)'
    数量匹配 = re.search(数量模式, text, re.DOTALL)
    数量整体 = 数量匹配.group(1).strip() if 数量匹配 else ""

    修复模式 = r'修复[：:]\s*([\s\S]*?)(?=缺陷[：:]|数量[：:]|$)'
    修复匹配 = re.search(修复模式, text, re.DOTALL)
    if not 修复匹配:
        return None
    修复原始 = 修复匹配.group(1).strip()
    if not 修复原始:
        return None

    # 如果修复原始为空或只有标点，返回None
    if not re.search(r'[a-zA-Z\u4e00-\u9fa5]', 修复原始):
        return None

    # 提取管径
    管径 = 提取管径(text)

    # 提取埋深
    埋深 = 提取埋深(text)

    # 分割修复项
    修复项列表 = 分割修复项(修复原始)

    # 分割数量项
    数量项列表 = 分割修复项(数量整体) if 数量整体 else []

    # 建立映射
    修复详情 = {}
    if len(修复项列表) == len(数量项列表) and len(修复项列表) > 0:
        for i, 修复 in enumerate(修复项列表):
            修复详情[修复] = 数量项列表[i]
    else:
        if len(数量项列表) == 1:
            for 修复 in 修复项列表:
                修复详情[修复] = 数量项列表[0]
        elif len(数量项列表) > 1:
            for i, 修复 in enumerate(修复项列表):
                if i < len(数量项列表):
                    修复详情[修复] = 数量项列表[i]
                else:
                    修复详情[修复] = ""
        else:
            # 没有数量，从修复项本身解析数量
            for 修复 in 修复项列表:
                数量 = ""
                m = 单位模式.search(修复)
                if m:
                    数量 = m.group(0)
                elif re.search(r'\d', 修复):
                    数量 = 修复
                修复详情[修复] = 数量

    if not 修复详情:
        return None

    return {
        "修复详情": 修复详情,
        "缺陷": 缺陷内容,
        "管径": 管径,
        "埋深": 埋深,
        "原始文本": text
    }


def 尝试非标准格式解析(text):
    """解析非标准格式，如：局部树脂固化修复，DN300"""
    # 提取管径
    管径 = 提取管径(text)

    # 提取埋深
    埋深 = 提取埋深(text)

    # 移除埋深描述后再分割
    text_clean = 埋深模式.sub(' ', text) if 埋深 else text

    # 分割修复项
    修复项列表 = 分割修复项(text_clean)

    # 对每个修复项单独解析
    修复详情 = {}
    for 项 in 修复项列表:
        项 = 项.strip()
        if not 项:
            continue
        # 跳过纯管径描述
        if 是纯管径描述(项) and 管径:
            continue
        # 跳过纯埋深描述
        if '埋深' in 项 and not re.search(修复动作词, 项):
            continue

        解析结果 = 解析单条修复项(项)
        for r in 解析结果:
            修复类型 = r['修复类型']
            if not 修复类型:
                continue
            # 如果修复类型只是纯管径，跳过
            if 是纯管径描述(修复类型) and 管径:
                continue
            # 过滤掉纯数字的修复类型
            if re.fullmatch(r'[\d\.\s]+', 修复类型):
                continue
            # 数量字符串
            数量字符串 = r['数量字符串'] if r['数量字符串'] else ""
            # 如果之前已有相同修复类型，累加
            if 修复类型 in 修复详情:
                # 尝试合并
                old = 修复详情[修复类型]
                if old and 数量字符串:
                    修复详情[修复类型] = f"{old}+{数量字符串}"
                elif 数量字符串:
                    修复详情[修复类型] = 数量字符串
            else:
                修复详情[修复类型] = 数量字符串

    if not 修复详情:
        return None

    # 如果管径没提取到，尝试从数量字符串里再找一次
    if not 管径:
        for v in 修复详情.values():
            管径 = 提取管径(v)
            if 管径:
                break

    return {
        "修复详情": 修复详情,
        "缺陷": "",
        "管径": 管径,
        "埋深": 埋深,
        "原始文本": text
    }


# ============ 以下函数保持不变，仅调整提取调用 ============

def 提取修复数据(所有实体数据):
    """从所有实体中提取修复数据"""
    修复数据列表 = []
    for entity in 所有实体数据:
        文本内容 = entity.get("文本内容", "") or entity.get("文字内容", "")
        if not 文本内容:
            continue
        # 放宽判断：包含"修复"或修复动作词
        if "修复" not in 文本内容 and not re.search(修复动作词, 文本内容):
            continue

        解析结果 = 解析修复数据(文本内容)
        if not 解析结果 or not 解析结果["修复详情"]:
            continue

        解析结果["图层"] = entity.get("图层", "")
        解析结果["句柄"] = entity.get("句柄", "")
        坐标 = entity.get("坐标", [])
        if 坐标 and len(坐标) > 0:
            解析结果["X坐标"] = 坐标[0][0] if isinstance(坐标[0], (list, tuple)) and len(坐标[0]) > 0 else ""
            解析结果["Y坐标"] = 坐标[0][1] if isinstance(坐标[0], (list, tuple)) and len(坐标[0]) > 1 else ""
        else:
            解析结果["X坐标"] = ""
            解析结果["Y坐标"] = ""

        修复数据列表.append(解析结果)

    return 修复数据列表


def 统计修复数据(修复数据列表):
    """
    按 (修复类型, 管径) 分组统计
    """
    分组统计 = defaultdict(lambda: {"数量": 0.0, "单位": "", "明细": []})
    类型汇总 = defaultdict(float)

    for item in 修复数据列表:
        修复详情 = item.get("修复详情", {})
        管径 = item.get("管径", "")
        for 修复类型, 数量字符串 in 修复详情.items():
            if not 数量字符串:
                continue
            数值 = 0.0
            数字匹配 = re.search(r'(\d+\.?\d*)', 数量字符串)
            if 数字匹配:
                数值 = float(数字匹配.group(1))
            单位 = ""
            单位匹配 = re.search(r'[mM]3|立方米|[mM]\b|个|处|根|节|座|套|片|块|组|米', 数量字符串)
            if 单位匹配:
                单位 = 规范化单位(单位匹配.group(0))

            key = (修复类型, 管径)
            分组统计[key]["数量"] += 数值
            if not 分组统计[key]["单位"] and 单位:
                分组统计[key]["单位"] = 单位
            分组统计[key]["明细"].append({
                "数量": 数量字符串,
                "管径": 管径,
                "埋深": item.get("埋深", "")
            })
            类型汇总[修复类型] += 数值

    return 分组统计, 类型汇总


def 保存单个文件Excel(修复数据列表, 分组统计, 类型汇总, 输出路径, 文件名):
    """保存单个文件，三个Sheet"""
    wb = Workbook()

    # Sheet1: 修复数据明细
    ws1 = wb.active
    ws1.title = "修复数据明细"
    headers = ["序号", "图层", "修复详情", "管径", "埋深", "X坐标", "Y坐标", "句柄", "原始文本"]
    ws1.append(headers)

    标题字体 = Font(bold=True, size=11, color="FFFFFF")
    标题填充 = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    边框 = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

    for col in range(1, len(headers) + 1):
        cell = ws1.cell(row=1, column=col)
        cell.font = 标题字体
        cell.fill = 标题填充
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = 边框

    for idx, item in enumerate(修复数据列表, 1):
        修复详情文本 = "; ".join([f"{k}:{v}" for k, v in item.get("修复详情", {}).items()])
        row = [
            idx,
            item.get("图层", ""),
            修复详情文本,
            item.get("管径", ""),
            item.get("埋深", ""),
            item.get("X坐标", ""),
            item.get("Y坐标", ""),
            item.get("句柄", ""),
            item.get("原始文本", "")
        ]
        ws1.append(row)

    column_widths = [6, 15, 35, 12, 15, 14, 14, 14, 50]
    for i, width in enumerate(column_widths, 1):
        ws1.column_dimensions[get_column_letter(i)].width = width

    for row in range(2, len(修复数据列表) + 2):
        for col in range(1, len(headers) + 1):
            cell = ws1.cell(row=row, column=col)
            cell.border = 边框
            cell.alignment = Alignment(wrap_text=True, vertical='top')

    # Sheet2: 统计（按管径分组）
    ws2 = wb.create_sheet("修复数据统计")
    ws2.append(["修复类型", "管径", "总数量", "单位", "出现次数"])
    for (修复类型, 管径), 数据 in sorted(分组统计.items(), key=lambda x: x[1]["数量"], reverse=True):
        ws2.append([
            修复类型,
            管径 if 管径 else "无管径",
            数据["数量"],
            数据["单位"],
            len(数据["明细"])
        ])
    for i, width in enumerate([30, 12, 15, 10, 12], 1):
        ws2.column_dimensions[get_column_letter(i)].width = width

    # Sheet3: 分类明细
    ws3 = wb.create_sheet("分类明细")
    ws3.append(["修复类型", "管径", "数量字符串", "埋深"])
    row_num = 2
    for (修复类型, 管径), 数据 in sorted(分组统计.items(), key=lambda x: x[1]["数量"], reverse=True):
        for detail in 数据["明细"]:
            ws3.cell(row=row_num, column=1, value=修复类型)
            ws3.cell(row=row_num, column=2, value=管径 if 管径 else "")
            ws3.cell(row=row_num, column=3, value=detail["数量"])
            ws3.cell(row=row_num, column=4, value=detail.get("埋深", ""))
            row_num += 1
    for i, width in enumerate([30, 12, 20, 20], 1):
        ws3.column_dimensions[get_column_letter(i)].width = width

    wb.save(输出路径)
    print(f"✅ 单个文件Excel已保存: {输出路径}")


def 保存汇总Excel(全局数据, 输出路径):
    """保存汇总文件"""
    if not 全局数据:
        print("⚠️ 没有汇总数据")
        return

    所有修复项 = []
    for entry in 全局数据:
        for 修复类型, 数量字符串 in entry.get("修复详情", {}).items():
            所有修复项.append({
                "文件名": entry.get("文件名", ""),
                "修复类型": 修复类型,
                "数量字符串": 数量字符串,
                "管径": entry.get("管径", ""),
                "埋深": entry.get("埋深", ""),
                "图层": entry.get("图层", ""),
                "句柄": entry.get("句柄", ""),
                "X坐标": entry.get("X坐标", ""),
                "Y坐标": entry.get("Y坐标", ""),
                "原始文本": entry.get("原始文本", "")
            })

    文件分组统计 = defaultdict(lambda: defaultdict(lambda: {"总数量": 0.0, "单位": "", "次数": 0}))
    for item in 所有修复项:
        文件名 = item["文件名"]
        修复类型 = item["修复类型"]
        管径 = item["管径"]
        数量字符串 = item["数量字符串"]
        数值 = 0.0
        数字匹配 = re.search(r'(\d+\.?\d*)', 数量字符串)
        if 数字匹配:
            数值 = float(数字匹配.group(1))
        单位 = ""
        单位匹配 = re.search(r'[mM]3|立方米|[mM]\b|个|处|根|节|座|套|片|块|组|米', 数量字符串)
        if 单位匹配:
            单位 = 规范化单位(单位匹配.group(0))

        key = (修复类型, 管径)
        文件分组统计[文件名][key]["总数量"] += 数值
        文件分组统计[文件名][key]["次数"] += 1
        if not 文件分组统计[文件名][key]["单位"] and 单位:
            文件分组统计[文件名][key]["单位"] = 单位

    wb = Workbook()

    # Sheet1: 汇总明细
    ws1 = wb.active
    ws1.title = "汇总明细"
    headers1 = ["序号", "文件名", "图层", "修复详情", "管径", "埋深", "X坐标", "Y坐标", "句柄", "原始文本"]
    ws1.append(headers1)

    标题字体 = Font(bold=True, size=11, color="FFFFFF")
    标题填充 = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    边框 = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

    for col in range(1, len(headers1) + 1):
        cell = ws1.cell(row=1, column=col)
        cell.font = 标题字体
        cell.fill = 标题填充
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = 边框

    for idx, entry in enumerate(全局数据, 1):
        修复详情文本 = "; ".join([f"{k}:{v}" for k, v in entry.get("修复详情", {}).items()])
        row = [
            idx,
            entry.get("文件名", ""),
            entry.get("图层", ""),
            修复详情文本,
            entry.get("管径", ""),
            entry.get("埋深", ""),
            entry.get("X坐标", ""),
            entry.get("Y坐标", ""),
            entry.get("句柄", ""),
            entry.get("原始文本", "")
        ]
        ws1.append(row)

    col_widths1 = [6, 20, 15, 35, 12, 15, 14, 14, 14, 50]
    for i, width in enumerate(col_widths1, 1):
        ws1.column_dimensions[get_column_letter(i)].width = width

    for row in range(2, len(全局数据) + 2):
        for col in range(1, len(headers1) + 1):
            cell = ws1.cell(row=row, column=col)
            cell.border = 边框
            cell.alignment = Alignment(wrap_text=True, vertical='top')

    # Sheet2: 汇总统计
    分组统计 = defaultdict(lambda: {"数量": 0.0, "单位": "", "明细": []})
    for item in 所有修复项:
        数量字符串 = item["数量字符串"]
        数值 = 0.0
        数字匹配 = re.search(r'(\d+\.?\d*)', 数量字符串)
        if 数字匹配:
            数值 = float(数字匹配.group(1))
        单位 = ""
        单位匹配 = re.search(r'[mM]3|立方米|[mM]\b|个|处|根|节|座|套|片|块|组|米', 数量字符串)
        if 单位匹配:
            单位 = 规范化单位(单位匹配.group(0))
        key = (item["修复类型"], item["管径"])
        分组统计[key]["数量"] += 数值
        if not 分组统计[key]["单位"] and 单位:
            分组统计[key]["单位"] = 单位
        分组统计[key]["明细"].append(item)

    ws2 = wb.create_sheet("汇总统计")
    ws2.append(["修复类型", "管径", "总数量", "单位", "出现次数"])
    for (修复类型, 管径), 数据 in sorted(分组统计.items(), key=lambda x: x[1]["数量"], reverse=True):
        ws2.append([
            修复类型,
            管径 if 管径 else "无管径",
            数据["数量"],
            数据["单位"],
            len(数据["明细"])
        ])
    for i, width in enumerate([30, 12, 15, 10, 12], 1):
        ws2.column_dimensions[get_column_letter(i)].width = width

    # Sheet3: 汇总分类明细
    ws3 = wb.create_sheet("汇总分类明细")
    ws3.append(["修复类型", "管径", "数量字符串", "埋深", "文件名"])
    row_num = 2
    for (修复类型, 管径), 数据 in sorted(分组统计.items(), key=lambda x: x[1]["数量"], reverse=True):
        for detail in 数据["明细"]:
            ws3.cell(row=row_num, column=1, value=修复类型)
            ws3.cell(row=row_num, column=2, value=管径 if 管径 else "")
            ws3.cell(row=row_num, column=3, value=detail["数量字符串"])
            ws3.cell(row=row_num, column=4, value=detail.get("埋深", ""))
            ws3.cell(row=row_num, column=5, value=detail.get("文件名", ""))
            row_num += 1
    for i, width in enumerate([30, 12, 20, 20, 20], 1):
        ws3.column_dimensions[get_column_letter(i)].width = width

    # Sheet4: 各文件修复统计
    ws4 = wb.create_sheet("各文件修复统计")
    ws4.append(["文件名", "修复类型", "管径", "总数量", "单位", "出现次数"])

    file_names = sorted(文件分组统计.keys())
    current_row = 2
    for idx, 文件名 in enumerate(file_names):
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

    ws4.column_dimensions[get_column_letter(1)].width = 30
    ws4.column_dimensions[get_column_letter(2)].width = 30
    ws4.column_dimensions[get_column_letter(3)].width = 12
    ws4.column_dimensions[get_column_letter(4)].width = 15
    ws4.column_dimensions[get_column_letter(5)].width = 10
    ws4.column_dimensions[get_column_letter(6)].width = 12

    wb.save(输出路径)
    print(f"✅ 汇总Excel已保存: {输出路径}")


# ---------- 以下函数保持不变 ----------
def 获取实体几何信息(entity, doc=None, depth=0):
    try:
        dxftype = entity.dxftype()
        info = {
            "类型": dxftype,
            "图层": entity.dxf.layer,
            "颜色": entity.dxf.color if hasattr(entity.dxf, 'color') else None,
            "线型": entity.dxf.linetype if hasattr(entity.dxf, 'linetype') else None,
            "线宽": entity.dxf.lineweight if hasattr(entity.dxf, 'lineweight') else None,
            "句柄": entity.dxf.handle if hasattr(entity.dxf, 'handle') else None,
            "DXF类型码": dxftype,
        }
        coords = []
        if dxftype in ['TEXT', 'MTEXT']:
            if dxftype == 'TEXT':
                pos = entity.dxf.insert
                text = entity.dxf.text
                height = entity.dxf.height
                rotation = entity.dxf.rotation if hasattr(entity.dxf, 'rotation') else 0
            else:
                pos = entity.dxf.insert
                text = entity.plain_text() if hasattr(entity, 'plain_text') else str(entity)
                height = entity.dxf.height if hasattr(entity.dxf, 'height') else 1.0
                rotation = entity.dxf.rotation if hasattr(entity.dxf, 'rotation') else 0
            coords = [(round(pos[0], 3), round(pos[1], 3), round(pos[2], 3))]
            info["几何类型"] = "文本"
            info["文本内容"] = text.strip() if isinstance(text, str) else str(text)
            info["文字内容"] = info["文本内容"]
            info["高度"] = round(height, 3)
            info["旋转角度"] = round(rotation, 2)
        elif dxftype == 'MULTILEADER':
            info["几何类型"] = "多重引线"
            try:
                if hasattr(entity, 'text'):
                    info["文字内容"] = entity.text
                elif hasattr(entity, 'plain_text'):
                    info["文字内容"] = entity.plain_text()
                elif hasattr(entity.dxf, 'text'):
                    info["文字内容"] = entity.dxf.text
                else:
                    info["文字内容"] = ""
                info["文本内容"] = info["文字内容"]
            except:
                info["文字内容"] = ""
                info["文本内容"] = ""
            try:
                vertices = []
                if hasattr(entity, 'get_leader_vertices'):
                    leader_vertices = entity.get_leader_vertices()
                    if leader_vertices and len(leader_vertices) > 0:
                        for v in leader_vertices[0]:
                            if len(v) >= 2:
                                vertices.append((round(v[0], 3), round(v[1], 3), round(v[2] if len(v) > 2 else 0, 3)))
                if vertices:
                    coords = vertices
            except:
                coords = []
        else:
            info["几何类型"] = dxftype
            if hasattr(entity.dxf, 'insert'):
                pos = entity.dxf.insert
                coords = [(round(pos[0], 3), round(pos[1], 3), round(pos[2], 3))]
            elif hasattr(entity.dxf, 'location'):
                pos = entity.dxf.location
                coords = [(round(pos[0], 3), round(pos[1], 3), round(pos[2], 3))]
            elif hasattr(entity.dxf, 'center'):
                pos = entity.dxf.center
                coords = [(round(pos[0], 3), round(pos[1], 3), round(pos[2], 3))]
        info["坐标"] = coords
        if coords:
            info["坐标数量"] = len(coords)
        return info
    except Exception as e:
        print(f"⚠️ 提取实体 {entity.dxftype()} 信息时出错: {e}")
        return None


def 提取所有实体信息(doc, msp):
    所有实体数据 = []
    实体统计 = defaultdict(int)
    图层统计 = defaultdict(int)
    类型统计 = defaultdict(int)
    print("📊 开始扫描所有实体...")
    for entity in msp:
        try:
            dxftype = entity.dxftype()
            实体统计['总数'] += 1
            实体统计[dxftype] += 1
            layer = entity.dxf.layer
            图层统计[layer] += 1
            类型统计[dxftype] += 1
            info = 获取实体几何信息(entity, doc)
            if info:
                所有实体数据.append(info)
        except Exception as e:
            print(f"⚠️ 处理实体时出错: {e}")
            continue
    print(f"📝 总共扫描到 {实体统计['总数']} 个实体")
    print(f"   - 图层数: {len(图层统计)}")
    print(f"   - 实体类型数: {len(类型统计)}")
    return 所有实体数据, 实体统计, 图层统计, 类型统计


def 处理单个文件(file_path):
    print(f"🔍 处理文件：{file_path}")
    try:
        doc = ezdxf.readfile(file_path)
    except Exception as e:
        print(f"❌ 标准模式读取失败: {e}")
        try:
            from ezdxf import recover
            doc, auditor = recover.readfile(file_path)
            if auditor.has_errors:
                print(f"⚠️ 文件有错误，但已尝试修复: {auditor.errors}")
        except Exception as e2:
            print(f"❌ 恢复模式也失败: {e2}")
            return []

    msp = doc.modelspace()
    所有实体, _, _, _ = 提取所有实体信息(doc, msp)
    if not 所有实体:
        print("⚠️ 没有提取到任何实体数据")
        return []

    print("🔧 开始提取修复数据...")
    修复数据列表 = 提取修复数据(所有实体)
    print(f"✅ 找到 {len(修复数据列表)} 条修复数据")

    base_name = os.path.basename(file_path)
    for item in 修复数据列表:
        item["文件名"] = base_name

    if 修复数据列表:
        分组统计, 类型汇总 = 统计修复数据(修复数据列表)
        base = os.path.splitext(base_name)[0]
        excel_path = os.path.join(output_folder, f"{base}_修复数据统计.xlsx")
        保存单个文件Excel(修复数据列表, 分组统计, 类型汇总, excel_path, base)

        csv_path = os.path.join(output_folder, f"{base}_所有实体_详细数据.csv")
        try:
            with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
                all_fields = set()
                for entity in 所有实体:
                    all_fields.update(entity.keys())
                fieldnames = list(all_fields)
                writer = csv.DictWriter(f, fieldnames=fieldnames)
                writer.writeheader()
                for entity in 所有实体:
                    row = {}
                    for key, value in entity.items():
                        if isinstance(value, (list, dict, tuple)):
                            row[key] = str(value)[:500]
                        else:
                            row[key] = value
                    writer.writerow(row)
            print(f"✅ CSV已保存: {csv_path}")
        except Exception as e:
            print(f"⚠️ 保存CSV时出错: {e}")

        print(f"\n📊 {base_name} 修复数据统计:")
        for (修复类型, 管径), 数据 in sorted(分组统计.items(), key=lambda x: x[1]["数量"], reverse=True):
            管径显示 = f" 管径: {管径}" if 管径 else " 无管径"
            print(f"  {修复类型}{管径显示}: {数据['数量']} {数据['单位']} (共{len(数据['明细'])}处)")
    else:
        print("⚠️ 没有找到修复数据")

    return 修复数据列表


def 批量处理文件夹(folder_path):
    dxf_files = [f for f in os.listdir(folder_path) if f.lower().endswith(".dxf")]
    if not dxf_files:
        print("⚠️ 没有找到DXF文件")
        return
    print(f"📁 找到 {len(dxf_files)} 个DXF文件")
    print("="*70)

    全局数据 = []
    with ThreadPoolExecutor(max_workers=4) as executor:
        future_to_file = {executor.submit(处理单个文件, os.path.join(folder_path, f)): f for f in dxf_files}
        for future in as_completed(future_to_file):
            filename = future_to_file[future]
            try:
                result = future.result()
                if result:
                    全局数据.extend(result)
            except Exception as e:
                print(f"❌ 处理文件 {filename} 时出错: {e}")

    if 全局数据:
        print("\n" + "="*70)
        print("📊 生成所有文件的汇总数据...")
        汇总路径 = os.path.join(output_folder, "总汇总_修复数据统计.xlsx")
        保存汇总Excel(全局数据, 汇总路径)
    else:
        print("⚠️ 没有汇总数据可生成")


if __name__ == "__main__":
    批量处理文件夹(input_folder)