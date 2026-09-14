import os
import re
from copy import copy
import ezdxf
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter

# =============================
# 参数设置
# =============================
EXCEL文件夹 = r"E:\检查井缺陷\检查井所有报告\市政分检查井数据修改\分图报告"
DXF文件夹 = r"E:\管道报告3\按流域分市政分图（测试数据用图）"
输出文件夹 = r"E:\管道报告3\市政检查井区分结果"
日志文件 = os.path.join(输出文件夹, "井号分配日志.txt")
未分配汇总文件 = os.path.join(输出文件夹, "未分配井号汇总.xlsx")
os.makedirs(输出文件夹, exist_ok=True)

# =============================
# 工具函数
# =============================
def 标准化井号(val: str) -> str:
    """统一井号格式：保留中划线、去空格、去非法符号、全角数字转半角"""
    if not val:
        return ""
    val = str(val).strip().upper()
    # 全角数字与全角连字符转半角
    val = val.translate(str.maketrans('０１２３４５６７８９－—', '0123456789--'))
    # 仅保留字母、数字、中划线、‘井’字
    val = re.sub(r"[^A-Z0-9\-井]", "", val)
    # 连续连字符归一化
    val = re.sub(r"-{2,}", "-", val)
    return val

def 提取DXF所有文字(doc):
    """读取DXF所有文字，包括TEXT, MTEXT, ATTRIB, 块内文字"""
    texts = []
    msp = doc.modelspace()
    texts += [e.dxf.text for e in msp.query("TEXT") if hasattr(e.dxf, 'text')]
    texts += [e.text for e in msp.query("MTEXT") if hasattr(e, 'text')]
    for block in doc.blocks:
        for e in block:
            if e.dxftype() in ['TEXT', 'MTEXT', 'ATTRIB']:
                if hasattr(e.dxf, 'text'):
                    texts.append(e.dxf.text)
                elif hasattr(e, 'text'):
                    texts.append(e.text)
    return texts

def 去掉流域名(filename):
    if "流域" in filename:
        return filename.split("流域")[-1].replace(".dxf", "").strip()
    return filename.replace(".dxf", "").strip()

def 复制单元格样式(src, dst):
    if src.has_style:
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.number_format = src.number_format

# =============================
# 主逻辑
# =============================
excel_map = {
    f.replace(".xlsx", "").replace(".xls", "").lower(): os.path.join(EXCEL文件夹, f)
    for f in os.listdir(EXCEL文件夹)
    if f.lower().endswith((".xlsx", ".xls"))
}

log_lines = ["=== 处理日志 ===\n"]

# 记录每个Excel的已分配井号（所有流域合并）
excel_已分配井号汇总 = {v: set() for v in excel_map.values()}

for 文件名 in os.listdir(DXF文件夹):
    if not 文件名.lower().endswith(".dxf"):
        continue

    流域名 = 文件名.replace(".dxf", "")
    excel名 = 去掉流域名(文件名).lower()
    excel路径 = excel_map.get(excel名)

    if not excel路径:
        log_lines.append(f"[❌ 无匹配Excel] {流域名}\n")
        continue

    print(f"处理文件：{流域名}  对应Excel：{os.path.basename(excel路径)}")

    # 读取DXF
    try:
        doc = ezdxf.readfile(os.path.join(DXF文件夹, 文件名))
        dxf_texts = 提取DXF所有文字(doc)
        DXF井号集合 = set([标准化井号(t) for t in dxf_texts if t.strip() != ""])
    except Exception as e:
        log_lines.append(f"[❌ DXF读取失败] {流域名}: {e}\n")
        continue

    # 读取源Excel
    wb = load_workbook(excel路径)
    ws = wb.active

    # 原Excel井号集合与行号映射
    原Excel井号集合 = set()
    行_井号映射 = {}
    for r in range(2, ws.max_row + 1):
        val = ws.cell(r, 2).value
        if val:
            标准号 = 标准化井号(val)
            原Excel井号集合.add(标准号)
            行_井号映射[标准号] = r

    # 匹配DXF文字与Excel井号
    匹配井号 = DXF井号集合 & 原Excel井号集合
    excel_已分配井号汇总[excel路径].update(匹配井号)  # ✅ 汇总层面记录

    匹配行号 = [行_井号映射[h] for h in 匹配井号]

    # 图片映射
    图片映射 = {}
    for img in ws._images:
        try:
            anchor_row = img.anchor._from.row + 1
            图片映射[anchor_row] = img
        except:
            continue

    # 创建新Excel
    新wb = Workbook()
    新ws = 新wb.active

    # 复制列宽
    for col in range(1, 12):
        col_letter = get_column_letter(col)
        if ws.column_dimensions[col_letter].width:
            新ws.column_dimensions[col_letter].width = ws.column_dimensions[col_letter].width

    # 复制表头
    for c in range(1, 12):
        src = ws.cell(1, c)
        dst = 新ws.cell(1, c, value=src.value)
        复制单元格样式(src, dst)
    if ws.row_dimensions[1].height:
        新ws.row_dimensions[1].height = ws.row_dimensions[1].height

    当前行 = 2
    序号 = 1
    for r in 匹配行号:
        if ws.row_dimensions[r].height:
            新ws.row_dimensions[当前行].height = ws.row_dimensions[r].height
        for c in range(1, 12):
            src = ws.cell(r, c)
            dst = 新ws.cell(当前行, c, value=src.value)
            复制单元格样式(src, dst)
        新ws.cell(当前行, 1, value=序号)
        序号 += 1
        if r in 图片映射:
            try:
                新ws.add_image(图片映射[r], f"K{当前行}")
            except:
                pass
        当前行 += 1

    输出路径 = os.path.join(输出文件夹, f"{流域名}.xlsx")
    新wb.save(输出路径)
    print(f"✅ 已生成：{输出路径}")

# =============================
# 统一统计每条道路的“未分配井号”
# =============================
log_lines.append("\n=== 各道路未分配井号统计 ===\n")

未分配数据 = []  # 用于生成未分配井号汇总表

for excel路径 in excel_已分配井号汇总:
    try:
        wb = load_workbook(excel路径, data_only=True)
        ws = wb.active

        原Excel井号集合 = set()
        for r in range(2, ws.max_row + 1):
            val = ws.cell(r, 2).value
            if val:
                原Excel井号集合.add(标准化井号(val))

        已分配集合 = excel_已分配井号汇总[excel路径]
        未分配集合 = 原Excel井号集合 - 已分配集合

        if 未分配集合:
            log_lines.append(f"[⚠️ {os.path.basename(excel路径)} 未分配井号 {len(未分配集合)} 个]\n")
            for 井 in sorted(未分配集合):
                未分配数据.append([os.path.basename(excel路径), 井, "未分配"])
        else:
            log_lines.append(f"[✅ {os.path.basename(excel路径)} 所有井号已分配]\n")

    except Exception as e:
        log_lines.append(f"[❌ 无法统计 {os.path.basename(excel路径)}: {e}\n")

# =============================
# 写入日志文件
# =============================
with open(日志文件, "w", encoding="utf-8") as f:
    f.writelines(log_lines)

# =============================
# 生成未分配井号汇总.xlsx
# =============================
if 未分配数据:
    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = "未分配井号"
    ws_out.append(["道路文件名", "井号", "备注"])
    for row in 未分配数据:
        ws_out.append(row)
    wb_out.save(未分配汇总文件)
    print(f"⚠️ 已生成未分配井号汇总文件：{未分配汇总文件}")
else:
    print("✅ 所有道路井号均已分配，无需生成未分配汇总表。")

print("\n=== 全部处理完成 ===")
print(f"日志文件已生成：{日志文件}")
