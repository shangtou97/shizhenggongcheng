import os
import ezdxf
import concurrent.futures
from openpyxl import load_workbook, Workbook
from collections import defaultdict

# =============================
# 参数设置
# =============================
未分配井号文件 = r"E:\管道报告3\市政检查井区分结果\未分配井号汇总.xlsx"
CAD总图路径 = r"C:\Users\1\Desktop\20250829市政总图(2).dxf"
输出目录 = r"E:\管道报告3\市政检查井区分结果"
日志路径 = os.path.join(输出目录, "井号比对日志.txt")
os.makedirs(输出目录, exist_ok=True)

# =============================
# 工具函数
# =============================
def 标准化井号(val: str) -> str:
    """严格保留中划线，统一大小写，去空格和全角数字"""
    if not val:
        return ""
    val = str(val).strip().upper()
    val = val.translate(str.maketrans('０１２３４５６７８９－—', '0123456789--'))
    val = val.replace(" ", "")
    return val

def 提取DXF块文字(block):
    """提取单个块的所有文字"""
    texts = []
    for e in block:
        if e.dxftype() in ['TEXT', 'MTEXT', 'ATTRIB']:
            if hasattr(e.dxf, 'text'):
                texts.append(e.dxf.text)
            elif hasattr(e, 'text'):
                texts.append(e.text)
    return texts

def 提取DXF所有文字_多线程(doc):
    """多线程提取DXF中的所有文字"""
    texts = []
    msp = doc.modelspace()
    texts += [e.dxf.text for e in msp.query("TEXT") if hasattr(e.dxf, 'text')]
    texts += [e.text for e in msp.query("MTEXT") if hasattr(e, 'text')]

    blocks = list(doc.blocks)
    with concurrent.futures.ThreadPoolExecutor(max_workers=8) as executor:
        results = executor.map(提取DXF块文字, blocks)
        for res in results:
            texts.extend(res)
    return texts

# =============================
# 1️⃣ 读取未分配井号表
# =============================
if not os.path.exists(未分配井号文件):
    raise FileNotFoundError(f"未找到未分配井号文件：{未分配井号文件}")

wb = load_workbook(未分配井号文件)
ws = wb.active

未分配数据 = defaultdict(set)  # {道路名: {井号集合}}
for r in range(2, ws.max_row + 1):
    道路 = ws.cell(r, 1).value
    井号 = ws.cell(r, 2).value
    if 道路 and 井号:
        未分配数据[str(道路).strip()].add(标准化井号(井号))

总未分配数 = sum(len(v) for v in 未分配数据.values())
print(f"读取未分配井号数量：{总未分配数} 个，涉及 {len(未分配数据)} 条道路")

# =============================
# 2️⃣ 读取CAD总图并提取文字
# =============================
print(f"正在读取CAD总图：{CAD总图路径}")
doc = ezdxf.readfile(CAD总图路径)
texts = 提取DXF所有文字_多线程(doc)
CAD井号集合 = set([标准化井号(t) for t in texts if t.strip() != ""])
print(f"CAD总图提取井号数量：{len(CAD井号集合)}")

# =============================
# 3️⃣ 对比井号
# =============================
在CAD中存在的井号 = []  # [道路, 井号]
仍未找到的井号 = []      # [道路, 井号]

for 道路, 井号集合 in 未分配数据.items():
    for 井号 in 井号集合:
        if 井号 in CAD井号集合:
            在CAD中存在的井号.append([道路, 井号])
        else:
            仍未找到的井号.append([道路, 井号])

print(f"在CAD中找到的井号数量：{len(在CAD中存在的井号)}")
print(f"仍未在CAD中找到的井号数量：{len(仍未找到的井号)}")

# =============================
# 4️⃣ 输出Excel
# =============================
def 导出结果(data, filename):
    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.append(["道路", "井号"])
    for row in sorted(data, key=lambda x: (x[0], x[1])):
        ws_out.append(row)
    输出路径 = os.path.join(输出目录, filename)
    wb_out.save(输出路径)
    print(f"已生成：{输出路径}")

导出结果(在CAD中存在的井号, "在CAD中找到的井号.xlsx")
导出结果(仍未找到的井号, "仍未在CAD中找到的井号.xlsx")

# =============================
# 5️⃣ 输出日志
# =============================
with open(日志路径, "w", encoding="utf-8") as f:
    f.write(f"总未分配井号：{总未分配数}\n")
    f.write(f"在CAD中找到的井号：{len(在CAD中存在的井号)}\n")
    f.write(f"仍未在CAD中找到的井号：{len(仍未找到的井号)}\n")
    f.write("\n各道路统计：\n")
    for 道路 in sorted(未分配数据.keys()):
        f.write(f"{道路} - 未分配总数: {len(未分配数据[道路])}, "
                f"CAD找到: {len([x for x in 在CAD中存在的井号 if x[0]==道路])}, "
                f"未找到: {len([x for x in 仍未找到的井号 if x[0]==道路])}\n")
print(f"日志已生成：{日志路径}")
print("\n=== 比对完成 ===")
