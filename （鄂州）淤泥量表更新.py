import re
import openpyxl
import pandas as pd
import networkx as nx

# ==================== 🔧 配置区（请按实际文件修改） ==================== #
# --- 文件路径 ---
SOURCE_FILE = r"E:\鄂州项目\缺陷上传记录7.24.xlsx"        # 包含“✅ 目标:...”米数的日志文件
TARGET_FILE = r"E:\鄂州项目\鄂州清淤检测淤泥量单总计及信息.xlsx"   # 要被修改的主文件
OUTPUT_FILE = r"E:\鄂州项目\鄂州清淤检测淤泥量单总计及信息_全面修正.xlsx"
PIPELINE_DB  = r"E:\鄂州项目\管网测绘排查管线数据.xlsx"    # 管线数据库（含拓扑和属性）

# --- 管线数据库列映射（列名或索引号）---
# 注意：如果你的文件第一行是标题，直接填列名；若无标题则用数字索引（A=0, B=1, ...）
COL_FROM   = 'fromSurveyNo'   # 起点井号
COL_TO     = 'toSurveyNo'     # 终点井号
COL_LENGTH = 'length'         # 管段长度（可选，用于图的最短路径权重）
COL_ATTR   = 11               # L列：管道属性（雨水管/雨水渠/污水管/...）
COL_DIAM_R = 18               # S列：圆形管径
COL_WIDTH  = 19               # T列：矩形宽度
COL_HEIGHT = 20               # U列：矩形高度
COL_MAT_R  = 28               # AC列：圆形管材
COL_MAT_RECT = 31             # AF列：矩形管材

# --- 主文件结构 ---
SHEET_NAMES   = ['市政道路', '小区地块']   # 要处理的工作表
COL_START     = 2                         # 起点井号所在列（B列）
COL_END       = 3                         # 终点井号所在列（C列）
COL_LEN_OUT   = 8                         # 总米数写入列（H列）
COL_ATTR_OUT  = 4                         # 管道属性写入列（D列）
COL_DIAM_OUT  = 5                         # 管径写入列（E列）
COL_MAT_OUT   = 9                         # 管材写入列（I列）

# ==================== 工具函数 ==================== #
def clean_node(name):
    """去除 WS/YS 前缀，返回纯数字字符串"""
    return re.sub(r'^(WS|YS)', '', str(name).strip())

def build_graph_and_attrs(db_path):
    """读取管线数据库，返回拓扑图与边属性字典"""
    df = pd.read_excel(db_path)
    G = nx.Graph()
    edge_attr = {}

    for _, row in df.iterrows():
        u = clean_node(row[COL_FROM])
        v = clean_node(row[COL_TO])
        # 管道属性
        attr_val = str(row.iloc[COL_ATTR]) if pd.notna(row.iloc[COL_ATTR]) else ""
        # 管径
        if pd.notna(row.iloc[COL_DIAM_R]):
            diam = str(int(row.iloc[COL_DIAM_R]))
        elif pd.notna(row.iloc[COL_WIDTH]) and pd.notna(row.iloc[COL_HEIGHT]):
            diam = f"{int(row.iloc[COL_WIDTH])}*{int(row.iloc[COL_HEIGHT])}"
        else:
            diam = ""
        # 管材：圆形用AC列，矩形用AF列
        if pd.notna(row.iloc[COL_DIAM_R]):
            material = str(row.iloc[COL_MAT_R]) if pd.notna(row.iloc[COL_MAT_R]) else ""
        elif pd.notna(row.iloc[COL_WIDTH]) or pd.notna(row.iloc[COL_HEIGHT]):
            material = str(row.iloc[COL_MAT_RECT]) if pd.notna(row.iloc[COL_MAT_RECT]) else ""
        else:
            material = ""

        # 边属性
        data = {
            'attribute': attr_val,
            'diameter': diam,
            'material': material
        }
        G.add_edge(u, v)
        # 无向图双向存储
        edge_attr[(u, v)] = data
        edge_attr[(v, u)] = data

    return G, edge_attr

def get_first_edge_attr(G, edge_attr, start, end):
    """返回从 start 到 end 最短路径上第一条边的属性"""
    try:
        path = nx.shortest_path(G, start, end)
        if len(path) < 2:
            return None
        u, v = path[0], path[1]
        return edge_attr.get((u, v))
    except (nx.NetworkXNoPath, nx.NodeNotFound):
        return None

# ==================== 主流程 ==================== #
def main():
    # ---------- 1. 提取米数映射表 ----------
    print("📏 正在提取完整米数...")
    wb_src = openpyxl.load_workbook(SOURCE_FILE, data_only=True)
    ws_src = wb_src['Sheet3']
    pattern = re.compile(r"^✅ 目标: (.*?)-(.*?) \|.*?总米数: (\d+\.?\d*)")
    length_map = {}
    for row in ws_src.iter_rows(values_only=True):
        line = str(row[0]).strip()
        m = pattern.match(line)
        if m:
            n1, n2, length = m.groups()
            length_map[(clean_node(n1), clean_node(n2))] = float(length)
    print(f"   ✅ 提取到 {len(length_map)} 条米数记录")

    # ---------- 2. 加载管线数据库图 ----------
    print("🗺️  正在加载管线数据库...")
    G, edge_attr = build_graph_and_attrs(PIPELINE_DB)
    print(f"   ✅ 拓扑图已构建：{G.number_of_nodes()} 节点，{G.number_of_edges()} 管段")

    # ---------- 3. 更新主文件 ----------
    print("📝 正在更新主文件...")
    wb = openpyxl.load_workbook(TARGET_FILE)
    for sname in SHEET_NAMES:
        if sname not in wb.sheetnames:
            continue
        ws = wb[sname]
        for r in range(2, ws.max_row + 1):
            start_val = ws.cell(row=r, column=COL_START).value
            end_val   = ws.cell(row=r, column=COL_END).value
            if not start_val or not end_val:
                continue

            s_clean = clean_node(start_val)
            e_clean = clean_node(end_val)

            # 写入米数
            if (s_clean, e_clean) in length_map:
                ws.cell(row=r, column=COL_LEN_OUT).value = length_map[(s_clean, e_clean)]

            # 写入属性/管径/管材（取第一段）
            attr = get_first_edge_attr(G, edge_attr, s_clean, e_clean)
            if attr:
                ws.cell(row=r, column=COL_ATTR_OUT).value = attr['attribute']
                ws.cell(row=r, column=COL_DIAM_OUT).value = attr['diameter']
                ws.cell(row=r, column=COL_MAT_OUT).value  = attr['material']

    wb.save(OUTPUT_FILE)
    print(f"🎉 全部完成！结果已保存至：{OUTPUT_FILE}")

if __name__ == "__main__":
    main()