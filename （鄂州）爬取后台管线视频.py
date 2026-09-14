import os
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
import requests
from tqdm import tqdm
import pandas as pd
import shutil

# ================= 配置区 ================= #
API_URL = "http://183.36.37.4:20017/line/getLineByOid"
LINE_EXCEL_PATH = r"E:\鄂州项目\管网测绘排查管线数据.csv"  # 改为CSV
INSPECTED_EXCEL_PATH = r"E:\鄂州项目\E01_已检测管段清单_2026-9-11-15-40-29.xlsx"  # 保持Excel（原始数据来源）
THREADS = 30 
MAX_RETRY = 2
BASE_OUTPUT_DIR = r"E:\鄂州项目\管线视频按区块"
FAILED_FILE = r"E:\鄂州项目\失败视频OID.csv"  # 改为CSV
UNMATCHED_OUTPUT_FILE = r"E:\鄂州项目\未匹配与无数据OID汇总.csv"  # 改为CSV
VIDEO_BASE_URL = "http://ezhou.ecovista.com.cn/"
TOKEN = "Bearer eyJhbGciOiJIUzUxMiJ9.eyJsb2dpbl91c2VyX3NvdXJjZSI6IuacquefpSIsImxvZ2luX3VzZXJpZCI6MTIzMjYsImxvZ2luX3VzZXJfa2V5IjoiYTZhZDRiNDgtZjc3NS00YzIxLTlkZTktZTIxNzY0MzcwMjFmIn0._dL6ZZxOgMVVwdXBwGA4MQ8ltLPtPlQxe7ig4GfLFkJ6I6gM_tPocCt8-cnEd7Jib7jVPclBv6nE4RpxqwsYWg"

if not os.path.exists(BASE_OUTPUT_DIR): os.makedirs(BASE_OUTPUT_DIR)
headers = {"Authorization": TOKEN, "projectId": "ezhou", "User-Agent": "Mozilla/5.0"}
session = requests.Session()
adapter = requests.adapters.HTTPAdapter(pool_connections=50, pool_maxsize=50)
session.mount('http://', adapter)
session.headers.update(headers)

def clean_filename_or_folder(name):
    if pd.isna(name): return "未知区块"
    return "".join(c for c in str(name).strip() if c.isalnum() or c in ("_", "-", ".", " ", "#")).strip()

def format_date(date_value):
    """格式化日期，用于文件夹名称"""
    if pd.isna(date_value):
        return "未知日期"
    try:
        # 如果是 pandas Timestamp
        if hasattr(date_value, 'strftime'):
            return date_value.strftime("%Y-%m-%d")
        # 如果是字符串，尝试解析
        if isinstance(date_value, str):
            # 尝试常见日期格式
            for fmt in ["%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S"]:
                try:
                    dt = pd.to_datetime(date_value)
                    return dt.strftime("%Y-%m-%d")
                except:
                    continue
            # 如果都失败，返回原始字符串（清理后）
            return clean_filename_or_folder(date_value)
        # 其他类型尝试转换
        dt = pd.to_datetime(date_value)
        return dt.strftime("%Y-%m-%d")
    except:
        return "未知日期"

def get_tasks_from_excel():
    print("📂 正在读取和匹配 Excel 数据...")
    try:
        df_inspected = pd.read_excel(INSPECTED_EXCEL_PATH, header=1)
        # 列索引: B=1, D=3, K=10 (第11列), L=11 (第12列)
        c_b, c_d, c_k, c_l = df_inspected.columns[1], df_inspected.columns[3], df_inspected.columns[10], df_inspected.columns[11]
        
        inspected_data = [] # 存储用于匹配的完整记录
        for _, row in df_inspected.iterrows():
            f, t, m = str(row[c_b]).strip(), str(row[c_d]).strip(), str(row[c_l]).strip().upper()
            # 获取检测日期 (K列)
            inspect_date = row[c_k]
            if f and t:
                inspected_data.append({
                    "f": f, 
                    "t": t, 
                    "m": m,
                    "inspect_date": format_date(inspect_date)
                })

        # 改为读取CSV文件
        df_line = pd.read_csv(LINE_EXCEL_PATH, low_memory=False)
        # 将管线数据表建立查找索引
        line_dict = {}
        for _, row in df_line.iterrows():
            f, t, oid = str(row.get("fromSurveyNo", "")).strip(), str(row.get("toSurveyNo", "")).strip(), row.get("oid")
            if pd.isna(oid): continue
            line_dict[(f, t)] = int(oid)
            line_dict[(t, f)] = int(oid)

        tasks, unmatched = [], []
        matched_keys = set()
        for item in inspected_data:
            f, t, m, inspect_date = item["f"], item["t"], item["m"], item["inspect_date"]
            if (f, t) in line_dict:
                oid = line_dict[(f, t)]
                itype = "CCTV" if "CCTV" in m else ("QV" if "QV" in m else clean_filename_or_folder(m))
                tasks.append({
                    "oid": oid, 
                    "inspect_type": itype, 
                    "info": f"{f}->{t}",
                    "inspect_date": inspect_date  # 添加检测日期
                })
                matched_keys.add((f, t))
                matched_keys.add((t, f))
            else:
                unmatched.append({"type": "已检测表无法匹配到OID", "detail": f"起点: {f} -> 终点: {t}"})

        return tasks, unmatched
    except Exception as e:
        print(f"❌ Excel/CSV 读取失败: {e}")
        return [], []

def download_video(url, path):
    try:
        r = session.get(url, stream=True, timeout=20)
        if r.status_code == 200:
            with open(path, "wb") as f:
                for chunk in r.iter_content(chunk_size=256*1024): f.write(chunk)
            return True
    except: pass
    return False

def fetch_and_download(task):
    oid, itype = task["oid"], task["inspect_type"]
    # 获取检测日期，如果不存在则使用"未知日期"
    inspect_date = task.get("inspect_date", "未知日期")
    try:
        r = session.get(API_URL, params={"oid": oid}, timeout=5)
        if r.status_code != 200: return "FAILED"
        data = r.json().get("data", {})
        if not data: return "NO_DATA"
        
        f_s, t_s = clean_filename_or_folder(data.get("fromSurveyNo")), clean_filename_or_folder(data.get("toSurveyNo"))
        
        # 修改部分：只使用 fromCode 作为区块目录，不再复制到两个区块
        from_code = clean_filename_or_folder(data.get("fromCode"))
        # 如果 fromCode 为空，则使用 toCode 作为备选
        if not from_code or from_code == "未知区块":
            from_code = clean_filename_or_folder(data.get("toCode"))
        # 如果两个都为空，使用"未知区块"
        if not from_code or from_code == "未知区块":
            from_code = "未知区块"
        
        paths = [(f"ossPath{i}", data[f"ossPath{i}"]) for i in range(1, 9) if data.get(f"ossPath{i}")]
        if not paths: return "NO_VIDEO"
        
        for k, rel in paths:
            fname = f"{f_s}-{t_s}_oid{oid}_{k}.mp4"
            # 只使用 fromCode 对应的区块目录
            p_dir = os.path.join(BASE_OUTPUT_DIR, from_code, inspect_date, itype)
            os.makedirs(p_dir, exist_ok=True)
            p_path = os.path.join(p_dir, fname)
            if not os.path.exists(p_path) and not download_video(VIDEO_BASE_URL + rel, p_path): 
                continue
            
            # 视频已经保存在 fromCode 区块目录下，不再复制到 toCode
            # 删除了原来遍历 codes 并复制到每个区块的循环
        
        return "SUCCESS"
    except: return "FAILED"

# ================= 主程序循环交互 ================= #
while True:
    print("\n" + "="*50)
    print("请选择爬取模式:")
    print("1. Excel匹配爬取 (若存在失败文件则优先重试)")
    print("2. OID区间爬取")
    print("3. 退出程序")
    
    choice = input("请输入数字 (1/2/3): ").strip()
    if choice == "3": break
        
    tasks_to_process, unmatched_lines = [], []
    if choice == "1":
        all_tasks, unmatched_lines = get_tasks_from_excel()
        if os.path.exists(FAILED_FILE) and os.path.getsize(FAILED_FILE) > 0:
            # 改为读取CSV文件
            df_f = pd.read_csv(FAILED_FILE, low_memory=False)
            t_map = {t["oid"]: t for t in all_tasks}
            tasks_to_process = [t_map[oid] for oid in df_f["oid"] if oid in t_map]
            print(f"🔄 检测到失败文件，共重试 {len(tasks_to_process)} 个任务")
        else:
            tasks_to_process = all_tasks
    elif choice == "2":
        try:
            start = int(input("请输入起始OID: "))
            end = int(input("请输入终止OID: "))
            tasks_to_process = [{"oid": i, "inspect_type": "未分类", "info": "手动输入", "inspect_date": "手动输入"} for i in range(start, end + 1)]
        except ValueError:
            print("❌ 输入格式错误！")
            continue
    else: continue

    print(f"\n🚀 开始下载，任务数: {len(tasks_to_process)}")
    failed, no_data_list = [], []
    with ThreadPoolExecutor(max_workers=THREADS) as executor:
        futures = {executor.submit(fetch_and_download, t): t for t in tasks_to_process}
        for f in tqdm(as_completed(futures), total=len(futures)):
            res = f.result()
            t = futures[f]
            if res == "FAILED": failed.append(t["oid"])
            elif res in ["NO_DATA", "NO_VIDEO"]: 
                no_data_list.append({"oid": t['oid'], "info": t.get('info', 'N/A'), "reason": res})

    print(f"\n任务完成 | 成功: {len(tasks_to_process)-len(failed)-len(no_data_list)} | 无数据: {len(no_data_list)} | 失败: {len(failed)}")
    
    # 汇总并写入汇总文件（改为CSV格式）
    summary_rows = []
    for item in unmatched_lines:
        summary_rows.append({"分类": item["type"], "OID": "未匹配到OID", "管线信息/详情": item["detail"]})
    for item in no_data_list:
        summary_rows.append({"分类": f"无视频数据({item['reason']})", "OID": item["oid"], "管线信息/详情": item["info"]})
    
    if summary_rows:
        pd.DataFrame(summary_rows).to_csv(UNMATCHED_OUTPUT_FILE, index=False, encoding='utf-8-sig')
        print(f"📁 汇总记录已保存至: {UNMATCHED_OUTPUT_FILE}")

    if failed:
        pd.DataFrame({"oid": failed}).to_csv(FAILED_FILE, index=False, encoding='utf-8-sig')
    elif os.path.exists(FAILED_FILE):
        os.remove(FAILED_FILE)