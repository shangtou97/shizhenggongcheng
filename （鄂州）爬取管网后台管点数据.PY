import requests
import pandas as pd
from concurrent.futures import ThreadPoolExecutor, as_completed
from tqdm import tqdm
import time
import os
import threading
import json

# ================= 配置区 ================= #

URL = "http://183.36.37.4:20017/point/getPointByOid"

START_OID = 469000   # 起始469000
END_OID = 570000

THREADS = 25       # 折中并发数，兼顾速度与服务器稳定性
BATCH_SIZE = 20000
MAX_RETRY = 3
MAX_FAILED_RETRY = 3  # 失败OID的最大重试轮数

OUTPUT_FILE = r"E:\鄂州项目\管网测绘排查管点数据.csv"  # 改为安全高效的CSV格式
FAILED_FILE = r"E:\鄂州项目\失败OID.xlsx"

# 登录Token（从浏览器复制）
TOKEN = "Bearer eyJhbGciOiJIUzUxMiJ9.eyJsb2dpbl91c2VyX3NvdXJjZSI6IuacquefpSIsImxvZ2luX3VzZXJpZCI6MTIzMjYsImxvZ2luX3VzZXJfa2V5IjoiYzhjNzgxZWQtNWQxYS00ZjI2LTg3ZmEtMmZmNTk1YzE3MTllIn0._4UBNoRT50QfxvU5p_u6gD50s0FjH5Rvj49OCJuVFep91OCDeRaNxz888KjYEAJ1HcbUAKnrQYOD_tW-xxR3Cw"

# ================= 调试信息 ================= #
print("="*50)
print("调试信息：")
print(f"当前工作目录: {os.getcwd()}")
print(f"输出文件路径: {OUTPUT_FILE}")
print(f"输出文件目录是否存在: {os.path.exists(os.path.dirname(OUTPUT_FILE))}")
print(f"失败文件路径: {FAILED_FILE}")
print(f"失败文件目录是否存在: {os.path.exists(os.path.dirname(FAILED_FILE))}")
print("="*50)

# ========================================= #

headers = {
    "Accept": "application/json, text/plain, */*",
    "Authorization": TOKEN,
    "projectId": "ezhou",
    "Origin": "http://183.36.37.4:8102",
    "Referer": "http://183.36.37.4:8102/",
    "User-Agent": "Mozilla/5.0"
}

session = requests.Session()
session.headers.update(headers)
csv_lock = threading.Lock()
DEBUG = False  # 调试开关

def is_point_data(data):
    """
    判断是否为管点数据，支持灵活的管点特征校验
    """
    if DEBUG:
        print(f"数据类型检查: {type(data)}")
        if isinstance(data, dict):
            print(f"数据keys: {list(data.keys())}")
    
    # 方法1：检查是否有type字段且为Point
    if isinstance(data, dict) and "type" in data:
        if data["type"] == "Point":
            return True
        elif data["type"] == "LineString":
            return False
    
    # 方法2：检查是否有coordinates字段，且是单个点坐标（管点）
    if isinstance(data, dict) and "coordinates" in data:
        coords = data["coordinates"]
        if isinstance(coords, list) and len(coords) == 2 and not isinstance(coords[0], list):
            return True
    
    # 方法3：检查是否有管点专属特征字段
    if isinstance(data, dict):
        point_fields = ['pointType', 'groundElevation', 'depth', 'wellDepth', 'wellDiameter', 'angle']
        for field in point_fields:
            if field in data and data[field] is not None:
                return True
    
    # 如果以上不符合但数据不为空，默认接收
    if isinstance(data, dict) and data:
        return True
    
    return False

def append_to_csv(data_list):
    """线程安全的批量追加写入 CSV，自动保持所有原始字段列样式不变"""
    if not data_list:
        return
    df = pd.DataFrame(data_list)
    file_exists = os.path.exists(OUTPUT_FILE)
    with csv_lock:
        df.to_csv(OUTPUT_FILE, mode='a', index=False, header=not file_exists, encoding='utf-8-sig')

def fetch(oid):
    """抓取单个OID，加入管点专属校验"""
    for i in range(MAX_RETRY):
        try:
            r = session.get(URL, params={"oid": oid}, timeout=12)
            
            if r.status_code != 200:
                time.sleep(0.2)
                continue
            
            result = r.json()
            
            if "data" in result and result["data"]:
                row = result["data"]
                
                # 判断是否为管点数据
                if is_point_data(row):
                    row["oid"] = oid
                    return row
                else:
                    if DEBUG:
                        print(f"OID {oid} 被过滤（不是管点数据）")
                    return None
            
            return None
            
        except Exception:
            time.sleep(0.5)
            
    return "FAILED"

def load_failed_oids_from_file(file_path):
    """
    从失败文件中读取OID列表
    """
    if not os.path.exists(file_path):
        print(f"⚠️ 失败文件不存在: {file_path}")
        return []
    
    try:
        df = pd.read_excel(file_path)
        if "oid" in df.columns:
            oid_list = df["oid"].tolist()
            print(f"📂 从失败文件读取到 {len(oid_list)} 个OID")
            return oid_list
        else:
            print(f"⚠️ 失败文件中没有 'oid' 列")
            return []
    except Exception as e:
        print(f"❌ 读取失败文件出错: {e}")
        return []

def retry_failed_oids(failed_oids, max_retry_rounds=3):
    """
    对失败的OID进行多次重试提取
    """
    if not failed_oids:
        print("没有需要重试的OID")
        return [], []
    
    print(f"\n{'='*60}")
    print(f"🔄 开始重试 {len(failed_oids)} 个失败的OID")
    print(f"最大重试轮数: {max_retry_rounds}")
    print(f"{'='*60}")
    
    all_retry_success = []
    current_failed = failed_oids.copy()
    
    for round_num in range(1, max_retry_rounds + 1):
        if not current_failed:
            break
            
        print(f"\n📌 第 {round_num} 轮重试，剩余 {len(current_failed)} 个OID")
        
        retry_success = []
        still_failed = []
        
        retry_batch_size = min(5000, len(current_failed))
        
        for i in range(0, len(current_failed), retry_batch_size):
            batch_oids = current_failed[i:i + retry_batch_size]
            print(f"  处理子批次: {i+1}-{min(i+retry_batch_size, len(current_failed))}")
            
            batch_success = []
            batch_failed = []
            
            with ThreadPoolExecutor(max_workers=THREADS) as executor:
                futures = {executor.submit(fetch, oid): oid for oid in batch_oids}
                
                for future in tqdm(as_completed(futures), total=len(futures),
                                   desc=f"重试第{round_num}轮子批次"):
                    oid = futures[future]
                    result = future.result()
                    
                    if result == "FAILED":
                        batch_failed.append(oid)
                    elif result:
                        batch_success.append(result)
            
            if batch_success:
                print(f"  ✅ 本子批次成功 {len(batch_success)} 个")
                append_to_csv(batch_success)
                all_retry_success.extend(batch_success)
                retry_success.extend(batch_success)
            
            if batch_failed:
                still_failed.extend(batch_failed)
                print(f"  ❌ 本子批次仍失败 {len(batch_failed)} 个")
            
            if i + retry_batch_size < len(current_failed):
                time.sleep(1)
        
        current_failed = still_failed
        
        if current_failed and round_num < max_retry_rounds:
            wait_time = 3 * round_num
            print(f"\n⏳ 本轮重试完成，成功 {len(retry_success)} 个，仍有 {len(current_failed)} 个失败")
            print(f"⏱️  等待 {wait_time} 秒后开始下一轮重试...")
            time.sleep(wait_time)
    
    print(f"\n{'='*60}")
    print(f"🔄 重试完成统计：")
    print(f"✅ 重试成功: {len(all_retry_success)} 个")
    print(f"❌ 最终失败: {len(current_failed)} 个")
    print(f"{'='*60}")
    
    return all_retry_success, current_failed

# ================= 主程序 ================= #
print(f"开始采集 OID {START_OID} 到 {END_OID}")
total_success = 0
failed_oids = []

for batch_start in range(START_OID, END_OID, BATCH_SIZE):
    batch_end = min(batch_start + BATCH_SIZE, END_OID)
    print(f"\n处理批次: {batch_start} - {batch_end}")

    batch_rows = []
    batch_failed = []

    with ThreadPoolExecutor(max_workers=THREADS) as executor:
        futures = {executor.submit(fetch, oid): oid for oid in range(batch_start, batch_end)}

        for future in tqdm(as_completed(futures), total=len(futures),
                           desc=f"OID {batch_start}-{batch_end}"):
            oid = futures[future]
            result = future.result()

            if result == "FAILED":
                batch_failed.append(oid)
            elif result:
                batch_rows.append(result)

    print(f"本批次获取到 {len(batch_rows)} 条有效管点数据")
    total_success += len(batch_rows)

    if batch_rows:
        append_to_csv(batch_rows)

    if batch_failed:
        failed_oids.extend(batch_failed)

    time.sleep(0.5)

# 保存失败OID（第一轮）
print(f"\n总共成功数据: {total_success} 条")
print(f"总共失败OID: {len(failed_oids)} 条")
if failed_oids:
    print(f"正在保存失败OID到: {FAILED_FILE}")
    pd.DataFrame({"oid": failed_oids}).to_excel(FAILED_FILE, index=False)
    if os.path.exists(FAILED_FILE):
        print(f"失败OID文件保存成功，大小: {os.path.getsize(FAILED_FILE)} 字节")

print("\n" + "="*50)
print("第一轮采集完成检查：")
print(f"成功数据文件是否存在: {os.path.exists(OUTPUT_FILE)}")
print(f"失败OID文件是否存在: {os.path.exists(FAILED_FILE)}")
print("="*50)

# ================= 新增：自动重试失败的OID ================= #
print("\n" + "="*60)
print("🚀 开始自动重试失败的OID")
print("="*60)

if os.path.exists(FAILED_FILE):
    retry_oids = load_failed_oids_from_file(FAILED_FILE)
    
    if retry_oids:
        retry_success, final_failed = retry_failed_oids(retry_oids, max_retry_rounds=MAX_FAILED_RETRY)
        
        if final_failed:
            print(f"\n💾 保存最终失败的OID到: {FAILED_FILE}")
            pd.DataFrame({"oid": final_failed}).to_excel(FAILED_FILE, index=False)
            print(f"✅ 最终失败OID已保存，共 {len(final_failed)} 个")
        else:
            if os.path.exists(FAILED_FILE):
                os.remove(FAILED_FILE)
                print(f"🎉 所有OID都提取成功，已删除失败文件: {FAILED_FILE}")
        
        total_success += len(retry_success)
        print(f"\n📊 最终统计：")
        print(f"  总成功数据: {total_success} 条")
        print(f"  重试成功: {len(retry_success)} 条")
        print(f"  最终失败: {len(final_failed)} 条")
    else:
        print("ℹ️ 失败文件中没有OID数据，无需重试")
else:
    print(f"ℹ️ 没有失败OID文件，无需重试")

# ================= 最终检查 ================= #
print("\n" + "="*60)
print("最终检查：")
print(f"成功数据文件是否存在: {os.path.exists(OUTPUT_FILE)}")
if os.path.exists(OUTPUT_FILE):
    file_size = os.path.getsize(OUTPUT_FILE)
    print(f"成功数据文件大小: {file_size/1024/1024:.2f} MB")
print(f"失败OID文件是否存在: {os.path.exists(FAILED_FILE)}")
if os.path.exists(FAILED_FILE):
    file_size = os.path.getsize(FAILED_FILE)
    print(f"失败OID文件大小: {file_size/1024:.2f} KB")
print("="*60)

print("\n✅ 采集完成")
print(f"📁 成功数据保存: {OUTPUT_FILE}")
if os.path.exists(FAILED_FILE):
    final_failed_df = pd.read_excel(FAILED_FILE)
    print(f"📁 最终失败OID: {FAILED_FILE} (共 {len(final_failed_df)} 个)")
else:
    print("🎉 所有OID已全部提取成功！")