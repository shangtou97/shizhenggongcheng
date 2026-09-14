import requests
import pandas as pd
from concurrent.futures import ThreadPoolExecutor, as_completed
from tqdm import tqdm
import time
import os
import threading
import json

# ================= 配置区 ================= #

URL = "http://183.36.37.4:20017/line/getLineByOid"

START_OID = 29000  # 起始29000
END_OID = 150000   # 结束

THREADS = 25
BATCH_SIZE = 30000
MAX_RETRY = 3
MAX_FAILED_RETRY = 3  # 失败OID的最大重试轮数

OUTPUT_FILE = r"E:\鄂州项目\管网测绘排查管线数据.csv"  # 改为安全高效的CSV格式
FAILED_FILE = r"E:\鄂州项目\失败OID.xlsx"

# 登录Token（从浏览器复制）
TOKEN = "Bearer eyJhbGciOiJIUzUxMiJ9.eyJsb2dpbl91c2VyX3NvdXJjZSI6IuacquefpSIsImxvZ2luX3VzZXJpZCI6MTIzMjYsImxvZ2luX3VzZXJfa2V5IjoiYzhjNzgxZWQtNWQxYS00ZjI2LTg3ZmEtMmZmNTk1YzE3MTllIn0._4UBNoRT50QfxvU5p_u6gD50s0FjH5Rvj49OCJuVFep91OCDeRaNxz888KjYEAJ1HcbUAKnrQYOD_tW-xxR3Cw"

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

# 添加调试开关
DEBUG = False  # 改为False减少输出

def is_line_data(data):
    """
    判断是否为管线数据，添加更灵活的判断逻辑
    """
    if DEBUG:
        print(f"数据类型检查: {type(data)}")
        if isinstance(data, dict):
            print(f"数据keys: {list(data.keys())}")
    
    # 方法1：检查是否有type字段且为LineString
    if isinstance(data, dict) and "type" in data:
        if data["type"] == "LineString":
            return True
        elif data["type"] == "Point":
            return False
    
    # 方法2：检查是否有coordinates字段，且是多个点（管线）
    if isinstance(data, dict) and "coordinates" in data:
        coords = data["coordinates"]
        if isinstance(coords, list) and len(coords) >= 2:
            return True
    
    # 方法3：检查是否有长度字段（管线特征）
    if isinstance(data, dict):
        line_fields = ['length', 'startPoint', 'endPoint', 'pipeType', 'lineMaterial']
        for field in line_fields:
            if field in data and data[field] is not None:
                return True
    
    # 如果以上都不符合，但数据不为空，默认返回True以保存数据
    if isinstance(data, dict) and data:
        if DEBUG:
            print(f"无法确定类型，但保存数据: {list(data.keys())}")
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
    """抓取单个OID"""
    for i in range(MAX_RETRY):
        try:
            r = session.get(URL, params={"oid": oid}, timeout=12)
            
            if r.status_code != 200:
                if DEBUG:
                    print(f"OID {oid} 状态码: {r.status_code}")
                time.sleep(0.2)
                continue
            
            result = r.json()
            
            if DEBUG and oid in [29000, 29001, 30000]:  # 只调试几个示例
                print(f"OID {oid} 完整响应: {json.dumps(result, ensure_ascii=False, indent=2)[:500]}")
            
            if "data" in result and result["data"]:
                row = result["data"]
                
                # 判断是否为管线数据
                if is_line_data(row):
                    row["oid"] = oid
                    return row
                else:
                    if DEBUG:
                        print(f"OID {oid} 被过滤（不是管线数据）")
                    return None
            
            return None
            
        except Exception as e:
            if DEBUG:
                print(f"OID {oid} 异常: {e}")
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
            print(f"⚠️ 失败文件中没有 'oid' 列，当前列: {list(df.columns)}")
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

# ================= 测试数据结构 ================= #
print("="*50)
print("测试OID数据结构...")
test_oids = [29000, 29500, 30000, 31000]

for test_oid in test_oids:
    try:
        r = session.get(URL, params={"oid": test_oid}, timeout=12)
        if r.status_code == 200:
            result = r.json()
            if "data" in result and result["data"]:
                data = result["data"]
                print(f"\nOID {test_oid} 数据结构:")
                print(f"类型: {type(data)}")
                if isinstance(data, dict):
                    print(f"Keys: {list(data.keys())}")
                    if "type" in data:
                        print(f"type字段值: {data['type']}")
                else:
                    print(f"数据: {str(data)[:200]}")
            else:
                print(f"\nOID {test_oid}: 没有data字段或data为空")
    except Exception as e:
        print(f"\nOID {test_oid} 测试失败: {e}")

print("\n" + "="*50)
print("开始正式采集...")
print("="*50)

failed_oids = []
total_saved = 0

# ================= 第一轮采集 ================= #

for batch_start in range(START_OID, END_OID, BATCH_SIZE):
    batch_end = min(batch_start + BATCH_SIZE, END_OID)
    
    print(f"\n📦 处理批次: {batch_start} - {batch_end}")
    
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
                total_saved += 1
    
    if batch_rows:
        append_to_csv(batch_rows)
        print(f"✅ 批次 {batch_start}-{batch_end} 完成，获取到 {len(batch_rows)} 条数据并安全写入")
    else:
        print(f"❌ 批次 {batch_start}-{batch_end} 没有获取到数据")
    
    if batch_failed:
        failed_oids.extend(batch_failed)
        print(f"⚠️ 本批次失败 {len(batch_failed)} 个OID")
    
    time.sleep(1)

# 保存失败OID（第一轮）
if failed_oids:
    print(f"\n正在保存失败OID到: {FAILED_FILE}")
    pd.DataFrame({"oid": failed_oids}).to_excel(FAILED_FILE, index=False)
    if os.path.exists(FAILED_FILE):
        print(f"失败OID文件保存成功，大小: {os.path.getsize(FAILED_FILE)} 字节")

# 第一轮统计
print("\n" + "="*60)
print("第一轮采集完成统计：")
print(f"✅ 成功数据: {total_saved} 条")
print(f"❌ 失败OID: {len(failed_oids)} 个")
print(f"📁 数据文件: {os.path.exists(OUTPUT_FILE)}")
print(f"📁 失败文件: {os.path.exists(FAILED_FILE)}")
print("="*60)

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
        
        total_saved += len(retry_success)
        print(f"\n📊 最终统计：")
        print(f"  总成功数据: {total_saved} 条")
        print(f"  重试成功: {len(retry_success)} 条")
        print(f"  最终失败: {len(final_failed)} 个")
    else:
        print("ℹ️ 失败文件中没有OID数据，无需重试")
else:
    print(f"ℹ️ 没有失败OID文件，无需重试")

# ================= 最终检查 ================= #
print("\n" + "="*60)
print("最终检查：")
print(f"✅ 成功数据文件: {os.path.exists(OUTPUT_FILE)}")
if os.path.exists(OUTPUT_FILE):
    file_size = os.path.getsize(OUTPUT_FILE)
    print(f"  文件大小: {file_size/1024/1024:.2f} MB")
print(f"✅ 失败OID文件: {os.path.exists(FAILED_FILE)}")
if os.path.exists(FAILED_FILE):
    file_size = os.path.getsize(FAILED_FILE)
    print(f"  文件大小: {file_size/1024:.2f} KB")
    try:
        final_df = pd.read_excel(FAILED_FILE)
        print(f"  失败数量: {len(final_df)} 个")
    except:
        pass
print("="*60)

print("\n✅ 采集完成")
print(f"📁 成功数据保存: {OUTPUT_FILE}")
print(f"📊 总成功数据: {total_saved} 条")
if os.path.exists(FAILED_FILE):
    print(f"📁 最终失败OID: {FAILED_FILE}")
else:
    print("🎉 所有OID已全部提取成功！")