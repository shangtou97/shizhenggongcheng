import requests
import pandas as pd
from concurrent.futures import ThreadPoolExecutor, as_completed
from tqdm import tqdm
import time
import os
import threading

# ================= 统一配置区 ================= #

# 登录Token（从浏览器复制）
TOKEN = "Bearer eyJhbGciOiJIUzUxMiJ9.eyJsb2dpbl91c2VyX3NvdXJjZSI6IuacquefpSIsImxvZ2luX3VzZXJpZCI6MTIzMjYsImxvZ2luX3VzZXJfa2V5IjoiOTkwOWZhZDgtZmZhYy00MjQ4LThmNmUtMjVlYjZjMDY2MjM3In0.-fCCt4Z-QJNlZnt1XZbmdaQnrDyzRtFmgB4_LckEP4ge88y4_5LAnAWAc-xWMOWG3qnE6hdzTymuiJKS2K8BKg"

# 全局并发控制
THREADS = 25
MAX_RETRY = 3
MAX_FAILED_RETRY = 3

# 任务配置字典
TASKS = {
    "POINT": {
        "name": "管点数据",
        "url": "http://183.36.37.4:20017/point/getPointByOid",
        "start_oid": 469000,
        "end_oid": 570000,
        "batch_size": 20000,
        "output_file": r"E:\鄂州项目\管网测绘排查管点数据.csv",
        "failed_file": r"E:\鄂州项目\管点_失败OID.xlsx"
    },
    "LINE": {
        "name": "管线数据",
        "url": "http://183.36.37.4:20017/line/getLineByOid",
        "start_oid": 29000,
        "end_oid": 150000,
        "batch_size": 30000,
        "output_file": r"E:\鄂州项目\管网测绘排查管线数据.csv",
        "failed_file": r"E:\鄂州项目\管线_失败OID.xlsx"
    }
}

# ================= 初始化 ================= #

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

# ================= 核心逻辑 ================= #

def append_to_csv(data_list, output_file):
    """线程安全的批量追加写入 CSV，确保列结构干净对齐"""
    if not data_list:
        return
    df = pd.DataFrame(data_list)
    
    # 核心加固：如果文件已存在，强制对齐列名，避免脏数据扩展错位
    with csv_lock:
        file_exists = os.path.exists(output_file)
        if file_exists:
            try:
                existing_df = pd.read_csv(output_file, nrows=1, encoding='utf-8-sig')
                existing_cols = existing_df.columns.tolist()
                # 补全缺失的列，多余的列按原样排列，确保永远从A列顺序对齐
                df = df.reindex(columns=existing_cols)
            except Exception:
                pass
        df.to_csv(output_file, mode='a', index=False, header=not file_exists, encoding='utf-8-sig')

def is_valid_entity_data(row):
    """
    严格校验：过滤掉后台返回的错误提示信息（如 msg:发生错误，请联系管理员）
    确保只有正常的实体属性字典才会被接收
    """
    if not isinstance(row, dict) or len(row) == 0:
        return False
    
    # 如果包含错误提示的关键字或者code不为成功，则判定为无效数据
    error_keys = ["msg", "message", "error", "errmsg"]
    for k in error_keys:
        if k in row and row[k] is not None:
            val_str = str(row[k])
            if "发生错误" in val_str or "管理员" in val_str or "error" in val_str.lower():
                return False
                
    # 检查常见的后端统一返回包装结构（防止误把 {"code": 500, "msg": "..."} 当作数据）
    if "code" in row and row["code"] not in [200, "200", 0, "0"]:
        if "data" not in row:
            return False

    return True

def fetch(url, oid):
    """抓取单个OID，增加防错与清洗机制"""
    for i in range(MAX_RETRY):
        try:
            r = session.get(url, params={"oid": oid}, timeout=12)
            
            if r.status_code != 200:
                time.sleep(0.2)
                continue
            
            result = r.json()
            
            if isinstance(result, dict):
                # 兼容直接返回或者嵌套在 data 里的情况
                row = result.get("data", result)
                
                # 如果嵌套层里自带 code 且报错
                if isinstance(result, dict) and result.get("code") not in [200, "200", 0, "0", None]:
                    # 检查是不是真正的业务数据恰好带了code
                    if not is_valid_entity_data(row):
                        return "NOT_FOUND", oid

                if is_valid_entity_data(row):
                    row["oid"] = oid
                    return "SUCCESS", row
                elif row is None or row == {}:
                    return "NOT_FOUND", oid
                else:
                    # 命中了错误提示信息，视为该条数据异常或不存在
                    return "NOT_FOUND", oid
            
            time.sleep(0.2)
            
        except Exception:
            time.sleep(0.5)
            
    return "FAILED", oid

def retry_failed_oids(task_name, url, failed_oids, output_file):
    """统一重试逻辑"""
    if not failed_oids:
        return [], []
    
    print(f"\n[{task_name}] 🔄 开始重试 {len(failed_oids)} 个失败的OID...")
    all_retry_success = []
    current_failed = failed_oids.copy()
    
    for round_num in range(1, MAX_FAILED_RETRY + 1):
        if not current_failed:
            break
            
        print(f"[{task_name}] 📌 第 {round_num} 轮重试，剩余 {len(current_failed)} 个")
        
        batch_success = []
        still_failed = []
        
        with ThreadPoolExecutor(max_workers=THREADS) as executor:
            futures = {executor.submit(fetch, url, oid): oid for oid in current_failed}
            for future in tqdm(as_completed(futures), total=len(futures), desc=f"重试第{round_num}轮"):
                oid = futures[future]
                status, data = future.result()
                
                if status == "SUCCESS":
                    batch_success.append(data)
                elif status == "FAILED":
                    still_failed.append(oid)
                    
        if batch_success:
            append_to_csv(batch_success, output_file)
            all_retry_success.extend(batch_success)
            print(f"  ✅ 成功找回 {len(batch_success)} 条")
            
        current_failed = still_failed
        
        if current_failed and round_num < MAX_FAILED_RETRY:
            time.sleep(3)
            
    return all_retry_success, current_failed

def run_task(task_key, config):
    """执行单个采集任务"""
    task_name = config["name"]
    url = config["url"]
    start_oid = config["start_oid"]
    end_oid = config["end_oid"]
    batch_size = config["batch_size"]
    output_file = config["output_file"]
    failed_file = config["failed_file"]
    
    print(f"\n{'='*60}")
    print(f"🚀 开始采集 [{task_name}] | 范围: {start_oid} - {end_oid}")
    print(f"{'='*60}")
    
    total_success = 0
    total_not_found = 0
    failed_oids = []

    # 第一轮采集
    for batch_start in range(start_oid, end_oid, batch_size):
        batch_end = min(batch_start + batch_size, end_oid)
        print(f"\n📦 处理批次: {batch_start} - {batch_end}")
        
        batch_rows = []
        batch_failed = []
        
        with ThreadPoolExecutor(max_workers=THREADS) as executor:
            futures = {executor.submit(fetch, url, oid): oid for oid in range(batch_start, batch_end)}
            
            for future in tqdm(as_completed(futures), total=len(futures), desc=f"OID {batch_start}-{batch_end}"):
                oid = futures[future]
                status, data = future.result()
                
                if status == "SUCCESS":
                    batch_rows.append(data)
                elif status == "FAILED":
                    batch_failed.append(oid)
                elif status == "NOT_FOUND":
                    total_not_found += 1

        if batch_rows:
            append_to_csv(batch_rows, output_file)
            total_success += len(batch_rows)
            print(f"✅ 批次完成，获取并写入 {len(batch_rows)} 条数据")
            
        if batch_failed:
            failed_oids.extend(batch_failed)
            print(f"⚠️ 本批次网络请求失败 {len(batch_failed)} 个OID")
            
        time.sleep(0.5)
        
    print(f"\n[{task_name}] 第一轮采集结束：成功 {total_success} 条 | 确无数据/错误拦截 {total_not_found} 条 | 请求失败 {len(failed_oids)} 个")

    if os.path.exists(failed_file):
        try:
            old_failed_df = pd.read_excel(failed_file)
            if "oid" in old_failed_df.columns:
                old_failed_oids = old_failed_df["oid"].tolist()
                failed_oids = list(set(failed_oids + old_failed_oids))
                print(f"📂 发现历史失败记录，已合并。共计待重试 OID: {len(failed_oids)} 个")
        except Exception as e:
            print(f"❌ 读取历史失败文件出错: {e}")

    if failed_oids:
        retry_success, final_failed = retry_failed_oids(task_name, url, failed_oids, output_file)
        total_success += len(retry_success)
        
        if final_failed:
            pd.DataFrame({"oid": final_failed}).to_excel(failed_file, index=False)
            print(f"💾 仍有 {len(final_failed)} 个失败，已保存至: {failed_file}")
        else:
            if os.path.exists(failed_file):
                os.remove(failed_file)
            print(f"🎉 失败的OID已全部重试成功！")
    else:
        print(f"🎉 没有请求失败的OID，无需重试！")
        
    print(f"\n[{task_name}] ✅ 最终统计：共入库有效数据 {total_success} 条！")
    return total_success

# ================= 主程序执行入口 ================= #
if __name__ == "__main__":
    print("🌟 开始执行管网测绘数据全面排查脚本 🌟")
    
    # 1. 执行管点任务
    run_task("POINT", TASKS["POINT"])
    
    # 2. 执行管线任务
    run_task("LINE", TASKS["LINE"])
    
    print("\n" + "="*60)
    print("✅ 所有任务执行完毕！")
    print(f"📁 管点文件: {TASKS['POINT']['output_file']}")
    print(f"📁 管线文件: {TASKS['LINE']['output_file']}")
    print("="*60)