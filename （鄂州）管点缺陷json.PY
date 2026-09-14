# -*- coding: utf-8 -*-
"""
单井缺陷 JSON 探测工具（低并发安全限速版）
"""
import os
import json
import asyncio
import aiohttp
from datetime import datetime

# ================= 只需改这里 ================= #
TARGET_WELL_NO = "E01011157"    # ← 目标井号 (surveyNo)
START_OID = 100                 # ← 搜索 FID 范围起点
END_OID   = 50000               # ← 搜索 FID 范围终点
MAX_CONCURRENT = 25             # ← 严格控制低并发（防封禁）
REQUEST_TIMEOUT = 3            # ← 请求超时时间（秒）
# ============================================== #

BASE_HOST = "http://183.36.37.4:20017"
POINT_URL = f"{BASE_HOST}/defect/getDefectPointByOid"

TOKEN = "Bearer eyJhbGciOiJIUzUxMiJ9.eyJsb2dpbl91c2VyX3NvdXJjZSI6IuacquefpSIsImxvZ2luX3VzZXJpZCI6MTIzMjYsImxvZ2luX3VzZXJfa2V5IjoiNDJkOTIxNTAtMDU1MS00ZTRjLWEzY2ItNmRhNGIxODg5OWFjIn0.m8wIYXTtGXIS8HxJ8u4fiVfejUEWQwub_B_lxgz-ZJgvtwN0JBL8dNQTwLH_N6nZ2Zhl1PU2pUDuFpsLYkIntg"

SNAPSHOT_DIR = r"E:\鄂州项目\well_defect_snapshots"
DIFF_DIR     = r"E:\鄂州项目\well_defect_diffs"
MASTER_CACHE_FILE = os.path.join(SNAPSHOT_DIR, f"master_cache_{START_OID}_{END_OID}.json")

headers = {
    "Accept-Encoding": "gzip",
    "User-Agent": "okhttp/4.10.0",
    "coordinate": '{"lng":"114.836135","lat":"30.42347"}',
    "projectId": "ezhou",
    "source": "app",
    "Authorization": TOKEN,
    "Host": "183.36.37.4:20017",
    "Connection": "Keep-Alive",
}

os.makedirs(SNAPSHOT_DIR, exist_ok=True)
os.makedirs(DIFF_DIR, exist_ok=True)

async def test_connection_jump(start_oid, end_oid):
    print(f"\n[连通性测试] 正在设定范围内均匀跳跃测试 50 个 OID [{start_oid} ~ {end_oid}]...")
    total_range = end_oid - start_oid + 1
    step = max(1, total_range // 50)
    test_oids = [start_oid + i * step for i in range(50)]
    test_oids = [oid for oid in test_oids if oid <= end_oid]
    
    conn = aiohttp.TCPConnector(limit=10, keepalive_timeout=10)
    success_count = 0
    data_returned_count = 0
    
    async with aiohttp.ClientSession(connector=conn) as session:
        for oid in test_oids:
            try:
                async with session.get(POINT_URL, params={"oid": oid}, headers=headers, timeout=5) as r:
                    if r.status == 200:
                        success_count += 1
                        res = await r.json()
                        if res.get("code") == 200 and res.get("data"):
                            data_returned_count += 1
            except Exception:
                pass
                
    print(f"[测试结果] 测试了 {len(test_oids)} 个点 | HTTP 200 响应: {success_count} 个 | 含有效数据返回: {data_returned_count} 个")
    if success_count == 0:
        print("[错误警告] 服务器无任何 HTTP 200 响应！")
        return False
    else:
        print("[连通性正常] 服务器连接成功，开始全范围扫描...\n")
        return True

async def fetch_single_oid_async(session, oid, semaphore, state, cache_data, total_count):
    async with semaphore:
        try:
            # 每次请求前微小延迟，保护服务器不被瞬时打垮
            await asyncio.sleep(0.05)
            async with session.get(POINT_URL, params={"oid": oid}, headers=headers, timeout=REQUEST_TIMEOUT) as r:
                state["completed"] += 1
                if state["completed"] % 500 == 0 or state["completed"] == total_count:
                    print(f"[下载进度] 已扫描: {state['completed']}/{total_count} | 有效实体缓存: {len(cache_data)}")
                    
                if r.status == 200:
                    res = await r.json()
                    if res.get("code") == 200 and res.get("data"):
                        cache_data[str(oid)] = res
        except Exception:
            state["completed"] += 1
            if state["completed"] % 500 == 0 or state["completed"] == total_count:
                print(f"[下载进度] 已扫描: {state['completed']}/{total_count} | 有效实体缓存: {len(cache_data)}")

async def download_full_range_to_cache(start_oid, end_oid):
    total_count = end_oid - start_oid + 1
    print(f"[缓存构建] 开始全范围扫描 [{start_oid} ~ {end_oid}] (共计 {total_count} 个)...")
    semaphore = asyncio.Semaphore(MAX_CONCURRENT)
    conn = aiohttp.TCPConnector(limit=MAX_CONCURRENT + 10, keepalive_timeout=30)
    
    cache_data = {}
    state = {"completed": 0}
    
    async with aiohttp.ClientSession(connector=conn) as session:
        tasks = [
            fetch_single_oid_async(session, oid, semaphore, state, cache_data, total_count)
            for oid in range(start_oid, end_oid + 1)
        ]
        await asyncio.gather(*tasks)
        
    with open(MASTER_CACHE_FILE, "w", encoding="utf-8") as f:
        json.dump(cache_data, f, ensure_ascii=False)
        
    print(f"[缓存构建完成] 成功缓存有效管点缺陷数据 {len(cache_data)} 条，已写入: {MASTER_CACHE_FILE}")
    return cache_data

def load_master_cache(start_oid, end_oid):
    if os.path.exists(MASTER_CACHE_FILE):
        print(f"[本地缓存] 正在加载主缓存文件: {os.path.basename(MASTER_CACHE_FILE)}...")
        try:
            with open(MASTER_CACHE_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                print(f"[本地缓存] 加载成功！包含 {len(data)} 条有效实体。")
                return data
        except Exception as e:
            print(f"[缓存警告] 主缓存文件损坏 ({e})，将重新下载...")
            
    return asyncio.run(download_full_range_to_cache(start_oid, end_oid))

def find_oid_in_cache(cache_data, well_no):
    print(f"[本地检索] 正在缓存中匹配井号 [{well_no}]...")
    for oid_str, res in cache_data.items():
        data = res.get("data") or {}
        point = data.get("point") or {}
        defect = data.get("defect") or {}
        
        p_surveyNo = str(point.get("surveyNo") or "")
        d_fromSurveyNo = str(defect.get("fromSurveyNo") or "")
        d_fromCode = str(defect.get("fromCode") or "")
        
        if (well_no in p_surveyNo or 
            well_no in d_fromSurveyNo or 
            well_no in d_fromCode):
            return int(oid_str), res
            
    return None, None

def find_latest_snapshot(oid):
    files = [f for f in os.listdir(SNAPSHOT_DIR)
             if f.startswith(f"{oid}_") and f.endswith(".json")]
    if not files:
        return None
    files.sort()
    return os.path.join(SNAPSHOT_DIR, files[-1])

def save_snapshot(oid, data):
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    fp = os.path.join(SNAPSHOT_DIR, f"{oid}_{ts}.json")
    with open(fp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    return fp

def flatten(obj, prefix="", out=None):
    if out is None:
        out = {}
    if isinstance(obj, dict):
        for k, v in obj.items():
            flatten(v, f"{prefix}.{k}" if prefix else k, out)
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            flatten(v, f"{prefix}[{i}]", out)
    else:
        out[prefix] = obj
    return out

def diff_snapshots(old_flat, new_flat):
    keys = set(old_flat) | set(new_flat)
    changes = []
    for k in sorted(keys):
        ov = old_flat.get(k, "<缺失>")
        nv = new_flat.get(k, "<缺失>")
        if ov != nv:
            changes.append((k, ov, nv))
    return changes

def save_diff_to_file(oid, changes):
    if not changes:
        return None
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    fp = os.path.join(DIFF_DIR, f"{oid}_diff_{ts}.txt")
    with open(fp, "w", encoding="utf-8") as f:
        f.write(f"oid = {oid}\n")
        f.write(f"时间 = {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write("=" * 60 + "\n")
        for k, ov, nv in changes:
            f.write(f"{k}\n")
            f.write(f"   旧: {ov}\n")
            f.write(f"   新: {nv}\n")
    return fp

def main():
    well_no = TARGET_WELL_NO

    print("=" * 70)
    print(f"目标井号: {well_no} | 全量搜索范围: {START_OID} ~ {END_OID}")
    print(f"执行时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 70)

    is_connected = asyncio.run(test_connection_jump(START_OID, END_OID))
    if not is_connected:
        input("\n连通性测试失败，按回车退出...")
        return

    cache_data = load_master_cache(START_OID, END_OID)

    oid, cached_result = find_oid_in_cache(cache_data, well_no)
    
    if not oid:
        print(f"[本地检索] 未能在当前缓存中找到井号 [{well_no}]。")
        user_input = input("如需手动输入 OID 或按回车退出: ").strip()
        if not user_input.isdigit():
            return
        oid = int(user_input)
        import requests
        r = requests.get(POINT_URL, params={"oid": oid}, headers=headers, timeout=15)
        result = r.json()
    else:
        print(f"[检索成功] 在本地缓存中瞬间匹配到 OID = {oid}，正在请求最新网络数据进行比对...")
        import requests
        r = requests.get(POINT_URL, params={"oid": oid}, headers=headers, timeout=15)
        result = r.json()
        
        if result.get("code") == 200 and result.get("data"):
            cache_data[str(oid)] = result
            with open(MASTER_CACHE_FILE, "w", encoding="utf-8") as f:
                json.dump(cache_data, f, ensure_ascii=False)

    code = result.get("code")
    msg  = result.get("msg")
    if code != 200 or not result.get("data"):
        print(f"[警告] 接口返回异常: code={code}, msg={msg}")
        print(json.dumps(result, ensure_ascii=False, indent=2))
        input("\n按回车退出...")
        return

    print("\n【完整 JSON】")
    print(json.dumps(result, ensure_ascii=False, indent=2))

    data = result.get("data") or {}
    defect = data.get("defect") or {}
    point  = data.get("point") or {}

    print("\n【关键字段速览】")
    print(f"  defect.fid          = {defect.get('fid')}   （匹配 OID = {oid}）")
    print(f"  defect.fromSurveyNo = {defect.get('fromSurveyNo')}")
    print(f"  defect.fromCode     = {defect.get('fromCode')}")
    print(f"  defect.wellDefect   = {defect.get('wellDefect')}   ← ★ 重点")
    print(f"  point.surveyNo      = {point.get('surveyNo')}")

    old_path = find_latest_snapshot(oid)
    changes = []
    if old_path:
        with open(old_path, "r", encoding="utf-8") as f:
            old_result = json.load(f)
        old_flat = flatten(old_result)
        new_flat = flatten(result)
        changes = diff_snapshots(old_flat, new_flat)

        print(f"\n【与上次快照对比】上次: {os.path.basename(old_path)}")
        if not changes:
            print("  （无变化）")
        else:
            print(f"  共 {len(changes)} 处变化：")
            for k, ov, nv in changes:
                print(f"  {k} -> 旧: {ov} | 新: {nv}")
    else:
        print("\n【与上次快照对比】这是第一次记录，无历史快照（已建立基线）")

    new_path = save_snapshot(oid, result)
    print(f"\n【快照已保存】{new_path}")

    if changes:
        diff_path = save_diff_to_file(oid, changes)
        if diff_path:
            print(f"【Diff 已保存】{diff_path}")

    input("\n按回车退出...")

if __name__ == "__main__":
    main()