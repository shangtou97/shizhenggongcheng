import requests
import pandas as pd
from concurrent.futures import ThreadPoolExecutor, as_completed
from tqdm import tqdm
import time
import os

# ================= 配置区 ================= #

URL = "http://183.36.37.4:20017/defect/getDefectByOid"

START_OID = 1   #起始
END_OID = 20000

THREADS = 30
BATCH_SIZE = 4000
MAX_RETRY = 3

OUTPUT_FILE = r"E:\学习资料1\PythonApplication3\PythonApplication3\逆坡数据3.31\管网测绘排查逆坡数据.csv"
FAILED_FILE = r"E:\学习资料1\PythonApplication3\PythonApplication3\逆坡数据3.31\失败OID.csv"

# 登录Token（从浏览器复制）
TOKEN = "Bearer eyJhbGciOiJIUzUxMiJ9.eyJsb2dpbl91c2VyX3NvdXJjZSI6IuacquefpSIsImxvZ2luX3VzZXJpZCI6MTIzMjYsImxvZ2luX3VzZXJfa2V5IjoiMzZmZWZmNWMtMTIwMy00YzcwLTk4ZGEtOTkzMTZlMTA1NjU2In0.M0wAW-7pAcMsVrSvi8u4VBLk5Jm2NK704F0mgiMwib38gGmYyA0x5ya3bth-mfGAQ9pcF-wtwjJajOJ75vJpYQ"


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


def fetch(oid):
    """抓取单个OID"""

    for i in range(MAX_RETRY):

        try:

            r = session.get(URL, params={"oid": oid}, timeout=6)

            if r.status_code != 200:

                continue

            result = r.json()

            if "data" in result and result["data"]:

                row = result["data"]
                row["oid"] = oid

                return row

            return None

        except:

            time.sleep(0.5)

    return "FAILED"


def save_to_excel(data):
    # 添加调试信息
    print(f"save_to_excel 被调用，数据条数: {len(data)}")
    print(f"尝试保存到: {OUTPUT_FILE}")
    
    df = pd.DataFrame(data)

    if not os.path.exists(OUTPUT_FILE):

        df.to_excel(OUTPUT_FILE, index=False)
        print(f"创建新文件并保存 {len(df)} 条数据")

    else:

        old = pd.read_excel(OUTPUT_FILE)

        df = pd.concat([old, df])

        df.to_excel(OUTPUT_FILE, index=False)
        print(f"追加保存 {len(df)} 条数据到现有文件")
    
    # 检查文件是否真的创建了
    if os.path.exists(OUTPUT_FILE):
        print(f"文件保存成功，大小: {os.path.getsize(OUTPUT_FILE)} 字节")
    else:
        print(f"文件保存失败，文件未创建")


failed_oids = []

# ================= 主程序 ================= #

print(f"开始采集 OID {START_OID} 到 {END_OID}")
total_success = 0

for batch_start in range(START_OID, END_OID, BATCH_SIZE):

    batch_end = min(batch_start + BATCH_SIZE, END_OID)
    print(f"\n处理批次: {batch_start} - {batch_end}")

    batch_rows = []

    with ThreadPoolExecutor(max_workers=THREADS) as executor:

        futures = {executor.submit(fetch, oid): oid for oid in range(batch_start, batch_end)}

        for future in tqdm(as_completed(futures), total=len(futures),
                           desc=f"OID {batch_start}-{batch_end}"):

            oid = futures[future]

            result = future.result()

            if result == "FAILED":

                failed_oids.append(oid)

            elif result:

                batch_rows.append(result)

    print(f"本批次获取到 {len(batch_rows)} 条有效数据")
    total_success += len(batch_rows)

    if batch_rows:

        save_to_excel(batch_rows)

    time.sleep(1)

# 保存失败OID
print(f"\n总共成功数据: {total_success} 条")
print(f"总共失败OID: {len(failed_oids)} 条")

if failed_oids:
    print(f"正在保存失败OID到: {FAILED_FILE}")
    pd.DataFrame({"oid": failed_oids}).to_excel(FAILED_FILE, index=False)
    if os.path.exists(FAILED_FILE):
        print(f"失败OID文件保存成功，大小: {os.path.getsize(FAILED_FILE)} 字节")

# 最终检查
print("\n" + "="*50)
print("最终检查：")
print(f"成功数据文件是否存在: {os.path.exists(OUTPUT_FILE)}")
print(f"失败OID文件是否存在: {os.path.exists(FAILED_FILE)}")
print("="*50)

print("采集完成")
print("成功数据保存:", OUTPUT_FILE)
print("失败OID数量:", len(failed_oids))