# -*- coding: utf-8 -*-
"""
管点缺陷采集（四阶段解耦版）
阶段1：多线程 requests 抓取所有 oid → 原始 JSON 落 _raw_oids.jsonl
阶段2：本地解析 JSON → 分区块 + 分缺陷类别写 Excel（每 1000 条一个文件）+ 图片清单
阶段3：读图片清单，异步批量下载图片（需用户确认）
阶段4：询问是否嵌入图片 → 把图片嵌入 Excel（需用户确认）

分流规则：
  defectType = 4  → 雨水箅缺陷（inletDefect 6位）→ 雨水箅文件
  defectType 其它（3/5/未知）→ 全部归入井缺陷文件

启动时可选：
  1) 重新爬取
  2) 读取本地 _raw_oids.jsonl（跳过阶段1，直接从阶段2开始）
  3) 退出

Excel 列：
  优先级列（通用 + 缺陷列 + 混接列 + 图片列）+ 完整 JSON 展平字段
"""
import warnings
warnings.filterwarnings("ignore")

import asyncio
import aiohttp
import aiofiles
import pandas as pd
import requests
from tqdm import tqdm
import time, os, re, signal, threading, json, sys
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage
import hashlib

# ================= 配置 ================= #
POINT_URL = "http://zd.ecovista.com.cn:20017/defect/getDefectPointByOid"

START_OID = 100
END_OID   = 75000

FETCH_THREADS     = 25
MAX_RETRY         = 3
MAX_FAILED_RETRY  = 3
REQUEST_TIMEOUT   = 12

IMG_CONCURRENCY   = 300
IMG_TIMEOUT       = 15

MAX_RECORDS_PER_FILE = 5000
BATCH_SIZE = 20000
IMG_BUF_SIZE = 2000
RAW_BUF_SIZE = 5000
DONE_BUF_SIZE = 10000

OUTPUT_DIR     = r"E:\鄂州项目\管点缺陷\管点缺陷_解码表"
PHOTO_BASE_DIR = r"E:\鄂州项目\管点缺陷\管点缺陷_解码表\images"
DONE_FILE      = os.path.join(OUTPUT_DIR, "_done_oids.txt")
RAW_JSONL      = os.path.join(OUTPUT_DIR, "_raw_oids.jsonl")
IMG_LIST_FILE  = os.path.join(OUTPUT_DIR, "_image_tasks.jsonl")
FAILED_FILE    = os.path.join(OUTPUT_DIR, "_failed_oids.xlsx")

IMAGE_BASE_URL = "http://ezhou.ecovista.com.cn"

EXCEL_IMAGE_WIDTH  = 200
EXCEL_IMAGE_HEIGHT = 150

TOKEN = "Bearer eyJhbGciOiJIUzUxMiJ9.eyJsb2dpbl91c2VyX3NvdXJjZSI6IuacquefpSIsImxvZ2luX3VzZXJpZCI6MTIzMjYsImxvZ2luX3VzZXJfa2V5IjoiYTQ3MmU2MTctN2I3MS00MDBiLTg2ZmYtYTQ0NzU4ZTE2ZDEzIn0._3F0xQhx9GJXvRat6wqj6I_HTKYY-VrvGp3srACipwIehZODHZFCSdrQTWBqRyFMYVzJXgH3amEtkBgdWsa6Cw"

# ================= 井缺陷 ================= #
WELL_DEFECT_MAP = [
    {"field": "井盖被埋",           "values": {"9": "未调查", "0": "否", "1": "是"}},
    {"field": "井盖丢失",           "values": {"9": "未调查", "0": "否", "1": "是"}},
    {"field": "井盖错盖",           "values": {"9": "未调查", "0": "否", "1": "是"}},
    {"field": "井盖破损",           "values": {"9": "未调查", "0": "否", "1": "是"}},
    {"field": "井框破损",           "values": {"9": "未调查", "0": "否", "1": "是"}},
    {"field": "防坠网破损或缺失",   "values": {"9": "未调查", "0": "否", "1": "是"}},
    {"field": "抹面脱落",           "values": {"9": "未调查", "0": "否", "1": "是"}},
    {"field": "爬梯缺损",           "values": {"9": "未调查", "0": "否", "1": "是"}},
    {"field": "井壁泥垢",           "values": {"9": "未调查", "0": "否", "1": "是"}},
    {"field": "井底沉积",           "values": {"9": "未调查", "0": "否", "1": "是"}},
    {"field": "井壁裂缝",           "values": {"9": "未调查", "0": "无", "1": "一级", "2": "二级", "3": "三级", "4": "四级"}},
    {"field": "井壁渗漏",           "values": {"9": "未调查", "0": "无", "1": "一级", "2": "二级", "3": "三级", "4": "四级"}},
    {"field": "井框突出或凹陷",     "values": {"9": "未调查", "0": "否", "1": "突出", "2": "凹陷"}},
    {"field": "井盖标识",           "values": {"9": "未调查", "0": "雨", "1": "污", "2": "其他"}},
    {"field": "井框松动",           "values": {"9": "未调查", "0": "否", "1": "是"}},
    {"field": "接口密封失效",       "values": {"9": "未调查", "0": "良好", "1": "失效"}},
    {"field": "插销断裂缺失",       "values": {"9": "未调查", "0": "否", "1": "是"}},
    {"field": "井筒变形",           "values": {"9": "未调查", "0": "否", "1": "是"}},
]

# ================= 雨水箅缺陷 ================= #
INLET_DEFECT_MAP = [
    {"field": "箅子被埋", "values": {"9": "未调查", "0": "否", "1": "是"}},
    {"field": "箅子丢失", "values": {"9": "未调查", "0": "否", "1": "是"}},
    {"field": "箅子破损", "values": {"9": "未调查", "0": "否", "1": "是"}},
    {"field": "箅底沉积", "values": {"9": "未调查", "0": "否", "1": "是"}},
    {"field": "箅壁裂缝", "values": {"9": "未调查", "0": "无", "1": "一级", "2": "二级", "3": "三级", "4": "四级"}},
    {"field": "箅壁渗漏", "values": {"9": "未调查", "0": "无", "1": "一级", "2": "二级", "3": "三级", "4": "四级"}},
]


# ================= 分流 ================= #
def get_output_category(defect_type):
    if defect_type == 4:
        return "雨水箅缺陷"
    return "井缺陷"


# ================= 列定义 ================= #
COMMON_COLS = [
    "查询oid", "区块", "井号", "管点属性", "管点类型",
    "缺陷类型码", "缺陷类别", "采集时间",
    "defect.wellDefect", "defect.inletDefect",
]

WELL_DEFECT_COLS = [item["field"] for item in WELL_DEFECT_MAP]
INLET_DEFECT_COLS = [item["field"] for item in INLET_DEFECT_MAP]
MIXING_COLS = ["混接类型", "混接状态"]
TAIL_COLS = ["图片数量", "图片路径"]


def get_priority_cols(category):
    if category == "雨水箅缺陷":
        return COMMON_COLS + INLET_DEFECT_COLS + TAIL_COLS
    else:
        return COMMON_COLS + WELL_DEFECT_COLS + MIXING_COLS + TAIL_COLS


os.makedirs(OUTPUT_DIR, exist_ok=True)
os.makedirs(PHOTO_BASE_DIR, exist_ok=True)

running = True


def signal_handler(sig, frame):
    global running
    print("\n检测到 Ctrl+C，正在停止...")
    running = False


signal.signal(signal.SIGINT, signal_handler)


# ============================================================
# 通用缓冲
# ============================================================

_raw_buf = []
_raw_buf_lock = threading.Lock()


def dump_raw(oid, data):
    line = json.dumps({"oid": oid, "data": data}, ensure_ascii=False)
    with _raw_buf_lock:
        _raw_buf.append(line)
        if len(_raw_buf) >= RAW_BUF_SIZE:
            _flush_raw_locked()


def _flush_raw_locked():
    if not _raw_buf:
        return
    with open(RAW_JSONL, "a", encoding="utf-8") as f:
        f.write("\n".join(_raw_buf) + "\n")
    _raw_buf.clear()


def flush_raw():
    with _raw_buf_lock:
        _flush_raw_locked()


_img_buf = []
_img_buf_lock = threading.Lock()


def write_img_task(item):
    with _img_buf_lock:
        _img_buf.append(item)
        if len(_img_buf) >= IMG_BUF_SIZE:
            _flush_img_buf_locked()


def _flush_img_buf_locked():
    if not _img_buf:
        return
    with open(IMG_LIST_FILE, "a", encoding="utf-8") as f:
        f.write("\n".join(json.dumps(x, ensure_ascii=False) for x in _img_buf) + "\n")
    _img_buf.clear()


def flush_img_buf():
    with _img_buf_lock:
        _flush_img_buf_locked()


_done_buffer = []
_done_lock = threading.Lock()


def mark_done(oid):
    with _done_lock:
        _done_buffer.append(oid)
        if len(_done_buffer) >= DONE_BUF_SIZE:
            with open(DONE_FILE, "a") as f:
                f.write("\n".join(str(x) for x in _done_buffer) + "\n")
            _done_buffer.clear()


def flush_done_buffer():
    with _done_lock:
        if _done_buffer:
            with open(DONE_FILE, "a") as f:
                f.write("\n".join(str(x) for x in _done_buffer) + "\n")
            _done_buffer.clear()


def load_done():
    if not os.path.exists(DONE_FILE):
        return set()
    s = set()
    with open(DONE_FILE, "r") as f:
        for line in f:
            line = line.strip()
            if line.isdigit():
                s.add(int(line))
    return s


def safe_name(s):
    return re.sub(r'[\\/*?:"<>|]', '_', str(s))


def get_block_photo_dir(block_code):
    d = os.path.join(PHOTO_BASE_DIR, safe_name(block_code))
    os.makedirs(d, exist_ok=True)
    return d


def get_block_file_path(block_code, file_idx, category=""):
    base = f"管点缺陷_{safe_name(block_code)}"
    if category:
        base = f"{base}_{safe_name(category)}"
    fname = f"{base}.xlsx" if file_idx == 0 else f"{base}_{file_idx + 1}.xlsx"
    return os.path.join(OUTPUT_DIR, fname)


def decode_well_defect(wd):
    result = {}
    if not wd or not isinstance(wd, str):
        for item in WELL_DEFECT_MAP:
            result[item["field"]] = ""
        return result
    wd = wd.strip()
    for i, item in enumerate(WELL_DEFECT_MAP):
        if i < len(wd):
            ch = wd[i]
            result[item["field"]] = item["values"].get(ch, f"未知({ch})")
        else:
            result[item["field"]] = ""
    return result


def decode_inlet_defect(idf):
    result = {}
    if not idf or not isinstance(idf, str):
        for item in INLET_DEFECT_MAP:
            result[item["field"]] = ""
        return result
    idf = idf.strip()
    for i, item in enumerate(INLET_DEFECT_MAP):
        if i < len(idf):
            ch = idf[i]
            result[item["field"]] = item["values"].get(ch, f"未知({ch})")
        else:
            result[item["field"]] = ""
    return result


def flatten(prefix, obj, out):
    if isinstance(obj, dict):
        for k, v in obj.items():
            flatten(f"{prefix}.{k}" if prefix else k, v, out)
    else:
        out[prefix] = obj


def build_row_for_category(row, category):
    """
    按类别返回：优先列在前 + 其余所有字段追加到末尾。
    缺的优先列补空字符串。保证每行列结构与表头一致。
    """
    out = {}
    for c in get_priority_cols(category):
        out[c] = row.get(c, "")
    for k, v in row.items():
        if k not in out:
            out[k] = v
    return out


HEADERS = {
    "Accept-Encoding": "gzip",
    "User-Agent": "okhttp/4.10.0",
    "coordinate": '{"lng":"114.836135","lat":"30.42347"}',
    "projectId": "ezhou",
    "source": "app",
    "Authorization": TOKEN,
    "Host": "zd.ecovista.com.cn:20017",
    "Connection": "Keep-Alive",
}

IMG_HEADERS = {
    "Authorization": TOKEN,
    "projectId": "ezhou",
    "User-Agent": "Mozilla/5.0",
}

session = requests.Session()
session.headers.update(HEADERS)
adapter = requests.adapters.HTTPAdapter(
    pool_connections=FETCH_THREADS,
    pool_maxsize=FETCH_THREADS,
    max_retries=0,
    pool_block=False,
)
session.mount("http://", adapter)
session.mount("https://", adapter)


# ============================================================
# 阶段 1：抓取
# ============================================================

def fetch_one_sync(oid):
    if not running:
        return None

    for _ in range(MAX_RETRY):
        try:
            r = session.get(POINT_URL, params={"oid": oid},
                            timeout=REQUEST_TIMEOUT)
            if r.status_code != 200:
                time.sleep(0.1)
                continue

            j = r.json()
            if not isinstance(j, dict) or j.get("code") != 200 or not j.get("data"):
                return ("EMPTY", oid)

            return ("OK", oid, j["data"])

        except Exception:
            time.sleep(0.1)
            continue

    return ("FAIL", oid)


def stage1_fetch_sync():
    global running
    print("\n" + "=" * 60)
    print("【阶段 1】抓取原始 JSON（多线程）")
    print("=" * 60)

    done_oids = load_done()
    print(f"断点续跑: 已完成 {len(done_oids)} 个 oid")

    all_oids = [oid for oid in range(START_OID, END_OID) if oid not in done_oids]
    total = len(all_oids)
    print(f"待处理: {total} 个 oid\n")
    if total == 0:
        print("阶段 1 无需处理")
        return

    t_start = time.time()
    success_count = 0
    empty_count = 0
    fail_count = 0
    failed_oids = []

    for bstart in range(0, total, BATCH_SIZE):
        if not running:
            break
        batch = all_oids[bstart:bstart + BATCH_SIZE]
        print(f"\n>>> 批次 {bstart} - {bstart + len(batch) - 1}（{len(batch)}）")
        t0 = time.time()

        with ThreadPoolExecutor(max_workers=FETCH_THREADS) as executor:
            futures = {executor.submit(fetch_one_sync, oid): oid for oid in batch}

            for future in tqdm(as_completed(futures), total=len(futures),
                               desc=f"抓取 {bstart}", ncols=100, mininterval=2.0):
                res = future.result()
                if res is None:
                    continue
                status = res[0]
                if status == "OK":
                    _, oid, data = res
                    dump_raw(oid, data)
                    success_count += 1
                    mark_done(oid)
                elif status == "EMPTY":
                    empty_count += 1
                    mark_done(res[1])
                elif status == "FAIL":
                    fail_count += 1
                    failed_oids.append(res[1])

        elapsed = time.time() - t0
        rate = len(batch) / elapsed if elapsed > 0 else 0
        print(f">>> 批次 {elapsed:.1f}s，速度 {rate:.0f} oid/s")

        flush_raw()
        flush_done_buffer()

    flush_raw()
    flush_done_buffer()

    if failed_oids and running:
        print(f"\n🔄 开始重试 {len(failed_oids)} 个失败的 OID...")
        current_failed = failed_oids.copy()
        for round_num in range(1, MAX_FAILED_RETRY + 1):
            if not current_failed or not running:
                break
            print(f"📌 第 {round_num} 轮重试，剩余 {len(current_failed)} 个")

            still_failed = []
            with ThreadPoolExecutor(max_workers=FETCH_THREADS) as executor:
                futures = {executor.submit(fetch_one_sync, oid): oid for oid in current_failed}
                for future in tqdm(as_completed(futures), total=len(futures),
                                   desc=f"重试第{round_num}轮", ncols=100):
                    oid = futures[future]
                    res = future.result()
                    if res is None:
                        continue
                    status = res[0]
                    if status == "OK":
                        _, _, data = res
                        dump_raw(oid, data)
                        success_count += 1
                        mark_done(oid)
                    elif status == "EMPTY":
                        empty_count += 1
                        mark_done(oid)
                    elif status == "FAIL":
                        still_failed.append(oid)

            flush_raw()
            flush_done_buffer()
            current_failed = still_failed
            if current_failed and round_num < MAX_FAILED_RETRY:
                time.sleep(3)

        if current_failed:
            pd.DataFrame({"oid": current_failed}).to_excel(FAILED_FILE, index=False)
            print(f"💾 仍有 {len(current_failed)} 个失败，已保存至: {FAILED_FILE}")
        else:
            if os.path.exists(FAILED_FILE):
                os.remove(FAILED_FILE)
            print(f"🎉 失败的 OID 已全部重试成功！")

    flush_raw()
    flush_done_buffer()

    total_elapsed = time.time() - t_start
    print("\n" + "=" * 60)
    print("【阶段 1】完成")
    print("=" * 60)
    print(f"成功: {success_count}  空: {empty_count}  失败: {fail_count}")
    print(f"耗时: {total_elapsed:.1f}s  速度: {total / total_elapsed:.0f} oid/s")
    print("=" * 60)


# ============================================================
# 阶段 2：解析
# ============================================================

def flush_one_block(block_key, block_dfs, block_file_index):
    rows = block_dfs[block_key]
    if not rows:
        return 0
    idx = block_file_index[block_key]
    block_code, category = block_key
    fp = get_block_file_path(block_code, idx, category)

    # 每行按"优先列 + 其余字段"整理（保留全部 JSON 字段）
    normalized = [build_row_for_category(r, category) for r in rows]

    # 合并所有行出现过的列：优先列在前，其余按首次出现顺序追加
    priority = get_priority_cols(category)
    all_cols = list(priority)
    seen = set(priority)
    for r in normalized:
        for k in r.keys():
            if k not in seen:
                all_cols.append(k)
                seen.add(k)

    df = pd.DataFrame(normalized, columns=all_cols)
    df = df.fillna("")

    df.to_excel(fp, index=False, engine="openpyxl")
    block_file_index[block_key] = idx + 1
    n = len(rows)
    rows.clear()
    return n


def stage2_parse():
    print("\n" + "=" * 60)
    print("【阶段 2】本地解析 JSON → 分区块 + 分缺陷类别写 Excel")
    print("=" * 60)

    if not os.path.exists(RAW_JSONL):
        print(f"没有原始 JSON 文件: {RAW_JSONL}")
        return

    if os.path.exists(IMG_LIST_FILE):
        os.remove(IMG_LIST_FILE)

    block_dfs = defaultdict(list)
    block_file_index = defaultdict(int)

    seen_oids = set()
    total = 0
    dup = 0
    type_counter = defaultdict(int)

    with open(RAW_JSONL, "r", encoding="utf-8") as f:
        for line in tqdm(f, desc="解析", ncols=100, mininterval=1.0):
            line = line.strip()
            if not line:
                continue
            try:
                obj = json.loads(line)
            except Exception:
                continue

            oid = obj.get("oid")
            data = obj.get("data")
            if oid is None or not isinstance(data, dict):
                continue

            if oid in seen_oids:
                dup += 1
                continue
            seen_oids.add(oid)

            defect = data.get("defect") or {}
            point  = data.get("point") or {}
            block_code = point.get("zoneCode") or defect.get("fromCode") or "未分类"

            defect_type = defect.get("defectType")
            out_category = get_output_category(defect_type)
            type_counter[out_category] += 1

            row = {
                "查询oid": oid,
                "区块": block_code,
                "井号": defect.get("fromSurveyNo") or point.get("surveyNo"),
                "管点属性": point.get("pointProperty"),
                "管点类型": point.get("pointType"),
                "缺陷类型码": defect_type,
                "缺陷类别": out_category,
                "采集时间": time.strftime("%Y-%m-%d %H:%M:%S"),
            }
            # 展平全部字段（保证完整 JSON 落表）
            flat = {}
            flatten("defect", defect, flat)
            flatten("point", point, flat)
            row.update(flat)

            if out_category == "雨水箅缺陷":
                row.update(decode_inlet_defect(defect.get("inletDefect")))
            else:
                if defect.get("wellDefect"):
                    row.update(decode_well_defect(defect.get("wellDefect")))
                else:
                    for item in WELL_DEFECT_MAP:
                        row[item["field"]] = ""
                if defect.get("mixingType"):
                    row["混接类型"] = defect.get("mixingType")
                if defect.get("mixingStatusDefinitionDescription"):
                    row["混接状态"] = defect.get("mixingStatusDefinitionDescription")

            # 图片任务
            img_names = []
            for i in range(1, 5):
                p = defect.get(f"uploadPath{i}")
                if p and isinstance(p, str) and p.strip():
                    url = f"{IMAGE_BASE_URL}/{p.lstrip('/')}"
                    fname = f"{oid}_d{i}.jpg"
                    img_names.append(fname)
                    write_img_task({
                        "url": url, "oid": oid, "idx": i,
                        "block": block_code, "fname": fname
                    })
            row["图片数量"] = len(img_names)
            row["图片路径"] = ";".join(img_names)

            bucket_key = (block_code, out_category)
            block_dfs[bucket_key].append(row)
            total += 1

            if len(block_dfs[bucket_key]) >= MAX_RECORDS_PER_FILE:
                flush_one_block(bucket_key, block_dfs, block_file_index)

    for bucket_key in list(block_dfs.keys()):
        flush_one_block(bucket_key, block_dfs, block_file_index)

    flush_img_buf()

    print(f"\n【阶段 2】完成，共解析 {total} 条（去重跳过 {dup} 条）")
    print(f"生成 Excel 文件数: {sum(block_file_index.values())}")
    print("各缺陷类别统计：")
    for cat, cnt in sorted(type_counter.items(), key=lambda x: -x[1]):
        print(f"  {cat}: {cnt}")


# ============================================================
# 阶段 3：下载图片
# ============================================================

async def img_download_worker(session_async, queue, sem, pbar, stats):
    while True:
        item = await queue.get()
        if item is None:
            queue.task_done()
            break
        url, block_code, fname = item
        try:
            res = await download_one(session_async, url, block_code, fname, sem)
            if res:
                stats["ok"] += 1
            else:
                stats["fail"] += 1
        except Exception:
            stats["fail"] += 1
        finally:
            pbar.update(1)
            queue.task_done()


async def download_one(session_async, url, block_code, fname, sem):
    if not url or not running:
        return None
    photo_dir = get_block_photo_dir(block_code)
    fp = os.path.join(photo_dir, fname)

    if os.path.exists(fp) and os.path.getsize(fp) > 0:
        return fname

    for attempt in range(MAX_RETRY):
        try:
            async with sem:
                async with session_async.get(
                    url, headers=IMG_HEADERS,
                    timeout=aiohttp.ClientTimeout(total=IMG_TIMEOUT)
                ) as r:
                    if r.status == 200:
                        data = await r.read()
                        if data:
                            async with aiofiles.open(fp, "wb") as f:
                                await f.write(data)
                            return fname
        except Exception:
            await asyncio.sleep(0.1 * (attempt + 1))
            continue
    return None


async def stage3_images():
    global running
    print("\n" + "=" * 60)
    print("【阶段 3】批量下载图片")
    print("=" * 60)

    if not os.path.exists(IMG_LIST_FILE):
        print("没有图片清单文件，跳过")
        return

    tasks = []
    with open(IMG_LIST_FILE, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            try:
                tasks.append(json.loads(line))
            except Exception:
                pass

    seen = set()
    uniq_tasks = []
    for t in tasks:
        key = (t.get("block"), t.get("fname"))
        if key in seen:
            continue
        seen.add(key)
        uniq_tasks.append(t)
    tasks = uniq_tasks

    total = len(tasks)
    print(f"待下载图片: {total} 张\n")
    if total == 0:
        return

    pbar = tqdm(total=total, desc="图片", ncols=100, mininterval=1.0)
    stats = {"ok": 0, "fail": 0}

    queue = asyncio.Queue(maxsize=20000)
    connector = aiohttp.TCPConnector(
        limit=IMG_CONCURRENCY,
        limit_per_host=IMG_CONCURRENCY,
        ttl_dns_cache=300,
        enable_cleanup_closed=True,
    )
    async with aiohttp.ClientSession(
        headers=IMG_HEADERS, connector=connector,
        timeout=aiohttp.ClientTimeout(total=IMG_TIMEOUT)
    ) as session_async:
        sem = asyncio.Semaphore(IMG_CONCURRENCY)
        workers = [asyncio.create_task(
            img_download_worker(session_async, queue, sem, pbar, stats))
            for _ in range(IMG_CONCURRENCY)]

        for t in tasks:
            if not running:
                break
            await queue.put((t["url"], t["block"], t["fname"]))

        await queue.join()
        for _ in range(IMG_CONCURRENCY):
            await queue.put(None)
        await asyncio.gather(*workers)

    pbar.close()
    print(f"\n【阶段 3】完成，共处理 {total} 张 "
          f"(成功 {stats['ok']}，失败 {stats['fail']})")


# ============================================================
# 阶段 4：嵌入图片
# ============================================================

def resize_image_for_excel(params):
    row_idx, full_path, temp_dir = params
    try:
        with PILImage.open(full_path) as img:
            if img.mode == 'RGBA':
                img = img.convert('RGB')
            ratio = min(EXCEL_IMAGE_WIDTH / img.width, EXCEL_IMAGE_HEIGHT / img.height)
            new_size = (int(img.width * ratio), int(img.height * ratio))
            resized = img.resize(new_size, PILImage.Resampling.LANCZOS)
            temp_name = f"tmp_{row_idx}_{hashlib.md5(full_path.encode()).hexdigest()[:8]}.jpg"
            temp_path = os.path.join(temp_dir, temp_name)
            resized.save(temp_path, format='JPEG', quality=95)
            return row_idx, temp_path
    except Exception:
        return row_idx, None


def insert_photos_to_excel(file_path, block_code):
    print(f"\n  插入图片: {os.path.basename(file_path)}")
    photo_dir = get_block_photo_dir(block_code)
    temp_dir = os.path.join(photo_dir, "_tmp_excel")
    os.makedirs(temp_dir, exist_ok=True)

    try:
        wb = load_workbook(file_path)
        ws = wb.active
        headers = [cell.value for cell in ws[1]]

        if "图片" not in headers:
            if "图片路径" in headers:
                insert_idx = headers.index("图片路径") + 1
            else:
                insert_idx = len(headers) + 1
            ws.insert_cols(insert_idx)
            ws.cell(row=1, column=insert_idx, value="图片")
            headers = [cell.value for cell in ws[1]]
            img_col_idx = insert_idx
        else:
            img_col_idx = headers.index("图片") + 1

        ws.column_dimensions[get_column_letter(img_col_idx)].width = 30

        if "图片路径" not in headers:
            print(f"    ⚠ 无'图片路径'列")
            return 0
        path_col_idx = headers.index("图片路径") + 1

        row_mapping = {}
        for row_idx in range(2, ws.max_row + 1):
            path_cell = ws.cell(row=row_idx, column=path_col_idx)
            paths = path_cell.value
            if not paths or not isinstance(paths, str):
                continue
            first_img = paths.split(";")[0].strip()
            if not first_img:
                continue
            full = os.path.join(photo_dir, first_img)
            if os.path.exists(full):
                row_mapping[row_idx] = full

        if not row_mapping:
            print(f"    没有找到可插入的图片")
            return 0

        print(f"    找到 {len(row_mapping)} 张图，缩小中...")
        params_list = [(r, p, temp_dir) for r, p in row_mapping.items()]
        temp_map = {}
        with ThreadPoolExecutor(max_workers=16) as ex:
            for fut in as_completed([ex.submit(resize_image_for_excel, p) for p in params_list]):
                r, tp = fut.result()
                if tp:
                    temp_map[r] = tp

        print(f"    嵌入 Excel...")
        inserted = 0
        for row_idx, _ in row_mapping.items():
            tp = temp_map.get(row_idx)
            if tp and os.path.exists(tp):
                try:
                    img = XLImage(tp)
                    img.width = EXCEL_IMAGE_WIDTH
                    img.height = EXCEL_IMAGE_HEIGHT
                    cell = f"{get_column_letter(img_col_idx)}{row_idx}"
                    img.anchor = cell
                    ws.add_image(img)
                    inserted += 1
                except Exception:
                    pass

        wb.save(file_path)
        print(f"    完成，插入 {inserted} 张")
        return inserted
    except Exception as e:
        print(f"    失败: {e}")
        return 0
    finally:
        try:
            for f in os.listdir(temp_dir):
                os.remove(os.path.join(temp_dir, f))
            os.rmdir(temp_dir)
        except Exception:
            pass


def stage4_embed():
    print("\n" + "=" * 60)
    print("【阶段 4】把图片嵌入 Excel")
    print("=" * 60)

    files = [f for f in os.listdir(OUTPUT_DIR)
             if f.endswith(".xlsx") and f.startswith("管点缺陷_")]
    print(f"待处理文件: {len(files)}\n")

    if not files:
        return

    def _process(f):
        stem = f[len("管点缺陷_"):-len(".xlsx")]
        m = re.match(r"^(.+?)(_\d+)?$", stem)
        stem2 = m.group(1) if m else stem
        block_code = stem2.split("_")[0]
        file_path = os.path.join(OUTPUT_DIR, f)
        return insert_photos_to_excel(file_path, block_code)

    total = 0
    max_workers = min(8, max(1, len(files)))
    with ThreadPoolExecutor(max_workers=max_workers) as ex:
        for fut in as_completed([ex.submit(_process, f) for f in files]):
            total += fut.result()

    print(f"\n【阶段 4】完成，共嵌入 {total} 张图片")


# ============================================================
# 主流程
# ============================================================

def ask_yes_no(prompt):
    while True:
        choice = input(prompt).strip().lower()
        if choice in ("y", "yes", "是", ""):
            return True
        elif choice in ("n", "no", "否"):
            return False
        else:
            print("请输入 y 或 n")


def ask_start_mode():
    """返回 'fetch' / 'local' / 'quit'"""
    print("\n" + "=" * 60)
    print("请选择启动方式：")
    print("=" * 60)
    if os.path.exists(RAW_JSONL):
        size_mb = os.path.getsize(RAW_JSONL) / 1024 / 1024
        print(f"  [1] 重新爬取（走阶段 1，会覆盖/追加 _raw_oids.jsonl）")
        print(f"  [2] 读取本地 JSONL 生成 Excel（跳过阶段 1）")
        print(f"      本地文件: {RAW_JSONL}  ({size_mb:.1f} MB)")
    else:
        print(f"  [1] 重新爬取（走阶段 1）")
        print(f"  [2] 读取本地 JSONL（未找到 {RAW_JSONL}，不可用）")
    print(f"  [0] 退出")
    print("=" * 60)

    while True:
        choice = input("请输入选项 [1/2/0]（默认 1）: ").strip()
        if choice == "" or choice == "1":
            return "fetch"
        elif choice == "2":
            if not os.path.exists(RAW_JSONL):
                print(f"⚠ 本地文件不存在: {RAW_JSONL}")
                continue
            return "local"
        elif choice == "0":
            return "quit"
        else:
            print("请输入 1、2 或 0")


async def main():
    print("=" * 60)
    print("管点缺陷采集（四阶段解耦版）")
    print("=" * 60)
    print(f"FID范围: {START_OID} - {END_OID - 1}")
    print(f"抓取线程: {FETCH_THREADS}  图片并发: {IMG_CONCURRENCY}")
    print(f"输出: {OUTPUT_DIR}")
    print("=" * 60)

    mode = ask_start_mode()
    if mode == "quit":
        print("已退出")
        return

    t_start = time.time()

    if mode == "fetch":
        await asyncio.to_thread(stage1_fetch_sync)
    else:
        print("\n>>> 已选择：读取本地 JSONL，跳过阶段 1（爬取）")
        if not os.path.exists(RAW_JSONL):
            print(f"⚠ 本地文件不存在，退出: {RAW_JSONL}")
            return

    await asyncio.to_thread(stage2_parse)

    print("\n" + "=" * 60)
    print("Excel 已生成完毕")
    print("=" * 60)
    if not ask_yes_no("是否继续下载图片？(y/n): "):
        print("\n已跳过图片下载与嵌入步骤")
        print(f"\n全部完成，总耗时 {time.time() - t_start:.1f}s")
        return

    await stage3_images()

    print("\n" + "=" * 60)
    print("图片下载已完成")
    print("=" * 60)
    if not ask_yes_no("是否继续把图片插入 Excel？(y/n): "):
        print("\n已跳过图片嵌入步骤")
        print(f"\n全部完成，总耗时 {time.time() - t_start:.1f}s")
        return

    stage4_embed()

    print(f"\n全部完成，总耗时 {time.time() - t_start:.1f}s")


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        print("\n用户中断")