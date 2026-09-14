import requests
import pandas as pd
from concurrent.futures import ThreadPoolExecutor, as_completed
from tqdm import tqdm
import time
import os
import re
import json
from openpyxl import load_workbook
from openpyxl.drawing.image import Image
from openpyxl.utils import get_column_letter
import io
from PIL import Image as PILImage
import hashlib
import threading
import signal
import sys
import tempfile
import shutil
from collections import defaultdict

# ================= 配置区 ================= #

URL = "http://183.36.37.4:20017/defect/getDefectByOid"

START_OID = 478652
END_OID = 478652

THREADS = 25
BATCH_SIZE = 30000
MAX_RETRY = 5
REQUEST_TIMEOUT = 5

# 每个区块Excel文件最大记录数
MAX_RECORDS_PER_FILE = 1000

# 输出目录（改为目录，每个区块生成独立文件）
OUTPUT_DIR = r"E:\鄂州项目\管网测绘排查异常点"
PHOTO_BASE_DIR = r"E:\鄂州项目\defect_images"
FAILED_FILE = r"E:\鄂州项目\失败OID.xlsx"

# 正确的图片服务器基础URL
IMAGE_BASE_URL = "http://ezhou.ecovista.com.cn"

# Excel中图片的显示尺寸（只控制显示大小，不影响图片质量）
EXCEL_IMAGE_WIDTH = 200
EXCEL_IMAGE_HEIGHT = 150

# 登录Token
TOKEN = "Bearer eyJhbGciOiJIUzUxMiJ9.eyJsb2dpbl91c2VyX3NvdXJjZSI6IuacquefpSIsImxvZ2luX3VzZXJpZCI6MTIzMjYsImxvZ2luX3VzZXJfa2V5IjoiYmEzNDQ0YzYtZDVkNi00Njk2LWI4MmItNjM1NGIxNTAzMTVlIn0.yTSAgQ_EcBOrLvelAtUsJrOl-l5LrPSThkpFIVpQcwgb4EkAJX4V7nIbqpeHkllZU_j7rxguBsfOlCjrawW6rA"

# ========================================= #

# 创建基础目录
os.makedirs(OUTPUT_DIR, exist_ok=True)
os.makedirs(PHOTO_BASE_DIR, exist_ok=True)

# 全局变量
running = True
downloaded_images = set()  # 全局去重（跨区块）
image_lock = threading.Lock()

# 区块数据缓存：{fromcode: [rows]}
block_data_cache = defaultdict(list)
# 区块图片目录：{fromcode: photo_dir}
block_photo_dirs = {}
# 区块文件路径列表：{fromcode: [file_path1, file_path2, ...]}
block_file_paths = defaultdict(list)
# 区块当前文件索引：{fromcode: current_file_index}
block_file_index = defaultdict(int)
# 区块当前文件记录数：{fromcode: current_file_record_count}
block_file_record_count = defaultdict(int)
# 区块写入锁
block_write_locks = defaultdict(threading.Lock)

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
session.timeout = REQUEST_TIMEOUT


def signal_handler(sig, frame):
    global running
    print("\n检测到Ctrl+C，正在停止...")
    running = False


signal.signal(signal.SIGINT, signal_handler)


def get_image_hash(url):
    """根据URL生成唯一标识"""
    if not url:
        return None
    match = re.search(r'([a-f0-9]{32}_\d{14})', url)
    if match:
        return match.group(1)
    return hashlib.md5(url.encode()).hexdigest()


def extract_image_urls_from_data(data):
    """从数据中提取所有图片URL"""
    image_urls = []
    
    def find_images(obj):
        if isinstance(obj, dict):
            for key, value in obj.items():
                if isinstance(value, str):
                    if any(ext in value.lower() for ext in ['.jpg', '.jpeg', '.png', '.gif', '.bmp']):
                        if value.startswith('/'):
                            value = f"{IMAGE_BASE_URL}{value}"
                        elif not value.startswith('http'):
                            if not value.startswith('images/'):
                                value = f"images/{value}"
                            value = f"{IMAGE_BASE_URL}/{value}"
                        image_urls.append(value)
                else:
                    find_images(value)
        elif isinstance(obj, list):
            for item in obj:
                find_images(item)
    
    find_images(data)
    return image_urls


def get_block_code(data):
    """从数据中提取区块代码（fromcode）"""
    if isinstance(data, dict):
        # 尝试从data中获取fromcode
        fromcode = data.get("fromcode")
        if fromcode and isinstance(fromcode, str) and fromcode.strip():
            return fromcode.strip()
        
        # 尝试从data中的其他字段获取
        for key, value in data.items():
            if key.lower() in ["fromcode", "block", "区块", "blockcode"]:
                if value and isinstance(value, str) and value.strip():
                    return value.strip()
    
    return "未分类"


def get_block_photo_dir(block_code):
    """获取区块的图片目录"""
    if block_code not in block_photo_dirs:
        # 清理区块代码，用作目录名
        safe_name = re.sub(r'[\\/*?:"<>|]', '_', block_code)
        photo_dir = os.path.join(PHOTO_BASE_DIR, safe_name)
        os.makedirs(photo_dir, exist_ok=True)
        block_photo_dirs[block_code] = photo_dir
    return block_photo_dirs[block_code]


def get_block_file_path(block_code, file_index=None):
    """获取区块的Excel文件路径，支持分文件"""
    safe_name = re.sub(r'[\\/*?:"<>|]', '_', block_code)
    
    if file_index is None:
        file_index = block_file_index[block_code]
    
    if file_index == 0:
        file_name = f"管网测绘排查异常点_{safe_name}.xlsx"
    else:
        file_name = f"管网测绘排查异常点_{safe_name}_{file_index + 1}.xlsx"
    
    file_path = os.path.join(OUTPUT_DIR, file_name)
    
    # 如果文件索引不在列表中，添加
    if file_path not in block_file_paths[block_code]:
        block_file_paths[block_code].append(file_path)
    
    return file_path


def get_current_block_file_path(block_code):
    """获取当前区块文件路径"""
    return get_block_file_path(block_code, block_file_index[block_code])


def download_single_image(img_url, oid, index, block_code):
    """下载单张图片到对应的区块目录，保持原始质量"""
    try:
        if not img_url or not running:
            return None
        
        image_id = get_image_hash(img_url)
        if not image_id:
            return None
        
        with image_lock:
            if image_id in downloaded_images:
                return None
            downloaded_images.add(image_id)
        
        # 检测图片格式
        ext = '.jpg'
        if '.png' in img_url.lower():
            ext = '.png'
        elif '.gif' in img_url.lower():
            ext = '.gif'
        elif '.bmp' in img_url.lower():
            ext = '.bmp'
        
        # 获取区块图片目录
        photo_dir = get_block_photo_dir(block_code)
        filename = f"{oid}_{index}_{image_id}{ext}"
        filepath = os.path.join(photo_dir, filename)
        
        if os.path.exists(filepath):
            # 返回相对路径（相对于区块目录的路径）
            return filename
        
        photo_headers = {
            "Authorization": TOKEN,
            "projectId": "ezhou",
            "User-Agent": "Mozilla/5.0",
            "Referer": "http://183.36.37.4:8102/"
        }
        
        response = requests.get(img_url, headers=photo_headers, timeout=20)
        
        if response.status_code == 200:
            content_type = response.headers.get('content-type', '')
            if content_type.startswith('image/'):
                with open(filepath, 'wb') as f:
                    f.write(response.content)
                return filename
        
        return None
        
    except Exception as e:
        return None


def fetch(oid):
    """抓取单个OID"""
    if not running:
        return None
    
    for i in range(MAX_RETRY):
        try:
            r = session.get(URL, params={"oid": oid}, timeout=REQUEST_TIMEOUT)
            
            if r.status_code != 200:
                continue
            
            result = r.json()
            
            if isinstance(result, dict) and "data" in result:
                data = result["data"]
                
                if data and isinstance(data, dict):
                    # 提取区块代码
                    block_code = get_block_code(data)
                    
                    row = {
                        "oid": oid,
                        "区块": block_code,
                        "采集时间": time.strftime("%Y-%m-%d %H:%M:%S")
                    }
                    
                    for key, value in data.items():
                        row[key] = value
                    
                    image_urls = extract_image_urls_from_data(data)
                    
                    if image_urls:
                        downloaded_paths = []
                        for idx, url in enumerate(image_urls):
                            if not running:
                                break
                            img_path = download_single_image(url, oid, idx, block_code)
                            if img_path:
                                downloaded_paths.append(img_path)
                        
                        if downloaded_paths:
                            row["图片路径"] = ";".join(downloaded_paths)
                            row["图片数量"] = len(downloaded_paths)
                        else:
                            row["图片数量"] = 0
                    else:
                        row["图片数量"] = 0
                    
                    # 返回数据时带上区块信息
                    return row
                else:
                    return None
            else:
                return None
                
        except:
            continue
    
    return "FAILED"


def save_to_block_excel(block_code, rows):
    """保存数据到区块对应的Excel文件，每1000条自动分文件"""
    if not rows or not running:
        return
    
    with block_write_locks[block_code]:
        # 对每一行逐条处理，以便控制文件大小
        for row in rows:
            # 检查当前文件记录数是否已达到上限
            current_count = block_file_record_count[block_code]
            
            # 如果当前文件已有1000条，创建新文件
            if current_count >= MAX_RECORDS_PER_FILE:
                block_file_index[block_code] += 1
                block_file_record_count[block_code] = 0
            
            # 获取当前文件路径
            file_path = get_current_block_file_path(block_code)
            
            # 将单行转换为DataFrame
            df = pd.DataFrame([row])
            
            # 确保"图片"列存在
            if "图片" not in df.columns:
                df["图片"] = ""
            
            # 将图片相关列移到最前面
            cols = df.columns.tolist()
            priority_cols = ["oid", "区块", "图片", "图片数量", "图片路径"]
            other_cols = [col for col in cols if col not in priority_cols]
            new_cols = []
            
            for col in priority_cols:
                if col in cols:
                    new_cols.append(col)
            new_cols.extend(other_cols)
            new_cols = list(dict.fromkeys(new_cols))
            df = df[new_cols]
            
            if not os.path.exists(file_path):
                # 创建新文件
                df.to_excel(file_path, index=False, engine='openpyxl')
                block_file_record_count[block_code] = 1
                print(f"创建区块文件: {os.path.basename(file_path)}，保存 1 条记录")
            else:
                try:
                    old = pd.read_excel(file_path, engine='openpyxl')
                    df = pd.concat([old, df], ignore_index=True)
                    if 'oid' in df.columns:
                        df = df.drop_duplicates(subset=['oid'], keep='last')
                    df.to_excel(file_path, index=False, engine='openpyxl')
                    block_file_record_count[block_code] = len(df)
                    # 只在每100条或最后一条时打印
                    if len(df) % 100 == 0 or len(df) >= MAX_RECORDS_PER_FILE:
                        print(f"追加到区块文件 {os.path.basename(file_path)}，当前总记录数: {len(df)}")
                except Exception as e:
                    print(f"保存Excel失败: {e}")
                    # 如果读取失败，尝试直接写入
                    df.to_excel(file_path, index=False, engine='openpyxl')
                    block_file_record_count[block_code] = 1


def save_batch_to_blocks(batch_rows):
    """将一批数据按区块分组保存"""
    if not batch_rows:
        return
    
    # 按区块分组
    block_groups = defaultdict(list)
    for row in batch_rows:
        block_code = row.get("区块", "未分类")
        block_groups[block_code].append(row)
    
    # 分别保存到各个区块文件
    for block_code, rows in block_groups.items():
        save_to_block_excel(block_code, rows)


def resize_image_for_excel(params):
    """多线程调整图片大小，返回临时文件路径"""
    row_idx, full_path, temp_dir = params
    try:
        with PILImage.open(full_path) as img:
            if img.mode == 'RGBA':
                img = img.convert('RGB')
            ratio = min(EXCEL_IMAGE_WIDTH/img.width, EXCEL_IMAGE_HEIGHT/img.height)
            new_size = (int(img.width * ratio), int(img.height * ratio))
            resized_img = img.resize(new_size, PILImage.Resampling.LANCZOS)
            temp_filename = f"temp_img_{row_idx}_{int(time.time()*1000)}_{hashlib.md5(full_path.encode()).hexdigest()[:8]}.jpg"
            temp_path = os.path.join(temp_dir, temp_filename)
            resized_img.save(temp_path, format='JPEG', quality=95)
            return row_idx, temp_path
    except Exception as e:
        return row_idx, None


def get_all_block_excel_files(block_code):
    """获取区块所有的Excel文件"""
    safe_name = re.sub(r'[\\/*?:"<>|]', '_', block_code)
    pattern = re.compile(rf'管网测绘排查异常点_{re.escape(safe_name)}(?:_(\d+))?\.xlsx')
    
    files = []
    for f in os.listdir(OUTPUT_DIR):
        match = pattern.match(f)
        if match:
            files.append(os.path.join(OUTPUT_DIR, f))
    
    # 按文件名排序
    def sort_key(filepath):
        filename = os.path.basename(filepath)
        match = pattern.match(filename)
        if match and match.group(1):
            return int(match.group(1))
        return 0
    
    return sorted(files, key=sort_key)


def insert_photos_to_block_excel(block_code):
    """为单个区块的所有Excel文件插入图片"""
    photo_dir = get_block_photo_dir(block_code)
    
    # 获取该区块所有的Excel文件
    excel_files = get_all_block_excel_files(block_code)
    
    if not excel_files:
        print(f"  没有找到区块 [{block_code}] 的Excel文件")
        return
    
    print(f"\n处理区块: {block_code}")
    print(f"  找到 {len(excel_files)} 个Excel文件")
    print(f"  图片目录: {photo_dir}")
    
    total_inserted = 0
    total_errors = 0
    
    for file_idx, file_path in enumerate(excel_files):
        if not running:
            print("\n程序已被用户停止")
            break
        
        print(f"\n  文件 {file_idx + 1}/{len(excel_files)}: {os.path.basename(file_path)}")
        
        start_time = time.time()
        temp_dir = os.path.join(photo_dir, f"temp_excel_images_{file_idx}")
        os.makedirs(temp_dir, exist_ok=True)
        
        try:
            wb = load_workbook(file_path)
            ws = wb.active
            
            headers = [cell.value for cell in ws[1]]
            
            # 确保"图片"列存在
            if "图片" not in headers:
                oid_col_idx = headers.index("oid") + 1 if "oid" in headers else 1
                ws.insert_cols(oid_col_idx + 1)
                ws.cell(row=1, column=oid_col_idx + 1, value="图片")
                img_col_idx = oid_col_idx + 1
                ws.column_dimensions[get_column_letter(img_col_idx)].width = 20
                headers = [cell.value for cell in ws[1]]
            else:
                img_col_idx = headers.index("图片") + 1
                ws.column_dimensions[get_column_letter(img_col_idx)].width = 20
            
            if "图片路径" not in headers:
                print(f"  警告: Excel中没有'图片路径'列，无法插入图片")
                continue
            
            path_col_idx = headers.index("图片路径") + 1
            
            # 收集需要插入的图片
            row_mapping = {}
            print(f"  正在扫描Excel数据...")
            for row_idx in range(2, ws.max_row + 1):
                path_cell = ws.cell(row=row_idx, column=path_col_idx)
                photo_paths = path_cell.value
                if photo_paths and isinstance(photo_paths, str):
                    first_photo = photo_paths.split(';')[0].strip()
                    full_photo_path = os.path.join(photo_dir, first_photo)
                    if os.path.exists(full_photo_path):
                        row_mapping[row_idx] = full_photo_path
            
            if not row_mapping:
                print(f"  没有找到需要插入的图片")
                continue
            
            print(f"  找到 {len(row_mapping)} 张图片需要插入")
            
            # 多线程调整大小
            print(f"  正在多线程调整图片大小...")
            params_list = [(row_idx, full_path, temp_dir) for row_idx, full_path in row_mapping.items()]
            temp_files_map = {}
            
            with ThreadPoolExecutor(max_workers=8) as executor:
                futures = [executor.submit(resize_image_for_excel, p) for p in params_list]
                for future in tqdm(as_completed(futures), total=len(futures), desc=f"  调整大小", ncols=80):
                    row_idx, temp_path = future.result()
                    if temp_path:
                        temp_files_map[row_idx] = temp_path
            
            # 插入图片
            print(f"  正在插入图片到Excel...")
            inserted_count = 0
            error_count = 0
            total = len(row_mapping)
            
            for row_idx, full_path in row_mapping.items():
                temp_path = temp_files_map.get(row_idx)
                if temp_path and os.path.exists(temp_path):
                    try:
                        excel_img = Image(temp_path)
                        excel_img.width = EXCEL_IMAGE_WIDTH
                        excel_img.height = EXCEL_IMAGE_HEIGHT
                        cell = f"{get_column_letter(img_col_idx)}{row_idx}"
                        excel_img.anchor = cell
                        ws.add_image(excel_img)
                        inserted_count += 1
                    except Exception as e:
                        error_count += 1
                else:
                    error_count += 1
                
                if inserted_count % 100 == 0:
                    wb.save(file_path)
                    print(f"  已插入 {inserted_count}/{total} 张图片（已保存）")
            
            wb.save(file_path)
            
            elapsed = time.time() - start_time
            print(f"  完成! 成功插入: {inserted_count} 张, 失败: {error_count} 张, 耗时: {elapsed:.2f} 秒")
            
            total_inserted += inserted_count
            total_errors += error_count
            
        except Exception as e:
            print(f"  插入照片时出错: {str(e)}")
            import traceback
            traceback.print_exc()
        finally:
            # 清理临时文件
            for f in os.listdir(temp_dir):
                try:
                    os.remove(os.path.join(temp_dir, f))
                except:
                    pass
            try:
                os.rmdir(temp_dir)
            except:
                pass
    
    print(f"\n  区块 [{block_code}] 总计: 成功插入 {total_inserted} 张, 失败 {total_errors} 张")


def insert_photos_to_all_blocks():
    """为所有区块的Excel文件插入图片"""
    print("\n" + "="*50)
    print("开始插入图片到所有区块文件...")
    print("="*50)
    
    # 获取所有区块目录
    block_codes = []
    for item in os.listdir(PHOTO_BASE_DIR):
        item_path = os.path.join(PHOTO_BASE_DIR, item)
        if os.path.isdir(item_path):
            block_codes.append(item)
    
    if not block_codes:
        print("没有找到任何区块图片目录")
        return
    
    print(f"找到 {len(block_codes)} 个区块: {block_codes}")
    
    for block_code in block_codes:
        if not running:
            print("\n程序已被用户停止")
            break
        insert_photos_to_block_excel(block_code)
    
    print("\n" + "="*50)
    print("所有区块图片插入完成！")
    print("="*50)


# ================= 主程序 ================= #

print("="*50)
print("开始采集缺陷数据（按区块分类）")
print("="*50)
print(f"OID范围: {START_OID} - {END_OID}")
print(f"线程数: {THREADS}")
print(f"批次大小: {BATCH_SIZE}")
print(f"每个文件最大记录数: {MAX_RECORDS_PER_FILE}")
print(f"输出目录: {OUTPUT_DIR}")
print(f"图片基础目录: {PHOTO_BASE_DIR}")
print(f"图片显示尺寸: {EXCEL_IMAGE_WIDTH}x{EXCEL_IMAGE_HEIGHT} 像素")
print("注意：每个区块生成独立的Excel文件和图片目录，每1000条数据自动分文件")
print("按 Ctrl+C 可停止程序")
print("="*50)

failed_oids = []
all_rows = []
empty_count = 0
batch_count = 0

# 检查输出目录中是否已有文件
existing_files = [f for f in os.listdir(OUTPUT_DIR) if f.endswith('.xlsx')]
if existing_files:
    print(f"\n发现已存在的区块文件: {existing_files}")
    response = input("是否继续追加数据？(y/n): ")
    if response.lower() != 'y':
        print("程序退出")
        sys.exit()
    
    # 扫描已有文件，恢复记录数状态
    print("正在扫描已有文件记录数...")
    for f in existing_files:
        # 解析区块名和文件索引
        if f.startswith("管网测绘排查异常点_") and f.endswith(".xlsx"):
            name_part = f[10:-5]  # 去掉"管网测绘排查异常点_"和".xlsx"
            # 检查是否有索引
            if "_" in name_part and name_part.split("_")[-1].isdigit():
                block_name = "_".join(name_part.split("_")[:-1])
                file_idx = int(name_part.split("_")[-1]) - 1
            else:
                block_name = name_part
                file_idx = 0
            
            try:
                df = pd.read_excel(os.path.join(OUTPUT_DIR, f), engine='openpyxl')
                count = len(df)
                # 更新记录数
                if block_name not in block_file_index:
                    block_file_index[block_name] = 0
                    block_file_record_count[block_name] = 0
                
                if file_idx > block_file_index[block_name]:
                    block_file_index[block_name] = file_idx
                    block_file_record_count[block_name] = count
                elif file_idx == block_file_index[block_name]:
                    if count > block_file_record_count[block_name]:
                        block_file_record_count[block_name] = count
                
                block_file_paths[block_name].append(os.path.join(OUTPUT_DIR, f))
                print(f"  已加载: {f} ({count}条)")
            except Exception as e:
                print(f"  读取文件 {f} 失败: {e}")

for batch_start in range(START_OID, END_OID, BATCH_SIZE):
    if not running:
        print("\n程序已被用户停止")
        break
    
    batch_end = min(batch_start + BATCH_SIZE, END_OID)
    batch_rows = []
    batch_count += 1
    
    print(f"\n批次 {batch_count}: {batch_start}-{batch_end}")
    start_time = time.time()
    
    with ThreadPoolExecutor(max_workers=THREADS) as executor:
        futures = {executor.submit(fetch, oid): oid for oid in range(batch_start, batch_end)}
        
        for future in tqdm(as_completed(futures), total=len(futures),
                           desc=f"批次 {batch_start}-{batch_end}", 
                           ncols=80):
            
            if not running:
                print("\n正在取消剩余任务...")
                break
            
            oid = futures[future]
            
            try:
                result = future.result(timeout=10)
                
                if result == "FAILED":
                    failed_oids.append(oid)
                elif result is None:
                    empty_count += 1
                elif result:
                    batch_rows.append(result)
                    all_rows.append(result)
                    
            except Exception as e:
                failed_oids.append(oid)
    
    if batch_rows:
        save_batch_to_blocks(batch_rows)
        print(f"批次完成: 成功 {len(batch_rows)} 条")
    
    elapsed = time.time() - start_time
    print(f"批次耗时: {elapsed:.2f} 秒")
    
    if failed_oids and len(failed_oids) % 1000 == 0:
        pd.DataFrame({"oid": failed_oids}).to_excel(FAILED_FILE, index=False)
    
    time.sleep(0.5)

if failed_oids:
    pd.DataFrame({"oid": failed_oids}).to_excel(FAILED_FILE, index=False)
    print(f"\n失败OID已保存: {FAILED_FILE}")

print("\n" + "="*50)
print("数据采集完成统计")
print("="*50)
print(f"成功采集: {len(all_rows)} 条")
print(f"空数据: {empty_count} 条")
print(f"失败: {len(failed_oids)} 条")

total_images = 0
block_stats = defaultdict(int)
for row in all_rows:
    total_images += row.get("图片数量", 0)
    block_code = row.get("区块", "未分类")
    block_stats[block_code] += 1

print(f"总共下载图片: {total_images} 张")
print(f"图片保存目录: {PHOTO_BASE_DIR}")

print("\n区块统计:")
for block_code, count in sorted(block_stats.items()):
    # 计算文件数量
    file_count = len(block_file_paths.get(block_code, []))
    print(f"  {block_code}: {count} 条记录, {file_count} 个文件")

print("="*50)

if total_images > 0:
    response = input(f"\n发现 {total_images} 张图片，是否插入到所有区块的Excel中？(y/n): ")
    if response.lower() == 'y':
        insert_photos_to_all_blocks()
    else:
        print("跳过图片插入")
else:
    print("\n没有图片需要插入")

print("\n程序执行完成！")