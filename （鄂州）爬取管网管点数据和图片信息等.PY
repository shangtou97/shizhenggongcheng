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

# ================= 配置区 ================= #

URL = "http://183.36.37.4:20017/point/getPointByOid"

START_OID = 478652  #471602
END_OID = 479000

THREADS = 20
BATCH_SIZE = 5000
MAX_RETRY = 3
BATCH_EXCEL_SIZE = 1000  # 每1000条写入一个单独的Excel文件

OUTPUT_DIR = r"E:\鄂州项目\图片数据9.9"  # 输出目录
FAILED_FILE = os.path.join(OUTPUT_DIR, "失败OID.xlsx")
PHOTO_DIR = os.path.join(OUTPUT_DIR, "下载照片")  # 照片保存目录（同时作为缓存目录）
DEBUG_FILE = os.path.join(OUTPUT_DIR, "调试信息.txt")  # 调试信息文件

# CSV管点信息表路径（固定配置）
CSV_POINT_FILE = r"E:\鄂州项目\管网测绘排查管点数据.csv"  # CSV文件路径，E列为surveyNo，G列为oid

# 正确的图片服务器基础URL（从图片元素中提取）
IMAGE_BASE_URL = "http://ezhou.ecovista.com.cn"

# Excel中图片的尺寸设置
EXCEL_IMAGE_WIDTH = 200  # 像素宽度
EXCEL_IMAGE_HEIGHT = 150  # 像素高度

# 登录Token（从浏览器复制）
TOKEN = "Bearer eyJhbGciOiJIUzUxMiJ9.eyJsb2dpbl91c2VyX3NvdXJjZSI6IuacquefpSIsImxvZ2luX3VzZXJpZCI6MTIzMjYsImxvZ2luX3VzZXJfa2V5IjoiYmEzNDQ0YzYtZDVkNi00Njk2LWI4MmItNjM1NGIxNTAzMTVlIn0.yTSAgQ_EcBOrLvelAtUsJrOl-l5LrPSThkpFIVpQcwgb4EkAJX4V7nIbqpeHkllZU_j7rxguBsfOlCjrawW6rA"

# ================= 照片字段映射配置 ================= #

# ossPath字段到照片类型的映射
OSS_PATH_MAPPING = {
    "osspath1": "远景照片",
    "osspath2": "井内照片",
    "osspath3": "开井照片",
    "osspath4": "节点照片",
    "osspath5": None,
    "osspath6": None,
    "osspath7": None,
}

# 定义四类照片的标准名称（用于关键词匹配）
PHOTO_FIELD_MAPPING = {
    "开井照片": ["开井照片", "开井", "开盖照片", "开盖"],
    "井内照片": ["井内照片", "井内", "内部照片", "井下照片", "井下"],
    "远景照片": ["远景照片", "远景", "环境照片", "全景照片", "环境"],
    "节点照片": ["节点照片", "节点", "关井照片", "关井", "关盖照片", "关盖"]
}

# 照片类型对应的Excel列名
PHOTO_COLUMNS = {
    "开井照片": "开井照片_图片",
    "井内照片": "井内照片_图片", 
    "远景照片": "远景照片_图片",
    "节点照片": "节点照片_图片"
}

# 照片类型在Excel中的显示顺序
PHOTO_DISPLAY_ORDER = ["开井照片", "井内照片", "远景照片", "节点照片"]

# ========================================= #

# 创建照片保存目录
os.makedirs(PHOTO_DIR, exist_ok=True)

# 创建照片分类子目录
PHOTO_TYPES = ["开井照片", "井内照片", "远景照片", "节点照片"]
for photo_type in PHOTO_TYPES:
    os.makedirs(os.path.join(PHOTO_DIR, photo_type), exist_ok=True)

# 全局集合，用于记录已下载的图片（基于URL的哈希值）
downloaded_images = set()
# 线程锁，用于保护downloaded_images的并发访问
image_lock = threading.Lock()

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

# 用于调试的日志文件
debug_log = open(DEBUG_FILE, "w", encoding="utf-8")

# 全局缓存：surveyNo -> oid 映射
survey_no_cache = {}
# 全局缓存锁
cache_lock = threading.Lock()

def log_debug(message):
    """记录调试信息"""
    print(message)
    debug_log.write(message + "\n")
    debug_log.flush()

def load_survey_cache(csv_file_path):
    """
    从CSV管点信息表加载surveyNo到oid的映射缓存
    CSV格式：E列 header 为 "surveyNo"，G列 header 为 "oid"
    """
    global survey_no_cache
    
    if not os.path.exists(csv_file_path):
        log_debug(f"CSV文件不存在: {csv_file_path}")
        return False
    
    try:
        log_debug(f"开始加载CSV缓存文件: {csv_file_path}")
        df = pd.read_csv(csv_file_path, encoding='utf-8')
        
        # 检查必要的列是否存在
        if 'surveyNo' not in df.columns:
            log_debug("CSV文件中没有 'surveyNo' 列")
            return False
        if 'oid' not in df.columns:
            log_debug("CSV文件中没有 'oid' 列")
            return False
        
        # 构建缓存
        with cache_lock:
            survey_no_cache = {}
            for idx, row in df.iterrows():
                survey_no = str(row['surveyNo']).strip()
                oid = row['oid']
                if pd.notna(survey_no) and pd.notna(oid):
                    # 处理oid可能是浮点数的情况
                    if isinstance(oid, float):
                        oid = int(oid) if oid.is_integer() else oid
                    survey_no_cache[survey_no] = oid
        
        log_debug(f"成功加载 {len(survey_no_cache)} 条surveyNo->oid映射")
        return True
        
    except Exception as e:
        log_debug(f"加载CSV缓存失败: {str(e)}")
        return False

def read_excel_oids(excel_file_path):
    """
    从Excel文件中读取井号列表（A列，从第二行开始）
    返回：oid列表（通过surveyNo映射到oid）
    """
    if not os.path.exists(excel_file_path):
        log_debug(f"Excel文件不存在: {excel_file_path}")
        return []
    
    try:
        log_debug(f"开始读取Excel文件: {excel_file_path}")
        df = pd.read_excel(excel_file_path, header=None)
        
        # 获取A列数据（从第二行开始，索引0对应第一行）
        survey_nos = []
        for idx in range(1, len(df)):  # 从第二行开始
            val = df.iloc[idx, 0]  # A列
            if pd.notna(val):
                survey_no = str(val).strip()
                if survey_no:
                    survey_nos.append(survey_no)
        
        log_debug(f"从Excel读取到 {len(survey_nos)} 个井号")
        
        # 通过缓存映射到oid
        oid_list = []
        not_found = []
        with cache_lock:
            for survey_no in survey_nos:
                if survey_no in survey_no_cache:
                    oid_list.append(survey_no_cache[survey_no])
                else:
                    not_found.append(survey_no)
        
        if not_found:
            log_debug(f"以下井号在缓存中未找到: {not_found}")
        
        log_debug(f"成功映射到 {len(oid_list)} 个oid")
        return oid_list
        
    except Exception as e:
        log_debug(f"读取Excel文件失败: {str(e)}")
        return []

def get_image_hash(url):
    """根据URL生成唯一标识，用于去重"""
    # 提取URL中的关键部分（globalid和时间戳）
    # 例如：1f9cd7bbaa2d45ff8361ece1ff803069_20260314100003
    match = re.search(r'([a-f0-9]{32}_\d{14})', url)
    if match:
        return match.group(1)
    # 如果没有匹配到，使用URL的MD5
    return hashlib.md5(url.encode()).hexdigest()

def get_photo_type(field_name):
    """根据字段名判断照片类型"""
    field_lower = field_name.lower()
    
    # 先检查是否是ossPath字段
    if field_lower in OSS_PATH_MAPPING:
        photo_type = OSS_PATH_MAPPING[field_lower]
        if photo_type:
            log_debug(f"字段 {field_name} 通过OSS映射匹配到: {photo_type}")
        return photo_type
    
    # 关键词匹配逻辑
    for photo_type, keywords in PHOTO_FIELD_MAPPING.items():
        for keyword in keywords:
            if keyword in field_name or keyword.lower() in field_lower:
                log_debug(f"字段 {field_name} 通过关键词匹配到: {photo_type}")
                return photo_type
    
    return None

def get_oss_path_number(field_name):
    """从字段名中提取OSSPATH的编号"""
    # 匹配 osspath1, osspath2, osspath3, osspath4 等
    match = re.search(r'osspath(\d+)', field_name.lower())
    if match:
        return f"OSSPath{match.group(1)}"
    return None

def download_photo(url, oid, photo_type, field_name=None, survey_no=None):
    """下载照片并返回本地路径（带全局去重）"""
    try:
        if not url or not isinstance(url, str):
            return None
        
        url = url.strip()
        if not url:
            return None
        
        log_debug(f"尝试下载照片: OID={oid}, 类型={photo_type}, 原始URL={url}")
        
        # 生成图片唯一标识
        image_id = get_image_hash(url)
        
        # 检查是否已下载（全局去重）
        with image_lock:
            if image_id in downloaded_images:
                log_debug(f"图片已下载过，跳过: {image_id}")
                # 查找已存在的文件
                for existing_photo_type in PHOTO_TYPES:
                    existing_path = os.path.join(PHOTO_DIR, existing_photo_type)
                    if os.path.exists(existing_path):
                        for file in os.listdir(existing_path):
                            if image_id in file:
                                log_debug(f"找到已存在的文件: {file}")
                                return os.path.join(existing_photo_type, file)
                return None
            downloaded_images.add(image_id)
        
        # 生成文件名：使用 surveyNo_OSSPATHX 格式
        # 获取OSSPATH编号
        oss_path_num = get_oss_path_number(field_name) if field_name else None
        
        if survey_no and oss_path_num:
            # 使用 surveyNo_OSSPATHX 格式
            filename = f"{survey_no}_{oss_path_num}.jpg"
        else:
            # 降级方案：使用原来的命名方式
            type_abbr = {
                "开井照片": "KJ",
                "井内照片": "JN", 
                "远景照片": "YJ",
                "节点照片": "JD"
            }.get(photo_type, "QT")
            
            timestamp_match = re.search(r'(\d{14})', url)
            timestamp = timestamp_match.group(1) if timestamp_match else time.strftime("%Y%m%d_%H%M%S")
            filename = f"{oid}_{type_abbr}_{image_id}.jpg"
        
        save_dir = os.path.join(PHOTO_DIR, photo_type)
        filepath = os.path.join(save_dir, filename)
        
        # 检查文件是否已存在（二次检查）
        if os.path.exists(filepath):
            log_debug(f"文件已存在，跳过下载: {filename}")
            return os.path.join(photo_type, filename)
        
        # 处理URL
        if url.startswith('http'):
            if 'zhou.evco.vista.com.cn' in url or '183.36.37.4' in url:
                import urllib.parse
                parsed = urllib.parse.urlparse(url)
                full_url = f"{IMAGE_BASE_URL}{parsed.path}"
            else:
                full_url = url
        elif url.startswith('//'):
            full_url = f"http:{url}"
            if 'zhou.evco.vista.com.cn' in full_url or '183.36.37.4' in full_url:
                import urllib.parse
                parsed = urllib.parse.urlparse(full_url)
                full_url = f"{IMAGE_BASE_URL}{parsed.path}"
        else:
            if url.startswith('/'):
                full_url = f"{IMAGE_BASE_URL}{url}"
            else:
                full_url = f"{IMAGE_BASE_URL}/{url}"
        
        log_debug(f"处理后的完整URL: {full_url}")
        
        # 下载图片
        photo_headers = {
            "Authorization": TOKEN,
            "projectId": "ezhou",
            "User-Agent": "Mozilla/5.0",
            "Referer": "http://183.36.37.4:8102/"
        }
        
        for retry in range(MAX_RETRY):
            try:
                with requests.Session() as img_session:
                    img_session.headers.update(photo_headers)
                    response = img_session.get(full_url, timeout=30, stream=True)
                    
                    if response.status_code == 200:
                        content_type = response.headers.get('content-type', '')
                        
                        if not content_type.startswith('image/'):
                            log_debug(f"不是图片内容: {full_url} - {content_type}")
                            response.close()
                            return None
                        
                        # 保存图片
                        with open(filepath, "wb") as f:
                            for chunk in response.iter_content(chunk_size=8192):
                                if chunk:
                                    f.write(chunk)
                        
                        file_size = os.path.getsize(filepath)
                        log_debug(f"照片下载成功: {filename} (大小: {file_size} 字节)")
                        
                        response.close()
                        return os.path.join(photo_type, filename)
                        
                    elif response.status_code == 404:
                        log_debug(f"照片不存在(404): {full_url}")
                        response.close()
                        return None
                    else:
                        log_debug(f"下载失败，状态码: {response.status_code}")
                        response.close()
                        
            except Exception as e:
                log_debug(f"下载异常(尝试{retry+1}/{MAX_RETRY}): {str(e)}")
                time.sleep(2)
    
    except Exception as e:
        log_debug(f"下载图片异常 {url}: {str(e)}")
    
    return None

def resize_image_for_excel(image_path, max_width=EXCEL_IMAGE_WIDTH, max_height=EXCEL_IMAGE_HEIGHT):
    """调整图片大小以适应Excel单元格"""
    try:
        with PILImage.open(image_path) as img:
            # 计算缩放比例
            ratio = min(max_width/img.width, max_height/img.height)
            new_size = (int(img.width * ratio), int(img.height * ratio))
            
            # 调整大小
            resized_img = img.resize(new_size, PILImage.Resampling.LANCZOS)
            
            # 保存到内存中的字节流
            img_bytes = io.BytesIO()
            resized_img.save(img_bytes, format='JPEG')
            img_bytes.seek(0)
            
            return img_bytes
    except Exception as e:
        log_debug(f"调整图片大小失败: {str(e)}")
        return None

def insert_photos_to_excel(rows_data, output_file):
    """将照片插入到Excel文件中（避免重复插入）"""
    if not os.path.exists(output_file):
        log_debug(f"Excel文件不存在: {output_file}，无法插入图片")
        return
    
    try:
        # 加载工作簿
        wb = load_workbook(output_file)
        ws = wb.active
        
        # 获取列索引
        headers = [cell.value for cell in ws[1]]
        
        # 找到照片列的位置
        photo_col_indices = {}
        for photo_type in PHOTO_DISPLAY_ORDER:
            col_name = PHOTO_COLUMNS[photo_type]
            if col_name in headers:
                photo_col_indices[photo_type] = headers.index(col_name) + 1
                log_debug(f"找到{photo_type}列: 第{photo_col_indices[photo_type]}列")
        
        if not photo_col_indices:
            log_debug("未找到照片列")
            return
        
        # 设置列宽
        for col_idx in photo_col_indices.values():
            col_letter = get_column_letter(col_idx)
            ws.column_dimensions[col_letter].width = 25
        
        # 获取已存在的图片锚点，避免重复插入
        existing_anchors = set()
        for image in ws._images:
            if hasattr(image, 'anchor'):
                existing_anchors.add(str(image.anchor))
        
        # 遍历数据行
        for row_idx, row_data in enumerate(rows_data, start=2):
            oid = row_data.get('oid')
            log_debug(f"正在为OID={oid}插入照片")
            
            # 设置行高
            ws.row_dimensions[row_idx].height = EXCEL_IMAGE_HEIGHT * 0.75
            
            # 为每种照片类型插入图片
            for photo_type in PHOTO_DISPLAY_ORDER:
                if photo_type in photo_col_indices:
                    col_idx = photo_col_indices[photo_type]
                    photo_path_key = f"{photo_type}_路径"
                    
                    if photo_path_key in row_data and row_data[photo_path_key]:
                        photo_paths = row_data[photo_path_key].split(';')
                        
                        if photo_paths:
                            # 只插入第一张照片
                            first_photo = photo_paths[0]
                            full_photo_path = os.path.join(PHOTO_DIR, first_photo)
                            
                            if os.path.exists(full_photo_path):
                                cell = f"{get_column_letter(col_idx)}{row_idx}"
                                
                                # 检查这个单元格是否已经有图片
                                if cell in existing_anchors:
                                    log_debug(f"  - 单元格{cell}已有图片，跳过")
                                    continue
                                
                                # 调整图片大小
                                img_bytes = resize_image_for_excel(full_photo_path)
                                if img_bytes:
                                    img = Image(img_bytes)
                                    img.width = EXCEL_IMAGE_WIDTH
                                    img.height = EXCEL_IMAGE_HEIGHT
                                    img.anchor = cell
                                    
                                    ws.add_image(img)
                                    existing_anchors.add(cell)
                                    log_debug(f"  - 插入{photo_type}图片到单元格{cell}")
                                else:
                                    log_debug(f"  - 调整{photo_type}图片大小失败")
                            else:
                                log_debug(f"  - {photo_type}图片文件不存在: {full_photo_path}")
                    else:
                        log_debug(f"  - {photo_type}没有照片")
        
        # 保存工作簿
        wb.save(output_file)
        log_debug(f"照片插入完成: {output_file}")
        
    except Exception as e:
        log_debug(f"插入照片到Excel时出错: {str(e)}")

def save_to_excel(data, output_file):
    """保存数据到Excel"""
    if not data:
        return
    
    df = pd.DataFrame(data)
    
    # 重新排列列
    all_columns = list(df.columns)
    photo_display_columns = [PHOTO_COLUMNS[pt] for pt in PHOTO_DISPLAY_ORDER if PHOTO_COLUMNS[pt] in all_columns]
    photo_info_columns = [col for col in all_columns if '照片' in col and col not in photo_display_columns]
    other_columns = [col for col in all_columns if col not in photo_display_columns and col not in photo_info_columns]
    
    df = df[other_columns + photo_info_columns + photo_display_columns]
    
    df.to_excel(output_file, index=False)
    log_debug(f"保存 {len(data)} 条记录到文件: {output_file}")

def extract_photo_urls(value):
    """从各种格式中提取照片URL（去重）"""
    urls = []
    
    if isinstance(value, str):
        if value and value.strip():
            # 如果是分号分隔的多个URL
            if ';' in value:
                for part in value.split(';'):
                    part = part.strip()
                    if part:
                        urls.append(part)
            else:
                urls.append(value.strip())
    elif isinstance(value, list):
        for item in value:
            if isinstance(item, str) and item.strip():
                urls.append(item.strip())
    
    # 去重
    return list(dict.fromkeys(urls))

def extract_photos(data, oid):
    """从数据中提取四类照片（避免重复）"""
    photo_info = {
        "开井照片_数量": 0,
        "井内照片_数量": 0, 
        "远景照片_数量": 0,
        "节点照片_数量": 0,
        "照片总数": 0
    }
    
    # 为Excel图片列预留位置
    for photo_type in PHOTO_TYPES:
        photo_info[f"{photo_type}_路径"] = ""
    
    # 获取surveyNo字段
    survey_no = data.get('surveyNo', None)
    if survey_no:
        log_debug(f"\n处理 OID={oid}, surveyNo={survey_no}")
    else:
        log_debug(f"\n处理 OID={oid}, 未找到surveyNo字段")
    
    # 记录当前OID已处理的URL，避免同一个OID内重复
    processed_urls = set()
    
    # 检查每个字段
    for field_name, field_value in data.items():
        photo_type = get_photo_type(field_name)
        
        if photo_type and field_value:
            log_debug(f"发现{photo_type}字段: {field_name} = {field_value}")
            
            urls = extract_photo_urls(field_value)
            
            if urls:
                log_debug(f"找到 {len(urls)} 个URL: {urls}")
                
                downloaded_paths = []
                for url in urls:
                    # 检查是否在当前OID内已处理过
                    url_hash = get_image_hash(url)
                    if url_hash in processed_urls:
                        log_debug(f"当前OID内已处理过该URL，跳过: {url}")
                        continue
                    
                    # 传入字段名和surveyNo
                    path = download_photo(url, oid, photo_type, field_name, survey_no)
                    if path:
                        downloaded_paths.append(path)
                        processed_urls.add(url_hash)
                
                if downloaded_paths:
                    # 保存路径（用分号分隔）
                    photo_info[f"{photo_type}_路径"] = ";".join(downloaded_paths)
                    photo_info[f"{photo_type}_数量"] = len(downloaded_paths)
                    log_debug(f"成功下载 {len(downloaded_paths)} 张{photo_type}")
    
    # 计算总数
    total = sum(photo_info[f"{photo_type}_数量"] for photo_type in PHOTO_TYPES)
    photo_info["照片总数"] = total
    
    log_debug(f"照片统计: 开井={photo_info['开井照片_数量']}, 井内={photo_info['井内照片_数量']}, "
              f"远景={photo_info['远景照片_数量']}, 节点={photo_info['节点照片_数量']}, 总计={total}")
    
    return photo_info

def fetch(oid):
    """抓取单个OID"""
    log_debug(f"\n{'='*50}")
    log_debug(f"开始处理 OID={oid}")
    
    for i in range(MAX_RETRY):
        try:
            r = session.get(URL, params={"oid": oid}, timeout=10)
            
            if r.status_code != 200:
                log_debug(f"OID {oid} 返回状态码: {r.status_code}")
                continue
            
            result = r.json()
            
            if isinstance(result, dict) and "data" in result:
                data = result["data"]
                
                if data and isinstance(data, dict):
                    row = {
                        "oid": oid,
                        "采集时间": time.strftime("%Y-%m-%d %H:%M:%S")
                    }
                    
                    for key, value in data.items():
                        row[key] = value
                    
                    for photo_type in PHOTO_DISPLAY_ORDER:
                        row[PHOTO_COLUMNS[photo_type]] = ""
                    
                    photo_info = extract_photos(data, oid)
                    row.update(photo_info)
                    
                    return row
                else:
                    return None
            else:
                return None
                
        except Exception as e:
            log_debug(f"OID {oid} 请求异常: {str(e)}")
            time.sleep(0.5)
    
    return "FAILED"

def test_single_oid():
    """测试单个OID"""
    test_oid = 470867
    log_debug(f"\n{'='*50}")
    log_debug(f"测试单个OID: {test_oid}")
    
    try:
        r = session.get(URL, params={"oid": test_oid}, timeout=10)
        log_debug(f"状态码: {r.status_code}")
        
        if r.status_code == 200:
            result = r.json()
            if isinstance(result, dict) and "data" in result:
                data = result["data"]
                log_debug(f"数据字段数: {len(data)}")
                
                # 获取surveyNo
                survey_no = data.get('surveyNo', '未找到')
                log_debug(f"surveyNo: {survey_no}")
                
                log_debug("\n测试ossPath字段映射关系:")
                for field in ['ossPath1', 'ossPath2', 'ossPath3', 'ossPath4']:
                    if field in data:
                        photo_type = get_photo_type(field)
                        oss_num = get_oss_path_number(field)
                        log_debug(f"  {field} -> {photo_type}, OSS编号: {oss_num}")
                        
                        # 测试文件名格式
                        if survey_no != '未找到' and oss_num:
                            log_debug(f"    文件名格式: {survey_no}_{oss_num}.jpg")
    except Exception as e:
        log_debug(f"测试失败: {str(e)}")

def run_batch_collection():
    """运行批量采集模式"""
    global all_rows, failed_oids, empty_count
    
    failed_oids = []
    all_rows = []
    empty_count = 0
    
    # 创建批次输出目录
    batch_dir = os.path.join(OUTPUT_DIR, "批次文件")
    os.makedirs(batch_dir, exist_ok=True)
    
    # 用于统计
    batch_counter = 1
    batch_rows_buffer = []
    
    for batch_start in range(START_OID, END_OID, BATCH_SIZE):
        batch_end = min(batch_start + BATCH_SIZE, END_OID)
        batch_rows = []
        
        log_debug(f"\n开始处理批次: {batch_start}-{batch_end}")
        
        with ThreadPoolExecutor(max_workers=THREADS) as executor:
            futures = {executor.submit(fetch, oid): oid for oid in range(batch_start, batch_end)}
            
            for future in tqdm(as_completed(futures), total=len(futures),
                               desc=f"OID {batch_start}-{batch_end}"):
                
                oid = futures[future]
                
                try:
                    result = future.result()
                    
                    if result == "FAILED":
                        failed_oids.append(oid)
                    elif result is None:
                        empty_count += 1
                    elif result:
                        batch_rows.append(result)
                        all_rows.append(result)
                        batch_rows_buffer.append(result)
                        
                except Exception as e:
                    log_debug(f"处理OID {oid} 时出错: {str(e)}")
                    failed_oids.append(oid)
        
        if batch_rows:
            # 检查是否达到批次大小，写入独立的Excel文件
            if len(batch_rows_buffer) >= BATCH_EXCEL_SIZE:
                batch_file = os.path.join(batch_dir, f"批次_{batch_counter}_{batch_rows_buffer[0]['oid']}_{batch_rows_buffer[-1]['oid']}.xlsx")
                save_to_excel(batch_rows_buffer, batch_file)
                insert_photos_to_excel(batch_rows_buffer, batch_file)
                log_debug(f"批次文件已保存: {batch_file}")
                batch_counter += 1
                batch_rows_buffer = []
            
            log_debug(f"批次 {batch_start}-{batch_end} 完成，成功: {len(batch_rows)}")
        
        time.sleep(1)
    
    # 处理剩余的数据
    if batch_rows_buffer:
        batch_file = os.path.join(batch_dir, f"批次_{batch_counter}_剩余_{len(batch_rows_buffer)}条.xlsx")
        save_to_excel(batch_rows_buffer, batch_file)
        insert_photos_to_excel(batch_rows_buffer, batch_file)
        log_debug(f"剩余批次文件已保存: {batch_file}")

def run_excel_matching(excel_file_path):
    """运行Excel匹配采集模式"""
    global all_rows, failed_oids, empty_count
    
    # 加载CSV缓存（使用配置的固定路径）
    if not load_survey_cache(CSV_POINT_FILE):
        log_debug("加载CSV缓存失败，无法继续")
        return
    
    # 从Excel读取oid列表
    oid_list = read_excel_oids(excel_file_path)
    if not oid_list:
        log_debug("未从Excel读取到任何oid，请检查文件格式")
        return
    
    log_debug(f"开始匹配采集，共 {len(oid_list)} 个oid")
    
    failed_oids = []
    all_rows = []
    empty_count = 0
    batch_rows_buffer = []
    
    # 创建批次输出目录
    batch_dir = os.path.join(OUTPUT_DIR, "匹配采集批次")
    os.makedirs(batch_dir, exist_ok=True)
    
    batch_counter = 1
    
    with ThreadPoolExecutor(max_workers=THREADS) as executor:
        futures = {executor.submit(fetch, oid): oid for oid in oid_list}
        
        for future in tqdm(as_completed(futures), total=len(futures),
                           desc=f"匹配采集"):
            
            oid = futures[future]
            
            try:
                result = future.result()
                
                if result == "FAILED":
                    failed_oids.append(oid)
                elif result is None:
                    empty_count += 1
                elif result:
                    all_rows.append(result)
                    batch_rows_buffer.append(result)
                    
                    # 检查是否达到批次大小，写入独立的Excel文件
                    if len(batch_rows_buffer) >= BATCH_EXCEL_SIZE:
                        batch_file = os.path.join(batch_dir, f"匹配批次_{batch_counter}_{batch_rows_buffer[0]['oid']}_{batch_rows_buffer[-1]['oid']}.xlsx")
                        save_to_excel(batch_rows_buffer, batch_file)
                        insert_photos_to_excel(batch_rows_buffer, batch_file)
                        log_debug(f"匹配批次文件已保存: {batch_file}")
                        batch_counter += 1
                        batch_rows_buffer = []
                        
            except Exception as e:
                log_debug(f"处理OID {oid} 时出错: {str(e)}")
                failed_oids.append(oid)
    
    # 处理剩余的数据
    if batch_rows_buffer:
        batch_file = os.path.join(batch_dir, f"匹配批次_{batch_counter}_剩余_{len(batch_rows_buffer)}条.xlsx")
        save_to_excel(batch_rows_buffer, batch_file)
        insert_photos_to_excel(batch_rows_buffer, batch_file)
        log_debug(f"剩余匹配批次文件已保存: {batch_file}")
    
    # 保存失败OID
    if failed_oids:
        pd.DataFrame({"oid": failed_oids}).to_excel(FAILED_FILE, index=False)

# ================= 主程序 ================= #

def main():
    """主程序入口"""
    log_debug("="*60)
    log_debug("管网测绘排查管点数据采集程序")
    log_debug("="*60)
    
    # 先加载CSV缓存（默认加载，两种模式都支持）
    log_debug(f"\n正在加载CSV管点信息表: {CSV_POINT_FILE}")
    cache_loaded = load_survey_cache(CSV_POINT_FILE)
    if cache_loaded:
        log_debug("CSV缓存加载成功！")
    else:
        log_debug("CSV缓存加载失败，匹配采集模式将不可用")
    
    # 先测试单个OID
    test_single_oid()
    
    # 选择模式
    print("\n" + "="*50)
    print("请选择运行模式:")
    print("1. 批量采集模式 (按OID范围采集)")
    print("2. Excel匹配采集模式 (根据Excel中的井号匹配采集)")
    print("="*50)
    
    mode = input("请输入模式编号 (1 或 2): ").strip()
    
    if mode == "2":
        # Excel匹配采集模式
        print("\n" + "="*50)
        print("Excel匹配采集模式")
        print("="*50)
        
        if not cache_loaded:
            print("CSV缓存未加载，无法进行匹配采集！")
            log_debug("CSV缓存未加载，无法进行匹配采集")
            debug_log.close()
            return
        
        # 输入Excel文件路径
        excel_path = input("请输入包含井号的Excel文件路径 (A列从第二行开始): ").strip()
        if not excel_path:
            print("必须指定Excel文件路径！")
            log_debug("用户取消操作：未指定Excel文件路径")
            debug_log.close()
            return
        
        log_debug(f"CSV文件路径: {CSV_POINT_FILE}")
        log_debug(f"Excel文件路径: {excel_path}")
        
        confirm = input(f"\n确认开始匹配采集？(y/n): ")
        if confirm.lower() != 'y':
            log_debug("用户取消匹配采集")
            debug_log.close()
            return
        
        run_excel_matching(excel_path)
        
    else:
        # 批量采集模式
        print("\n" + "="*50)
        print("批量采集模式")
        print("="*50)
        print(f"起始OID: {START_OID}")
        print(f"结束OID: {END_OID}")
        print(f"每批次写入: {BATCH_EXCEL_SIZE} 条")
        
        confirm = input(f"\n确认开始批量采集？(y/n): ")
        if confirm.lower() != 'y':
            log_debug("用户取消批量采集")
            debug_log.close()
            return
        
        run_batch_collection()
    
    # 打印统计信息
    log_debug("\n" + "="*50)
    log_debug("采集完成统计")
    log_debug("="*50)
    log_debug(f"成功采集: {len(all_rows) if 'all_rows' in dir() else 0} 条")
    log_debug(f"空数据: {empty_count if 'empty_count' in dir() else 0} 条")
    log_debug(f"失败: {len(failed_oids) if 'failed_oids' in dir() else 0} 条")
    log_debug(f"失败OID保存: {FAILED_FILE}")
    log_debug(f"照片保存目录: {PHOTO_DIR}")
    
    # 统计照片下载情况（去重后）
    if 'all_rows' in dir() and all_rows:
        total_photos = 0
        unique_photos = set()
        for row in all_rows:
            total_photos += row.get("照片总数", 0)
            for photo_type in PHOTO_TYPES:
                path_key = f"{photo_type}_路径"
                if path_key in row and row[path_key]:
                    for path in row[path_key].split(';'):
                        if path:
                            unique_photos.add(path)
        
        log_debug(f"总共下载照片（含重复）: {total_photos} 张")
        log_debug(f"实际唯一照片: {len(unique_photos)} 张")
    
    debug_log.close()
    print(f"\n调试信息已保存到: {DEBUG_FILE}")
    print("采集完成")
    print(f"\n批次Excel文件已生成在: {os.path.join(OUTPUT_DIR, '批次文件')} 或 {os.path.join(OUTPUT_DIR, '匹配采集批次')}")
    print(f"照片类型对应关系已修正: ossPath3=开井照片, ossPath1=远景照片")
    print(f"照片命名格式: surveyNo_OSSPathX.jpg")
    print(f"每张图片大小调整为: {EXCEL_IMAGE_WIDTH} x {EXCEL_IMAGE_HEIGHT} 像素")
    
    if mode == "2":
        print(f"\n匹配采集完成！")
        print(f"CSV缓存文件: {CSV_POINT_FILE}")
        print(f"匹配Excel文件: {excel_path}")

if __name__ == "__main__":
    main()