import os
import re
import asyncio
import aiohttp
import pandas as pd
from tqdm import tqdm
import time

# ================= 配置区 ================= #
BASE_API_URL = "http://183.36.37.4:20017"
PIPELINE_EXCEL_PATH = r"E:\鄂州项目\管网测绘排查管线数据.csv"
CONCURRENT_LIMIT = 5          # 并发数（建议根据带宽和服务器承受能力调整）
MAX_RETRIES = 3               # 单个视频上传失败后最大重试次数
TOKEN = "Bearer eyJhbGciOiJIUzUxMiJ9.eyJsb2dpbl91c2VyX3NvdXJjZSI6IuacquefpSIsImxvZ2luX3VzZXJpZCI6MTIzMjYsImxvZ2luX3VzZXJfa2V5IjoiYTQ3MmU2MTctN2I3MS00MDBiLTg2ZmYtYTQ0NzU4ZTE2ZDEzIn0._3F0xQhx9GJXvRat6wqj6I_HTKYY-VrvGp3srACipwIehZODHZFCSdrQTWBqRyFMYVzJXgH3amEtkBgdWsa6Cw"

headers = {
    "Authorization": TOKEN,
    "projectId": "ezhou",
    "User-Agent": "Mozilla/5.0"
}

# ================= 全局缓存管线数据 ================= #
_PIPELINE_CACHE = None

def get_pipeline_df():
    """全局单例缓存管线 CSV 数据"""
    global _PIPELINE_CACHE
    if _PIPELINE_CACHE is None:
        print(f"📊 正在加载管线数据表（请稍候）: {PIPELINE_EXCEL_PATH}")
        df = pd.read_csv(
            PIPELINE_EXCEL_PATH,
            usecols=lambda col: col in ["fromSurveyNo", "toSurveyNo", "oid"],
            low_memory=False
        )
        df["fromSurveyNo"] = df["fromSurveyNo"].astype(str).str.strip()
        df["toSurveyNo"] = df["toSurveyNo"].astype(str).str.strip()
        _PIPELINE_CACHE = df
        print(f"✅ 管线数据表加载完成，共缓存 {len(df)} 条管段记录。")
    return _PIPELINE_CACHE

def clean_well_no(well_str):
    """去除井号中自带的 WS, YS, HS 等前缀，只保留纯编号（如 E01102091）"""
    if not well_str:
        return ""
    cleaned = re.sub(r'^(WS|YS|HS)', '', well_str, flags=re.IGNORECASE)
    return cleaned.strip()

def query_oid_by_wells(well_a, well_b):
    """从管线表中根据两个井号查询 OID 及对应的 ossPath 类型"""
    df = get_pipeline_df()
    clean_a = clean_well_no(well_a)
    clean_b = clean_well_no(well_b)

    match_forward = df[(df["fromSurveyNo"] == clean_a) & (df["toSurveyNo"] == clean_b)]
    if not match_forward.empty:
        return int(match_forward.iloc[0]["oid"]), "ossPath2"

    match_reverse = df[(df["fromSurveyNo"] == clean_b) & (df["toSurveyNo"] == clean_a)]
    if not match_reverse.empty:
        return int(match_reverse.iloc[0]["oid"]), "ossPath3"

    return None, None

def get_pipeline_segment(oid):
    """根据 OID 获取管段信息（井号对）"""
    df = get_pipeline_df()
    match = df[df["oid"] == oid]
    if not match.empty:
        row = match.iloc[0]
        return f"{row['fromSurveyNo']}->{row['toSurveyNo']}"
    return "未知管段"

def parse_info_from_filename(filename):
    """智能解析文件名"""
    try:
        base_name = os.path.basename(filename)
        name_core = os.path.splitext(base_name)[0]
        parts = name_core.split("_")

        forced_oss_path = None
        for p in parts:
            if p.lower() in ["osspath2", "osspath3"]:
                forced_oss_path = p.lower()

        if len(parts) >= 3:
            raw_well_a = parts[1]
            raw_well_b = parts[2]

            if any(char.isdigit() for char in raw_well_a) and any(char.isdigit() for char in raw_well_b):
                oid, oss_key = query_oid_by_wells(raw_well_a, raw_well_b)
                if oid and oss_key:
                    if forced_oss_path:
                        oss_key = "ossPath2" if forced_oss_path == "osspath2" else "ossPath3"
                    return oid, oss_key, None
    except Exception:
        pass
    return None, None, filename

def parse_oid_rules(rule_input):
    """
    解析 OID 规则，格式如: "29941-OSSPATH3, 29948-OSSPATH3"
    返回: [(oid, oss_key), ...]
    """
    rules = [r.strip() for r in rule_input.split(",") if r.strip()]
    result = []
    
    for rule in rules:
        # 支持 - 或 _ 分隔符
        parts = re.split(r'[-_]', rule)
        if len(parts) >= 2:
            oid_str = parts[0].strip()
            oss_direction = parts[1].strip().lower()
            
            if oid_str.isdigit():
                oid = int(oid_str)
                oss_key = "ossPath2" if "2" in oss_direction else "ossPath3"
                result.append((oid, oss_key))
            else:
                print(f"  ❌ OID 格式错误 [{rule}]，应为数字。")
        else:
            print(f"  ❌ 规则格式错误 [{rule}]，应为 'OID-OSSPATH2/3'")
    
    return result

async def upload_single_video_async(file_path, oid, oss_key, semaphore, position, root_dir):
    """
    单视频异步上传核心协程，内置重试机制（最多 MAX_RETRIES 次）
    position: 用于 tqdm 进度条的行位置（0 ~ CONCURRENT_LIMIT-1）
    """
    async with semaphore:
        filename = os.path.basename(file_path)
        rel_path = os.path.relpath(file_path, root_dir)
        object_name = f"videos/{rel_path.replace(os.sep, '/')}"
        file_size = os.path.getsize(file_path)
        
        # 获取管段号
        segment_info = get_pipeline_segment(oid)
        # 获取完整路径
        full_path = file_path

        # 重试循环
        for attempt in range(1, MAX_RETRIES + 1):
            retry_suffix = f" (重试 {attempt}/{MAX_RETRIES})" if attempt > 1 else ""
            print(f"📤 [开始上传{retry_suffix}] {filename} (OID: {oid}, 管段: {segment_info}, 方向: {oss_key})")

            try:
                # 1. 获取预签名上传 URL
                presign_url_api = f"{BASE_API_URL}/get_presigned_url_for_oss_upload"
                async with aiohttp.ClientSession(headers=headers) as temp_session:
                    async with temp_session.get(presign_url_api, params={"objectName": object_name}, timeout=15) as resp:
                        if resp.status != 200:
                            err_text = await resp.text()
                            print(f"❌ [获取预签名失败] {filename} (尝试 {attempt}/{MAX_RETRIES})")
                            if attempt == MAX_RETRIES:
                                return "FAILED", f"文件路径: {full_path}, OID: {oid}, 管段: {segment_info}, 获取预签名URL失败: {err_text}"
                            continue  # 重试
                        data = await resp.json() if "application/json" in resp.headers.get("content-type", "") else {"data": (await resp.text()).strip()}
                        upload_url = data.get("data")

                if not upload_url or not upload_url.startswith("http"):
                    print(f"❌ [无效上传地址] {filename} (尝试 {attempt}/{MAX_RETRIES})")
                    if attempt == MAX_RETRIES:
                        return "FAILED", f"文件路径: {full_path}, OID: {oid}, 管段: {segment_info}, 无效的上传地址"
                    continue

                # 2. 文件流上传（带进度条）
                put_headers = {"Content-Type": "video/mp4"}

                async def file_stream_with_progress(path):
                    loop = asyncio.get_running_loop()
                    chunk_size = 131072
                    with tqdm(
                        total=file_size,
                        desc=filename,
                        unit="B",
                        unit_scale=True,
                        unit_divisor=1024,
                        leave=False,
                        position=position,
                        mininterval=0.5
                    ) as pbar:
                        def blocking_read():
                            with open(path, "rb") as f:
                                while chunk := f.read(chunk_size):
                                    yield chunk
                        for chunk in await loop.run_in_executor(None, lambda: list(blocking_read())):
                            pbar.update(len(chunk))
                            yield chunk

                async with aiohttp.ClientSession(headers=headers) as temp_session:
                    async with temp_session.put(upload_url, data=file_stream_with_progress(file_path), headers=put_headers, timeout=600) as put_resp:
                        if put_resp.status not in [200, 204]:
                            err_text = await put_resp.text()
                            print(f"❌ [OSS上传失败] {filename} (尝试 {attempt}/{MAX_RETRIES})")
                            if attempt == MAX_RETRIES:
                                return "FAILED", f"文件路径: {full_path}, OID: {oid}, 管段: {segment_info}, OSS上传失败: {err_text}"
                            continue  # 重试

                    # 3. 更新后端 OSS 路径
                    update_api = f"{BASE_API_URL}/line/updateLineOssVideo"
                    payload = {"fid": oid, oss_key: object_name}
                    async with temp_session.post(update_api, json=payload, timeout=15) as update_resp:
                        if update_resp.status == 200:
                            print(f"✅ [上传成功并同步] {filename} (OID: {oid}, 管段: {segment_info})")
                            return "SUCCESS", oid
                        else:
                            err_text = await update_resp.text()
                            print(f"❌ [后端同步失败] {filename} (尝试 {attempt}/{MAX_RETRIES})")
                            if attempt == MAX_RETRIES:
                                return "FAILED", f"文件路径: {full_path}, OID: {oid}, 管段: {segment_info}, 后端状态同步失败: {err_text}"
                            continue  # 重试

            except Exception as e:
                print(f"❌ [上传异常] {filename} (尝试 {attempt}/{MAX_RETRIES}): {e}")
                if attempt == MAX_RETRIES:
                    return "FAILED", f"文件路径: {full_path}, OID: {oid}, 管段: {segment_info}, 异常: {e}"
                # 否则继续重试

        # 理论上不会走到这里，但以防万一
        return "FAILED", f"文件路径: {full_path}, OID: {oid}, 管段: {segment_info}, 超过最大重试次数"

async def batch_upload_runner(tasks_meta, root_dir):
    """并发执行上传任务队列，每个任务分配独立的进度条位置"""
    semaphore = asyncio.Semaphore(CONCURRENT_LIMIT)

    tasks = [
        upload_single_video_async(
            item["path"],
            item["oid"],
            item["oss_key"],
            semaphore,
            i % CONCURRENT_LIMIT,
            root_dir
        )
        for i, item in enumerate(tasks_meta)
    ]

    success_count = 0
    failed_list = []

    for future in asyncio.as_completed(tasks):
        status, info = await future
        if status == "SUCCESS":
            success_count += 1
        else:
            failed_list.append(info)

    print(f"\n✨ 本轮任务结束 | 成功: {success_count} | 失败: {len(failed_list)}")
    if failed_list:
        print("⚠️ 失败详情:")
        for item in failed_list[:10]:
            print(f" - {item}")

def scan_videos_in_path(target_path):
    """递归扫描目录及其所有子目录，返回所有 .mp4 文件路径列表"""
    video_files = []
    if os.path.isfile(target_path) and target_path.lower().endswith(".mp4"):
        video_files.append(target_path)
    elif os.path.isdir(target_path):
        # 使用 os.walk 递归遍历所有子目录
        for root, dirs, files in os.walk(target_path):
            for file in files:
                if file.lower().endswith(".mp4"):
                    video_files.append(os.path.join(root, file))
    return video_files

# ================= 交互主程序 ================= #
def main():
    try:
        get_pipeline_df()
    except Exception as e:
        print(f"❌ 加载管线表失败: {e}")
        return

    while True:
        print("\n=================== 视频智能上传系统 ===================")
        print("1. 批量全自动扫描并上传本地目录视频")
        print("2. 单独精准选择文件夹或单视频靶向上传")
        print("3. 退出系统")
        choice = input("请选择操作模式 (1/2/3): ").strip()

        if choice == "3":
            break

        if choice == "1":
            local_dir = input(r"请输入要扫描的文件夹路径 (直接回车默认使用当前默认路径): ").strip().strip('"')
            if not local_dir:
                local_dir = r"E:\鄂州项目\新建文件夹"

            print(f"📂 正在递归扫描目录及所有子目录: {local_dir}")
            all_videos = scan_videos_in_path(local_dir)
            print(f"🔍 找到共计 {len(all_videos)} 个视频文件。")

            matched_tasks = []
            unmatched_files = []

            # 第一遍：分离匹配和未匹配
            for path in all_videos:
                filename = os.path.basename(path)
                oid, oss_key, _ = parse_info_from_filename(filename)
                if oid and oss_key:
                    matched_tasks.append({"path": path, "oid": oid, "oss_key": oss_key})
                else:
                    unmatched_files.append(path)

            # ========== 先展示未匹配的文件 ========== #
            if unmatched_files:
                print(f"\n⚠️ 共有 {len(unmatched_files)} 个视频文件未能自动匹配：")
                for idx, fpath in enumerate(unmatched_files, 1):
                    print(f"  [{idx}] {os.path.basename(fpath)}")

                interact = input("\n是否通过输入规则来手动补录并上传？(y/n): ").strip().lower()
                if interact == 'y':
                    manual_tasks = []

                    for fpath in unmatched_files:
                        filename = os.path.basename(fpath)
                        print(f"\n📁 正在为文件处理规则: [{filename}]")
                        print("💡 提示：输入多段规则，用逗号隔开。")
                        print("   支持两种格式：")
                        print("   1) 管线规则: E01207530-E01207531-OSSPATH2")
                        print("   2) OID规则: 29941-OSSPATH3, 29948-OSSPATH3")
                        rule_input = input("请输入规则: ").strip()

                        if not rule_input:
                            print("⚠️ 未输入规则，跳过此视频。")
                            continue

                        # 检查是否为 OID 规则（纯数字+OSSPATH）
                        oid_rules = parse_oid_rules(rule_input)
                        if oid_rules:
                            # 使用 OID 规则
                            for oid, oss_key in oid_rules:
                                manual_tasks.append({"path": fpath, "oid": oid, "oss_key": oss_key})
                                print(f"  ✅ 添加 OID 规则: OID={oid}, {oss_key}")
                            continue

                        # 否则尝试解析为管线规则（井号格式）
                        rules = [r.strip() for r in rule_input.split(",") if r.strip()]

                        for single_rule in rules:
                            rule_parts = single_rule.replace("_", "-").split("-")
                            if len(rule_parts) < 3:
                                print(f"  ❌ 规则格式错误 [{single_rule}]（应为 起始井-终止井-osspath2/3），跳过。")
                                continue

                            well_a = rule_parts[0].strip()
                            well_b = rule_parts[1].strip()
                            oss_direction = rule_parts[2].strip().lower()
                            oss_key = "ossPath2" if "2" in oss_direction else "ossPath3"

                            oid, _ = query_oid_by_wells(well_a, well_b)

                            if not oid:
                                print(f"  ❌ 在管线表中未找到 [{well_a} 到 {well_b}] 对应的 OID。")
                                manual_oid_str = input(f"  👉 请输入管段 [{well_a} -> {well_b}] 对应的 OID: ").strip()
                                if manual_oid_str.isdigit():
                                    oid = int(manual_oid_str)
                                else:
                                    print("  ❌ 输入的 OID 无效，跳过此管段。")
                                    continue
                            else:
                                print(f"  ✅ 成功在管线表中匹配到管段 [{well_a} -> {well_b}] 的 OID: {oid}")

                            manual_tasks.append({"path": fpath, "oid": oid, "oss_key": oss_key})

                    # 将手动补录的任务添加到匹配列表中
                    matched_tasks.extend(manual_tasks)

            # ========== 统一上传所有匹配到的任务 ========== #
            if matched_tasks:
                print(f"\n🚀 共 {len(matched_tasks)} 个任务准备上传（包含自动匹配和手动补录）...")
                
                # 记录开始时间
                start_time = time.time()
                
                asyncio.run(batch_upload_runner(matched_tasks, local_dir))
                
                # 记录结束时间并计算耗时
                end_time = time.time()
                elapsed_time = end_time - start_time
                hours = int(elapsed_time // 3600)
                minutes = int((elapsed_time % 3600) // 60)
                seconds = int(elapsed_time % 60)
                print(f"⏱️ 总上传耗时: {hours}小时 {minutes}分钟 {seconds}秒")
            else:
                print("\n⚠️ 没有可上传的任务。")

        elif choice == "2":
            target_path = input("请输入要上传的【单个视频文件全路径】或【文件夹路径】: ").strip().strip('"')
            if not os.path.exists(target_path):
                print("❌ 路径不存在，请重新输入。")
                continue

            root_dir = os.path.dirname(target_path) if os.path.isfile(target_path) else target_path
            videos = scan_videos_in_path(target_path)
            print(f"🔍 目标路径下共找到 {len(videos)} 个视频。")

            target_tasks = []
            for path in videos:
                filename = os.path.basename(path)
                oid, oss_key, _ = parse_info_from_filename(filename)

                if not oid or not oss_key:
                    print(f"\n⚠️ 目标文件 [{filename}] 无法自动识别。")
                    print("💡 提示：输入多段规则，用逗号隔开。")
                    print("   支持两种格式：")
                    print("   1) 管线规则: E01207530-E01207531-OSSPATH2")
                    print("   2) OID规则: 29941-OSSPATH3, 29948-OSSPATH3")
                    rule_input = input("请输入规则: ").strip()
                    
                    # 检查是否为 OID 规则（纯数字+OSSPATH）
                    oid_rules = parse_oid_rules(rule_input)
                    if oid_rules:
                        # 使用 OID 规则
                        for oid, oss_key in oid_rules:
                            target_tasks.append({"path": path, "oid": oid, "oss_key": oss_key})
                            print(f"  ✅ 添加 OID 规则: OID={oid}, {oss_key}")
                        continue

                    # 否则尝试解析为管线规则（井号格式）
                    rules = [r.strip() for r in rule_input.split(",") if r.strip()]

                    for single_rule in rules:
                        rule_parts = single_rule.replace("_", "-").split("-")
                        if len(rule_parts) >= 3:
                            well_a, well_b = rule_parts[0].strip(), rule_parts[1].strip()
                            oss_direction = rule_parts[2].strip().lower()
                            oss_key = "ossPath2" if "2" in oss_direction else "ossPath3"
                            sub_oid, _ = query_oid_by_wells(well_a, well_b)
                        else:
                            sub_oid = None

                        if not sub_oid:
                            print(f"  ❌ 规则 [{single_rule}] 未能在表中找到 OID。")
                            manual_oid_str = input("  👉 请手动输入 OID: ").strip()
                            if manual_oid_str.isdigit():
                                sub_oid = int(manual_oid_str)
                            else:
                                continue

                        target_tasks.append({"path": path, "oid": sub_oid, "oss_key": oss_key})
                else:
                    target_tasks.append({"path": path, "oid": oid, "oss_key": oss_key})

            if target_tasks:
                print(f"\n🚀 开始执行靶向上传...")
                
                # 记录开始时间
                start_time = time.time()
                
                asyncio.run(batch_upload_runner(target_tasks, root_dir))
                
                # 记录结束时间并计算耗时
                end_time = time.time()
                elapsed_time = end_time - start_time
                hours = int(elapsed_time // 3600)
                minutes = int((elapsed_time % 3600) // 60)
                seconds = int(elapsed_time % 60)
                print(f"⏱️ 总上传耗时: {hours}小时 {minutes}分钟 {seconds}秒")

        else:
            print("❌ 输入错误，请重新选择。")

if __name__ == "__main__":
    main()