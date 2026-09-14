import requests
import json
import time
import uuid
import pandas as pd
import networkx as nx
import os
import re

# ==================== 1. 配置区 ==================== #
FETCH_POINT_URL = "http://zd.ecovista.com.cn:20017/point/getPointByOid"
UPDATE_POINT_URL = "http://zd.ecovista.com.cn:20017/point/update"
DELETE_POINT_URL = "http://zd.ecovista.com.cn:20017/point/delete"
FETCH_LINE_URL   = "http://zd.ecovista.com.cn:20017/line/getLineByOid"
UPDATE_LINE_URL  = "http://zd.ecovista.com.cn:20017/line/update" 
DELETE_LINE_URL  = "http://zd.ecovista.com.cn:20017/line/delete"

# 缺陷服务地址（保持与您抓包一致）
DEFECT_BASE_URL = "http://183.36.37.4:20017"
FETCH_DEFECT_URL = DEFECT_BASE_URL + "/defect/getDefectByOid"
UPDATE_DEFECT_URL_SINGLE = DEFECT_BASE_URL + "/defect/update"
DELETE_DEFECT_URL = DEFECT_BASE_URL + "/defect/delete"
ADD_DEFECT_URL    = "http://zd.ecovista.com.cn:20017/defect/insert"
UPDATE_DEFECT_URL = "http://zd.ecovista.com.cn:20017/defect/update"

# 管点映射文件（包含井号 surveyNo 和 OID oid 两列，列名必须完全匹配）- 改为CSV格式
POINT_MAPPING_FILE_PATH = r"E:\鄂州项目\管网测绘排查管点数据.csv"  # 改为.csv

TOKEN = "Bearer eyJhbGciOiJIUzUxMiJ9.eyJsb2dpbl91c2VyX3NvdXJjZSI6IuacquefpSIsImxvZ2luX3VzZXJpZCI6MTIzMjYsImxvZ2luX3VzZXJfa2V5IjoiOTkwOWZhZDgtZmZhYy00MjQ4LThmNmUtMjVlYjZjMDY2MjM3In0.-fCCt4Z-QJNlZnt1XZbmdaQnrDyzRtFmgB4_LckEP4ge88y4_5LAnAWAc-xWMOWG3qnE6hdzTymuiJKS2K8BKg"
LOG_FILE_PATH     = r"E:\鄂州项目\鄂州测绘数据记录\数据修改留痕日志.txt"
EXCEL_LOG_PATH    = r"E:\鄂州项目\缺陷上传记录7.22.xlsx"
OID_FILE_PATH     = r"E:\鄂州项目\管网测绘排查管线数据.csv"  # 改为.csv
BATCH_IMPORT_PATH = r"E:\鄂州项目\7.22缺陷记录(已上传后台).xlsx"

headers = {
    "Accept": "application/json, text/plain, */*",
    "Authorization": TOKEN,
    "projectId": "ezhou",
    "Content-Type": "application/json;charset=UTF-8",
    "User-Agent": "Mozilla/5.0 (Linux; Android 10; Mobile)"
}

session = requests.Session()
session.headers.update(headers)

TOPOLOGY_GRAPH = nx.Graph()
POINT_MAPPING = {}   # 全局变量，存储 surveyNo -> oid 映射

# ==================== 记录功能 ==================== #
def record_to_excel(record_data):
    new_df = pd.DataFrame([record_data])
    if os.path.exists(EXCEL_LOG_PATH):
        try:
            df = pd.read_excel(EXCEL_LOG_PATH)
            df = pd.concat([df, new_df], ignore_index=True)
            df.to_excel(EXCEL_LOG_PATH, index=False)
        except Exception as e:
            print(f"⚠️ Excel记录失败: {e}")
    else:
        new_df.to_excel(EXCEL_LOG_PATH, index=False)

# ==================== 辅助功能 ==================== #
def load_topology():
    global TOPOLOGY_GRAPH
    if not os.path.exists(OID_FILE_PATH):
        print(f"❌ 错误：拓扑文件不存在: {OID_FILE_PATH}")
        return
    try:
        # 改为读取CSV文件，添加 low_memory=False 避免类型警告
        df = pd.read_csv(OID_FILE_PATH, low_memory=False)
        required_columns = ['fromSurveyNo', 'toSurveyNo', 'oid', 'length']
        for col in required_columns:
            if col not in df.columns:
                raise ValueError(f"❌ 拓扑数据表缺失必要列: {col}")
        for index, row in df.iterrows():
            f_node = str(row['fromSurveyNo']).strip()
            t_node = str(row['toSurveyNo']).strip()
            try:
                length = float(row['length'])
            except (ValueError, TypeError):
                raise ValueError(f"❌ 数据错误：第 {index+2} 行的 length 值 '{row['length']}' 无效")
            TOPOLOGY_GRAPH.add_edge(f_node, t_node, oid=row['oid'], length=length, from_node=f_node, to_node=t_node)
        print(f"✅ 拓扑图加载完成，共 {TOPOLOGY_GRAPH.number_of_nodes()} 个节点，{TOPOLOGY_GRAPH.number_of_edges()} 个管段。")
    except Exception as e:
        print(f"❌ 拓扑加载失败，请检查 CSV 文件格式: {e}")
        raise

def load_point_mapping():
    """
    加载管点映射表（surveyNo -> oid），存入全局 POINT_MAPPING
    只应在程序启动时调用一次。
    """
    global POINT_MAPPING
    mapping = {}
    if not os.path.exists(POINT_MAPPING_FILE_PATH):
        print(f"❌ 管点映射文件不存在: {POINT_MAPPING_FILE_PATH}")
        POINT_MAPPING = {}
        return
    try:
        # 改为读取CSV文件，添加 low_memory=False 避免类型警告
        df = pd.read_csv(POINT_MAPPING_FILE_PATH, low_memory=False)
        if 'surveyNo' not in df.columns or 'oid' not in df.columns:
            print(f"❌ 映射文件缺少列 'surveyNo' 或 'oid'，现有列: {df.columns.tolist()}")
            POINT_MAPPING = {}
            return
        for _, row in df.iterrows():
            survey_no = str(row['surveyNo']).strip()
            oid = row['oid']
            if pd.notna(survey_no) and pd.notna(oid):
                mapping[survey_no] = int(oid) if str(oid).isdigit() else oid
        POINT_MAPPING = mapping
        print(f"✅ 管点映射表加载成功，共 {len(POINT_MAPPING)} 条记录。")
    except Exception as e:
        print(f"❌ 加载管点映射表失败: {e}")
        POINT_MAPPING = {}

def format_wkt(input_str):
    s = str(input_str).strip()
    if "h" in s and "~" in s: return s
    if s.isdigit():
        if len(s) == 3: return f"{s[0]}h~{s[1:]}h"
        if len(s) == 4: return f"{int(s[:2])}h~{s[2:]}h"
        if len(s) == 2: return f"{s[0]}h~{s[1]}h"
    return s

def parse_distance(dist_val):
    val_str = str(dist_val).strip()
    try:
        if '-' in val_str: return float(val_str.split('-')[0].strip())
        else: return float(val_str)
    except: return 0.0

def parse_detect_dir(dir_val):
    val = str(dir_val).strip()
    if '正' in val or val == '1': return 1
    if '反' in val or val == '0' or val == '2': return 0
    return 1

def smart_cast(old_value, input_string):
    if old_value is None: return input_string
    try:
        if isinstance(old_value, int): return int(input_string)
        elif isinstance(old_value, float): return float(input_string)
        elif isinstance(old_value, list): return json.loads(input_string)
        return str(input_string)
    except: return input_string

def log_change(msg):
    try:
        with open(LOG_FILE_PATH, "a", encoding="utf-8") as f:
            f.write(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {msg}\n")
    except Exception as e: print(f"⚠️ 日志写入失败: {e}")

# ==================== 删除管点/管线（保持不变） ==================== #
def delete_point_by_oid(point_oid):
    try:
        point_data = get_point_detail(point_oid)
        survey_no = point_data.get('surveyNo', '未知') if point_data else '未知'
        if survey_no != '未知' and survey_no in TOPOLOGY_GRAPH:
            connected = get_lines_by_point_survey_no(survey_no)
            if connected:
                print(f"⚠️ 管点 {point_oid} 关联了 {len(connected)} 条管线")
                for info in connected:
                    print(f"   - 管线OID: {info.get('oid')}")
                confirm = input("是否强制删除管点及其关联管线？(y/n): ").strip().lower()
                if confirm != 'y':
                    return False
                for info in connected:
                    line_oid = info.get('oid')
                    if line_oid:
                        delete_line_by_oid(line_oid)
        r = session.post(DELETE_POINT_URL, params={"oid": point_oid}, timeout=10)
        if r.status_code == 200:
            result = r.json()
            if result.get('code') == 200:
                print(f"✅ 管点 [{point_oid}] 已成功删除。")
                record_to_excel({"时间": time.strftime('%Y-%m-%d %H:%M:%S'), "OID": point_oid, "缺陷": "删除管点", "UUID": survey_no, "状态": "删除成功"})
                log_change(f"【删除管点】OID: {point_oid} | SurveyNo: {survey_no}")
                return True
            else:
                print(f"❌ 删除失败: {result.get('msg')}")
                return False
        else:
            print(f"❌ 删除失败 (状态码 {r.status_code}): {r.text}")
            return False
    except Exception as e:
        print(f"❌ 删除管点异常: {e}")
        return False

def delete_line_by_oid(line_oid):
    try:
        line_data = get_line_detail(line_oid)
        from_no = line_data.get('fromSurveyNo', '未知') if line_data else '未知'
        to_no = line_data.get('toSurveyNo', '未知') if line_data else '未知'
        defects = get_defects_by_line_oid(line_oid)
        if defects:
            print(f"📊 管线 {line_oid} 下有 {len(defects)} 个缺陷，正在删除...")
            for defect in defects:
                defect_oid = defect.get('oid')  # 注意缺陷的oid字段
                if defect_oid:
                    delete_defect_by_oid(defect_oid, line_oid, silent=True)
        r = session.post(DELETE_LINE_URL, params={"oid": line_oid}, timeout=10)
        if r.status_code == 200:
            result = r.json()
            if result.get('code') == 200:
                print(f"✅ 管线 [{line_oid}] 已成功删除。")
                record_to_excel({"时间": time.strftime('%Y-%m-%d %H:%M:%S'), "OID": line_oid, "缺陷": "删除管线", "UUID": f"{from_no}->{to_no}", "状态": "删除成功"})
                log_change(f"【删除管线】OID: {line_oid} | {from_no}->{to_no}")
                return True
            else:
                print(f"❌ 删除失败: {result.get('msg')}")
                return False
        else:
            print(f"❌ 删除失败 (状态码 {r.status_code}): {r.text}")
            return False
    except Exception as e:
        print(f"❌ 删除管线异常: {e}")
        return False

# ==================== 缺陷相关函数（使用OID） ==================== #
def get_defect_by_oid(defect_oid):
    """根据缺陷OID查询详情（支持oid和id两种参数）"""
    try:
        resp = session.get(FETCH_DEFECT_URL, params={"oid": defect_oid}, timeout=10)
        if resp.status_code == 200:
            data = resp.json().get("data")
            if data:
                return data
    except Exception as e:
        print(f"⚠️ 查询缺陷(oid参数)失败: {e}")
    # 备用：有些服务用id参数
    try:
        resp = session.get(FETCH_DEFECT_URL, params={"id": defect_oid}, timeout=10)
        if resp.status_code == 200:
            data = resp.json().get("data")
            if data:
                return data
    except Exception as e:
        print(f"⚠️ 查询缺陷(id参数)失败: {e}")
    print(f"❌ 未找到缺陷 OID: {defect_oid}")
    return None

def show_defect_details(defect_oid):
    defect_data = get_defect_by_oid(defect_oid)
    if not defect_data:
        print(f"❌ 未找到缺陷 OID: {defect_oid}")
        return
    print(f"\n📊 ======= 缺陷详细信息 (OID: {defect_oid}) =======")
    print(json.dumps(defect_data, indent=4, ensure_ascii=False))
    print("==================================================\n")
    print("📌 缺陷摘要:")
    print(f"  缺陷OID: {defect_data.get('oid', '未知')}")
    print(f"  缺陷ID: {defect_data.get('id', '未知')}")
    print(f"  缺陷类型: {defect_data.get('lineDefect', '未知')}")
    print(f"  缺陷等级: {defect_data.get('defectLevel', '未知')}级")
    print(f"  缺陷位置: {defect_data.get('defectSpoint', 0)}m - {defect_data.get('defectEpoint', 0)}m")
    print(f"  检测方向: {'正向' if defect_data.get('detectDir') == 1 else '反向'}")
    print(f"  所属管线: {defect_data.get('fromSurveyNo', '未知')} -> {defect_data.get('toSurveyNo', '未知')}")
    print(f"  全局ID: {defect_data.get('globalid', '未知')}")
    print(f"  缺陷描述: {defect_data.get('defectDescription', '未知')}")
    print(f"  环状位置: {defect_data.get('defectWkt', '未知')}")
    return defect_data

def delete_defect_by_oid(defect_oid, line_oid=None, silent=False):
    """
    根据缺陷OID删除缺陷（尝试两种payload格式）
    """
    try:
        # 获取缺陷信息用于日志
        defect_data = get_defect_by_oid(defect_oid)
        defect_name = defect_data.get('lineDefect', '未知') if defect_data else '未知'
        globalid = defect_data.get('globalid', '未知') if defect_data else '未知'
    except:
        defect_name = '未知'
        globalid = '未知'

    # 尝试两种格式：{"oid": oid} 和 {"defect": {"oid": oid}}
    payloads = [
        {"oid": defect_oid},                    # 格式1：直接oid
        {"defect": {"oid": defect_oid}}         # 格式2：嵌套defect对象
    ]
    for idx, payload in enumerate(payloads, 1):
        try:
            r = session.post(DELETE_DEFECT_URL, json=payload, timeout=10)
            if r.status_code == 200:
                result = r.json()
                if result.get('code') == 200:
                    if not silent:
                        print(f"✅ 缺陷 [{defect_oid}] 已成功删除 (使用格式{idx})。")
                    record_to_excel({
                        "时间": time.strftime('%Y-%m-%d %H:%M:%S'),
                        "OID": line_oid or defect_oid,
                        "缺陷": f"删除缺陷:{defect_name}",
                        "UUID": globalid,
                        "状态": "删除成功"
                    })
                    log_change(f"【删除缺陷】缺陷OID: {defect_oid} | 名称: {defect_name} | 管线OID: {line_oid} | GlobalID: {globalid}")
                    return True
                else:
                    if not silent:
                        print(f"⚠️ 格式{idx}返回错误: {result.get('msg')}")
            else:
                if not silent:
                    print(f"⚠️ 格式{idx}状态码 {r.status_code}: {r.text[:200]}")
        except Exception as e:
            if not silent:
                print(f"⚠️ 格式{idx}异常: {e}")
    if not silent:
        print(f"❌ 删除缺陷 [{defect_oid}] 失败，所有尝试均未成功。")
    return False

def get_defects_by_line_oid(line_oid):
    try:
        resp = session.get(FETCH_DEFECT_URL, params={"lineOid": line_oid}, timeout=10)
        if resp.status_code == 200:
            data = resp.json().get("data")
            if isinstance(data, list):
                return data
            elif isinstance(data, dict):
                return [data] if data else []
        return []
    except Exception as e:
        print(f"⚠️ 获取管线缺陷列表失败: {e}")
        return []

def get_line_detail(line_oid):
    try:
        resp = session.get(FETCH_LINE_URL, params={"oid": line_oid}, timeout=10)
        if resp.status_code == 200:
            return resp.json().get("data")
        return None
    except:
        return None

# ==================== 缺陷修改功能 ==================== #
def update_defect_field(defect_oid, field_name, new_value):
    defect_data = get_defect_by_oid(defect_oid)
    if not defect_data:
        print(f"❌ 未找到缺陷 OID: {defect_oid}")
        return False
    if field_name not in defect_data:
        print(f"❌ 字段 '{field_name}' 不存在")
        return False
    old_value = defect_data[field_name]
    print(f"📌 当前值: {old_value}")
    try:
        if isinstance(old_value, int):
            new_value = int(new_value)
        elif isinstance(old_value, float):
            new_value = float(new_value)
        elif isinstance(old_value, bool):
            new_value = new_value.lower() in ['true', '1', 'yes', 'y']
        elif isinstance(old_value, list):
            new_value = json.loads(new_value)
    except Exception as e:
        print(f"⚠️ 类型转换失败: {e}")
    defect_data[field_name] = new_value
    try:
        r_update = session.post(UPDATE_DEFECT_URL_SINGLE, json=defect_data, timeout=10)
        if r_update.status_code == 200:
            result = r_update.json()
            if result.get('code') == 200:
                print(f"✅ 更新成功: {old_value} -> {new_value}")
                log_change(f"【缺陷修改】OID:{defect_oid} {field_name}: {old_value}->{new_value}")
                record_to_excel({"时间": time.strftime('%Y-%m-%d %H:%M:%S'), "OID": defect_oid, "缺陷": f"修改字段:{field_name}", "UUID": defect_data.get('globalid','未知'), "状态": f"更新成功: {old_value}->{new_value}"})
                return True
            else:
                print(f"❌ 更新失败: {result.get('msg')}")
                return False
        else:
            print(f"❌ 请求失败 ({r_update.status_code}): {r_update.text[:200]}")
            return False
    except Exception as e:
        print(f"❌ 异常: {e}")
        return False

def update_defect_multiple_fields(defect_oid, fields_dict):
    defect_data = get_defect_by_oid(defect_oid)
    if not defect_data:
        print(f"❌ 未找到缺陷 OID: {defect_oid}")
        return False
    updated = []
    for k, v in fields_dict.items():
        if k not in defect_data:
            print(f"⚠️ 跳过不存在的字段: {k}")
            continue
        old = defect_data[k]
        try:
            if isinstance(old, int): v = int(v)
            elif isinstance(old, float): v = float(v)
            elif isinstance(old, bool): v = v.lower() in ['true','1']
        except: pass
        defect_data[k] = v
        updated.append(f"{k}: {old}->{v}")
    if not updated:
        print("❌ 没有字段被更新")
        return False
    try:
        r_update = session.post(UPDATE_DEFECT_URL_SINGLE, json=defect_data, timeout=10)
        if r_update.status_code == 200:
            result = r_update.json()
            if result.get('code') == 200:
                print(f"✅ 批量更新成功: {', '.join(updated)}")
                log_change(f"【缺陷批量修改】OID:{defect_oid} 更新:{', '.join(updated)}")
                return True
            else:
                print(f"❌ 更新失败: {result.get('msg')}")
                return False
        else:
            print(f"❌ 请求失败 ({r_update.status_code}): {r_update.text[:200]}")
            return False
    except Exception as e:
        print(f"❌ 异常: {e}")
        return False

def defect_edit_console(defect_oid):
    print(f"\n{'='*60}")
    print(f"   🔧 缺陷编辑控制台 - OID: {defect_oid}")
    print("   [1] 查看缺陷详细信息")
    print("   [2] 修改单个字段")
    print("   [3] 批量修改多个字段")
    print("   [4] 修改缺陷位置信息 (起点/终点/环状位置)")
    print("   [5] 修改缺陷类型/等级")
    print("   [6] 删除此缺陷")
    print("   [b] 返回")
    print("="*60)
    choice = input("请选择操作: ").strip()
    
    if choice == '1':
        show_defect_details(defect_oid)
        return defect_edit_console(defect_oid)
    elif choice == '2':
        defect_data = get_defect_by_oid(defect_oid)
        if defect_data:
            print("\n📋 可用字段:")
            for key in defect_data.keys():
                print(f"   - {key}")
        field = input("\n请输入要修改的字段名: ").strip()
        if not field:
            return
        new_value = input(f"请输入 '{field}' 的新值: ").strip()
        if new_value:
            update_defect_field(defect_oid, field, new_value)
        return defect_edit_console(defect_oid)
    elif choice == '3':
        print("\n📝 批量修改（格式: 字段名=新值，多个用逗号分隔）")
        input_str = input("请输入修改内容: ").strip()
        if not input_str:
            return
        fields_dict = {}
        for item in input_str.split(','):
            if '=' in item:
                key, value = item.split('=', 1)
                fields_dict[key.strip()] = value.strip()
        if fields_dict:
            update_defect_multiple_fields(defect_oid, fields_dict)
        return defect_edit_console(defect_oid)
    elif choice == '4':
        print("\n📍 修改缺陷位置信息")
        spoint = input("起点位置(m) (留空不修改): ").strip()
        epoint = input("终点位置(m) (留空不修改): ").strip()
        wkt = input("环状位置 (留空不修改): ").strip()
        fields = {}
        if spoint: fields['defectSpoint'] = float(spoint)
        if epoint: fields['defectEpoint'] = float(epoint)
        if wkt: fields['defectWkt'] = format_wkt(wkt)
        if fields:
            update_defect_multiple_fields(defect_oid, fields)
        return defect_edit_console(defect_oid)
    elif choice == '5':
        print("\n🏷️ 修改缺陷类型和等级")
        for defect_name in DEFECT_DICTIONARY.keys():
            print(f"   - {defect_name}")
        defect_name = input("缺陷名称 (留空不修改): ").strip()
        level = input("缺陷等级 (1-5, 留空不修改): ").strip()
        fields = {}
        if defect_name and defect_name in DEFECT_DICTIONARY:
            config = DEFECT_DICTIONARY[defect_name]
            fields['lineDefect'] = defect_name
            fields['spriteId'] = config["spriteId"]
            fields['defectType'] = config["defectType"]
        if level and level.isdigit():
            fields['defectLevel'] = int(level)
        if fields:
            update_defect_multiple_fields(defect_oid, fields)
        return defect_edit_console(defect_oid)
    elif choice == '6':
        confirm = input(f"⚠️ 确认删除缺陷 [{defect_oid}]？(y/n): ").strip().lower()
        if confirm == 'y':
            line_oid = input("请输入该缺陷所属的管线OID (用于日志记录，可直接回车): ").strip()
            delete_defect_by_oid(defect_oid, line_oid if line_oid else None)
        return
    elif choice.lower() == 'b':
        return
    else:
        print("❌ 无效选择")
        return defect_edit_console(defect_oid)

# ==================== 全量缺陷核心矩阵字典 ==================== #
DEFECT_DICTIONARY = {
    "无": {"spriteId": "DA00", "defectType": 0, "default_wkt": ""},
    "沉积": {"spriteId": "DA01", "defectType": 1, "default_wkt": "0h~1h"},
    "结垢": {"spriteId": "DA02", "defectType": 1, "default_wkt": "0h~1h"},
    "障碍物": {"spriteId": "DA03", "defectType": 1, "default_wkt": "0h~1h"},
    "残墙、坝根": {"spriteId": "DA04", "defectType": 1, "default_wkt": "0h~1h"},
    "树根": {"spriteId": "DA05", "defectType": 1, "default_wkt": "0h~1h"},
    "浮渣": {"spriteId": "DA06", "defectType": 1, "default_wkt": "0h~1h"},
    "破裂": {"spriteId": "DA07", "defectType": 2, "default_wkt": "0h~1h"},
    "变形": {"spriteId": "DA08", "defectType": 2, "default_wkt": "0h~4h"},
    "腐蚀": {"spriteId": "DA09", "defectType": 2, "default_wkt": "0h~1h"},
    "错口": {"spriteId": "DA10", "defectType": 2, "default_wkt": "0h~1h"},
    "起伏": {"spriteId": "DA11", "defectType": 2, "default_wkt": "0h~1h"},
    "脱节": {"spriteId": "DA12", "defectType": 2, "default_wkt": "0h~1h"},
    "接口材料脱落": {"spriteId": "DA13", "defectType": 2, "default_wkt": "0h~1h"},
    "支管暗接": {"spriteId": "DA14", "defectType": 2, "default_wkt": "0h~1h"},
    "异物穿入": {"spriteId": "DA15", "defectType": 2, "default_wkt": "0h~1h"},
    "渗漏": {"spriteId": "DA16", "defectType": 2, "default_wkt": "0h~1h"},
}

# ==================== 批量导入缺陷（使用OID，无defectDescription） ==================== #
def batch_import_from_excel(file_path):
    try:
        df = pd.read_excel(file_path)
        print(f"📄 成功加载文件，共 {len(df)} 行数据...")
        for index, row in df.iterrows():
            raw_node_str = str(row['管段'])
            nodes = [n.strip() for n in raw_node_str.replace('-', '_').split('_')]
            if len(nodes) < 2: continue
            start_n, end_n = nodes[0], nodes[1]
            dist_str = str(row['缺陷距离']).strip()
            if "-" in dist_str:
                try:
                    start_dist = float(dist_str.split("-")[0].strip())
                    end_dist = float(dist_str.split("-")[1].strip())
                except:
                    start_dist = parse_distance(dist_str)
                    end_dist = start_dist + 0.1
            else:
                start_dist = parse_distance(dist_str)
                end_dist = start_dist + 0.1
            user_defined_dir = parse_detect_dir(str(row.get('检测方向', '1')))
            if start_n not in TOPOLOGY_GRAPH or end_n not in TOPOLOGY_GRAPH:
                print(f"⚠️ 第 {index+2} 行跳过: 节点 {start_n} 或 {end_n} 不在拓扑中")
                continue
            try:
                traverse_path = nx.shortest_path(TOPOLOGY_GRAPH, start_n, end_n, weight="length")
            except:
                print(f"⚠️ 第 {index+2} 行跳过: 节点不连通")
                continue
            curr_d = 0.0
            found_target = False
            for i in range(len(traverse_path)-1):
                u = traverse_path[i]; v = traverse_path[i+1]
                edge = TOPOLOGY_GRAPH.get_edge_data(u, v)
                seg_len = edge['length']
                if curr_d + seg_len >= start_dist and curr_d <= end_dist:
                    found_target = True
                    oid = edge['oid']
                    resp = session.get(FETCH_LINE_URL, params={"oid": oid}).json()
                    line_data = resp.get("data")
                    if not line_data: break
                    db_from = str(line_data.get('fromSurveyNo', '')).strip()
                    db_to = str(line_data.get('toSurveyNo', '')).strip()
                    dist_from_u_start = start_dist - curr_d
                    dist_from_u_end = end_dist - curr_d
                    if dist_from_u_start < 0: dist_from_u_start = 0
                    if dist_from_u_end > seg_len: dist_from_u_end = seg_len
                    is_aligned = (u == db_from)
                    if is_aligned:
                        physical_spoint = dist_from_u_start
                        physical_epoint = dist_from_u_end
                    else:
                        physical_spoint = seg_len - dist_from_u_end
                        physical_epoint = seg_len - dist_from_u_start
                    physical_spoint = max(0.0, physical_spoint)
                    physical_epoint = max(0.0, physical_epoint)
                    raw_c = str(row['缺陷']).strip()
                    level_match = re.search(r'(\d+)级', raw_c)
                    d_level = int(level_match.group(1)) if level_match else 3
                    defect_name = re.sub(r'\d+级', '', raw_c)
                    config = DEFECT_DICTIONARY.get(defect_name, DEFECT_DICTIONARY["破裂"])
                    defect_uuid = str(uuid.uuid4()).replace("-", "")
                    payload = {
                        "defectEpoint": round(physical_epoint, 2),
                        "defectLevel": d_level,
                        "defectLocation": round(((physical_spoint + physical_epoint) / 2) / seg_len, 2),
                        "defectSpoint": round(physical_spoint, 2),
                        "defectType": config["defectType"],
                        "defectWkt": format_wkt(str(row.get('环状位置', ''))),
                        "detectDir": user_defined_dir,
                        "fromCode": line_data.get('code', '未知'),
                        "fromGlobalid": line_data.get('globalid', ''),
                        "fromSurveyNo": line_data.get('fromSurveyNo', ''),
                        "lineDefect": defect_name,
                        "lineDefectMethod": str(row.get('检测方式', 'QV')),
                        "spriteId": config["spriteId"],
                        "toCode": line_data.get('toCode', '未知'),
                        "toGlobalid": line_data.get('globalid', ''),
                        "toSurveyNo": line_data.get('toSurveyNo', ''),
                        "globalid": defect_uuid,
                        "subprojectId": "ezhou"
                    }
                    post_resp = session.post(ADD_DEFECT_URL, json=payload, timeout=10)
                    if post_resp.status_code == 200:
                        record_to_excel({"时间": time.strftime('%Y-%m-%d %H:%M:%S'), "OID": oid, "缺陷": defect_name, "UUID": defect_uuid, "状态": f"导入成功(换算起点:{round(physical_spoint,2)}m)"})
                        print(f"✅ 第 {index+2} 行上传成功 | 宏观段:{start_n}-{end_n} | 命中物理OID:{oid} | 起点换算为:{round(physical_spoint,2)}m | 方向:{'正向' if user_defined_dir==1 else '反向'}")
                    else:
                        print(f"❌ 第 {index+2} 行 OID {oid} 提交失败: {post_resp.text[:200]}")
                    break
                curr_d += seg_len
            if not found_target:
                print(f"⚠️ 第 {index+2} 行未能匹配到有效管段")
    except Exception as e:
        print(f"❌ 批量处理异常: {e}")

# ==================== 单个修改终端（提示使用OID） ==================== #
def defect_management_sub_console(line_oid, online_line_data):
    print(f"\n==================================================")
    print(f"   🛠️  进入管线 [OID: {line_oid}] 缺陷精准同步终端")
    print("   [1] -> 新增一条缺陷 (Insert)")
    print("   [2] -> 修改/覆盖已有缺陷 (Update)")
    print("   [3] -> 删除缺陷 (Delete)")
    print("   [4] -> 查询缺陷详情 (Query by OID)")
    print("   [5] -> 编辑缺陷字段 (Edit Defect)")
    print("   [6] -> 删除此管线及其所有缺陷")
    print("   [n] -> 退出")
    print(f"==================================================")
    choice = input("请选择缺陷操作指令 >> ").strip()
    if choice == '3':
        defect_oid = input("⚠️ 请输入要删除的缺陷 OID (不是数字ID) >> ").strip()
        if defect_oid:
            delete_defect_by_oid(defect_oid, line_oid)
        else:
            print("❌ 请输入有效的OID")
        return
    if choice == '4':
        defect_oid = input("请输入缺陷 OID >> ").strip()
        if defect_oid:
            show_defect_details(defect_oid)
        return
    if choice == '5':
        defect_oid = input("请输入要编辑的缺陷 OID >> ").strip()
        if defect_oid:
            defect_edit_console(defect_oid)
        return
    if choice == '6':
        confirm = input(f"⚠️ 确认删除管线 [{line_oid}] 及其所有缺陷？(y/n): ").strip().lower()
        if confirm == 'y':
            delete_line_by_oid(line_oid)
        return
    if choice not in ['1', '2']:
        return

    pipe_length = float(online_line_data.get("length") or online_line_data.get("pipeLength") or 2.5)
    line_globalid = online_line_data.get("globalid") or f"L_{line_oid}"
    from_code = online_line_data.get("code") or "E01-L01"
    to_code = online_line_data.get("toCode") or from_code
    from_survey_no = online_line_data.get("fromSurveyNo") or "E01011162"
    to_survey_no = online_line_data.get("toSurveyNo") or "E01011160"
    defect_uuid = str(uuid.uuid4()).replace("-", "")
    print("\n✍️  --- 📥 像素级字段全量输入面板 ---")
    defect_name_input = input("-> 1. 输入缺陷名称 (默认: 破裂) >> ").strip() or "破裂"
    config = DEFECT_DICTIONARY.get(defect_name_input, {"spriteId": "", "defectType": 2, "default_wkt": "0h~1h"})
    method_input = input("-> 2. 检测方式 (默认: QV) >> ").strip() or "QV"
    if defect_name_input == "无":
        d_level_int, calc_spoint, calc_epoint, calc_location, final_wkt = 0, 0, pipe_length, 0.5, ""
    else:
        defect_level_val = input("-> 3. 缺陷等级 (默认 3) >> ").strip() or "3"
        d_level_int = int(defect_level_val) if defect_level_val.isdigit() else 3
        s_point_input = input("-> 4. 起点位置(m) >> ").strip() or "0.0"
        e_point_input = input("-> 5. 终点位置(m) >> ").strip() or "0.1"
        calc_spoint, calc_epoint = float(s_point_input), float(e_point_input)
        calc_location = round(((calc_spoint + calc_epoint) / 2) / pipe_length, 2)
        if calc_location > 1.0: calc_location = 0.5
        wkt_raw = input(f"-> 6. 环状位置/时钟 (默认: {config['default_wkt']}) >> ").strip() or config['default_wkt']
        final_wkt = format_wkt(wkt_raw)
    dir_input = input("-> 7. 检测方向 (0:反向, 1:正向, 默认: 1) >> ").strip() or "1"
    final_detect_dir = int(dir_input) if dir_input in ['0', '1'] else 0
    payload = {
        "defectEpoint": calc_epoint,
        "defectLevel": d_level_int,
        "defectLocation": calc_location,
        "defectRepairLevel": "I",
        "defectSpoint": calc_spoint,
        "defectType": config["defectType"],
        "defectWkt": final_wkt,
        "detectDir": final_detect_dir,
        "fromCode": from_code,
        "fromGlobalid": line_globalid,
        "fromSurveyNo": from_survey_no,
        "lineDefect": defect_name_input,
        "lineDefectMethod": method_input,
        "note": "",
        "spriteId": config["spriteId"],
        "subprojectId": "ezhou",
        "toCode": to_code,
        "toGlobalid": line_globalid,
        "toSurveyNo": to_survey_no,
        "globalid": defect_uuid
    }
    if choice == '2':
        # 修改时，需要原缺陷的OID（用于覆盖）
        defect_oid = input("-> 请输入要覆盖的缺陷 OID >> ").strip()
        if defect_oid:
            payload["oid"] = defect_oid  # 假设更新接口需要oid字段
        else:
            print("❌ 未输入OID，取消操作")
            return
    url = ADD_DEFECT_URL if choice == '1' else UPDATE_DEFECT_URL
    if input(f"确认提交？(y/n) >> ").strip().lower() == 'y':
        try:
            r = session.post(url, json=payload, timeout=10)
            if r.status_code == 200:
                print(f"📡 提交成功, UUID: {defect_uuid}")
                record_to_excel({"时间": time.strftime('%Y-%m-%d %H:%M:%S'), "OID": line_oid, "缺陷": defect_name_input, "UUID": defect_uuid, "状态": "成功"})
                log_change(f"【像素级同步】OID: {line_oid} | 缺陷: {defect_name_input} | UUID: {defect_uuid}")
            else:
                print(f"❌ 提交失败，状态码 {r.status_code}: {r.text[:200]}")
        except Exception as e:
            print(f"❌ 网络传输异常: {e}")

# ==================== 计算米数（不变） ==================== #
def calculate_total_length(file_path):
    if not os.path.exists(file_path):
        print(f"❌ 文件不存在: {file_path}")
        return
    try:
        df = pd.read_excel(file_path)
        if '管段' not in df.columns:
            print("❌ 表格中找不到列名 '管段'")
            return
        print(f"📄 成功加载计算文件，共 {len(df)} 行数据...")
        print("-" * 70)
        for index, row in df.iterrows():
            raw_node_str = str(row['管段']).strip()
            if not raw_node_str or raw_node_str == 'nan':
                continue
            nodes = [n.strip() for n in raw_node_str.replace('-', '_').split('_')]
            if len(nodes) < 2:
                print(f"⚠️ 第 {index+2} 行格式异常，跳过: {raw_node_str}")
                continue
            start_n, end_n = nodes[0], nodes[1]
            if start_n not in TOPOLOGY_GRAPH or end_n not in TOPOLOGY_GRAPH:
                print(f"⚠️ 目标: {raw_node_str} -> 节点不在拓扑网络中")
                continue
            try:
                traverse_path = nx.shortest_path(TOPOLOGY_GRAPH, start_n, end_n, weight="length")
                total_len = 0.0
                for i in range(len(traverse_path)-1):
                    u = traverse_path[i]; v = traverse_path[i+1]
                    edge = TOPOLOGY_GRAPH.get_edge_data(u, v)
                    total_len += edge['length']
                path_str = " -> ".join(traverse_path)
                print(f"✅ 目标: {raw_node_str} | 连接管段: {path_str} | 总米数: {round(total_len, 3)} m")
            except nx.NetworkXNoPath:
                print(f"⚠️ 目标: {raw_node_str} -> 节点之间不连通")
            except Exception as e:
                print(f"❌ 目标: {raw_node_str} -> 计算异常: {e}")
        print("-" * 70)
        print("🎉 完整米数计算完毕！\n")
    except Exception as e:
        print(f"❌ 读取计算文件时发生异常: {e}")

# ==================== 管点测绘状态管理（不变） ==================== #
def get_point_detail(oid):
    try:
        resp = session.get(FETCH_POINT_URL, params={"oid": oid}, timeout=10)
        if resp.status_code == 200:
            return resp.json().get("data")
        return None
    except:
        return None

def get_lines_by_point_survey_no(survey_no):
    connected_lines = []
    if survey_no not in TOPOLOGY_GRAPH:
        return connected_lines
    for neighbor in TOPOLOGY_GRAPH.neighbors(survey_no):
        edge_data = TOPOLOGY_GRAPH.get_edge_data(survey_no, neighbor)
        if edge_data:
            connected_lines.append({
                'oid': edge_data.get('oid'),
                'fromSurveyNo': edge_data.get('from_node', survey_no),
                'toSurveyNo': edge_data.get('to_node', neighbor),
                'length': edge_data.get('length', 0),
                'neighbor': neighbor
            })
    return connected_lines

def update_line_coordinate_status(line_oid, point_survey_no, is_recorded=True):
    try:
        resp = session.get(FETCH_LINE_URL, params={"oid": line_oid}, timeout=10)
        if resp.status_code != 200:
            return False
        line_data = resp.json().get("data")
        if not line_data:
            return False
        from_survey = line_data.get('fromSurveyNo', '')
        to_survey = line_data.get('toSurveyNo', '')
        if from_survey != point_survey_no and to_survey != point_survey_no:
            return False
        if is_recorded:
            line_data['isDetectRecorded'] = True
            line_data['isCoordinateUploaded'] = "11"
            if isinstance(line_data.get('isDetected'), str):
                line_data['isDetected'] = "3"
            else:
                line_data['isDetected'] = 3
        else:
            line_data['isDetectRecorded'] = False
            line_data['isCoordinateUploaded'] = "00"
            if isinstance(line_data.get('isDetected'), str):
                line_data['isDetected'] = "0"
            else:
                line_data['isDetected'] = 0
        r_update = session.post(UPDATE_LINE_URL, json={"line": line_data}, timeout=10)
        if r_update.status_code == 200 and r_update.json().get('code') == 200:
            role = "起点" if from_survey == point_survey_no else "终点"
            print(f"   ✅ 管线 [{line_oid}] {role} 测绘状态更新为 {'已测绘' if is_recorded else '未测绘'}")
            log_change(f"【管线测绘同步】管线OID:{line_oid} 管点:{point_survey_no} 状态:{'已测绘' if is_recorded else '未测绘'}")
            return True
        return False
    except:
        return False

def sync_point_status_to_lines(point_oid, is_recorded=True):
    print(f"\n🔄 正在同步管点 [{point_oid}] 状态到关联管线...")
    point_data = get_point_detail(point_oid)
    if not point_data:
        print("❌ 未找到管点数据")
        return 0, 0
    survey_no = point_data.get('surveyNo')
    if not survey_no:
        print("⚠️ 管点无 surveyNo，无法同步")
        return 0, 0
    connected = get_lines_by_point_survey_no(survey_no)
    if not connected:
        print(f"⚠️ 未找到与 {survey_no} 相连的管线")
        return 0, 0
    print(f"📊 找到 {len(connected)} 条关联管线")
    success = fail = 0
    for line_info in connected:
        line_oid = line_info.get('oid')
        if not line_oid:
            continue
        print(f"   处理管线 OID: {line_oid}...")
        if update_line_coordinate_status(line_oid, survey_no, is_recorded):
            success += 1
        else:
            fail += 1
        time.sleep(0.1)
    print(f"\n📊 同步完成: 成功 {success} 条, 失败 {fail} 条")
    return success, fail

def show_connected_lines(point_oid):
    point_data = get_point_detail(point_oid)
    if not point_data:
        print("❌ 未找到管点")
        return
    survey_no = point_data.get('surveyNo')
    if not survey_no:
        print("⚠️ 管点无 surveyNo")
        return
    connected = get_lines_by_point_survey_no(survey_no)
    if not connected:
        print(f"⚠️ 未找到与 {survey_no} 相连的管线")
        return
    print(f"\n📊 管点 {point_oid} ({survey_no}) 关联管线:")
    print("-" * 80)
    print(f"{'序号':<4} {'管线OID':<12} {'角色':<6} {'起点':<14} {'终点':<14} {'长度(m)':<10}")
    print("-" * 80)
    for i, info in enumerate(connected, 1):
        oid = info.get('oid')
        f = info.get('fromSurveyNo')
        t = info.get('toSurveyNo')
        role = "起点" if f == survey_no else "终点"
        print(f"{i:<4} {oid:<12} {role:<6} {f:<14} {t:<14} {info.get('length',0):<10.2f}")
    print("-" * 80)

def show_point_status(oid):
    point_data = get_point_detail(oid)
    if not point_data:
        print(f"❌ 未找到 OID {oid}")
        return
    print(f"\n📊 管点 {oid} 测绘状态:")
    fields = ['isCoordinateRecorded','isCoordinateUploaded','isManholeInspected','status','uploadTime','uploadAccount']
    for f in fields:
        if f in point_data:
            val = point_data[f]
            if isinstance(val, bool):
                icon = "✅" if val else "❌"
                print(f"  {f}: {icon} {val}")
            else:
                print(f"  {f}: {val}")
    rec = point_data.get('isCoordinateRecorded', False)
    up = point_data.get('isCoordinateUploaded', False)
    print("\n综合: " + ("✅ 已收点" if rec else "❌ 未收点") + " | " + ("✅ 已上传" if up else "❌ 未上传"))
    if input("显示关联管线？(y/n) ").lower() == 'y':
        show_connected_lines(oid)

def update_point_data(oid, point_data, operation_desc):
    try:
        r_update = session.post(UPDATE_POINT_URL, json={"point": point_data}, timeout=10)
        if r_update.status_code == 200 and r_update.json().get('code') == 200:
            print(f"✅ 管点 [{oid}] 更新成功: {operation_desc}")
            log_change(f"【管点更新】OID:{oid} {operation_desc}")
            return True
        else:
            print(f"❌ 更新失败: {r_update.text[:200]}")
            return False
    except Exception as e:
        print(f"❌ 异常: {e}")
        return False

def quick_update_point_status(oid):
    point_data = get_point_detail(oid)
    if not point_data:
        print("❌ 未找到管点")
        return
    print(f"\n📊 管点 {oid} 当前状态:")
    print(f"  isCoordinateRecorded: {point_data.get('isCoordinateRecorded')}")
    print(f"  isCoordinateUploaded: {point_data.get('isCoordinateUploaded')}")
    print("\n操作:")
    print("  1) 标记为已收点 (并同步管线)")
    print("  2) 标记为未收点 (并同步管线)")
    print("  3) 仅标记已上传")
    print("  4) 仅标记未上传")
    print("  5) 同时标记已收点+已上传 (并同步管线)")
    print("  6) 手动修改字段")
    print("  7) 查看关联管线")
    print("  8) 删除此管点")
    print("  0) 取消")
    choice = input("请选择: ").strip()
    if choice == '0':
        return
    if choice == '7':
        show_connected_lines(oid)
        return quick_update_point_status(oid)
    if choice == '8':
        confirm = input(f"⚠️ 确认删除管点 [{oid}]？(y/n): ").strip().lower()
        if confirm == 'y':
            delete_point_by_oid(oid)
        return
    need_sync = False
    if choice == '1':
        point_data['isCoordinateRecorded'] = True
        desc = "标记已收点"
        need_sync = True
    elif choice == '2':
        point_data['isCoordinateRecorded'] = False
        desc = "标记未收点"
        need_sync = True
    elif choice == '3':
        point_data['isCoordinateUploaded'] = True
        desc = "标记已上传"
    elif choice == '4':
        point_data['isCoordinateUploaded'] = False
        desc = "标记未上传"
    elif choice == '5':
        point_data['isCoordinateRecorded'] = True
        point_data['isCoordinateUploaded'] = True
        desc = "标记已收点+已上传"
        need_sync = True
    elif choice == '6':
        field = input("输入字段名: ").strip()
        if field not in point_data:
            print("❌ 字段不存在")
            return
        old = point_data[field]
        new = input(f"当前 {old}, 输入新值: ").strip()
        if isinstance(old, bool):
            new = new.lower() == 'true'
        elif isinstance(old, int):
            new = int(new)
        point_data[field] = new
        desc = f"修改 {field} {old}->{new}"
    else:
        print("❌ 无效选择")
        return
    confirm = input(f"确认执行 '{desc}'？(y/n) ").lower()
    if confirm != 'y':
        return
    if update_point_data(oid, point_data, desc) and need_sync:
        sync_point_status_to_lines(oid, point_data.get('isCoordinateRecorded', False))

def batch_mark_points(file_path, mark_type):
    if not os.path.exists(file_path):
        print("❌ 文件不存在")
        return
    try:
        df = pd.read_excel(file_path)
        col = None
        for c in ['oid','OID','管点OID','点号','fid']:
            if c in df.columns:
                col = c; break
        if not col:
            print("❌ 未找到OID列")
            return
        oids = df[col].dropna().tolist()
        oids = [int(x) if str(x).isdigit() else x for x in oids]
        print(f"📄 读取 {len(oids)} 个管点")
        type_map = {'recorded':'标记已收点','uploaded':'标记已上传','both':'标记已收点+已上传'}
        confirm = input(f"确认将 {len(oids)} 个管点{type_map[mark_type]}？(y/n) ").lower()
        if confirm != 'y':
            return
        success = fail = skip = 0
        sync_s = sync_f = 0
        for i, oid in enumerate(oids, 1):
            print(f"进度 {i}/{len(oids)} - OID {oid}")
            pd_data = get_point_detail(oid)
            if not pd_data:
                fail += 1; continue
            cur_rec = pd_data.get('isCoordinateRecorded', False)
            cur_up = pd_data.get('isCoordinateUploaded', False)
            if mark_type == 'recorded' and cur_rec:
                skip += 1; continue
            if mark_type == 'uploaded' and cur_up:
                skip += 1; continue
            if mark_type == 'both' and cur_rec and cur_up:
                skip += 1; continue
            need_sync = False
            if mark_type == 'recorded':
                pd_data['isCoordinateRecorded'] = True
                desc = "标记已收点"
                need_sync = True
            elif mark_type == 'uploaded':
                pd_data['isCoordinateUploaded'] = True
                desc = "标记已上传"
            else:
                pd_data['isCoordinateRecorded'] = True
                pd_data['isCoordinateUploaded'] = True
                desc = "标记已收点+已上传"
                need_sync = True
            if update_point_data(oid, pd_data, desc):
                success += 1
                if need_sync:
                    s, f = sync_point_status_to_lines(oid, True)
                    sync_s += s; sync_f += f
            else:
                fail += 1
            time.sleep(0.2)
        print(f"\n✅ 完成: 成功 {success}, 跳过 {skip}, 失败 {fail}")
        if mark_type != 'uploaded':
            print(f"   管线同步: 成功 {sync_s}, 失败 {sync_f}")
    except Exception as e:
        print(f"❌ 批量处理异常: {e}")

# ==================== 新增：批量按井号收点（直接使用全局映射表） ==================== #
def batch_mark_points_by_survey_no(file_path):
    """
    从 Excel 的 A 列（无表头）读取井号列表，在已加载的全局 POINT_MAPPING 中查找对应 OID，
    然后执行与单个管点选项5完全相同的操作：
      标记 isCoordinateRecorded = True, isCoordinateUploaded = True
      并同步关联管线
    打印详细每一条记录的结果。
    """
    global POINT_MAPPING

    # 检查映射表是否已加载
    if not POINT_MAPPING:
        print("❌ 管点映射表为空，请检查映射文件是否成功加载。")
        return

    # 读取井号文件（A列，无表头）
    if not os.path.exists(file_path):
        print(f"❌ 井号文件不存在: {file_path}")
        return
    try:
        df = pd.read_excel(file_path, header=None)
        survey_nos = df.iloc[:, 0].dropna().astype(str).str.strip().tolist()
        if not survey_nos:
            print("❌ 未读取到任何井号（A列为空）")
            return
        print(f"📄 读取到 {len(survey_nos)} 个井号")
    except Exception as e:
        print(f"❌ 读取井号文件失败: {e}")
        return

    confirm = input(f"确认将 {len(survey_nos)} 个井号对应的管点标记为已收点+已上传并同步管线？(y/n) ").lower()
    if confirm != 'y':
        return

    # 逐条处理
    print("\n" + "="*120)
    print(f"{'序号':<6} {'井号':<20} {'OID':<12} {'状态':<10} {'管点更新':<12} {'管线同步(成功/总)'} 备注")
    print("="*120)

    success_count = 0
    fail_count = 0
    skip_count = 0
    total_sync_s = 0
    total_sync_f = 0

    for idx, survey_no in enumerate(survey_nos, 1):
        # 从映射表查找OID
        point_oid = POINT_MAPPING.get(survey_no)
        if point_oid is None:
            print(f"{idx:<6} {survey_no:<20} {'未找到':<12} {'❌ 跳过':<10} {'-':<12} {'-':<20} 映射表中无此井号")
            fail_count += 1
            continue

        # 获取管点详情
        point_data = get_point_detail(point_oid)
        if not point_data:
            print(f"{idx:<6} {survey_no:<20} {point_oid:<12} {'❌ 失败':<10} {'获取详情失败':<12} {'-':<20}")
            fail_count += 1
            continue

        # 检查是否已同时标记
        if point_data.get('isCoordinateRecorded') and point_data.get('isCoordinateUploaded'):
            print(f"{idx:<6} {survey_no:<20} {point_oid:<12} {'⏭️ 跳过':<10} {'已标记':<12} {'-':<20} 已同时标记，无需操作")
            skip_count += 1
            continue

        # 更新管点
        point_data['isCoordinateRecorded'] = True
        point_data['isCoordinateUploaded'] = True
        desc = "批量按井号收点：标记已收点+已上传"
        update_ok = update_point_data(point_oid, point_data, desc)

        if update_ok:
            # 同步管线
            s, f = sync_point_status_to_lines(point_oid, True)
            total_sync_s += s
            total_sync_f += f
            sync_status = f"{s}/{s+f}" if (s+f)>0 else "0/0"
            print(f"{idx:<6} {survey_no:<20} {point_oid:<12} {'✅ 成功':<10} {'更新成功':<12} {sync_status:<20}")
            success_count += 1
        else:
            print(f"{idx:<6} {survey_no:<20} {point_oid:<12} {'❌ 失败':<10} {'更新失败':<12} {'-':<20}")
            fail_count += 1

        time.sleep(0.2)  # 避免请求过快

    # 汇总
    print("="*120)
    print(f"\n📊 批量收点完成：")
    print(f"   成功: {success_count}, 跳过: {skip_count}, 失败: {fail_count}")
    print(f"   管线同步累计: 成功 {total_sync_s}, 失败 {total_sync_f}")

# ==================== 管点状态管理菜单（新增选项8） ==================== #
def point_status_management():
    while True:
        print("\n" + "="*60)
        print("   📍 管点测绘状态管理")
        print("   [1] 查看管点状态")
        print("   [2] 快速修改管点状态")
        print("   [3] 批量标记为已收点")
        print("   [4] 批量标记为已上传")
        print("   [5] 批量标记为已收点+已上传")
        print("   [6] 查看管点关联管线")
        print("   [7] 删除管点")
        print("   [8] 批量按井号收点（标记已收点+已上传并同步管线）")
        print("   [b] 返回主菜单")
        choice = input("请选择: ").strip()
        if choice.lower() == 'b':
            break
        if choice == '1':
            oid = input("输入管点OID: ").strip()
            if oid:
                show_point_status(int(oid) if oid.isdigit() else oid)
        elif choice == '2':
            oid = input("输入管点OID: ").strip()
            if oid:
                quick_update_point_status(int(oid) if oid.isdigit() else oid)
        elif choice == '6':
            oid = input("输入管点OID: ").strip()
            if oid:
                show_connected_lines(int(oid) if oid.isdigit() else oid)
        elif choice == '7':
            oid = input("输入要删除的管点OID: ").strip()
            if oid:
                delete_point_by_oid(int(oid) if oid.isdigit() else oid)
        elif choice in ['3','4','5']:
            path = input("Excel文件路径: ").strip().strip('"')
            if path:
                type_map = {'3':'recorded','4':'uploaded','5':'both'}
                batch_mark_points(path, type_map[choice])
        elif choice == '8':
            path = input("请输入包含井号的Excel文件路径（A列为井号，无表头）: ").strip().strip('"')
            if path:
                batch_mark_points_by_survey_no(path)
        else:
            print("无效选择")

# ==================== 主程序 ==================== #
def start_terminal():
    # 启动时一次性加载拓扑图和管点映射表
    load_topology()
    load_point_mapping()  # 加载映射表，存入全局 POINT_MAPPING

    while True:
        print("\n" + "="*60)
        print("   🏠 主菜单")
        print("   [输入OID] 查询并编辑管点/管线")
        print("   [b] 批量导入缺陷")
        print("   [c] 计算完整米数")
        print("   [p] 管点状态管理")
        print("   [q] 查询/编辑缺陷")
        print("   [d] 删除功能菜单")
        print("   [exit] 退出")
        print("="*60)
        user_input = input("请输入指令 >> ").strip()
        if user_input.lower() == 'exit':
            break
        if user_input.lower() == 'b':
            batch_import_from_excel(BATCH_IMPORT_PATH)
            continue
        if user_input.lower() == 'c':
            calc_file_path = input("请输入用于计算米数的Excel文件绝对路径 (拖拽文件进来即可) >> ").strip()
            calc_file_path = calc_file_path.strip('"').strip("'")
            calculate_total_length(calc_file_path)
            continue
        if user_input.lower() == 'p':
            point_status_management()
            continue
        if user_input.lower() == 'q':
            defect_oid = input("请输入缺陷 OID >> ").strip()
            if defect_oid:
                show_defect_details(defect_oid)
                edit_choice = input("\n是否进入编辑模式？(y/n) ").lower()
                if edit_choice == 'y':
                    defect_edit_console(defect_oid)
            continue
        if user_input.lower() == 'd':
            print("\n" + "="*40)
            print("   🗑️ 删除功能菜单")
            print("   [1] 删除管点")
            print("   [2] 删除管线")
            print("   [3] 删除缺陷")
            print("   [b] 返回")
            print("="*40)
            del_choice = input("请选择: ").strip()
            if del_choice == '1':
                oid = input("输入要删除的管点OID: ").strip()
                if oid:
                    delete_point_by_oid(int(oid) if oid.isdigit() else oid)
            elif del_choice == '2':
                oid = input("输入要删除的管线OID: ").strip()
                if oid:
                    delete_line_by_oid(int(oid) if oid.isdigit() else oid)
            elif del_choice == '3':
                defect_oid = input("输入要删除的缺陷 OID: ").strip()
                if defect_oid:
                    line_oid = input("输入所属管线OID (可选，直接回车): ").strip()
                    delete_defect_by_oid(defect_oid, line_oid if line_oid else None)
                else:
                    print("❌ 请输入有效的OID")
            continue
        if not user_input:
            continue

        target_oid = int(user_input) if user_input.isdigit() else user_input
        is_point, online_data = True, None
        # 先检查是否是缺陷
        defect_data = get_defect_by_oid(target_oid)
        if defect_data:
            print(f"\n📊 ======= 锁定目标缺陷数据 =======")
            show_defect_details(target_oid)
            edit_choice = input("\n是否进入编辑模式？(y/n) ").lower()
            if edit_choice == 'y':
                defect_edit_console(target_oid)
            continue
        # 尝试管点
        try:
            online_data = session.get(FETCH_POINT_URL, params={"oid": target_oid}, timeout=10).json().get("data")
        except:
            pass
        if not online_data:
            is_point = False
            try:
                online_data = session.get(FETCH_LINE_URL, params={"oid": target_oid}, timeout=10).json().get("data")
            except:
                pass
        if not online_data:
            print(f"❌ 线上未找到该 OID 对应的数据！")
            continue

        print(f"\n📊 ======= 锁定目标线上原生数据 =======\n{json.dumps(online_data, indent=4, ensure_ascii=False)}\n===========================================\n")
        if is_point:
            rec = online_data.get('isCoordinateRecorded', False)
            up = online_data.get('isCoordinateUploaded', False)
            icon = "✅" if (rec and up) else "❌"
            print(f"💡 管点状态: {icon} 收点: {'已收' if rec else '未收'} | 上传: {'已上传' if up else '未上传'}")
            print("   [s] 进入状态管理  [u] 标记已上传  [r] 标记已收点(同步管线)  [l] 查看关联管线  [del] 删除此管点")
        else:
            print("   [d] 进入缺陷匹配面板  [del] 删除此管线及其所有缺陷")
        field = input(f"请输入操作/字段名 (n取消) >> ").strip()
        if field.lower() == 'n' or not field:
            continue

        if is_point:
            if field.lower() == 's':
                quick_update_point_status(target_oid)
                continue
            elif field.lower() == 'u':
                online_data['isCoordinateUploaded'] = True
                update_point_data(target_oid, online_data, "标记已上传")
                continue
            elif field.lower() == 'r':
                online_data['isCoordinateRecorded'] = True
                if update_point_data(target_oid, online_data, "标记已收点"):
                    sync_point_status_to_lines(target_oid, True)
                continue
            elif field.lower() == 'l':
                show_connected_lines(target_oid)
                continue
            elif field.lower() == 'del':
                confirm = input(f"⚠️ 确认删除管点 [{target_oid}]？(y/n): ").strip().lower()
                if confirm == 'y':
                    delete_point_by_oid(target_oid)
                continue
            raw_input = input(f"请输入 [{field}] 的全新内容 >> ").strip()
            online_data[field] = smart_cast(online_data.get(field), raw_input)
            try:
                r_update = session.post(UPDATE_POINT_URL, json={"point": online_data}, timeout=10)
                print(f"📡 修改成功，响应: {r_update.text[:200]}")
            except Exception as e:
                print(f"❌ 异常: {e}")
        else:
            if field.lower() == 'd':
                defect_management_sub_console(target_oid, online_line_data=online_data)
                continue
            elif field.lower() == 'del':
                confirm = input(f"⚠️ 确认删除管线 [{target_oid}] 及其所有缺陷？(y/n): ").strip().lower()
                if confirm == 'y':
                    delete_line_by_oid(target_oid)
                continue
            raw_input = input(f"请输入 [{field}] 的全新内容 >> ").strip()
            online_data[field] = smart_cast(online_data.get(field), raw_input)
            try:
                r_update = session.post(UPDATE_LINE_URL, json={"line": online_data}, timeout=10)
                print(f"📡 修改成功，响应: {r_update.text[:200]}")
            except Exception as e:
                print(f"❌ 异常: {e}")

if __name__ == "__main__":
    start_terminal()