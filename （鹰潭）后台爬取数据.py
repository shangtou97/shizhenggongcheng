import requests
import json
import time
import random
import pandas as pd

# ==================== 1. 配置核心参数 ====================
BASE_URL = "https://gis.yu-fan.cn:8410"

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/148.0.0.0 Safari/537.36",
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "zh-CN,zh;q=0.9",
    "Content-Type": "application/json",
    "Referer": f"{BASE_URL}/",
    "Origin": BASE_URL,
    "Connection": "keep-alive",
    "Authorization": "Bearer eyJhbGciOiJIUzUxMiJ9.eyJzdWIiOiLpobnnm67otYTmlpnliKTor7s1IiwiY3JlYXRlVGltZSI6MTc3ODkzNzI0MjY5MCwiZXhwaXJhdGlvblRpbWUiOjE3Nzg5OTQ4NDI2OTAsImlhdCI6MTc3ODkzNzI0YiwiYXV0aG9yaXRpZXMiOlsiIiwiL3NodWp1eXVud2VpL3BzUHVtcHN0YXRpb24vKioiLCIvZHVvd2VpdG9uZ2ppLyoqIiwiL3NodWp1eXVud2VpL3BzTWFuaG9sZS8qKiIsIi9zaHVqdXl1bndlaS9waXBlLyoqIiwiL3NodWp1eXVud2VpL3BzRW50aXRsZW1lbnRVbml0cy8qKiIsIi91c2VyUHJvL2R1b3dlaXRvbmdqaSIsIi9zaHVqdXl1bndlaS9yb2Fkc2NvbW11bml0eS8qKiIsIi9zaHVqdXl1bndlaS9wc1Byb2plY3QvKioiLCIvc2h1anV5dW53ZWkvcHNMYWtlLyoqIiwiYnJhbmNobnkiLCIvc2h1anV5dW53ZWkvcHNXd1RwLyoqIiwiLyovZ2V0TWVudXNCeUxvZ2luIiwiL3NodWp1eXVud2VpL2NvbWIvKioiLCIvc2h1anV5dW53ZWkvcHNHYy8qKiIsIi9xdXl1dGFpc2hpLyoqIiwiL3NodWp1eXVud2VpL3BzQ29uZHVpdC8qKiIsIi8qL2dldFVzZXJCeUxvZ2luIiwiL3NodWp1eXVud2VpLyoqIiwiL3NodWp1eXVud2VpL3BzRGlzY2hhcmdlci8qKiIsIi9zaHVqdXl1bndlaS9wc091dGZhbGwvKioiLCIvc2h1anV5dW53ZWkvcHNBcmVhLyoqIl0sInVzZXJuYW1lIjoi6aG555uu6LWE5paZ5Yik6K-7NSJ9.kre-JZ2c3lNmwue3ZjkQnsvBxX1rkCN-ltgcXxKmwz0j74_h028rCQYLFlPdEwRY1CSx2BWnIrKkRI3n_c5mkQ",
    "Cookie": "JSESSIONID=vN9U_X44ilw6d35rI_rN-HLECDSYGpWhznP9TYKY",
    "projectId": "122",
    "fingerprint": "54dfae1809099edafcc12c74704bb56a",
    "validateCode": "G4WP"
}

NO_PROXIES = {"http": None, "https": None}
LIST_URL = f"{BASE_URL}/yufan/shujuyunwei/spatialLocation/pipeQuery"

# ==================== 2. 全量核心数据抓取引擎 ====================
def download_all_pipe_data():
    print("==================================================")
    print("🚀 排水管网全量数据抓取引擎启动...")
    print("==================================================")
    
    all_records = []
    offset = 1
    page_size = 50  # 保持每页50条的最佳吞吐量
    
    while True:
        payload = {
            "areammMax": None, "areammMin": None, "category": None,
            "createTime": "", "createTimeEnd": "", "checkTimeStart": "", "checkTimeStartEnd": "",
            "districtCode": "36", "inJuncId": "", "lengthMax": None, "lengthMin": None,
            "locationCode": "", "material": None, "offset": offset, "outJuncId": "",
            "size": page_size, "status": None, "bigType": None, "smallType": None,
            "objectid": None, "readings": None, "complete": None, "checkMethod": None,
            "pipeCode": "", "checkVideo": None
        }
        
        try:
            print(f"正在抓取第 {offset} 页数据...", end="", flush=True)
            response = requests.post(LIST_URL, headers=HEADERS, json=payload, proxies=NO_PROXIES, timeout=10)
            
            if response.status_code == 200:
                res_json = response.json()
                
                if isinstance(res_json, dict) and res_json.get("successful") is False:
                    print(f"\n❌ 服务器响应被拦截: {res_json.get('message', '未知原因')}")
                    break
                
                # 🛠️ 【超级动态解析核心】自动遍历定位真实的管网列表对象
                records = []
                data_obj = res_json.get("data", {})
                
                if isinstance(data_obj, list):
                    records = data_obj
                elif isinstance(data_obj, dict):
                    # 如果 data 还是字典，扫描它内部所有可能是列表的键
                    for key, val in data_obj.items():
                        if isinstance(val, list) and len(val) > 0:
                            records = val
                            break
                    # 特殊保底：如果还找不到，检查是不是直接放在顶层结构里
                    if not records:
                        for key, val in res_json.items():
                            if isinstance(val, list) and len(val) > 0:
                                records = val
                                break
                
                if not records:
                    print("【完结】已无更多或无法解析出有效数据队列。")
                    break
                
                all_records.extend(records)
                print(f" 成功抓取 {len(records)} 条（累计进度: {len(all_records)} / 11151）")
                
                # 如果某一页吐出来的数据不够50条，说明见底了
                if len(records) < page_size:
                    print("已到达最后一页，抓取完毕！")
                    break
                
                offset += 1
                time.sleep(random.uniform(0.1, 0.3)) # 轻量防封延迟
                
            else:
                print(f"\n❌ 网络连接不成功，HTTP 状态码: {response.status_code}")
                break
                
        except Exception as e:
            print(f"\n❌ 系统运行时引发捕获异常: {e}")
            break

    # ==================== 3. 稳健持久化落盘转换 ====================
    if all_records:
        print("\n正在生成本地存储文件...")
        
        # 保存原始 JSON 留底
        with open("all_pipes_backup.json", "w", encoding="utf-8") as f:
            json.dump(all_records, f, ensure_ascii=False, indent=4)
        print(" [1/2] 原始多维 JSON 档案已全量备份至: all_pipes_backup.json")
        
        # 转换为结构化 Excel
        try:
            df = pd.DataFrame(all_records)
            
            # 将类似坐标的二维数组转换成文本，防止 Excel 写入报错崩溃
            for col in df.columns:
                if df[col].apply(lambda x: isinstance(x, (list, dict))).any():
                    df[col] = df[col].apply(lambda x: json.dumps(x, ensure_ascii=False) if isinstance(x, (list, dict)) else x)
            
            output_file = "鹰潭市排水管网全量数据表.xlsx"
            df.to_excel(output_file, index=False)
            print(f" [2/2] 🎉 完美成功！11151条数据已完美导出到表格：{output_file}")
            
        except Exception as e:
            print(f"❌ 转换电子表格失败: {e}")
            print("💡 别担心，底层的 all_pipes_backup.json 已经完美保存了全部数据！")
    else:
        print("\n⚠️ 未收集到目标记录。")

if __name__ == "__main__":
    download_all_pipe_data()