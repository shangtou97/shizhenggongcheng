# -*- coding: utf-8 -*-
"""
CCTV视频与管网拓扑关联及 HTTP 请求上传脚本（多线程安全 + 绕过代理最终版）
"""

import os
import re
import requests
import networkx as nx
import pandas as pd
from concurrent.futures import ThreadPoolExecutor, as_completed
from requests_toolbelt import MultipartEncoder

class SurveyVideoTopologyUploader:
    def __init__(self, topology_excel_path, api_url, auth_token=None):
        self.topology_excel_path = topology_excel_path
        self.api_url = api_url
        self.auth_token = auth_token
        self.topology_graph = self._load_topology()

    def _load_topology(self):
        """构建管网拓扑网络图"""
        if not os.path.exists(self.topology_excel_path):
            raise FileNotFoundError(f"拓扑文件未找到: {self.topology_excel_path}")
        
        df_topo = pd.read_excel(self.topology_excel_path)
        G = nx.Graph()
        
        for _, row in df_topo.iterrows():
            from_node = str(row['fromSurveyNo']).strip()
            to_node = str(row['toSurveyNo']).strip()
            oid = row['oid']
            length = float(row['length'])
            
            G.add_edge(from_node, to_node, oid=oid, length=length, 
                       db_from=from_node, db_to=to_node)
        
        print(f"成功加载拓扑图，共包含节点: {G.number_of_nodes()} 个，边(管段): {G.number_of_edges()} 条。")
        return G

    def clean_node_name(self, raw_node_str):
        """井号清洗核心函数：将 WSE01551262 清洗为 E01551262"""
        node_str = str(raw_node_str).strip()
        if node_str.upper().startswith(('WS', 'YS')):
            cleaned = node_str[2:]
        else:
            cleaned = node_str
        return cleaned

    def locate_pipe_segment(self, start_node, end_node, measure_distance):
        """核心拓扑逻辑：根据起止井号和丈量距离，利用最短路径自动寻路"""
        start_node = str(start_node).strip()
        end_node = str(end_node).strip()

        try:
            path = nx.shortest_path(self.topology_graph, source=start_node, target=end_node, weight="length")
            path_str = ' -> '.join(path)
        except (nx.NetworkXNoPath, nx.NodeNotFound) as e:
            return None, f"路径不连通或节点不存在: {start_node} -> {end_node} ({str(e)})"

        curr_d = 0.0
        target_segment = None
        
        for i in range(len(path) - 1):
            u = path[i]
            v = path[i+1]
            edge_data = self.topology_graph[u][v]
            seg_len = edge_data['length']
            
            if curr_d <= measure_distance <= curr_d + seg_len or (i == len(path) - 2 and measure_distance > curr_d + seg_len):
                local_dist = measure_distance - curr_d
                db_from = edge_data['db_from']
                is_aligned = (u == db_from)
                
                physical_dist = local_dist if is_aligned else seg_len - local_dist
                
                target_segment = {
                    "oid": edge_data['oid'],
                    "from_node": u,
                    "to_node": v,
                    "seg_length": seg_len,
                    "is_aligned": is_aligned,
                    "local_dist": local_dist,
                    "physical_dist": physical_dist,
                    "path_str": path_str
                }
                break
            curr_d += seg_len
            
        if not target_segment:
            return None, f"丈量距离 {measure_distance} 超出了路径 {start_node}->{end_node} 总长度"
            
        return target_segment, "Success"

    def parse_video_filename(self, filename):
        """解析视频文件名并清洗前缀"""
        base_name = os.path.splitext(filename)[0]
        parts = base_name.split('_')
        
        if len(parts) >= 3:
            raw_start = parts[1]
            raw_end = parts[2]
            start_node = self.clean_node_name(raw_start)
            end_node = self.clean_node_name(raw_end)
            return start_node, end_node
            
        return None, None

    def scan_folder_and_process(self, video_folder, distance_mapping=None, max_workers=3):
        if not os.path.exists(video_folder):
            raise FileNotFoundError(f"视频文件夹未找到: {video_folder}")
            
        tasks = []
        for file in os.listdir(video_folder):
            if file.lower().endswith(('.mp4', '.avi', '.mov', '.mkv')):
                video_path = os.path.join(video_folder, file)
                start_node, end_node = self.parse_video_filename(file)
                
                if not start_node or not end_node:
                    print(f"[跳过] 无法从文件名解析起止井号: {file}")
                    continue
                
                measure_distance = 0.0
                if distance_mapping and file in distance_mapping:
                    measure_distance = distance_mapping[file]
                
                tasks.append({
                    "video_path": video_path,
                    "filename": file,
                    "start_node": start_node,
                    "end_node": end_node,
                    "measure_distance": measure_distance
                })
        
        task_df = pd.DataFrame(tasks)
        if task_df.empty:
            print("没有在文件夹中找到符合命名规则的视频文件。")
            return
            
        return self.process_and_upload_videos_multithread(task_df, max_workers=max_workers)

    def upload_single_video(self, row):
        """单个视频的处理与线程安全上传逻辑"""
        video_path = row.get('video_path')
        filename = row.get('filename')
        start_node = row.get('start_node')
        end_node = row.get('end_node')
        distance = float(row.get('measure_distance', 0.0))
        
        print(f"\n[线程开始] 正在处理: {filename}")
        
        seg_info, msg = self.locate_pipe_segment(start_node, end_node, distance)
        if not seg_info:
            print(f"  [匹配失败] {filename} -> {msg}")
            return {"filename": filename, "status": f"Failed: {msg}"}
            
        oid = seg_info['oid']
        is_aligned = seg_info['is_aligned']
        physical_dist = seg_info['physical_dist']
        print(f"  [匹配成功] {filename} 命中 OID: {oid} (路径: {seg_info['path_str']})")
        
        headers = {}
        if self.auth_token:
            headers["Authorization"] = self.auth_token

        try:
            file_size = os.path.getsize(video_path)
            print(f"  [开始上传] {filename} (大小: {file_size / (1024*1024):.2f} MB)...")
            
            # 线程内部独立 open 文件，避免多线程并发读取同一个文件流造成底层指针异常
            with open(video_path, 'rb') as f:
                fields = {
                    'oid': str(oid),
                    'from_node': str(seg_info['from_node']),
                    'to_node': str(seg_info['to_node']),
                    'is_aligned': str(is_aligned),
                    'physical_dist': f"{physical_dist:.2f}",
                    'measure_distance': str(distance),
                    'file': (filename, f, 'video/mp4')
                }
                
                encoder = MultipartEncoder(fields=fields)
                
                upload_headers = headers.copy()
                upload_headers['Content-Type'] = encoder.content_type
                
                # 核心：显式绕过本地代理（彻底解决 7890 端口 Read timed out 报错）
                proxies = {'http': None, 'https': None}
                response = requests.post(
                    self.api_url, 
                    headers=upload_headers, 
                    data=encoder, 
                    proxies=proxies, 
                    timeout=300
                )
                
                if response.status_code == 200:
                    res_json = response.json()
                    if res_json.get('code') == 200 or res_json.get('success'):
                        print(f"  [上传成功] {filename}")
                        return {"filename": filename, "status": "Success"}
                    else:
                        print(f"  [服务端拒绝] {filename} -> {res_json}")
                        return {"filename": filename, "status": f"Server Error: {res_json}"}
                else:
                    print(f"  [HTTP错误] {filename} -> 状态码: {response.status_code}")
                    return {"filename": filename, "status": f"HTTP {response.status_code}"}
                    
        except Exception as e:
            print(f"  [异常错误] {filename} -> {str(e)}")
            return {"filename": filename, "status": f"Exception: {str(e)}"}

    def process_and_upload_videos_multithread(self, task_df, max_workers=3):
        total_tasks = len(task_df)
        print(f"扫描完毕！共有 {total_tasks} 个视频文件待处理，已启用多线程并发（并发数: {max_workers}）...\n")
        
        results = []
        success_count = 0
        
        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            future_to_row = {executor.submit(self.upload_single_video, row): row for _, row in task_df.iterrows()}
            
            for idx, future in enumerate(as_completed(future_to_row), 1):
                row_data = future_to_row[future]
                filename = row_data['filename']
                try:
                    res = future.result()
                    status = res['status']
                    if status == "Success":
                        success_count += 1
                    results.append({"video_path": row_data['video_path'], "status": status})
                except Exception as exc:
                    results.append({"video_path": row_data['video_path'], "status": f"Exception: {exc}"})
                
        print(f"\n==================================================")
        print(f"全部任务执行完毕！成功上传: {success_count} / 总任务数: {total_tasks}")
        print(f"==================================================")
        return pd.DataFrame(results)

if __name__ == "__main__":
    TOPOLOGY_FILE = r"E:\鄂州项目\管网测绘排查管线数据.xlsx"                    
    VIDEO_DIR = r"E:\鄂州项目\清淤检测视频\新建文件夹"                     
    UPLOAD_API_URL = "http://183.36.37.4:20017/line/getLinesFromInput"  
    MY_TOKEN = "Bearer eyJhbGciOiJIUzUxMiJ9.eyJsb2dpbl91c2VyX3NvdXJjZSI6IuacquefpSIsImxvZ2luX3VzZXJpZCI6MTIzMjYsImxvZ2luX3VzZXJfa2V5IjoiYmFiMjJmMDItNTc4ZS00ZTQ5LTlkM2ItMjllMDBlOGYxNTRjIn0.B6hfLF4UYW2kc8V5rgA6SVjF7u5_v6QVoqmp3vAqOG-tG-_9FgEhKJ56aZtiIY2lAUcW57fmD4ds3ezHp94VDg"         
    
    try:
        uploader = SurveyVideoTopologyUploader(TOPOLOGY_FILE, UPLOAD_API_URL, auth_token=MY_TOKEN)
        # 如果内网带宽足够快，可将 max_workers 适当调高（例如 5）
        uploader.scan_folder_and_process(VIDEO_DIR, max_workers=3)
    except Exception as e:
        print(f"程序初始化或运行出错: {e}")