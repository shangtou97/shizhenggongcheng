import requests
import json

# 配置你的接口和Token
URL = "http://183.36.37.4:20017/point/getPointByOid"
TOKEN = "Bearer eyJhbGciOiJIUzUxMiJ9.eyJsb2dpbl91c2VyX3NvdXJjZSI6IuacquefpSIsImxvZ2luX3VzZXJpZCI6MTIzMjYsImxvZ2luX3VzZXJfa2V5IjoiZTFjNGU4ZmItNDJkYi00NmMxLWE1NmMtMWU4ODc3OTFiN2RmIn0.tANF05iBWyZxnbGyavk8GthD7q3xLmwlj9LLdC3DcM0R3W5kwYoPsCb3y3hFfG9GH62SRJyamYnkLlVO1_fhcA"

headers = {
    "Accept": "application/json, text/plain, */*",
    "Authorization": TOKEN,
    "projectId": "ezhou",
    "User-Agent": "Mozilla/5.0"
}

try:
    # 显式请求 OID 469604
    response = requests.get(URL, params={"oid": 469604}, headers=headers, timeout=10)
    
    print(f"状态码: {response.status_code}")
    if response.status_code == 200:
        data = response.json()
        print("\n================ 后台返回的完整数据如下 ================\n")
        # 格式化打印出漂亮的 JSON 结构
        print(json.dumps(data, indent=4, ensure_ascii=False))
        print("\n======================================================\n")
    else:
        print(f"请求失败，请检查网络或Token是否过期。服务器返回: {response.text}")
        
except Exception as e:
    print(f"请求发生异常: {e}")