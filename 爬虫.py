import requests
import json

class PlatformConnectionTest:
    def __init__(self):
        # 目标服务器基础地址
        self.base_url = "https://fd2i9wj30.8087aaaa.com"
        # 用户鉴权令牌
        self.auth_token = "b16f6d6c-4b6e-41c2-80d0-2ed4e0254795"
        
        self.session = requests.Session()
        self.session.trust_env = False
        self.session.proxies = {'http': None, 'https': None}
        
        self.headers = {
            "accept": "application/json, text/plain, */*",
            "authorization": self.auth_token,
            "content-type": "application/json",
            "user-agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/152.0.0.0 Safari/537.36 Edg/152.0.0.0"
        }

    def test_connection(self, endpoint: str = "/member/platfromBet/list"):
        """尝试连接后端的合法查询接口，验证连通性与Token有效性"""
        url = f"{self.base_url}{endpoint}"
        
        # 常见的查询参数（如分页、用户ID等）
        params = {
            "userId": 17689073,
            "page": 1,
            "size": 10
        }
        
        print(f"\n🚀 正在尝试与后端建立连接: {url}")
        
        try:
            # 发起 GET 请求测试连接
            response = self.session.get(url, params=params, headers=self.headers, timeout=30)
            
            print("\n" + "="*50)
            print("📥 后端连接响应结果")
            print("="*50)
            print(f"HTTP 状态码: {response.status_code}")
            print("\n响应头信息:")
            for k, v in response.headers.items():
                print(f"  {k}: {v}")
            
            print("-" * 50)
            print("服务器返回内容:")
            try:
                # 尝试解析并美观打印 JSON 数据
                formatted_json = json.dumps(response.json(), ensure_ascii=False, indent=2)
                print(formatted_json)
            except json.JSONDecodeError:
                print(response.text)
            print("="*50)
            
        except requests.exceptions.RequestException as e:
            print(f"❌ 连接失败，网络异常: {e}")

if __name__ == "__main__":
    tester = PlatformConnectionTest()
    # 默认请求列表查询接口以测试连通性
    tester.test_connection()