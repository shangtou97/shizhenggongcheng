import http.server
import socketserver
import urllib.request
import urllib.parse
import socket
import threading

# ==================== 配置区域 ====================
PROXY_PORT = 8888      # 主代理服务监听端口
SUB_PORT = 9999        # 订阅托管服务监听端口
UPSTREAM_PROXY = None  # 上游代理，暂保持 None

# ⚠️ 注意：当你用 Serveo 穿透主代理（端口 8888）拿到公网域名后，
# 请把下面引号里的域名改成你自己的（例如："xxxx.serveousercontent.com"）
SERVFEO_DOMAIN = "https://5c0c2c861f15896a-171-115-25-101.serveousercontent.com"
# ==================================================

# 1. 主代理请求处理类
class ProxyHandler(http.server.SimpleHTTPRequestHandler):
    def do_GET(self):
        self.handle_request()

    def do_POST(self):
        self.handle_request()

    def do_CONNECT(self):
        self.send_response(200, "Connection Established")
        self.end_headers()

    def handle_request(self):
        url = self.path
        if not url.startswith('http'):
            url = f"http://{self.headers.get('Host', '')}{url}"

        print(f"[代理请求] {self.command} {url}")

        try:
            content_length = int(self.headers.get('Content-Length', 0))
            body = self.rfile.read(content_length) if content_length > 0 else None

            headers = {}
            for key, value in self.headers.items():
                if key.lower() not in ['host', 'connection', 'proxy-connection']:
                    headers[key] = value

            req = urllib.request.Request(url, data=body, headers=headers, method=self.command)

            if UPSTREAM_PROXY:
                proxy_handler = urllib.request.ProxyHandler({'http': UPSTREAM_PROXY, 'https': UPSTREAM_PROXY})
                opener = urllib.request.build_opener(proxy_handler)
            else:
                opener = urllib.request.build_opener()

            with opener.open(req) as response:
                self.send_response(response.status)
                for key, value in response.headers.items():
                    if key.lower() in ['transfer-encoding', 'content-encoding']:
                        continue
                    self.send_header(key, value)
                self.end_headers()
                self.wfile.write(response.read())

        except Exception as e:
            print(f"[错误] 转发失败: {e}")
            try:
                self.send_error(500, str(e))
            except:
                pass

# 2. 订阅托管请求处理类
class SubHandler(http.server.SimpleHTTPRequestHandler):
    def do_GET(self):
        self.send_response(200)
        self.send_header("Content-Type", "text/plain; charset=utf-8")
        self.end_headers()
        
        # 动态生成 FLClash 节点订阅内容
        yaml_content = f"""proxies:
  - name: "鄂州家里代理"
    type: http
    server: {SERVFEO_DOMAIN}
    port: 443
"""
        self.wfile.write(yaml_content.encode('utf-8'))

    def log_message(self, format, *args):
        print(f"[订阅请求] 异地客户端成功获取了订阅配置")

# 3. 启动主代理服务线程
def run_proxy_server():
    server_address = ('', PROXY_PORT)
    httpd = socketserver.ThreadingTCPServer(server_address, ProxyHandler)
    print(f"[启动成功] 主代理服务正在监听端口: {PROXY_PORT}")
    httpd.serve_forever()

# 4. 启动订阅托管服务线程
def run_sub_server():
    server_address = ('', SUB_PORT)
    httpd = socketserver.ThreadingTCPServer(server_address, SubHandler)
    print(f"[启动成功] 订阅托管服务正在监听端口: {SUB_PORT}")
    httpd.serve_forever()

if __name__ == '__main__':
    print("=" * 65)
    print(" 🚀 正在启动鄂州代理与订阅一体化服务器...")
    print("=" * 65)
    
    # 使用多线程同时运行两个服务
    t1 = threading.Thread(target=run_proxy_server, daemon=True)
    t2 = threading.Thread(target=run_sub_server, daemon=True)
    
    t1.start()
    t2.start()
    
    print("-" * 65)
    print(" 📌 操作提示：")
    print("   1. 分别用 Serveo 将本地 8888 端口和 9999 端口穿透到公网。")
    print("   2. 将 8888 穿透后得到的域名更新到代码顶部的 SERVFEO_DOMAIN 中。")
    print("   3. 将 9999 穿透后得到的网址直接输入到异地 FLClash 中导入即可！")
    print("=" * 65)
    
    try:
        # 保持主线程运行
        while True:
            threading.Event().wait(1)
    except KeyboardInterrupt:
        print("\n[-] 服务器已安全关闭。")