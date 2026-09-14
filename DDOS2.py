import requests
import threading
import time
import sys

# --- 配置区 ---
# 设置你要测试的网站URL
#URL = "https://www9579110.8087uuuu.com:8888/?shareName=daohang#/home"
URL = "https://148.66.25.33:59634/"
# 设置并发线程数 (模拟用户数)
NUM_THREADS = 500000
# 每个线程发送的请求数
REQUESTS_PER_THREAD = 100000000
# ----------------

# 计数器
success_count = 0
failure_count = 0
lock = threading.Lock()


def make_request():
    """单个线程的工作函数，循环发送请求"""
    global success_count, failure_count

    for _ in range(REQUESTS_PER_THREAD):
        try:
            # 设置一个超时，以防请求永久挂起
            response = requests.get(URL, timeout=5)

            # 你可以根据状态码来判断成功或失败
            if response.status_code == 200:
                with lock:
                    success_count += 1
            else:
                with lock:
                    failure_count += 1
        except requests.exceptions.RequestException as e:
            # 捕获所有requests可能抛出的异常，如超时、连接错误等
            with lock:
                failure_count += 1

        # 实时打印进度，使用 sys.stdout.write 和 \r 来实现单行刷新
        sys.stdout.write(f"\r成功: {success_count} | 失败: {failure_count} | 总计: {success_count + failure_count}")
        sys.stdout.flush()


if __name__ == "__main__":
    print("=" * 50)
    print(f"开始压力测试...")
    print(f"目标URL: {URL}")
    print(f"并发用户数 (线程): {NUM_THREADS}")
    print(f"每个用户请求数: {REQUESTS_PER_THREAD}")
    print(f"总请求数: {NUM_THREADS * REQUESTS_PER_THREAD}")
    print("=" * 50)

    start_time = time.time()

    threads = []
    for i in range(NUM_THREADS):
        thread = threading.Thread(target=make_request)
        threads.append(thread)
        thread.start()

    # 等待所有线程完成
    for thread in threads:
        thread.join()

    end_time = time.time()
    total_time = end_time - start_time

    total_requests = success_count + failure_count
    rps = total_requests / total_time if total_time > 0 else 0

    print("\n" + "=" * 50)
    print("测试完成!")
    print(f"总耗时: {total_time:.2f} 秒")
    print(f"总请求数: {total_requests}")
    print(f"成功请求: {success_count}")
    print(f"失败请求: {failure_count}")
    print(f"平均每秒请求数 (RPS): {rps:.2f}")
    print("=" * 50)

    print("\n在测试期间，请在服务器上使用 'top', 'htop' 或其他监控工具检查CPU和内存使用情况。")