import requests
import sys
import json


def get_ip_info(ip_address=""):
    """
    查询给定IP地址的信息。
    如果ip_address为空，API将返回当前用户的IP信息。
    """
    # 使用 ip-api.com 的JSON API
    # 网址末尾留空代表查询自己的IP
    url = f"http://ip-api.com/json/{ip_address}?lang=zh-CN"

    try:
        # 发送HTTP GET请求，设置超时以防请求卡住
        response = requests.get(url, timeout=5)
        # response.raise_for_status() # 如果请求失败 (例如 404, 500), 会抛出异常

        # 检查响应状态码是否为 200 (成功)
        if response.status_code == 200:
            # 解析返回的JSON数据
            data = response.json()

            # API返回的数据中有一个'status'字段，'success'表示查询成功
            if data.get('status') == 'success':
                return data
            else:
                # API返回失败信息，例如查询的是一个无效的IP地址
                print(f"[-] API 查询失败: {data.get('message')}")
                return None
        else:
            print(f"[-] HTTP 请求错误: 状态码 {response.status_code}")
            return None

    except requests.exceptions.Timeout:
        print("[-] 请求超时，请检查您的网络连接。")
        return None
    except requests.exceptions.RequestException as e:
        print(f"[-] 网络请求发生错误: {e}")
        return None
    except json.JSONDecodeError:
        print("[-] 解析返回数据失败，可能不是有效的JSON格式。")
        return None


def display_info(info_dict):
    """
    以友好的格式打印IP信息。
    """
    if not info_dict:
        print("[!] 未获取到任何信息。")
        return

    # 定义一个翻译字典，让输出更友好
    translation_map = {
        "query": "查询IP",
        "country": "国家",
        "regionName": "省份/地区",
        "city": "城市",
        "lat": "纬度",
        "lon": "经度",
        "timezone": "时区",
        "isp": "ISP服务商",
        "org": "组织",
        "as": "AS号/自治系统",
    }

    print("\n" + "=" * 30)
    print(f"  IP 地址信息 ({info_dict.get('query')})")
    print("=" * 30)

    for key, value in info_dict.items():
        # 只显示我们关心的、并且在翻译字典中的键
        if key in translation_map:
            print(f"{translation_map[key]:<10}: {value}")

    print("=" * 30 + "\n")


if __name__ == "__main__":
    ip_to_query = ""

    # 检查是否有命令行参数
    if len(sys.argv) > 1:
        ip_to_query = sys.argv[1]
        print(f"[+] 从命令行参数获取IP: {ip_to_query}")
    else:
        # 如果没有命令行参数，则提示用户输入
        user_input = input("请输入要查询的 IP 地址 (直接回车则查询本机IP): ").strip()
        ip_to_query = user_input

    if not ip_to_query:
        print("[+] 未输入IP地址，正在查询本机公网IP...")

    # 调用函数获取信息
    ip_info = get_ip_info(ip_to_query)

    # 显示信息
    display_info(ip_info)