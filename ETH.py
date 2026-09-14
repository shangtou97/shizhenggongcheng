import os
import secrets
import time
import requests
from web3 import Web3

# --- 配置区 ---
ETHERSCAN_API_KEY = 'J6MZD3AB2EIGIRQMTAI3VHFVNZ6DAFGNDD'
NUMBER_TO_CHECK = 100000
REQUEST_DELAY = 0.25

# --- 网络API配置 ---
API_ENDPOINT = 'https://api.etherscan.io/api'
EXPLORER_URL = 'https://etherscan.io/address/'

# 1. 创建一个 Web3 的实例
w3 = Web3()


def generate_private_key():
    """生成一个64位的十六进制字符串，作为以太坊私钥。"""
    return secrets.token_hex(32)


# ========================  核心修改在这里  ========================
def private_key_to_address(private_key_hex):
    """从私钥推导出以太坊地址。"""
    try:
        # 关键修复：在调用 from_key 之前，必须将十六进制字符串转换为字节！
        private_key_bytes = bytes.fromhex(private_key_hex)

        # 现在传递的是正确的 bytes 类型
        account = w3.eth.account.from_key(private_key_bytes)
        return account.address
    except Exception:
        # 如果转换或派生失败，返回 None
        return None


# ================================================================

def check_address_balance(address, api_key):
    """使用 Etherscan API 检查以太坊地址的ETH余额。"""
    params = {'module': 'account', 'action': 'balance', 'address': address, 'tag': 'latest', 'apikey': api_key}
    try:
        response = requests.get(API_ENDPOINT, params=params, timeout=10)
        response.raise_for_status()
        data = response.json()
        if data['status'] == '1':
            balance_wei = int(data['result'])
            if balance_wei > 0:
                balance_eth = w3.from_wei(balance_wei, 'ether')
                return True, f"发现ETH余额: {balance_eth:.8f} ETH"
            else:
                return False, "余额为 0"
        else:
            return False, f"API返回错误: {data.get('message', '未知错误')}"
    except Exception:
        return False, "网络或解析错误"


if __name__ == "__main__":
    print("======= 开始在以太坊(ETH)网络上进行余额探索 (已修复私钥处理) =======")
    print(f"将检查 {NUMBER_TO_CHECK} 个随机生成的地址...")
    print(f"API查询延迟设置为 {REQUEST_DELAY} 秒。")
    print("=" * 60)

    found_count = 0
    start_time = time.time()

    for i in range(1, NUMBER_TO_CHECK + 1):
        private_key = generate_private_key()  # 这是一个 64 位的字符串

        # 现在这个函数能正确处理私钥了
        address = private_key_to_address(private_key)

        if not address:
            if (i % 100) == 0: print(".", end="", flush=True)
            continue

        if (i % 10) == 0 or i < 10:  # 每10次打印一次，或者前10次都打印
            print(f"\n[{i}/{NUMBER_TO_CHECK}] 正在查询: {address}", end=" ... ")

        has_balance, message = check_address_balance(address, ETHERSCAN_API_KEY)

        if has_balance:
            print(f"🎉🎉🎉 找到了! {message} 🎉🎉🎉")
            found_count += 1
            with open("found_eth_balance.txt", "a", encoding='utf-8') as f:
                f.write("=" * 20 + f" 找到一个有余额的地址! " + "=" * 20 + "\n")
                f.write(f"时间: {time.strftime('%Y-%m-%d %H:%M:%S')}\n")
                f.write(f"地址: {address}\n")
                f.write(f"余额: {message.split(': ')[1]}\n")
                # 这里打印的 private_key 肯定是 64 位字符串
                f.write(f"私钥 (!!!请妥善、离线保管!!!): {private_key}\n")
                f.write(f"Etherscan链接: {EXPLORER_URL}{address}\n")
                f.write("=" * 68 + "\n\n")
        else:
            if (i % 10) == 0 or i < 10:
                print(f"结果: {message}", end="")

        time.sleep(REQUEST_DELAY)

    end_time = time.time()
    total_time = end_time - start_time

    print("\n\n======= 探索结束 =======")
    print(f"总共检查了 {NUMBER_TO_CHECK} 个地址，耗时 {total_time:.2f} 秒。")
    print(f"发现了 {found_count} 个有余额的地址。")
    if found_count > 0:
        print("详细信息已保存在 found_eth_balance.txt 文件中。请立即检查并妥善保管该文件！")

    input("\n任务完成，请按任意键退出...")