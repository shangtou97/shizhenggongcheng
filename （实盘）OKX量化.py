# -*- coding: utf-8 -*-
import time
import hmac
import base64
import json
import requests
import pandas as pd
import numpy as np
from datetime import datetime
import os
import urllib3

# 禁用 SSL 警告
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ================== 代理與環境配置 ================== #
os.environ['http_proxy'] = ''
os.environ['https_proxy'] = ''

proxy_url = "http://127.0.0.1:7897"
proxies = {
    "http": proxy_url,
    "https": proxy_url,
}

# ================== API配置 ================== #
API_KEY = "b1ee71e8-f062-4192-9bbd-befd3c949c7e"
SECRET_KEY = "A770CB6185F24CD65CB3D291F3BAE8E9"
PASSPHRASE = "Gt010226.."

BASE_URL = "https://www.okx.com"

# ================== 策略参数 ================== #
SYMBOLS = [
    "BTC-USDT-SWAP",
    "ETH-USDT-SWAP",
    "SOL-USDT-SWAP",
    "BNB-USDT-SWAP",
    "XRP-USDT-SWAP"
]

TOTAL_FUNDS = 2000  # 总资金 USDT
LEVERAGE = 50       # 最大杠杆
POSITION_RATIO = 0.05  # 只用5%资金（100 USDT）

TAKE_PROFIT = 1.05
STOP_LOSS = 0.98

MAX_LOSS_COUNT = 3
COOLDOWN_TIME = 1800

# 合约面值（每张合约代表的币数量）
CONTRACT_VAL = {
    "BTC-USDT-SWAP": 0.01,  # BTC 每张0.01个
    "ETH-USDT-SWAP": 0.1,   # ETH 每张0.1个
    "SOL-USDT-SWAP": 1,     # SOL 每张1个
    "BNB-USDT-SWAP": 0.1,   # BNB 每张0.1个
    "XRP-USDT-SWAP": 10,    # XRP 每张10个
}

positions = {}
loss_count = {}
pause_until = {}

# ================== 获取账户余额 ================== #
def get_account_balance():
    """获取账户USDT余额"""
    path = "/api/v5/account/balance"
    try:
        res = requests.get(BASE_URL + path, headers=headers("GET", path), 
                          proxies=proxies, verify=False, timeout=10)
        if res.status_code == 200:
            data = res.json()
            if data.get("code") == "0" and data.get("data"):
                for detail in data["data"][0].get("details", []):
                    if detail.get("ccy") == "USDT":
                        equity = float(detail.get("eq", 0))
                        print(f"账户USDT余额: {equity:.2f}")
                        return equity
    except Exception as e:
        print(f"获取余额失败: {e}")
    return 0

# ================== API签名 ================== #
def get_timestamp():
    return datetime.utcnow().isoformat("T", "milliseconds") + "Z"

def sign(message):
    mac = hmac.new(SECRET_KEY.encode(), message.encode(), digestmod="sha256")
    return base64.b64encode(mac.digest()).decode()

def headers(method, path, body=""):
    ts = get_timestamp()
    msg = ts + method + path + body
    return {
        "OK-ACCESS-KEY": API_KEY,
        "OK-ACCESS-SIGN": sign(msg),
        "OK-ACCESS-TIMESTAMP": ts,
        "OK-ACCESS-PASSPHRASE": PASSPHRASE,
        "Content-Type": "application/json"
    }

# ================== 获取合约信息 ================== #
def get_instrument_info(symbol):
    """获取合约信息"""
    url = f"/api/v5/public/instruments?instType=SWAP&instId={symbol}"
    try:
        res = requests.get(BASE_URL + url, proxies=proxies, verify=False, timeout=10)
        if res.status_code == 200:
            data = res.json()
            if data.get("code") == "0" and data.get("data"):
                inst = data["data"][0]
                lot_sz = float(inst.get("lotSz", "0.001"))
                min_sz = float(inst.get("minSz", lot_sz))
                ct_val = float(inst.get("ctVal", CONTRACT_VAL.get(symbol, 1)))
                return {
                    "lot_sz": lot_sz,
                    "min_sz": min_sz,
                    "ct_val": ct_val
                }
    except Exception as e:
        print(f"获取合约信息失败 {symbol}: {e}")
    
    return {
        "lot_sz": 0.001,
        "min_sz": 0.001,
        "ct_val": CONTRACT_VAL.get(symbol, 1)
    }

def calculate_position_size(symbol, price, available_balance):
    """计算正确的仓位大小（合约张数）"""
    # 每次交易使用的资金（USDT）
    position_usdt = min(TOTAL_FUNDS * POSITION_RATIO, available_balance * 0.5)
    
    # 使用杠杆后的名义价值
    nominal_value = position_usdt * LEVERAGE
    
    # 获取合约信息
    inst_info = get_instrument_info(symbol)
    ct_val = inst_info["ct_val"]  # 每张合约的价值（币数量）
    lot_sz = inst_info["lot_sz"]  # 最小交易单位
    
    # 计算应开合约张数
    # 名义价值 = 张数 * 价格 * 每张合约币数量
    # 所以张数 = 名义价值 / (价格 * 每张合约币数量)
    contracts = nominal_value / (price * ct_val)
    
    # 转换为实际币数量
    size = contracts * ct_val
    
    # 调整到符合最小交易单位
    if lot_sz > 0:
        decimal_places = len(str(lot_sz).split('.')[-1]) if '.' in str(lot_sz) else 0
        rounded = int(size / lot_sz) * lot_sz
        size = round(rounded, decimal_places)
    
    # 确保最小数量
    if size < inst_info["min_sz"]:
        size = inst_info["min_sz"]
    
    print(f"{symbol} 计算详情:")
    print(f"  - 使用资金: {position_usdt:.2f} USDT")
    print(f"  - 杠杆: {LEVERAGE}x")
    print(f"  - 名义价值: {nominal_value:.2f} USDT")
    print(f"  - 合约面值: {ct_val} {symbol.split('-')[0]}/张")
    print(f"  - 价格: {price:.2f}")
    print(f"  - 合约张数: {contracts:.2f} 张")
    print(f"  - 最终数量: {size:.6f} {symbol.split('-')[0]}")
    
    return size

# ================== 获取K线 ================== #
def get_kline(symbol):
    url = f"/api/v5/market/candles?instId={symbol}&bar=1m&limit=100"
    try:
        res = requests.get(BASE_URL + url, proxies=proxies, verify=False, timeout=10)
        
        if res.status_code != 200:
            print(f"API请求失败 {symbol}: HTTP {res.status_code}")
            return pd.DataFrame()
            
        data = res.json()
        
        if data.get("code") != "0":
            print(f"API错误 {symbol}: {data.get('msg')}")
            return pd.DataFrame()
            
        if not data.get("data") or len(data["data"]) == 0:
            return pd.DataFrame()
            
        df = pd.DataFrame(data["data"], columns=[
            "ts","o","h","l","c","vol","v1","v2","confirm"
        ])
        df["c"] = df["c"].astype(float)
        return df[::-1]
        
    except Exception as e:
        print(f"获取K线异常 {symbol}: {e}")
        return pd.DataFrame()

# ================== 指标 ================== #
def indicators(df):
    if df.empty:
        return df
        
    df["ma5"] = df["c"].rolling(5).mean()
    df["ma20"] = df["c"].rolling(20).mean()

    delta = df["c"].diff()
    gain = delta.clip(lower=0).rolling(14).mean()
    loss = -delta.clip(upper=0).rolling(14).mean()
    rs = gain / loss
    df["rsi"] = 100 - (100 / (1 + rs))
    return df

# ================== BTC过滤 ================== #
def market_filter():
    df = get_kline("BTC-USDT-SWAP")
    if df.empty or len(df) < 5:
        return "neutral"
        
    change = (df["c"].iloc[-1] - df["c"].iloc[-5]) / df["c"].iloc[-5]

    if change < -0.01:
        return "bear"
    elif change > 0.01:
        return "bull"
    return "neutral"

# ================== 信号 ================== #
def get_signal(df):
    if df.empty or len(df) < 20:
        return None
        
    last = df.iloc[-1]

    if last["ma5"] > last["ma20"] and last["rsi"] < 50:
        return "long"

    if last["ma5"] < last["ma20"] and last["rsi"] > 50:
        return "short"

    return None

# ================== 下单 ================== #
def place_order(symbol, side, size):
    path = "/api/v5/trade/order"
    
    # 调整数量精度
    inst_info = get_instrument_info(symbol)
    lot_sz = inst_info["lot_sz"]
    
    if lot_sz > 0:
        decimal_places = len(str(lot_sz).split('.')[-1]) if '.' in str(lot_sz) else 0
        adjusted_size = int(size / lot_sz) * lot_sz
        adjusted_size = round(adjusted_size, decimal_places)
    else:
        adjusted_size = size
    
    if adjusted_size < inst_info["min_sz"]:
        adjusted_size = inst_info["min_sz"]
    
    print(f"{symbol} 下单数量: {adjusted_size:.6f} (原:{size:.6f})")

    body = {
        "instId": symbol,
        "tdMode": "cross",
        "side": "buy" if side == "long" else "sell",
        "posSide": "long" if side == "long" else "short",
        "ordType": "market",
        "sz": str(adjusted_size),
        "lever": str(LEVERAGE)
    }

    body_json = json.dumps(body)
    try:
        res = requests.post(BASE_URL + path, headers=headers("POST", path, body_json), 
                           data=body_json, proxies=proxies, verify=False, timeout=10)
        result = res.json()
        print("下单返回:", result)
        
        if result.get("code") == "0":
            print(f"✓ {symbol} 下单成功!")
            return True, adjusted_size
        else:
            print(f"✗ {symbol} 下单失败: {result.get('msg')}")
            return False, 0
            
    except Exception as e:
        print(f"下单异常 {symbol}: {e}")
        return False, 0

# ================== 测试连接 ================== #
def test_connection():
    print("\n=== 测试API连接 ===")
    
    # 获取账户余额
    balance = get_account_balance()
    if balance <= 0:
        print("⚠ 警告: 无法获取账户余额或余额为0")
    
    test_symbol = SYMBOLS[0]
    print(f"\n测试获取 {test_symbol} 数据...")
    df = get_kline(test_symbol)
    
    if not df.empty:
        print(f"✓ 成功获取数据，最新价格: {df['c'].iloc[-1]:.2f}")
        return True
    else:
        print(f"✗ 获取数据失败")
        return False

# ================== 主循环 ================== #
def run():
    global positions
    
    # 获取账户余额
    balance = get_account_balance()
    if balance <= 0:
        print("\n⚠ 警告: 账户余额为0或无法获取，请确保:")
        print("1. 账户中有足够的USDT")
        print("2. API Key有正确的权限（交易权限）")
        print("\n程序将继续运行，但可能无法开仓")
    
    if not test_connection():
        print("\n连接测试失败，请检查配置")
        return

    print("\n开始运行交易策略...")
    print("=" * 50)
    
    while True:
        try:
            market = market_filter()
            print(f"当前市场状态: {market}")

            for symbol in SYMBOLS:
                now = time.time()

                if symbol in pause_until and now < pause_until[symbol]:
                    remaining = int(pause_until[symbol] - now)
                    if remaining % 30 == 0:  # 每30秒打印一次
                        print(f"{symbol} 冷却中，剩余 {remaining} 秒")
                    continue

                try:
                    df = indicators(get_kline(symbol))
                    
                    if df.empty or len(df) < 20:
                        continue
                        
                    signal = get_signal(df)
                    price = df["c"].iloc[-1]
                    
                    last = df.iloc[-1]
                    print(f"{symbol} 价格: {price:.2f}, MA5: {last['ma5']:.2f}, MA20: {last['ma20']:.2f}, RSI: {last['rsi']:.2f}, 信号: {signal}")

                    # ===== 持仓 ===== #
                    if symbol in positions:
                        pos = positions[symbol]

                        pnl = price / pos["entry"] if pos["side"]=="long" else pos["entry"]/price

                        if pnl >= TAKE_PROFIT:
                            print(f"✓ {symbol} 止盈 (收益: {pnl:.2%})")
                            place_order(symbol, "short" if pos["side"]=="long" else "long", pos["size"])
                            del positions[symbol]
                            loss_count[symbol] = 0

                        elif pnl <= STOP_LOSS:
                            print(f"✗ {symbol} 止损 (亏损: {pnl:.2%})")
                            place_order(symbol, "short" if pos["side"]=="long" else "long", pos["size"])
                            del positions[symbol]

                            loss_count[symbol] = loss_count.get(symbol, 0) + 1
                            if loss_count[symbol] >= MAX_LOSS_COUNT:
                                pause_until[symbol] = now + COOLDOWN_TIME
                                print(f"{symbol} 连续亏损{loss_count[symbol]}次，冷却{COOLDOWN_TIME}秒")

                    # ===== 开仓 ===== #
                    else:
                        if signal:
                            if market == "bear" and signal == "long":
                                print(f"{symbol} 熊市拒绝做多信号")
                                continue
                            if market == "bull" and signal == "short":
                                print(f"{symbol} 牛市拒绝做空信号")
                                continue

                            # 获取最新余额
                            balance = get_account_balance()
                            if balance <= 0:
                                print(f"{symbol} 余额不足，跳过开仓")
                                continue
                            
                            # 计算正确的仓位大小
                            size = calculate_position_size(symbol, price, balance)
                            
                            # 下单
                            success, actual_size = place_order(symbol, signal, size)
                            
                            if success:
                                positions[symbol] = {
                                    "side": signal,
                                    "entry": price,
                                    "size": actual_size
                                }
                                print(f"★ {symbol} 开仓成功 {signal}, 价格: {price:.2f}, 数量: {actual_size:.6f}")

                except Exception as e:
                    print(f"{symbol} 处理错误: {e}")

            time.sleep(3)
            
        except KeyboardInterrupt:
            print("\n用户中断，程序退出")
            break
        except Exception as e:
            print(f"主循环错误: {e}")
            time.sleep(10)

# ================== 启动 ================== #
if __name__ == "__main__":
    print("启动交易策略...")
    print(f"代理设置: {proxies}")
    run()