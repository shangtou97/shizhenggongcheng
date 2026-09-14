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
import threading
import queue
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from functools import lru_cache
from concurrent.futures import ThreadPoolExecutor, as_completed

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
API_KEY = "509d21a7-c68f-449e-b587-6f939289138e"
SECRET_KEY = "0B9767FE3F62141455B3AD826F4900E6"
PASSPHRASE = "Gt010226.."

BASE_URL = "https://www.okx.com"
USE_SIMULATED_TRADING = True

# ================== Excel日志配置 ================== #
EXCEL_FILE = r"E:\DaBaiCai\trading_log.xlsx"

# ================== 策略参数 ================== #
SYMBOLS = [
    "BTC-USDT-SWAP",
    "ETH-USDT-SWAP",
    "SOL-USDT-SWAP",
    "BNB-USDT-SWAP",
    "DOGE-USDT-SWAP",
    "BCH-USDT-SWAP",
    "PEPE-USDT-SWAP",
    "AAVE-USDT-SWAP",
    "XRP-USDT-SWAP"
]

TARGET_LEVERAGE = 100

USER_TOTAL_FUNDS = 0

# ================== 自定义合约张数限制配置 ================== #
CUSTOM_CONTRACT_LIMITS = {
    "BTC-USDT-SWAP": {"min": 10, "max": 50},
    "ETH-USDT-SWAP": {"min": 20, "max": 50},
    "SOL-USDT-SWAP": {"min": 20, "max": 50},
    "DOGE-USDT-SWAP": {"min": 200, "max": 300},
    "PEPE-USDT-SWAP": {"min": 300, "max": 500},
    "AAVE-USDT-SWAP": {"min": 50, "max": 300},
    "XRP-USDT-SWAP": {"min": 50, "max": 300},
    "BCH-USDT-SWAP": {"min": 50, "max": 400},
    "BNB-USDT-SWAP": {"min": 500, "max": 1000},
}

MAX_POSITION_QUANTITY = {}

TAKE_PROFIT_PERCENT = 0.04
STOP_LOSS_PERCENT = -0.02

MAX_LOSS_COUNT = 3
COOLDOWN_TIME = 10

# 程序运行控制
is_running = True
pending_logs = []
leverage_settings = {}
positions = {}
loss_count = {}
pause_until = {}

# 交易队列（异步执行交易）
trade_queue = queue.Queue()
trade_results = {}

# 缓存数据
cache = {
    "ticker_prices": {},
    "instruments": {},
    "kline_data": {},
    "balance": {"total_usdt": 0, "used_margin": 0, "available": 0},
    "last_ticker_update": 0,
    "last_balance_update": 0,
    "last_kline_update": 0
}
CACHE_DURATION_TICKER = 1  # 价格缓存1秒
CACHE_DURATION_BALANCE = 2  # 余额缓存2秒
CACHE_DURATION_KLINE = 3    # K线缓存3秒

# ================== 工具函数 ================== #
def get_timestamp():
    return datetime.utcnow().isoformat("T", "milliseconds") + "Z"

def sign(message):
    mac = hmac.new(SECRET_KEY.encode('utf-8'), message.encode('utf-8'), digestmod='sha256')
    return base64.b64encode(mac.digest()).decode()

def headers(method, request_path, body=''):
    timestamp = get_timestamp()
    
    if method == 'GET':
        message = timestamp + method + request_path
    else:
        message = timestamp + method + request_path + body
    
    signature = sign(message)
    
    headers = {
        'OK-ACCESS-KEY': API_KEY,
        'OK-ACCESS-SIGN': signature,
        'OK-ACCESS-TIMESTAMP': timestamp,
        'OK-ACCESS-PASSPHRASE': PASSPHRASE,
        'Content-Type': 'application/json'
    }
    
    if USE_SIMULATED_TRADING:
        headers['x-simulated-trading'] = '1'
    
    return headers

# ================== 异步交易执行器 ================== #
def trade_executor():
    """异步执行交易订单的线程"""
    global positions, loss_count, pause_until
    
    while is_running:
        try:
            # 获取交易任务（非阻塞，超时1秒）
            task = trade_queue.get(timeout=1)
            
            action = task.get("action")
            symbol = task.get("symbol")
            side = task.get("side")
            contract_count = task.get("contract_count")
            entry_price = task.get("entry_price")
            position_value = task.get("position_value")
            score = task.get("score", 0)
            
            if action == "open":
                success, actual_count = open_position_async(symbol, side, contract_count)
                if success:
                    positions[symbol] = {
                        "side": side,
                        "entry": entry_price,
                        "quantity": actual_count,
                        "timestamp": time.time(),
                        "weight_score": score
                    }
                    print(f"  ✅ {symbol} 开仓成功!")
                else:
                    print(f"  ❌ {symbol} 开仓失败!")
                    
            elif action == "close":
                current_price = task.get("current_price")
                success, _, pnl_usdt = close_position_async(symbol, side, contract_count, 
                                                            entry_price, current_price, 
                                                            position_value, score)
                if success:
                    if symbol in positions:
                        del positions[symbol]
                    if pnl_usdt > 0:
                        loss_count[symbol] = 0
                    else:
                        loss_count[symbol] = loss_count.get(symbol, 0) + 1
                        if loss_count[symbol] >= MAX_LOSS_COUNT:
                            pause_until[symbol] = time.time() + COOLDOWN_TIME
                            print(f"  ⏰ {symbol} 连续亏损{loss_count[symbol]}次，冷却{COOLDOWN_TIME}秒")
            
            trade_queue.task_done()
            
        except queue.Empty:
            continue
        except Exception as e:
            print(f"交易执行器错误: {e}")
            time.sleep(0.1)

def open_position_async(symbol, side, contract_count):
    """异步开仓"""
    if contract_count <= 0:
        return False, 0
    
    actual_leverage = leverage_settings.get(symbol, TARGET_LEVERAGE)
    precision = get_instrument_precision_cached(symbol)
    
    request_path = "/api/v5/trade/order"
    body = {
        "instId": symbol,
        "tdMode": "cross",
        "side": "buy" if side == "long" else "sell",
        "ordType": "market",
        "sz": str(contract_count),
        "posSide": "long" if side == "long" else "short"
    }
    body_json = json.dumps(body)
    
    try:
        req_headers = headers('POST', request_path, body_json)
        response = requests.post(BASE_URL + request_path, headers=req_headers, 
                                data=body_json, proxies=proxies, verify=False, timeout=5)
        
        if response.status_code == 200:
            result = response.json()
            if result.get('code') == '0':
                return True, contract_count
            else:
                print(f"开仓失败: {result.get('msg')}")
                return False, 0
        return False, 0
    except Exception as e:
        print(f"开仓异常: {e}")
        return False, 0

def close_position_async(symbol, side, contract_count, entry_price, current_price, position_value, score=0):
    """异步平仓"""
    if contract_count <= 0:
        return False, 0, 0
    
    request_path = "/api/v5/trade/order"
    actual_leverage = leverage_settings.get(symbol, TARGET_LEVERAGE)
    precision = get_instrument_precision_cached(symbol)
    
    close_side = "sell" if side == "long" else "buy"
    body = {
        "instId": symbol,
        "tdMode": "cross",
        "side": close_side,
        "ordType": "market",
        "sz": str(contract_count),
        "posSide": side
    }
    body_json = json.dumps(body)
    
    if side == "long":
        pnl_percent = (current_price / entry_price - 1) * actual_leverage
    else:
        pnl_percent = (1 - current_price / entry_price) * actual_leverage
    
    pnl_usdt = position_value * pnl_percent
    
    try:
        req_headers = headers('POST', request_path, body_json)
        response = requests.post(BASE_URL + request_path, headers=req_headers, 
                                data=body_json, proxies=proxies, verify=False, timeout=5)
        
        if response.status_code == 200:
            result = response.json()
            if result.get('code') == '0':
                order_id = result.get('data', [{}])[0].get('ordId', 'N/A')
                add_log_to_queue("平仓", symbol, "平多" if side == "long" else "平空", 
                               current_price, contract_count, position_value, 
                               actual_leverage, pnl_usdt, pnl_percent, order_id,
                               f"止盈" if pnl_usdt > 0 else "止损", score)
                return True, contract_count, pnl_usdt
            else:
                print(f"平仓失败: {result.get('msg')}")
                return False, 0, 0
        return False, 0, 0
    except Exception as e:
        print(f"平仓异常: {e}")
        return False, 0, 0

# ================== 批量获取数据（优化版） ================== #
def get_all_ticker_prices_batch(symbols):
    """批量获取所有品种的实时价格"""
    current_time = time.time()
    
    # 检查缓存
    if cache["last_ticker_update"] > current_time - CACHE_DURATION_TICKER:
        # 检查是否所有价格都在缓存中
        all_cached = True
        for s in symbols:
            if s not in cache["ticker_prices"] or cache["ticker_prices"][s] is None:
                all_cached = False
                break
        if all_cached:
            return {s: cache["ticker_prices"].get(s, 0) for s in symbols}
    
    try:
        request_path = f"/api/v5/market/tickers?instType=SWAP"
        response = requests.get(BASE_URL + request_path, proxies=proxies, verify=False, timeout=3)
        
        if response.status_code == 200:
            data = response.json()
            if data.get('code') == '0' and data.get('data'):
                for ticker in data['data']:
                    inst_id = ticker.get('instId')
                    if inst_id in SYMBOLS:
                        last_price = ticker.get('last')
                        if last_price:
                            cache["ticker_prices"][inst_id] = float(last_price)
                        else:
                            cache["ticker_prices"][inst_id] = 0
                
                cache["last_ticker_update"] = current_time
                return {s: cache["ticker_prices"].get(s, 0) for s in symbols}
    except Exception as e:
        pass
    
    # 返回缓存数据，缺失的用0代替
    result = {}
    for s in symbols:
        result[s] = cache["ticker_prices"].get(s, 0)
    return result

def get_kline_batch(symbols):
    """批量获取K线数据（使用线程池）"""
    current_time = time.time()
    
    # 检查缓存
    if cache["last_kline_update"] > current_time - CACHE_DURATION_KLINE:
        all_cached = all(s in cache["kline_data"] for s in symbols)
        if all_cached:
            return cache["kline_data"]
    
    results = {}
    
    def fetch_kline(symbol):
        try:
            df = get_kline_fast(symbol)
            if not df.empty and len(df) >= 20:
                df = indicators_fast(df)
                return symbol, df
        except:
            pass
        return symbol, pd.DataFrame()
    
    # 使用线程池并发获取
    with ThreadPoolExecutor(max_workers=10) as executor:
        futures = {executor.submit(fetch_kline, sym): sym for sym in symbols}
        for future in as_completed(futures):
            symbol, df = future.result()
            results[symbol] = df
            cache["kline_data"][symbol] = df
    
    cache["last_kline_update"] = current_time
    return results

def get_kline_fast(symbol):
    """快速获取K线（减少超时时间）"""
    request_path = f"/api/v5/market/candles?instId={symbol}&bar=1m&limit=100"
    try:
        response = requests.get(BASE_URL + request_path, proxies=proxies, 
                               verify=False, timeout=3)
        if response.status_code != 200:
            return pd.DataFrame()
        data = response.json()
        if data.get("code") != "0" or not data.get("data"):
            return pd.DataFrame()
        df = pd.DataFrame(data["data"], columns=["ts","o","h","l","c","vol","v1","v2","confirm"])
        df["c"] = df["c"].astype(float)
        return df[::-1]
    except:
        return pd.DataFrame()

def indicators_fast(df):
    """快速计算指标（使用更高效的方法）"""
    if df.empty:
        return df
    df["ma5"] = df["c"].rolling(5, min_periods=1).mean()
    df["ma20"] = df["c"].rolling(20, min_periods=1).mean()
    
    # 使用numpy加速RSI计算
    close = df["c"].values
    delta = np.diff(close, prepend=close[0])
    gain = np.where(delta > 0, delta, 0)
    loss = np.where(delta < 0, -delta, 0)
    
    # 简化RSI计算
    avg_gain = pd.Series(gain).rolling(14, min_periods=1).mean()
    avg_loss = pd.Series(loss).rolling(14, min_periods=1).mean()
    rs = avg_gain / (avg_loss + 1e-10)
    df["rsi"] = 100 - (100 / (1 + rs))
    
    return df

def get_usdt_balance_fast():
    """快速获取余额（使用缓存）"""
    current_time = time.time()
    
    # 检查缓存是否有效
    if cache["last_balance_update"] > current_time - CACHE_DURATION_BALANCE:
        if "available" in cache["balance"]:
            return cache["balance"]
    
    request_path = "/api/v5/account/balance"
    try:
        req_headers = headers('GET', request_path)
        response = requests.get(BASE_URL + request_path, headers=req_headers, 
                               proxies=proxies, verify=False, timeout=5)
        if response.status_code == 200:
            data = response.json()
            if data.get('code') == '0' and data.get('data'):
                account = data['data'][0]
                for detail in account.get('details', []):
                    if detail.get('ccy') == 'USDT':
                        eq_str = detail.get('eq', '0')
                        if eq_str == '':
                            eq_str = '0'
                        imr_str = detail.get('imr', '0')
                        if imr_str == '':
                            imr_str = '0'
                        usdt_balance = float(eq_str)
                        used_margin = float(imr_str)
                        available = max(0, usdt_balance - used_margin)
                        result = {
                            "total_usdt": usdt_balance,
                            "used_margin": used_margin,
                            "available": available
                        }
                        cache["balance"] = result
                        cache["last_balance_update"] = current_time
                        return result
    except Exception as e:
        print(f"获取余额失败: {e}")
    
    # 返回默认值
    default_result = {"total_usdt": 0, "used_margin": 0, "available": 0}
    cache["balance"] = default_result
    return default_result

@lru_cache(maxsize=128)
def get_instrument_precision_cached(symbol):
    """缓存合约信息"""
    request_path = f"/api/v5/public/instruments?instType=SWAP&instId={symbol}"
    try:
        response = requests.get(BASE_URL + request_path, proxies=proxies, verify=False, timeout=3)
        if response.status_code == 200:
            data = response.json()
            if data.get('code') == '0' and data.get('data'):
                inst = data['data'][0]
                min_sz = float(inst.get('minSz', '1'))
                ct_val = float(inst.get('ctVal', '0.01'))
                return {"min_sz": min_sz, "ct_val": ct_val}
    except:
        pass
    return {"min_sz": 1, "ct_val": 0.01}

def get_instrument_precision(symbol):
    return get_instrument_precision_cached(symbol)

# ================== 信号检测（简化版） ================== #
def get_signal_fast(df):
    """快速信号检测"""
    if df.empty or len(df) < 20:
        return None
    last = df.iloc[-1]
    if last["ma5"] > last["ma20"] and last["rsi"] < 80:
        return "long"
    if last["ma5"] < last["ma20"] and last["rsi"] > 20:
        return "short"
    return None

def calculate_dynamic_weight_fast(df, signal):
    """快速权重计算"""
    if df.empty or len(df) < 20:
        return 0.1, 0.5, 0.5, 0.5
    
    last = df.iloc[-1]
    rsi = last["rsi"]
    
    # RSI评分
    if signal == "long":
        if rsi < 30:
            rsi_score = 1.0
        elif rsi < 40:
            rsi_score = 0.8
        elif rsi < 50:
            rsi_score = 0.6
        elif rsi < 60:
            rsi_score = 0.4
        elif rsi < 70:
            rsi_score = 0.2
        else:
            rsi_score = 0.0
    else:
        if rsi > 70:
            rsi_score = 1.0
        elif rsi > 60:
            rsi_score = 0.8
        elif rsi > 50:
            rsi_score = 0.6
        elif rsi > 40:
            rsi_score = 0.4
        elif rsi > 30:
            rsi_score = 0.2
        else:
            rsi_score = 0.0
    
    # 趋势评分
    ma5 = last["ma5"]
    ma20 = last["ma20"]
    if not pd.isna(ma5) and not pd.isna(ma20) and ma20 != 0:
        trend_strength = abs(ma5 - ma20) / ma20
        trend_score = min(1.0, trend_strength / 0.05)
    else:
        trend_score = 0.3
    
    # 波动率评分
    volatility = df["c"].pct_change().rolling(20).std().iloc[-1]
    if pd.isna(volatility):
        volatility_score = 0.5
    else:
        volatility_score = min(1.0, volatility / 0.02)
    
    weight_score = (rsi_score * 0.4 + trend_score * 0.3 + volatility_score * 0.3)
    weight_score = max(0.1, min(1.0, weight_score))
    
    return weight_score, rsi_score, trend_score, volatility_score

def market_filter_fast():
    """快速市场过滤器"""
    df = cache["kline_data"].get("BTC-USDT-SWAP")
    if df is None or df.empty or len(df) < 5:
        return "neutral"
    change = (df["c"].iloc[-1] - df["c"].iloc[-5]) / df["c"].iloc[-5]
    if change < -0.01:
        return "bear"
    elif change > 0.01:
        return "bull"
    return "neutral"

# ================== 下单计算 ================== #
def calculate_order_contracts_fast(symbol, price, available_usdt, weight, signal_score_data):
    """快速计算下单张数"""
    global USER_TOTAL_FUNDS
    
    actual_leverage = leverage_settings.get(symbol, TARGET_LEVERAGE)
    position_value = USER_TOTAL_FUNDS * weight
    safe_available = available_usdt * 0.5
    position_value = min(position_value, safe_available)
    
    base_coin_quantity = (position_value * actual_leverage) / price
    precision = get_instrument_precision(symbol)
    ct_val = precision["ct_val"]
    
    contract_count = int(base_coin_quantity / ct_val)
    if contract_count < precision["min_sz"]:
        contract_count = int(precision["min_sz"])
    
    # 应用自定义限制
    if symbol in CUSTOM_CONTRACT_LIMITS:
        limits = CUSTOM_CONTRACT_LIMITS[symbol]
        if limits.get("min", 0) > 0 and contract_count < limits["min"]:
            return 0
        if limits.get("max", 0) > 0 and contract_count > limits["max"]:
            contract_count = limits["max"]
    
    return contract_count

def calculate_all_weights_fast(signals_data):
    """快速权重计算"""
    if not signals_data:
        return {}
    
    total_score = sum(data["weight_score"] for data in signals_data.values())
    if total_score == 0:
        return {symbol: 1.0 / len(signals_data) for symbol in signals_data.keys()}
    
    weights = {}
    for symbol, data in signals_data.items():
        raw_weight = data["weight_score"] / total_score
        weights[symbol] = min(0.35, max(0.05, raw_weight))
    
    total_weight = sum(weights.values())
    if total_weight > 0:
        weights = {k: v / total_weight for k, v in weights.items()}
    
    return weights

# ================== 日志函数 ================== #
def init_excel():
    if not os.path.exists(EXCEL_FILE):
        os.makedirs(os.path.dirname(EXCEL_FILE), exist_ok=True)
        wb = Workbook()
        ws = wb.active
        ws.title = "交易日志"
        
        headers = ["时间", "类型", "品种", "方向", "价格", "张数", "本金(USDT)", "杠杆", "盈亏(USDT)", "盈亏率(%)", "订单ID", "备注", "权重分数"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
            cell.alignment = Alignment(horizontal="center")
        
        wb.save(EXCEL_FILE)

def add_log_to_queue(log_type, symbol, side, price, quantity, position_value, leverage, pnl_usdt=0, pnl_percent=0, order_id="", remark="", score=0):
    global pending_logs
    if log_type == "平仓" and pnl_usdt != 0:
        log_data = {
            "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "type": log_type,
            "symbol": symbol,
            "side": side,
            "price": price,
            "quantity": quantity,
            "position_value": position_value,
            "leverage": leverage,
            "pnl_usdt": pnl_usdt,
            "pnl_percent": pnl_percent,
            "order_id": order_id,
            "remark": remark,
            "score": score
        }
        pending_logs.append(log_data)

def write_logs_to_excel():
    global pending_logs
    if not pending_logs:
        return
    
    try:
        if not os.path.exists(EXCEL_FILE):
            init_excel()
        
        wb = load_workbook(EXCEL_FILE)
        ws = wb.active
        
        for log in pending_logs:
            row_data = [
                log["time"], log["type"], log["symbol"], log["side"],
                log["price"], log["quantity"], log["position_value"],
                log["leverage"], log["pnl_usdt"], f"{log['pnl_percent']*100:.2f}%",
                log["order_id"], log["remark"], log["score"]
            ]
            ws.append(row_data)
            
            last_row = ws.max_row
            if log["pnl_usdt"] > 0:
                for col in range(1, 14):
                    ws.cell(row=last_row, column=col).fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
            elif log["pnl_usdt"] < 0:
                for col in range(1, 14):
                    ws.cell(row=last_row, column=col).fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        
        wb.save(EXCEL_FILE)
        pending_logs = []
    except Exception as e:
        print(f"写入Excel失败: {e}")

def excel_writer_thread():
    while is_running:
        time.sleep(10)
        if is_running:
            write_logs_to_excel()

# ================== 中断监听 ================== #
def interrupt_listener():
    global is_running
    print("\n💡 提示: 在控制台输入 'q' 或 'quit' 然后按回车可以安全中断程序")
    while is_running:
        try:
            user_input = input().strip().lower()
            if user_input in ['q', 'quit', 'exit', '停止']:
                print("\n⚠️ 检测到停止命令，正在安全停止程序...")
                is_running = False
                break
        except:
            pass
        time.sleep(0.3)

# ================== 账户设置 ================== #
def set_account_level():
    request_path = "/api/v5/account/set-acct-lv"
    body = {"acctLv": "3"}
    body_json = json.dumps(body)
    try:
        req_headers = headers('POST', request_path, body_json)
        response = requests.post(BASE_URL + request_path, headers=req_headers, 
                                data=body_json, proxies=proxies, verify=False, timeout=10)
        if response.status_code == 200:
            data = response.json()
            return data.get('code') == '0'
        return False
    except:
        return False

def set_account_mode():
    request_path = "/api/v5/account/set-position-mode"
    body = {"posMode": "long_short_mode"}
    body_json = json.dumps(body)
    try:
        req_headers = headers('POST', request_path, body_json)
        response = requests.post(BASE_URL + request_path, headers=req_headers, 
                                data=body_json, proxies=proxies, verify=False, timeout=10)
        if response.status_code == 200:
            data = response.json()
            return data.get('code') == '0'
        return False
    except:
        return False

def get_max_leverage(symbol):
    request_path = f"/api/v5/public/instruments?instType=SWAP&instId={symbol}"
    try:
        response = requests.get(BASE_URL + request_path, proxies=proxies, verify=False, timeout=5)
        if response.status_code == 200:
            data = response.json()
            if data.get('code') == '0' and data.get('data'):
                inst = data['data'][0]
                return int(float(inst.get('maxLever', '50')))
    except:
        pass
    return 50

def set_leverage(symbol, target_leverage):
    request_path = "/api/v5/account/set-leverage"
    max_lever = get_max_leverage(symbol)
    actual_leverage = min(target_leverage, max_lever)
    body = {"instId": symbol, "lever": str(actual_leverage), "mgnMode": "cross"}
    body_json = json.dumps(body)
    try:
        req_headers = headers('POST', request_path, body_json)
        response = requests.post(BASE_URL + request_path, headers=req_headers, 
                                data=body_json, proxies=proxies, verify=False, timeout=10)
        if response.status_code == 200:
            data = response.json()
            if data.get('code') == '0':
                leverage_settings[symbol] = actual_leverage
                return True, actual_leverage
        return False, 0
    except:
        return False, 0

# ================== 主程序 ================== #
def run():
    global positions, USER_TOTAL_FUNDS, is_running
    
    print("\n" + "="*60)
    print("启动OKX自动交易策略（高速版 - 异步交易）")
    print("="*60)
    print(f"运行模式: {'模拟交易' if USE_SIMULATED_TRADING else '实盘交易'}")
    print(f"目标杠杆: {TARGET_LEVERAGE}x")
    print(f"止盈: {TAKE_PROFIT_PERCENT*100}% | 止损: {abs(STOP_LOSS_PERCENT)*100}%")
    print(f"连续亏损{MAX_LOSS_COUNT}次后冷却{COOLDOWN_TIME}秒")
    
    if CUSTOM_CONTRACT_LIMITS:
        print("\n📊 自定义合约张数限制:")
        for symbol, limits in CUSTOM_CONTRACT_LIMITS.items():
            print(f"  {symbol}: {limits.get('min',0)}-{limits.get('max',0)}张")
    
    print("="*60)
    
    # 启动线程
    interrupt_thread = threading.Thread(target=interrupt_listener, daemon=True)
    interrupt_thread.start()
    excel_thread = threading.Thread(target=excel_writer_thread, daemon=True)
    excel_thread.start()
    trade_thread = threading.Thread(target=trade_executor, daemon=True)
    trade_thread.start()
    
    # 输入交易金额
    print("\n" + "="*60)
    print("请设置交易参数:")
    print("="*60)
    
    usdt_balance = get_usdt_balance_fast()
    print(f"当前账户可用USDT: {usdt_balance['available']:.2f} USDT")
    
    while True:
        try:
            user_input = input(f"\n请输入您想使用的总交易金额 (USDT，最大可用: {usdt_balance['available']:.2f}): ")
            USER_TOTAL_FUNDS = float(user_input)
            if USER_TOTAL_FUNDS <= 0:
                print("金额必须大于0，请重新输入")
            elif USER_TOTAL_FUNDS > usdt_balance['available']:
                print(f"金额超过可用余额 {usdt_balance['available']:.2f} USDT，请重新输入")
            else:
                break
        except ValueError:
            print("请输入有效的数字")
    
    print(f"\n✅ 已设置总交易金额: {USER_TOTAL_FUNDS:.2f} USDT")
    
    # 设置账户
    print("\n步骤1: 设置账户等级...")
    set_account_level()
    time.sleep(0.5)
    
    print("\n步骤2: 设置账户模式...")
    set_account_mode()
    time.sleep(0.5)
    
    print("\n步骤3: 设置杠杆...")
    with ThreadPoolExecutor(max_workers=5) as executor:
        futures = {executor.submit(set_leverage, symbol, TARGET_LEVERAGE): symbol for symbol in SYMBOLS}
        for future in as_completed(futures):
            symbol = futures[future]
            success, actual_leverage = future.result()
            if success:
                print(f"  ✅ {symbol} 杠杆设置成功: {actual_leverage}x")
            else:
                print(f"  ⚠️ {symbol} 杠杆设置失败，使用默认50x")
                leverage_settings[symbol] = 50
    
    print("\n" + "="*60)
    print("开始运行交易策略...")
    print("在控制台输入 'q' 或 'quit' 然后按回车即可安全停止程序")
    print("="*60)
    
    loop_count = 0
    
    while is_running:
        try:
            loop_start = time.time()
            loop_count += 1
            
            # 批量获取所有数据（一次循环只请求一次）
            kline_data = get_kline_batch(SYMBOLS)
            
            # 市场过滤
            market = market_filter_fast()
            
            # 每10次循环显示状态
            if loop_count % 10 == 1:
                print(f"\n📊 市场状态: {market.upper()} (循环: {loop_count})")
                usdt_balance = get_usdt_balance_fast()
                print(f"💰 USDT余额: {usdt_balance['total_usdt']:.2f} | 可用: {usdt_balance['available']:.2f}")
                if positions:
                    print(f"📊 当前持仓: {len(positions)}个")
            
            # 收集信号
            signals_data = {}
            for symbol in SYMBOLS:
                if not is_running:
                    break
                
                if symbol in pause_until and time.time() < pause_until[symbol]:
                    continue
                
                df = kline_data.get(symbol, pd.DataFrame())
                if df.empty or len(df) < 20:
                    continue
                
                signal = get_signal_fast(df)
                if signal:
                    weight_score, rsi_score, trend_score, volatility_score = calculate_dynamic_weight_fast(df, signal)
                    signals_data[symbol] = {
                        "signal": signal,
                        "price": df["c"].iloc[-1],
                        "weight_score": weight_score,
                        "rsi_score": rsi_score,
                        "trend_score": trend_score,
                        "volatility_score": volatility_score
                    }
            
            # 计算权重并提交开仓任务
            if signals_data:
                weights = calculate_all_weights_fast(signals_data)
                
                # 批量获取价格
                symbols_to_open = [s for s in weights.keys() if s not in positions]
                if symbols_to_open:
                    prices = get_all_ticker_prices_batch(symbols_to_open)
                    usdt_balance = get_usdt_balance_fast()
                    
                    for symbol, weight in weights.items():
                        if not is_running or symbol in positions:
                            continue
                        
                        if usdt_balance["available"] <= 10:
                            break
                        
                        data = signals_data[symbol]
                        price = prices.get(symbol)
                        if not price or price == 0:
                            continue
                        
                        contract_count = calculate_order_contracts_fast(symbol, price, usdt_balance["available"], weight, data)
                        if contract_count <= 0:
                            continue
                        
                        print(f"\n🚀 提交开仓任务: {symbol} {data['signal'].upper()} {contract_count}张")
                        
                        # 提交异步交易任务
                        trade_queue.put({
                            "action": "open",
                            "symbol": symbol,
                            "side": data['signal'],
                            "contract_count": contract_count,
                            "entry_price": price,
                            "position_value": USER_TOTAL_FUNDS * weight,
                            "score": data["weight_score"]
                        })
            
            # 持仓检查并提交平仓任务
            if positions:
                ticker_prices = get_all_ticker_prices_batch(list(positions.keys()))
                
                for symbol, pos in list(positions.items()):
                    current_price = ticker_prices.get(symbol)
                    if not current_price or current_price == 0:
                        continue
                    
                    actual_leverage = leverage_settings.get(symbol, TARGET_LEVERAGE)
                    precision = get_instrument_precision(symbol)
                    ct_val = precision["ct_val"]
                    
                    base_coin_quantity = pos["quantity"] * ct_val
                    position_value = (base_coin_quantity * pos["entry"]) / actual_leverage
                    
                    if pos["side"] == "long":
                        pnl_percent = (current_price / pos["entry"] - 1) * actual_leverage
                    else:
                        pnl_percent = (1 - current_price / pos["entry"]) * actual_leverage
                    
                    if pnl_percent >= TAKE_PROFIT_PERCENT:
                        print(f"\n🎯 {symbol} 触发止盈! 收益: {pnl_percent*100:.2f}%")
                        trade_queue.put({
                            "action": "close",
                            "symbol": symbol,
                            "side": pos["side"],
                            "contract_count": pos["quantity"],
                            "entry_price": pos["entry"],
                            "current_price": current_price,
                            "position_value": position_value,
                            "score": pos.get("weight_score", 0)
                        })
                    elif pnl_percent <= STOP_LOSS_PERCENT:
                        print(f"\n⚠️ {symbol} 触发止损! 亏损: {pnl_percent*100:.2f}%")
                        trade_queue.put({
                            "action": "close",
                            "symbol": symbol,
                            "side": pos["side"],
                            "contract_count": pos["quantity"],
                            "entry_price": pos["entry"],
                            "current_price": current_price,
                            "position_value": position_value,
                            "score": pos.get("weight_score", 0)
                        })
            
            # 动态调整循环间隔
            loop_time = time.time() - loop_start
            sleep_time = max(0.3, 0.8 - loop_time)
            time.sleep(sleep_time)
            
        except KeyboardInterrupt:
            print("\n\n用户中断，程序退出")
            break
        except Exception as e:
            print(f"主循环错误: {e}")
            time.sleep(3)
    
    # 等待交易队列完成
    print("\n正在等待所有交易完成...")
    trade_queue.join()
    
    print("\n正在保存剩余日志到Excel...")
    write_logs_to_excel()
    print("程序已安全停止")

if __name__ == "__main__":
    run()