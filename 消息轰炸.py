import pyautogui
import time
import pyperclip
from datetime import datetime

class AdvancedWeChatSender:
    def __init__(self):
        self.setup = False
    
    def setup_parameters(self):
        """设置发送参数"""
        print("=== 微信高级消息发送器 ===\n")
        
        # 发送次数
        while True:
            try:
                count = input("发送次数 (默认100次): ").strip()
                self.send_count = int(count) if count else 100
                break
            except ValueError:
                print("请输入有效数字！")
        
        # 发送间隔 - 支持毫秒
        while True:
            try:
                interval_input = input("发送间隔(支持秒和毫秒，如 0.5秒、0.01秒、0.001秒，默认0.5秒): ").strip()
                if not interval_input:
                    self.interval = 0.5
                    break
                
                self.interval = float(interval_input)
                if self.interval < 0.001:
                    print("间隔时间不能小于0.001秒(1毫秒)！")
                    continue
                break
            except ValueError:
                print("请输入有效数字！")
        
        # 循环发送
        loop = input("是否循环发送? (y/N): ").strip().lower()
        self.loop_send = loop == 'y'
        
        # 是否随机间隔
        random_interval = input("是否使用随机间隔? (y/N): ").strip().lower()
        if random_interval == 'y':
            while True:
                try:
                    min_interval = input("最小间隔(秒，默认0.1秒): ").strip()
                    self.min_interval = float(min_interval) if min_interval else 0.1
                    
                    max_interval = input("最大间隔(秒，默认1秒): ").strip()
                    self.max_interval = float(max_interval) if max_interval else 1.0
                    
                    if self.min_interval >= self.max_interval:
                        print("最小间隔必须小于最大间隔！")
                        continue
                    if self.min_interval < 0.001:
                        print("最小间隔不能小于0.001秒！")
                        continue
                    break
                except ValueError:
                    print("请输入有效数字！")
            self.use_random_interval = True
        else:
            self.use_random_interval = False
        
        self.setup = True
    
    def get_current_interval(self, cycle, message_index):
        """获取当前间隔时间"""
        if self.use_random_interval:
            import random
            return random.uniform(self.min_interval, self.max_interval)
        else:
            return self.interval
    
    def input_messages(self):
        """输入消息词典"""
        print("\n=== 输入消息内容 ===")
        print("支持多行消息，输入'END'结束输入")
        
        messages = []
        print("\n开始输入消息:")
        
        while True:
            line = input()
            if line.strip().upper() == 'END':
                break
            if line.strip():  # 忽略空行
                messages.append(line)
        
        return messages
    
    def send_single_message(self, message):
        """发送单条消息"""
        try:
            pyperclip.copy(message)
            time.sleep(0.05)  # 减少复制等待时间
            pyautogui.hotkey('ctrl', 'v')
            time.sleep(0.05)  # 减少粘贴等待时间
            pyautogui.press('enter')
            return True
        except Exception as e:
            print(f"发送失败: {e}")
            return False
    
    def start_sending(self):
        """开始发送消息"""
        if not self.setup:
            self.setup_parameters()
        
        messages = self.input_messages()
        if not messages:
            print("没有消息要发送！")
            return
        
        print(f"\n=== 发送准备 ===")
        print(f"消息数量: {len(messages)}")
        print(f"发送次数: {self.send_count}")
        if self.use_random_interval:
            print(f"间隔时间: 随机 {self.min_interval:.3f}-{self.max_interval:.3f} 秒")
        else:
            print(f"间隔时间: {self.interval:.3f} 秒")
        print(f"循环发送: {'是' if self.loop_send else '否'}")
        
        print(f"\n总预计发送消息数: {self.send_count * len(messages)}")
        if self.interval > 0:
            estimated_time = (self.send_count * len(messages) * (self.interval if not self.use_random_interval else (self.min_interval + self.max_interval)/2))
            print(f"预计耗时: {estimated_time:.1f} 秒")
        
        input("\n请在5秒内将光标定位到微信输入框，然后按回车开始发送...")
        time.sleep(1)
        
        total_sent = 0
        start_time = time.time()
        
        for cycle in range(self.send_count):
            print(f"\n--- 第 {cycle + 1} 轮发送 ---")
            
            for i, message in enumerate(messages):
                success = self.send_single_message(message)
                if success:
                    total_sent += 1
                    timestamp = datetime.now().strftime("%H:%M:%S")
                    current_interval = self.get_current_interval(cycle, i)
                    
                    if self.use_random_interval:
                        print(f"[{timestamp}] ✓ 发送 ({cycle+1}-{i+1}): {message} [间隔: {current_interval:.3f}s]")
                    else:
                        print(f"[{timestamp}] ✓ 发送 ({cycle+1}-{i+1}): {message}")
                else:
                    print(f"✗ 发送失败，停止发送")
                    return
                
                # 消息间间隔
                if i < len(messages) - 1 or self.loop_send:
                    current_interval = self.get_current_interval(cycle, i)
                    if current_interval > 0:
                        time.sleep(current_interval)
            
            # 如果不是循环发送，完成一轮后退出
            if not self.loop_send and cycle < self.send_count - 1:
                current_interval = self.get_current_interval(cycle, len(messages))
                if current_interval > 0:
                    time.sleep(current_interval)
        
        end_time = time.time()
        total_time = end_time - start_time
        
        print(f"\n=== 发送完成 ===")
        print(f"总共发送了 {total_sent} 条消息")
        print(f"总耗时: {total_time:.2f} 秒")
        print(f"平均每秒: {total_sent/total_time:.2f} 条")
    
    def quick_send(self, messages, interval=0.5):
        """快速发送模式"""
        print(f"快速发送 {len(messages)} 条消息...")
        print(f"间隔时间: {interval:.3f} 秒")
        print("5秒内定位到微信输入框...")
        time.sleep(5)
        
        start_time = time.time()
        for i, message in enumerate(messages):
            self.send_single_message(message)
            print(f"发送 {i+1}/{len(messages)}: {message}")
            if i < len(messages) - 1 and interval > 0:
                time.sleep(interval)
        
        end_time = time.time()
        print(f"\n快速发送完成！耗时: {end_time-start_time:.2f} 秒")
    
    def ultra_fast_mode(self):
        """极速模式 - 最小间隔发送"""
        print("\n=== 极速模式 ===")
        print("警告：此模式发送速度极快，可能被微信限制！")
        
        messages = self.input_messages()
        if not messages:
            return
        
        while True:
            try:
                count = input("发送次数 (默认50次): ").strip()
                send_count = int(count) if count else 50
                break
            except ValueError:
                print("请输入有效数字！")
        
        # 固定极短间隔
        interval = 0.001  # 1毫秒
        
        print(f"\n极速模式配置:")
        print(f"消息数量: {len(messages)}")
        print(f"发送次数: {send_count}")
        print(f"间隔时间: {interval:.3f} 秒")
        print(f"总消息数: {send_count * len(messages)}")
        
        confirm = input("\n确认开始极速发送? (y/N): ").strip().lower()
        if confirm != 'y':
            return
        
        print("3秒后开始极速发送...")
        time.sleep(3)
        
        total_sent = 0
        start_time = time.time()
        
        for cycle in range(send_count):
            for i, message in enumerate(messages):
                try:
                    pyperclip.copy(message)
                    pyautogui.hotkey('ctrl', 'v')
                    pyautogui.press('enter')
                    total_sent += 1
                    
                    # 极短间隔
                    if i < len(messages) - 1:
                        time.sleep(interval)
                        
                except Exception as e:
                    print(f"发送失败: {e}")
                    break
            
            print(f"已完成第 {cycle + 1}/{send_count} 轮")
        
        end_time = time.time()
        total_time = end_time - start_time
        
        print(f"\n=== 极速发送完成 ===")
        print(f"总共发送了 {total_sent} 条消息")
        print(f"总耗时: {total_time:.2f} 秒")
        print(f"平均每秒: {total_sent/total_time:.2f} 条")

# 使用示例
def main():
    sender = AdvancedWeChatSender()
    
    print("选择模式:")
    print("1. 标准模式 (设置参数)")
    print("2. 快速模式 (直接发送)")
    print("3. 极速模式 (最小间隔)")
    
    choice = input("请选择 (1/2/3): ").strip()
    
    if choice == "1":
        sender.start_sending()
    elif choice == "2":
        # 可以设置任意间隔，包括毫秒级
        custom_interval = input("请输入间隔时间(秒，如0.1、0.01、0.001): ").strip()
        interval = float(custom_interval) if custom_interval else 0.1
        
        messages = [
            "第一条测试消息",
            "第二条测试消息",
            "第三条测试消息",
           
        ]
        sender.quick_send(messages, interval=interval)
    elif choice == "3":
        sender.ultra_fast_mode()
    else:
        print("无效选择")

if __name__ == "__main__":
    main()