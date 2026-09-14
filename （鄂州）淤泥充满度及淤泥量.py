import math

def calculate_rectangular():
    """矩形管道计算逻辑"""
    print("\n--- 矩形管道数据输入 ---")
    H_mm = float(input("请输入矩形管道高度 (mm): "))
    B_mm = float(input("请输入矩形管道宽度 (mm): "))
    L_m = float(input("请输入管道长度 (m): "))
    h1_cm = float(input("请输入起始井淤泥高度 (cm): "))
    h2_cm = float(input("请输入终止井淤泥高度 (cm): "))
    
    if H_mm <= 0 or B_mm <= 0 or L_m <= 0 or h1_cm < 0 or h2_cm < 0:
        print("\n❌ 错误：输入数据必须大于0！")
        return

    H = H_mm / 1000.0
    B = B_mm / 1000.0
    h1 = min(h1_cm / 100.0, H)  # 封顶处理
    h2 = min(h2_cm / 100.0, H)
    
    if h1_cm / 100.0 > H or h2_cm / 100.0 > H:
        print("⚠️ 提示：部分淤泥高度超过管高，已自动按满管计算。")

    A_total = B * H
    A_silt = ((h1 + h2) * B) / 2.0
    fullness = (A_silt / A_total) * 100
    volume = A_silt * L_m

    print_results(A_total, A_silt, fullness, volume)


def calculate_circular():
    """圆形管道计算逻辑（积分/三角函数几何法）"""
    print("\n--- 圆形管道数据输入 ---")
    D_mm = float(input("请输入圆形管道管径 DN (mm): "))
    L_m = float(input("请输入管道长度 (m): "))
    h1_cm = float(input("请输入起始井淤泥高度 (cm): "))
    h2_cm = float(input("请输入终止井淤泥高度 (cm): "))

    if D_mm <= 0 or L_m <= 0 or h1_cm < 0 or h2_cm < 0:
        print("\n❌ 错误：输入数据必须大于0！")
        return

    R = (D_mm / 1000.0) / 2.0  # 管半径 (m)
    L = L_m
    h1 = min(h1_cm / 100.0, R * 2)  # 封顶处理
    h2 = min(h2_cm / 100.0, R * 2)

    if h1_cm / 100.0 > R * 2 or h2_cm / 100.0 > R * 2:
        print("⚠️ 提示：部分淤泥高度超过管径，已自动按满管计算。")

    A_total = math.pi * (R ** 2)  # 圆总面积

    # 计算两头截面的淤泥面积，再取平均值算体积（由于圆弧非线性，此为工程常用标准拟合）
    def get_circle_segment_area(h, r):
        if h <= 0: return 0.0
        if h >= 2 * r: return math.pi * (r ** 2)
        # 借助标准公式算弓形面积
        cos_val = (r - h) / r
        # 防止浮点数精度越界
        cos_val = max(-1.0, min(1.0, cos_val))
        theta = 2 * math.acos(cos_val)  # 圆心角 (弧度)
        area = 0.5 * (r ** 2) * (theta - math.sin(theta))
        return area

    A_silt1 = get_circle_segment_area(h1, R)
    A_silt2 = get_circle_segment_area(h2, R)
    
    A_silt_avg = (A_silt1 + A_silt2) / 2.0 # 平均淤泥截面积
    fullness = (A_silt_avg / A_total) * 100
    volume = A_silt_avg * L

    print_results(A_total, A_silt_avg, fullness, volume)


def print_results(A_total, A_silt, fullness, volume):
    """标准格式化输出"""
    print("\n" + "=" * 40)
    print("【计算结果】")
    print(f"管道总截面积: {A_total:.3f} ㎡")
    print(f"淤泥平均截面: {A_silt:.3f} ㎡")
    print(f"淤泥充满度  : {fullness:.3f}%")
    print(f"淤泥总量    : {volume:.3f} m³")
    print("=" * 40)


def main():
    print("=" * 40)
    print("    市政管道淤泥充满度/工程量计算系统")
    print("=" * 40)
    print("请选择管道截面类型:")
    print("1. 矩形管道 (方管/箱涵)")
    print("2. 圆形管道 (圆管/DN管)")
    
    choice = input("请输入选项 (1 或 2): ").strip()
    
    try:
        if choice == '1':
            calculate_rectangular()
        elif choice == '2':
            calculate_circular()
        else:
            print("❌ 选项错误：请输入 1 或 2！")
    except ValueError:
        print("❌ 输入错误：请输入正确的数字！")

if __name__ == "__main__":
    main()