# -*- coding: utf-8 -*-
import ezdxf
import re
import csv
import os
from collections import defaultdict

# === 设置路径 ===
input_folder = r"E:\03宣城道路部分根据施工单位意见调整后汇总26.7.05\02凤萃路（长桥路-景临路）管道修复平面图"  # 文件夹路径，放多个dxf文件
output_folder = r"E:\03宣城道路部分根据施工单位意见调整后汇总26.7.05\02凤萃路（长桥路-景临路）管道修复平面图" # 输出目录，存放CSV和标记后的DXF

os.makedirs(output_folder, exist_ok=True)


# === 已移除正则匹配，现在完整文本直接作为“井号” ===


def 获取实体坐标(entity):
    try:
        if entity.dxftype() in ['TEXT', 'MTEXT']:
            p = entity.dxf.insert
            return round(p[0], 3), round(p[1], 3), round(p[2], 3)
    except Exception as e:
        print(f"⚠️ 获取坐标失败: {e}")
        return None
    return None


def 提取文本内容(entity):
    """安全地提取文本内容"""
    try:
        if entity.dxftype() == 'MTEXT':
            text = entity.plain_text()
        elif entity.dxftype() == 'TEXT':
            text = entity.dxf.text
        else:
            return None
            
        if not isinstance(text, str) or not text.strip():
            return None
            
        return text.strip()
    except Exception as e:
        print(f"⚠️ 提取文本失败: {e}")
        return None


def 处理单个文件(file_path):
    print(f"🔍 处理文件：{file_path}")
    
    try:
        doc = ezdxf.readfile(file_path)
    except Exception as e:
        print(f"❌ 标准模式读取失败: {e}")
        try:
            from ezdxf import recover
            doc, auditor = recover.readfile(file_path)
            if auditor.has_errors:
                print(f"⚠️ 文件有错误，但已尝试修复: {auditor.errors}")
        except Exception as e2:
            print(f"❌ 恢复模式也失败: {e2}")
            return None
    
    msp = doc.modelspace()

    if "_提取井号标记" not in doc.layers:
        doc.layers.new(name="_提取井号标记", dxfattribs={"color": 1})

    井数据 = []
    文本统计 = defaultdict(int)
    找到的井号示例 = []

    print("📊 开始扫描所有实体...")
    
    # 统计所有文本实体
    for entity in msp:
        try:
            if entity.dxftype() in ['TEXT', 'MTEXT']:
                文本统计[entity.dxftype()] += 1
        except:
            pass
    
    print(f"📝 找到 {文本统计['TEXT']} 个TEXT实体, {文本统计['MTEXT']} 个MTEXT实体")

    # 主扫描逻辑
    for entity in msp:
        try:
            if entity.dxftype() in ['TEXT', 'MTEXT']:
                text = 提取文本内容(entity)
                if not text:
                    continue
                
                # 调试：输出前 10 个包含 W/Y 的文本
                if ('W' in text.upper() or 'Y' in text.upper()) and len(找到的井号示例) < 10:
                    print(f"  文本: '{text}' (图层: {entity.dxf.layer})")
                    找到的井号示例.append(text)
                
                # ★★★ 现在每个文本直接作为井号，不再进行子串筛选 ★★★
                井号列表 = [text]

                for 井号 in 井号列表:
                    print(f"  ✅ 捕获文本: {井号}")
                    coords = 获取实体坐标(entity)
                    if coords:
                        x, y, z = coords
                        井数据.append((x, y, z, 井号, entity.dxf.layer))
                        
        except Exception as e:
            print(f"⚠️ 处理实体时出错: {e}")
            continue

    print(f"🎯 总共找到 {len(井数据)} 条文本记录")
    
    if 井数据:
        print("📋 文本示例:")
        for i, (x, y, z, 井号, 图层) in enumerate(井数据[:10]):
            print(f"  {i+1}. {井号} (图层: {图层})")

    # 绘制标记
    for x, y, z, 井号, 原图层 in 井数据:
        try:
            msp.add_circle(center=(x, y), radius=1.0, dxfattribs={"layer": "_提取井号标记"})
            msp.add_text(
                text=f"#{井号}",
                dxfattribs={
                    "height": 1.5,
                    "layer": "_提取井号标记",
                    "color": 1,
                    "insert": (x + 1.5, y + 1.5)
                }
            )
        except Exception as e:
            print(f"⚠️ 绘制标记时出错: {e}")
            continue

    # 保存文件
    base = os.path.splitext(os.path.basename(file_path))[0]
    csv_path = os.path.join(output_folder, f"{base}_提取的井号与坐标_XYZ.csv")
    dxf_path = os.path.join(output_folder, f"标记后的_{base}.dxf")

    try:
        with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(["X坐标", "Y坐标", "Z坐标", "井号", "图层"])
            for row in 井数据:
                writer.writerow(row)

        doc.saveas(dxf_path)
        print(f"✅ 完成：{file_path}")
        print(f"  - 共 {len(井数据)} 条文本")
        print(f"  - CSV: {csv_path}")
        print(f"  - DXF: {dxf_path}\n")
        return True
    except Exception as e:
        print(f"❌ 保存文件时出错: {e}")
        return False


def 批量处理文件夹(folder_path):
    dxf_files = [f for f in os.listdir(folder_path) if f.lower().endswith(".dxf")]
    if not dxf_files:
        print("⚠️ 没有找到DXF文件")
        return
    
    print(f"找到 {len(dxf_files)} 个DXF文件")
    
    for dxf in dxf_files:
        try:
            print(f"\n{'='*60}")
            print(f"处理文件: {dxf}")
            print('='*60)
            处理单个文件(os.path.join(folder_path, dxf))
        except Exception as e:
            print(f"❌ 处理文件 {dxf} 时出错: {e}")

if __name__ == "__main__":
    批量处理文件夹(input_folder)
