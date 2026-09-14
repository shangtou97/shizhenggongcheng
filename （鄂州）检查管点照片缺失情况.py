import pandas as pd
import os
import numpy as np

# ================= 配置区 ================= #

EXCEL_FILE = r"E:\学习资料1\PythonApplication3\PythonApplication3\管点数据3.15\管网测绘排查管点数据_含照片.xlsx"  # 要检查的Excel文件
OUTPUT_FILE = r"E:\学习资料1\PythonApplication3\PythonApplication3\管点数据3.15\照片缺失检查结果.xlsx"  # 输出结果文件

# 列索引配置
H_COLUMN = 8 # 特征点列（第134列）
CD_COLUMN_NAME = "assumedReason"  # CD列的列名
CJ_COLUMN_NAME = "note"  # CJ列的列名

# 特征点的标识 - 严格只匹配"特征点"
FEATURE_POINT_VALUE = "特征点"

# 照片图片列的列名
PHOTO_IMAGE_COLUMNS = {
    "开井照片": "开井照片_图片",
    "井内照片": "井内照片_图片", 
    "远景照片": "远景照片_图片",
    "节点照片": "节点照片_图片"
}

# ========================================= #

def find_column_indices(df):
    """根据列名查找各列的索引"""
    col_indices = {
        "oid": None,
        "h": H_COLUMN - 1,  # pandas列从0开始，所以减1
        "cd": None,
        "cj": None,
        "photo_images": {}
    }
    
    print(f"\n正在查找列...")
    print(f"特征点列(H列): 第{H_COLUMN}列")
    
    # 遍历所有列查找
    for col_idx, col_name in enumerate(df.columns):
        col_name_str = str(col_name)
        
        # 查找OID列
        if col_idx == 0 or "oid" in col_name_str.lower():
            col_indices["oid"] = col_idx
            print(f"找到OID列: 第{col_idx+1}列 ({col_name})")
        
        # 查找CD列 (assumedReason)
        if col_name == CD_COLUMN_NAME:
            col_indices["cd"] = col_idx
            print(f"找到CD列(assumedReason): 第{col_idx+1}列")
        
        # 查找CJ列 (note)
        if col_name == CJ_COLUMN_NAME:
            col_indices["cj"] = col_idx
            print(f"找到CJ列(note): 第{col_idx+1}列")
        
        # 查找照片图片列
        for photo_type, image_col in PHOTO_IMAGE_COLUMNS.items():
            if image_col in col_name_str:
                col_indices["photo_images"][photo_type] = col_idx
                print(f"找到{photo_type}图片列: 第{col_idx+1}列 ({col_name})")
    
    # 如果没找到所有图片列，尝试根据位置查找（ER列开始）
    if len(col_indices["photo_images"]) < 4:
        print(f"\n尝试根据位置查找图片列...")
        # ER列大约是第145列左右（E=5, R=18, 5*26+18=148？需要确认）
        start_col = 145  # 从第145列开始查找
        photo_types = ["开井照片", "井内照片", "远景照片", "节点照片"]
        
        for i, photo_type in enumerate(photo_types):
            col_idx = start_col + i
            if col_idx < len(df.columns):
                col_name = df.columns[col_idx]
                col_indices["photo_images"][photo_type] = col_idx
                print(f"根据位置找到{photo_type}图片列: 第{col_idx+1}列 ({col_name})")
    
    return col_indices

def has_photo_in_cell(value):
    """判断单元格是否有照片（通过检查单元格内容）"""
    if pd.isna(value):
        return False
    
    value_str = str(value).strip()
    if value_str == "":
        return False
    
    # 如果单元格有内容（通常是图片路径），认为有照片
    return True

def check_photo_requirements():
    """
    检查照片完整性
    
    规则：
    1. 特征点(H列为"特征点"): 跳过检查
    2. 普通点:
       - 如果assumedReason(CD)和note(CJ)都为空 → 需要4张照片全有
       - 如果assumedReason(CD)或note(CJ)有内容 → 需要至少2张照片
    """
    
    print("="*50)
    print("开始检查照片完整性")
    print("="*50)
    
    if not os.path.exists(EXCEL_FILE):
        print(f"错误: 找不到文件 {EXCEL_FILE}")
        return
    
    # 加载Excel
    print(f"\n加载文件: {EXCEL_FILE}")
    df = pd.read_excel(EXCEL_FILE)
    print(f"总行数: {len(df)}")
    print(f"总列数: {len(df.columns)}")
    
    # 查找列
    col_indices = find_column_indices(df)
    
    # 检查必要列
    if col_indices["oid"] is None:
        print("错误: 未找到OID列")
        return
    if col_indices["cd"] is None:
        print(f"错误: 未找到CD列({CD_COLUMN_NAME})")
        return
    if col_indices["cj"] is None:
        print(f"错误: 未找到CJ列({CJ_COLUMN_NAME})")
        return
    if len(col_indices["photo_images"]) < 4:
        print("错误: 未找到完整的照片图片列")
        print(f"找到的图片列: {list(col_indices['photo_images'].keys())}")
        return
    
    print("\n开始检查数据...")
    
    # 存储不合格的结果
    bad_results = []
    total_checked = 0
    feature_points = 0
    all_qualified = 0
    
    # 遍历每一行
    for idx, row in df.iterrows():
        # 获取OID
        oid = row.iloc[col_indices["oid"]]
        if pd.isna(oid):
            continue
        
        total_checked += 1
        
        # 检查是否为特征点
        h_value = row.iloc[col_indices["h"]] if col_indices["h"] < len(row) else None
        is_feature = (str(h_value).strip() == FEATURE_POINT_VALUE) if pd.notna(h_value) else False
        
        # 特征点跳过
        if is_feature:
            feature_points += 1
            continue
        
        # 获取CD和CJ值
        cd_value = row.iloc[col_indices["cd"]]
        cj_value = row.iloc[col_indices["cj"]]
        
        cd_empty = pd.isna(cd_value) or str(cd_value).strip() == ""
        cj_empty = pd.isna(cj_value) or str(cj_value).strip() == ""
        
        # 检查各类型照片
        photo_status = {}
        total_photos = 0
        missing_photos = []
        existing_photos = []
        
        for photo_type, col_idx in col_indices["photo_images"].items():
            cell_value = row.iloc[col_idx]
            has_photo = has_photo_in_cell(cell_value)
            
            photo_status[photo_type] = has_photo
            if has_photo:
                total_photos += 1
                existing_photos.append(photo_type)
            else:
                missing_photos.append(photo_type)
        
        # 判断是否合格
        is_qualified = False
        if cd_empty and cj_empty:
            # 需要4张全有
            if total_photos == 4 and len(missing_photos) == 0:
                is_qualified = True
                all_qualified += 1
        else:
            # 需要至少2张
            if total_photos >= 2:
                is_qualified = True
                all_qualified += 1
        
        # 记录不合格的
        if not is_qualified:
            result = {
                "行号": idx + 2,  # Excel行号（从1开始，+2是因为有标题行和0索引）
                "OID": oid,
                "特征点": "是" if is_feature else "否",
                "assumedReason(CD)": "空" if cd_empty else "有内容",
                "note(CJ)": "空" if cj_empty else "有内容",
                "需要照片数": 4 if (cd_empty and cj_empty) else 2,
                "实际照片数": total_photos,
            }
            
            # 添加各类型照片状态
            for photo_type in PHOTO_IMAGE_COLUMNS.keys():
                result[f"{photo_type}"] = "有" if photo_status.get(photo_type, False) else "无"
            
            result["现有照片"] = "、".join(existing_photos) if existing_photos else "无"
            result["缺失照片"] = "、".join(missing_photos) if missing_photos else "无"
            
            bad_results.append(result)
            
            # 打印到控制台
            print(f"\n不合格: 行{idx+2}, OID={oid}")
            print(f"  assumedReason(CD): {'空' if cd_empty else '有内容'}")
            print(f"  note(CJ): {'空' if cj_empty else '有内容'}")
            print(f"  需要{4 if (cd_empty and cj_empty) else 2}张, 实际{total_photos}张")
            print(f"  照片详情: 开井={'有' if photo_status.get('开井照片', False) else '无'}, "
                  f"井内={'有' if photo_status.get('井内照片', False) else '无'}, "
                  f"远景={'有' if photo_status.get('远景照片', False) else '无'}, "
                  f"节点={'有' if photo_status.get('节点照片', False) else '无'}")
            if missing_photos:
                print(f"  缺失: {', '.join(missing_photos)}")
    
    # 输出统计
    print("\n" + "="*50)
    print("检查完成统计")
    print("="*50)
    print(f"总检查行数: {total_checked}")
    print(f"特征点数量: {feature_points} (已跳过)")
    print(f"普通点数量: {total_checked - feature_points}")
    print(f"合格数量: {all_qualified}")
    print(f"不合格数量: {len(bad_results)}")
    
    # 按缺失类型统计
    if bad_results:
        print("\n不合格情况分类:")
        missing_stats = {}
        cd_cj_stats = {
            "CD/CJ都为空(需4张)": 0,
            "CD/CJ有内容(需2张)": 0
        }
        
        for r in bad_results:
            missing = r["缺失照片"]
            missing_stats[missing] = missing_stats.get(missing, 0) + 1
            
            if r["assumedReason(CD)"] == "空" and r["note(CJ)"] == "空":
                cd_cj_stats["CD/CJ都为空(需4张)"] += 1
            else:
                cd_cj_stats["CD/CJ有内容(需2张)"] += 1
        
        print("\n  按缺失照片分类:")
        for missing, count in sorted(missing_stats.items(), key=lambda x: x[1], reverse=True):
            print(f"    缺失 {missing}: {count} 条")
        
        print("\n  按CD/CJ情况分类:")
        for case, count in cd_cj_stats.items():
            if count > 0:
                print(f"    {case}: {count} 条")
    
    # 保存结果
    if bad_results:
        df_result = pd.DataFrame(bad_results)
        df_result.to_excel(OUTPUT_FILE, index=False)
        print(f"\n详细结果已保存到: {OUTPUT_FILE}")
        print(f"共有 {len(bad_results)} 条数据需要补充照片")
    else:
        print("\n所有数据均符合要求！")

# ================= 主程序 ================= #

if __name__ == "__main__":
    check_photo_requirements()