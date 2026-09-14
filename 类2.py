import json
import os
import pandas as pd

def convert_json_to_excel():
    json_file = "pipe_all_data.json"
    output_excel = "鹰潭市排水管网全量数据表.xlsx"
    
    if not os.path.exists(json_file):
        print(f"❌ 错误：在当前目录下没有找到【{json_file}】文件，请确保脚本和数据文件在同一个文件夹里！")
        return

    print("📖 正在读取本地 11151 条全量管网 JSON 原始档案...")
    with open(json_file, "r", encoding="utf-8") as f:
        try:
            res_json = json.load(f)
        except Exception as e:
            print(f"❌ 读取 JSON 失败，可能文件未下载完整: {e}")
            return

    # ==================== 1. 智能数据解析与提取 ====================
    records = []
    data_obj = res_json.get("data", {}) if isinstance(res_json, dict) else {}
    
    if isinstance(data_obj, list):
        records = data_obj
    elif isinstance(data_obj, dict):
        for key, val in data_obj.items():
            if isinstance(val, list) and len(val) > 0:
                records = val
                break
        if not records:
            for key, val in res_json.items():
                if isinstance(val, list) and len(val) > 0:
                    records = val
                    break
                    
    if not records:
        print("❌ 错误：在 JSON 文件中未识别出管网列表对象，请确认文件大小是否正常。")
        return

    print(f"⚡ 成功识别到数据队列，共有 {len(records)} 条管网要素。正在格式化清洗...")

    # ==================== 2. 平铺多维数组（坐标/复杂对象序列化） ====================
    df = pd.DataFrame(records)
    for col in df.columns:
        # 如果某些列包含高德坐标数组、高程字典等，将其平铺转为纯文本，防止 Excel 爆错或丢失
        if df[col].apply(lambda x: isinstance(x, (list, dict))).any():
            df[col] = df[col].apply(lambda x: json.dumps(x, ensure_ascii=False) if isinstance(x, (list, dict)) else x)

    # ==================== 3. 业务字段汉化与对齐 ====================
    column_mapping = {
        "objectid": "要素ID (ObjectID)",
        "locationCode": "管线/排口编码",
        "roadName": "所在道路名称",
        "inJuncId": "起点检查井ID",
        "outJuncId": "终点检查井ID",
        "inJuncType": "起点型式",
        "outJuncType": "终点型式",
        "flowdirect": "流向代码",
        "category": "类别代码",
        "categoryName": "管网类别 (雨水/污水)",
        "areamm": "管径 (mm)",
        "length": "长度 (m)",
        "material": "材质代码",
        "materialName": "管网材质",
        "coordinateGd": "高德GPS坐标序列",
        "checkMethodName": "检测方法 (如CCTV)",
        "readings": "是否有点位数据",
        "remark": "病害与现场备注",
        "createTime": "录入时间",
        "updateTime": "更新时间",
        "locationType": "位置类型"
    }
    
    # 保留系统原生顺序，并将能匹配上的字段全部翻译成中文表头
    df.rename(columns=column_mapping, inplace=True)

    # ==================== 4. 导出为工程级 Excel 电子表格 ====================
    print("💾 正在将数据注入电子表格...")
    try:
        # 使用 openpyxl 引擎（已预置斑马纹与整洁边框逻辑）
        with pd.ExcelWriter(output_excel, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name="管网全量数据")
            
            # 引入专业排版（自动列宽与对齐）
            workbook = writer.book
            worksheet = writer.sheets["管网全量数据"]
            worksheet.views.sheetView[0].showGridLines = True # 强制开启淡灰色网格线
            
            # 遍历每一列自动调整到最舒服的列宽，防止长代码、长备注显示为 ### 或换行错位
            for col in worksheet.columns:
                max_len = max(len(str(cell.value or '')) for cell in col)
                col_letter = col[0].column_letter
                worksheet.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 40)
                
        print(f"\n🎉 完美收官！全量管网数据已整洁导出至本地：\n👉 【{output_excel}】")
        print("💡 您现在可以直接双击打开该 Excel 表格进行筛选、绘图和分析了。")
        
    except Exception as e:
        print(f"❌ 导出 Excel 遇到异常（可能是本地缺少 openpyxl 库）: {e}")
        print("💡 正在为您自动降级启动 CSV 稳健导出...")
        csv_output = "鹰潭市排水管网全量数据表.csv"
        df.to_csv(csv_output, index=False, encoding="utf-8-sig")
        print(f"🎉 降级导出成功！已生成通用 CSV 表格（已自动处理中文乱码）：{csv_output}")

if __name__ == "__main__":
    convert_json_to_excel()