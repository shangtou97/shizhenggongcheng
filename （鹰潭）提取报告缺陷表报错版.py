import os
import zipfile
import io
from docx import Document
from openpyxl import Workbook

def repair_and_open_docx(file_path):
    """
    内存修复：移除导致 'NULL' 报错的关系索引文件
    """
    with open(file_path, 'rb') as f:
        zip_data = io.BytesIO(f.read())
    new_zip_data = io.BytesIO()
    with zipfile.ZipFile(zip_data, 'r') as zin:
        with zipfile.ZipFile(new_zip_data, 'w') as zout:
            for item in zin.infolist():
                # 剔除损坏的关系映射文件
                if item.filename == 'word/_rels/document.xml.rels':
                    continue
                zout.writestr(item, zin.read(item.filename))
    new_zip_data.seek(0)
    return Document(new_zip_data)

# ====== 配置区 ======
word_folder = r"E:\安徽项目\新建文件夹"
excel_output_folder = r"E:\安徽项目\新建文件夹"

# 定义必须完全符合的表头序列
target_headers = ["序号", "管段编号", "管径（mm）", "长度(m)", "缺陷名称", "等级", "位置（m）", "修复建议", "备注"]
#target_headers = ["序号", "管道编号", "管径（mm）", "流向", "材质", "管道长度(m)", "检测长度（m）", "修复指数RI", "养护指数MI"]
# ====================

os.makedirs(excel_output_folder, exist_ok=True)

for fname in os.listdir(word_folder):
    if not fname.lower().endswith(".docx") or fname.startswith("~$"):
        continue

    word_path = os.path.join(word_folder, fname)
    print(f"🔍 正在检索文件：{fname}")

    try:
        try:
            # 正常尝试打开
            doc = Document(word_path)
        except Exception as e:
            if "NULL" in str(e):
                print(f"  🛠  检测到损坏，已启用底层修复模式...")
                doc = repair_and_open_docx(word_path)
            else:
                raise e

        out_rows = []
        table_count = 0

        # 直接遍历文档中所有的 Table 对象
        for table in doc.tables:
            try:
                # 获取该表第一行的所有单元格文字，并去除空格和换行
                cells = table.rows[0].cells
                current_headers = [c.text.strip().replace('\n', '') for c in cells]
                
                # 检查当前表头是否包含所有目标列名 (考虑到可能有空单元格或轻微差异)
                # 使用 set 检查是为了防止因为列数不完全一致但包含关键信息时被漏掉
                is_match = all(h in current_headers for h in target_headers)

                if is_match:
                    table_count += 1
                    print(f"  ✨ 匹配到第 {table_count} 张目标表格，正在提取内容...")
                    for row in table.rows:
                        out_rows.append([cell.text.strip() for cell in row.cells])
                    out_rows.append([]) # 表格之间留一个空行
            except Exception:
                continue # 如果某张表由于损坏无法读取行，跳过该表继续下一张

        if not out_rows:
            print(f"  ⚠ 在该文件中未找到列名为 {target_headers} 的表格。")
            continue

        # 保存为 Excel
        wb = Workbook()
        ws = wb.active
        ws.title = "提取结果"
        for row in out_rows:
            ws.append(row)

        save_path = os.path.join(excel_output_folder, f"{os.path.splitext(fname)[0]}_精确提取.xlsx")
        wb.save(save_path)
        print(f"✅ 成功提取：{save_path}")

    except Exception as e:
        print(f"❌ 文件 {fname} 提取失败：{e}")

print("\n🏁 任务全部处理完毕！")