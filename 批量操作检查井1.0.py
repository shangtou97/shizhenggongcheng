import os
from collections import defaultdict
from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Side
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.utils import get_column_letter
from PIL import Image

# 配置路径
base_path = r"E:\检查井缺陷\鄱阳路（检查井）"
doc_folder = os.path.join(base_path, "文档")
img_folder = os.path.join(base_path, "图片")
result_folder = os.path.join(base_path, "提取结果")
os.makedirs(result_folder, exist_ok=True)

start_key = "检查井缺陷汇总一览表"
end_key = "管道缺陷汇总一览表"
image_size = (240 , 155)
column_width = 30
row_height = 119

# 用于收集缺图信息
missing_images_summary = defaultdict(list)

def iter_block_items(parent):
    for child in parent.element.body.iterchildren():
        if child.tag.endswith('}p'):
            yield Paragraph(child, parent)
        elif child.tag.endswith('}tbl'):
            yield Table(child, parent)

# Step 1: 提取 Word 表格
def extract_word_tables():
    if not os.path.exists(doc_folder):
        print(f"❌ 文档目录不存在：{doc_folder}")
        return

    for fname in os.listdir(doc_folder):
        if not fname.endswith(".docx") or fname.startswith("~$"):
            continue

        doc_path = os.path.join(doc_folder, fname)
        doc = Document(doc_path)
        blocks = list(iter_block_items(doc))

        start_idx = end_idx = None
        for i, block in enumerate(blocks):
            if isinstance(block, Paragraph):
                text = block.text.strip()
                style = block.style.name
                if start_key in text and ("标题" in style or "Heading" in style):
                    start_idx = i
                if start_idx is not None and end_key in text and ("标题" in style or "Heading" in style):
                    end_idx = i
                    break

        if start_idx is None or end_idx is None:
            print(f"⚠ 未找到关键段落，跳过：{fname}")
            continue

        out_rows = []
        for b in blocks[start_idx+1:end_idx]:
            if isinstance(b, Paragraph):
                txt = b.text.strip()
                if txt:
                    out_rows.append([txt])
            elif isinstance(b, Table):
                for row in b.rows:
                    out_rows.append([cell.text.strip() for cell in row.cells])
                out_rows.append([])

        wb = Workbook()
        ws = wb.active
        for row in out_rows:
            ws.append(row)

        save_path = os.path.join(result_folder, f"{os.path.splitext(fname)[0]}_提取.xlsx")
        wb.save(save_path)
        print(f"✅ 提取完成：{save_path}")

# Step 2: 设置 Excel 样式
def style_excel():
    thin = Side(border_style="thin", color="000000")
    border = Border(top=thin, left=thin, right=thin, bottom=thin)

    for file in os.listdir(result_folder):
        if not file.endswith(".xlsx") or file.startswith("~$") or "_标记完成" in file:
            continue

        path = os.path.join(result_folder, file)
        wb = load_workbook(path)
        for ws in wb.worksheets:
            max_row = ws.max_row
            for col in range(1, 12):
                col_letter = get_column_letter(col)
                for row in range(1, max_row + 1):
                    cell = ws[f"{col_letter}{row}"]
                    cell.alignment = Alignment(wrap_text=True, horizontal='center', vertical='center')
                    cell.border = border
            ws["H1"].value = "爬梯"
            ws["I1"].value = "防坠网"
            ws["J1"].value = "测量计"
            ws["K1"].value = "附图"
        wb.save(path)
        print(f"✅ 样式完成：{path}")

# Step 3: 标记状态列
def mark_status():
    for file in os.listdir(result_folder):
        if not file.endswith(".xlsx") or file.startswith("~$") or "_标记完成" in file:
            continue

        path = os.path.join(result_folder, file)
        wb = load_workbook(path)
        ws = wb.active
        for i in range(2, ws.max_row + 1):
            f_val = str(ws[f"F{i}"].value or "")
            g_val = str(ws[f"G{i}"].value or "")
            ws[f"J{i}"] = "有" if "跳动和声响" in f_val else "无"
            ws[f"I{i}"] = "有" if "井盖埋没" in f_val else "无"
            ws[f"H{i}"] = "有" if "链条或锁具" in g_val else "无"
        new_path = os.path.join(result_folder, f"{os.path.splitext(file)[0]}_标记完成.xlsx")
        wb.save(new_path)
        print(f"✅ 标记完成：{new_path}")

# Step 4: 插入图片
def insert_images():
    for file in os.listdir(result_folder):
        if not file.endswith("_标记完成.xlsx"):
            continue

        path = os.path.join(result_folder, file)
        wb = load_workbook(path)
        ws = wb.active

        base_name = file.split("_")[0]
        road_img_folder = os.path.join(img_folder, base_name)
        if not os.path.exists(road_img_folder):
            print(f"⚠ 路名图片文件夹不存在：{road_img_folder}")
            continue

        ws.column_dimensions["K"].width = column_width
        temp_imgs = []

        for row in range(2, ws.max_row + 1):
            well_id_cell = ws[f"B{row}"]
            well_id = str(well_id_cell.value).strip() if well_id_cell.value else ""
            if not well_id:
                continue

            img_path = os.path.join(road_img_folder, f"{well_id}.png")
            if not os.path.exists(img_path):
                print(f"⚠ 缺少图片：{img_path}")
                missing_images_summary[base_name].append(well_id)
                continue

            try:
                resized_path = os.path.join(road_img_folder, f"resized_{well_id}.png")
                with Image.open(img_path) as img:
                    img.resize(image_size).save(resized_path)
                img_for_excel = ExcelImage(resized_path)
                img_for_excel.anchor = f"K{row}"
                ws.add_image(img_for_excel)
                ws.row_dimensions[row].height = row_height
                temp_imgs.append(resized_path)
                print(f"🖼 插图：{base_name}\\{well_id}.png → K{row}")
            except Exception as e:
                print(f"⚠ 插图失败：{well_id}，错误：{e}")

        wb.save(path)
        print(f"📄 插图完成：{path}")

        for temp in temp_imgs:
            try:
                os.remove(temp)
            except:
                pass

# Step 5: 生成缺图汇总表
def save_missing_images_summary():
    if not missing_images_summary:
        print("✅ 所有图片均已匹配，无缺图。")
        return
    summary_path = os.path.join(result_folder, "缺图汇总.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.append(["路名", "缺图井号"])
    for road, wells in missing_images_summary.items():
        for well in wells:
            ws.append([road, well])
    wb.save(summary_path)
    print(f"📊 缺图汇总表已保存：{summary_path}")

# Step 6: 筛选关键词并重写内容
def final_filtering():
    keywords = ["暗井", "车压", "打不开", "立管", "打不开且图上为井",
                "打不开且图上不为井","找不到井","线井","泵站","隔油池",
                "住户院内无法进入","现场新做井开挖施工","废井","假井",
                "拖把池","区域正在施工无法拍摄","沉油池","压埋"]

    for file in os.listdir(result_folder):
        if not file.endswith("_标记完成.xlsx"):
            continue

        path = os.path.join(result_folder, file)
        wb = load_workbook(path)
        ws = wb.active

        for row in range(2, ws.max_row + 1):
            d_val = str(ws[f"D{row}"].value or "")
            if any(key in d_val for key in keywords):
                ws[f"C{row}"] = d_val  # 写入 C 列
                for col in range(4, 11):  # D~J 列编号 4~10
                    col_letter = get_column_letter(col)
                    ws[f"{col_letter}{row}"] = "/"

        wb.save(path)
        print(f"✏️ 过滤完成：{path}")

# 主流程
extract_word_tables()
style_excel()
mark_status()
insert_images()
save_missing_images_summary()
final_filtering()

print("\n🏁 所有流程已完成。")
