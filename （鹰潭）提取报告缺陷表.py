import os
from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table
from openpyxl import Workbook

def iter_block_items(parent):
    """
    Yield each paragraph or table child of *parent*, in document order.
    """
    for child in parent.element.body.iterchildren():
        if child.tag.endswith('}p'):
            yield Paragraph(child, parent)
        elif child.tag.endswith('}tbl'):
            yield Table(child, parent)

# ====== 配置区，请修改为你自己的路径 ======
# 存放所有待处理 Word 文档的文件夹
word_folder = r"E:\安徽项目\新建文件夹"
# 批量提取后 Excel 文件输出到此文件夹
excel_output_folder = r"E:\安徽项目\新建文件夹"
# ===========================================

# 确保输出文件夹存在
os.makedirs(excel_output_folder, exist_ok=True)

# 要匹配的开始与结束标题
#start_key = "管道缺陷统计表"
#end_key   = "管道缺陷汇总表"
start_key = "管道缺陷统计表"
end_key   = "管道缺陷汇总表"

# 用来记录未处理文件
skipped_files = []

for fname in os.listdir(word_folder):
    if not fname.lower().endswith(".docx") or fname.startswith("~$"):
        continue

    word_path = os.path.join(word_folder, fname)
    print(f"🔍 处理文件：{fname}")

    try:
        doc = Document(word_path)
        blocks = list(iter_block_items(doc))

        # 找到“标题”样式中的开始/结束索引
        start_idx = end_idx = None
        for i, block in enumerate(blocks):
            if isinstance(block, Paragraph):
                txt = block.text.strip()
                style = block.style.name
                if start_key in txt and ("标题" in style or "Heading" in style):
                    start_idx = i
                if start_idx is not None and end_key in txt and ("标题" in style or "Heading" in style):
                    end_idx = i
                    break

        if start_idx is None or end_idx is None:
            print(f"⚠ 未在样式为“标题”的段落中找到 `{start_key}` 或 `{end_key}`，跳过此文件。")
            skipped_files.append(fname)
            continue

        # 提取 start_idx 到 end_idx 之间的内容
        out_rows = []
        for block in blocks[start_idx+1:end_idx]:
            if isinstance(block, Paragraph):
                text = block.text.strip()
                if text:
                    out_rows.append([text])
            elif isinstance(block, Table):
                for row in block.rows:
                    out_rows.append([cell.text.strip() for cell in row.cells])
                out_rows.append([])  # 表格后空一行

        # 写入 Excel
        wb = Workbook()
        ws = wb.active
        ws.title = "提取内容"
        for row in out_rows:
            ws.append(row)

        # 保存 Excel
        base_name = os.path.splitext(fname)[0]
        save_path = os.path.join(excel_output_folder, f"{base_name}_提取.xlsx")
        wb.save(save_path)
        print(f"✅ 已保存：{save_path}")

    except Exception as e:
        print(f"❌ 处理文件 {fname} 出错：{e}")
        skipped_files.append(fname)

print("🏁 批量提取完成！")

if skipped_files:
    print("\n⚠ 以下文件未处理成功：")
    for f in skipped_files:
        print(f"  - {f}")
else:
    print("\n🎉 所有文件均已成功处理！")
