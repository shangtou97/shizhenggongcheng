# -*- coding: utf-8 -*-
import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext

from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table
from openpyxl import Workbook


def iter_block_items(parent):
    for child in parent.element.body.iterchildren():
        if child.tag.endswith('}p'):
            yield Paragraph(child, parent)
        elif child.tag.endswith('}tbl'):
            yield Table(child, parent)


def extract_word_to_excel(word_folder, excel_output_folder, log_func):
    start_key = "管道缺陷汇总一览表"
    end_key = "管道缺陷数量统计表"

    os.makedirs(excel_output_folder, exist_ok=True)
    skipped = []

    for fname in os.listdir(word_folder):
        if not fname.lower().endswith(".docx") or fname.startswith("~$"):
            continue

        log_func(f"🔍 正在处理：{fname}")
        try:
            doc = Document(os.path.join(word_folder, fname))
            blocks = list(iter_block_items(doc))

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
                log_func("⚠ 未找到标题区间，跳过")
                skipped.append(fname)
                continue

            wb = Workbook()
            ws = wb.active
            ws.title = "提取内容"

            for block in blocks[start_idx + 1:end_idx]:
                if isinstance(block, Paragraph):
                    if block.text.strip():
                        ws.append([block.text.strip()])
                elif isinstance(block, Table):
                    for row in block.rows:
                        ws.append([cell.text.strip() for cell in row.cells])
                    ws.append([])

            save_path = os.path.join(
                excel_output_folder,
                f"{os.path.splitext(fname)[0]}_提取.xlsx"
            )
            wb.save(save_path)
            log_func(f"✅ 已保存：{save_path}")

        except Exception as e:
            log_func(f"❌ 出错：{e}")
            skipped.append(fname)

    if skipped:
        log_func("\n⚠ 未成功处理的文件：")
        for f in skipped:
            log_func(" - " + f)

    log_func("\n🎉 全部处理完成")
    messagebox.showinfo("完成", "处理完成！")


# ================= GUI =================

def choose_word_folder():
    path = filedialog.askdirectory()
    if path:
        word_var.set(path)


def choose_output_folder():
    path = filedialog.askdirectory()
    if path:
        out_var.set(path)


def log(msg):
    log_box.insert(tk.END, msg + "\n")
    log_box.see(tk.END)


def start_process():
    word_folder = word_var.get()
    out_folder = out_var.get()

    if not os.path.isdir(word_folder):
        messagebox.showerror("错误", "请选择正确的 Word 文件夹")
        return
    if not os.path.isdir(out_folder):
        messagebox.showerror("错误", "请选择正确的输出文件夹")
        return

    log_box.delete(1.0, tk.END)
    log("🚀 开始处理...\n")

    threading.Thread(
        target=extract_word_to_excel,
        args=(word_folder, out_folder, log),
        daemon=True
    ).start()


root = tk.Tk()
root.title("管道报告缺陷表批量提取工具")
root.geometry("750x500")

word_var = tk.StringVar()
out_var = tk.StringVar()

frame = tk.Frame(root)
frame.pack(padx=10, pady=10, fill=tk.X)

tk.Label(frame, text="Word 文件夹：").grid(row=0, column=0, sticky="w")
tk.Entry(frame, textvariable=word_var, width=70).grid(row=0, column=1)
tk.Button(frame, text="选择...", command=choose_word_folder).grid(row=0, column=2, padx=5)

tk.Label(frame, text="Excel 输出文件夹：").grid(row=1, column=0, sticky="w")
tk.Entry(frame, textvariable=out_var, width=70).grid(row=1, column=1)
tk.Button(frame, text="选择...", command=choose_output_folder).grid(row=1, column=2, padx=5)

tk.Button(
    root,
    text="开始提取",
    height=2,
    width=20,
    bg="#4CAF50",
    fg="white",
    command=start_process
).pack(pady=10)

log_box = scrolledtext.ScrolledText(root, height=15)
log_box.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

root.mainloop()
