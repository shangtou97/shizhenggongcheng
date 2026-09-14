# -*- coding: utf-8 -*-
from datetime import datetime, timedelta
import os
import random
import openpyxl
from docx import Document
import re

# ==== 路径配置 ====
excel_path = r"E:\改劳务合同\2026年6月员工信息登记表(2).xlsx"  # 请将此处修改为您的唯一 Excel 文件路径
template_path = r"E:\改劳务合同\模板文件.docx"  # Word 模板路径
output_folder = r"E:\改劳务合同\2026年6月份"  # 输出文件夹路径

# ==== 自定义签订日期范围 ====
# 请在此处修改您需要的日期范围（格式为 "YYYY年MM月DD日"）
start_date_str = "2026年05月26日"
end_date_str = "2026年05月30日"

# 创建输出目录
os.makedirs(output_folder, exist_ok=True)


# ==== 辅助函数：生成范围内的随机日期 ====
def get_random_date(start_str, end_str):
  # 将中文字符串转换为日期对象
  start_dt = datetime.strptime(
      start_str.replace("年", "-").replace("月", "-").replace("日", ""),
      "%Y-%m-%d",
  )
  end_dt = datetime.strptime(
      end_str.replace("年", "-").replace("月", "-").replace("日", ""), "%Y-%m-%d"
  )

  # 计算两个日期之间的天数差
  delta = end_dt - start_dt
  if delta.days < 0:
    return start_str  # 如果开始日期大于结束日期，默认返回开始日期

  # 随机增加 0 到 delta.days 之间的天数
  random_days = random.randint(0, delta.days)
  random_dt = start_dt + timedelta(days=random_days)

  # 转换回原格式
  return random_dt.strftime("%Y年%m月%d日")


# ==== 读取 Excel 表 ====
wb = openpyxl.load_workbook(excel_path)
ws = wb.active
info_data = {}

# 假设您的 Excel 表头从第1行开始，数据从第2行开始：
for row in ws.iter_rows(min_row=2, values_only=True):
  if not row[0]:  # 如果姓名行为空则跳过
    continue

  name = str(row[0]).strip()
  gender = str(row[1]).strip() if row[1] is not None else ""
  job = str(row[2]).strip() if row[2] is not None else ""
  phone = str(row[3]).strip() if row[3] is not None else ""
  address = str(row[4]).strip() if row[4] is not None else ""
  idcard = str(row[5]).strip() if row[5] is not None else ""
  wage = row[8] if len(row) > 8 and row[8] is not None else ""  # 第9列为日工资

  # 为每个人员在设定的范围内随机生成一个签订日期
  assigned_sign_date = get_random_date(start_date_str, end_date_str)

  info_data[name] = {
      "姓名": name,
      "性别": gender,
      "职务": job,
      "联系方式": phone,
      "住址": address,
      "身份证号码": idcard,
      "日工资": wage,
      "签订日期": assigned_sign_date,
  }

# ==== 缺失数据检测 ====
missing_data_people = []


# ==== 替换函数（段落/单元格，兼容模板中的空格并保留样式）====
def replace_in_paragraph(para, data):
  # 合并当前段落的所有 run 文本，用于统一正则匹配
  full_text = "".join(run.text for run in para.runs)

  # 定义针对模板中具体结构的正则替换规则（兼容花括号内带空格或文字的情况）
  patterns = [
      (r"姓名\s*[:：]\s*\{[^}]*\}", f"姓名：{data['姓名']}"),
      (r"性别\s*[:：]\s*\{[^}]*\}", f"性别：{data['性别']}"),
      (r"身份证号码\s*[:：]\s*\{[^}]*\}", f"身份证号码：{data['身份证号码']}"),
      (r"住址\s*[:：]\s*\{[^}]*\}", f"住址：{data['住址']}"),
      (r"联系方式\s*[:：]\s*\{[^}]*\}", f"联系方式：{data['联系方式']}"),
      (
          r"完成用工单位规定\s*\{[^}]*\}\s*劳务",
          f"完成用工单位规定 {data['职务']} 劳务",
      ),
      (
          r"乙方的劳务报酬按\s*\{[^}]*\}\s*元/日",
          f"乙方的劳务报酬按 {data['日工资']} 元/日",
      ),
      (r"签订日期\s*[:：]\s*\{[^}]*\}", f"签订日期：{data['签订日期']}"),
  ]

  # 依次执行替换
  for pattern, replacement in patterns:
    full_text = re.sub(pattern, replacement, full_text)

  # 重新写回 runs（将替换后的文本赋给第一个 run，其余设为空，防止格式崩塌）
  if para.runs:
    para.runs[0].text = full_text
    for run in para.runs[1:]:
      run.text = ""


# ==== 批量生成文档 ====
for name, data in info_data.items():
  # 检查缺失字段（排除签订日期）
  missing_fields = [
      k for k, v in data.items() if not str(v).strip() and k != "签订日期"
  ]
  if missing_fields:
    missing_data_people.append((name, missing_fields))
    continue

  doc = Document(template_path)

  # 替换正文段落
  for para in doc.paragraphs:
    replace_in_paragraph(para, data)

  # 替换表格中的单元格段落
  for table in doc.tables:
    for row in table.rows:
      for cell in row.cells:
        for para in cell.paragraphs:
          replace_in_paragraph(para, data)

  # 保存文件
  output_path = os.path.join(output_folder, f"{name}.docx")
  doc.save(output_path)

# ==== 打印缺失数据报告 ====
if missing_data_people:
  print("⚠ 以下人员数据缺失，未生成文档：")
  # 【已修正】此处将变量统一改为了正确的 person 和 fields
  for person, fields in missing_data_people:
    print(f" - {person} 缺失字段: {', '.join(fields)}")
else:
  print(
      "✅ 所有人数据完整，已在指定范围内随机生成签订日期，合同文档已全部成功生成！"
  )