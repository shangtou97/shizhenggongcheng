# pip install docx2python
from docx2python import docx2python

try:
    # 这个库不依赖 python-docx 的解析逻辑
    doc_data = docx2python(r"E:\孝感报告\市政道路\（仁恒）汉丹路检测报告.docx")
    
    # 打印前300个字看看
    print("读取成功！内容预览：")
    print(doc_data.text[:300]) 
except Exception as e:
    print(f"甚至 docx2python 也无法读取: {e}")