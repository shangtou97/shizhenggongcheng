from pyautocad import Autocad, APoint

acad = Autocad(create_if_not_exists=True)
print("✅ Connected to AutoCAD:", acad.doc.Name)

dx, dy = 0.0907, -0.1269
offset = APoint(dx, dy)

KEYWORDS = ["WS", "W"]

def is_well_number(text_str):
    # 转大写方便判断
    s = text_str.upper().strip()
    # 包含任一关键词
    if not any(k in s for k in KEYWORDS):
        return False
    # 如果带空格且长度超过10，就认为是描述，排除
    if " " in s and len(s) > 10:
        return False
    # 其余情况均认为是井号
    return True

moved_count = 0

for text_obj in acad.iter_objects("Text"):
    content = text_obj.TextString.strip()
    if is_well_number(content):
        text_obj.Move(APoint(0, 0), offset)
        print(f"✔️ Text '{content}' 已偏移 ({dx}, {dy})")
        moved_count += 1

for mtext_obj in acad.iter_objects("MText"):
    # MText没有统一属性，尝试取不同属性
    content = ""
    for attr in ['Contents', 'TextString', 'Text']:
        try:
            val = getattr(mtext_obj, attr)
            if val:
                content = val.strip()
                break
        except AttributeError:
            continue
    if is_well_number(content):
        mtext_obj.Move(APoint(0, 0), offset)
        print(f"✔️ MText '{content}' 已偏移 ({dx}, {dy})")

print("打印完成")
