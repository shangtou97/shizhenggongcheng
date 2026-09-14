from pyautocad import Autocad, APoint

acad = Autocad(create_if_not_exists=True)
print("✅ Connected to AutoCAD:", acad.doc.Name)

dx, dy = 7.8247, -0.7713
offset = APoint(dx, dy)

def get_active_layers():
    """获取当前所有打开的图层名称"""
    active_layers = []
    for layer in acad.doc.Layers:
        if layer.LayerOn and not layer.Freeze:
            active_layers.append(layer.Name)
    return active_layers

def move_objects_in_active_layers():
    """移动当前打开图层中的所有对象"""
    moved_count = 0
    active_layers = get_active_layers()
    
    print(f"📋 当前打开的图层: {active_layers}")
    
    if not active_layers:
        print("❌ 没有找到打开的图层")
        return
    
    # 处理所有类型的对象
    object_types = [
        "Text", "MText", "Line", "Circle", "Arc", "Polyline", 
        "BlockReference", "Hatch", "Dimension", "Ray", "XLine"
    ]
    
    for obj_type in object_types:
        for obj in acad.iter_objects(obj_type):
            try:
                # 检查对象所在图层是否打开
                if hasattr(obj, 'Layer') and obj.Layer in active_layers:
                    obj.Move(APoint(0, 0), offset)
                    moved_count += 1
                    
                    # 显示对象信息
                    obj_info = f"{obj_type} on layer '{obj.Layer}'"
                    if hasattr(obj, 'TextString'):
                        obj_info += f" - '{obj.TextString.strip()}'"
                    elif hasattr(obj, 'Contents'):
                        obj_info += f" - '{obj.Contents.strip()}'"
                    
                    print(f"✔️ 移动对象: {obj_info}")
                    
            except Exception as e:
                print(f"❌ 移动对象时出错: {e}")
                continue
    
    print(f"\n🎯 移动完成! 总共移动了 {moved_count} 个对象")

# 执行移动操作
move_objects_in_active_layers()
print("程序执行完毕")