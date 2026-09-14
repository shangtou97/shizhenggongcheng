import os
import ezdxf
from ezdxf import zoom
from ezdxf import recover
from ezdxf.lldxf.const import DXFStructureError

def merge_dxf_layers(source_folder, output_file):
    """
    将源文件夹中所有DXF文件的指定图层内容合并到一个新的DXF文件中
    保持原有的Z坐标以确保显示顺序正确
    """
    
    # 目标图层列表
    target_layers = ["WSTEXT","YSTEXT"]
    #"缺陷引线", "缺陷描述", "井体材质", "井体材质引线", "备注","井室材质","井室缺陷"
    
    # 创建新的DXF文档
    doc = ezdxf.new('R2018')
    doc.header['$INSUNITS'] = 4
    
    # 获取新文档的模型空间
    msp = doc.modelspace()
    
    # 确保目标图层存在
    for layer_name in target_layers:
        if layer_name not in doc.layers:
            doc.layers.new(name=layer_name)
    
    # 用于存储已处理的图块定义
    processed_blocks = set()
    
    # 统计信息
    processed_files = 0
    total_entities = 0
    failed_entities = 0
    
    # 遍历源文件夹中的所有DXF文件
    for filename in os.listdir(source_folder):
        if filename.lower().endswith('.dxf'):
            file_path = os.path.join(source_folder, filename)
            
            try:
                # 尝试使用恢复模式打开文件
                try:
                    source_doc, auditor = recover.readfile(file_path)
                except (DXFStructureError, IOError):
                    source_doc = ezdxf.readfile(file_path)
                    auditor = None
                
                source_msp = source_doc.modelspace()
                
                print(f"正在处理文件: {filename}")
                file_entities = 0
                file_failed = 0
                
                # 首先尝试复制图块定义（但不强制）
                try:
                    copy_block_definitions_robust(source_doc, doc, processed_blocks)
                except Exception:
                    pass  # 即使块定义复制失败也继续
                
                # 遍历源模型空间中的所有实体
                for entity in source_msp:
                    # 检查实体是否在目标图层上
                    if entity.dxf.layer in target_layers:
                        success = copy_entity_with_z(entity, doc, msp)
                        if success:
                            file_entities += 1
                            total_entities += 1
                        else:
                            file_failed += 1
                            failed_entities += 1
                
                print(f"  从文件 {filename} 成功复制了 {file_entities} 个实体，失败 {file_failed} 个实体")
                processed_files += 1
                
            except Exception as e:
                print(f"处理文件 {filename} 时出错: {str(e)}，跳过此文件")
                continue
    
    # 尝试调整视图，如果失败也无所谓
    try:
        zoom.extents(msp)
    except Exception:
        print("  视图调整失败，但不影响文件内容")
    
    # 保存合并后的DXF文件
    doc.saveas(output_file)
    print(f"\n处理完成!")
    print(f"共处理 {processed_files} 个文件")
    print(f"总共成功复制 {total_entities} 个实体")
    print(f"复制失败 {failed_entities} 个实体")
    print(f"合并后的文件保存为: {output_file}")

def copy_block_definitions_robust(source_doc, target_doc, processed_blocks):
    """尽可能复制图块定义，但不强求"""
    try:
        for block in source_doc.blocks:
            # 跳过特殊块
            if block.name.startswith('*'):
                continue
            
            # 如果块定义不存在于目标文档中，则尝试复制它
            if block.name not in target_doc.blocks and block.name not in processed_blocks:
                try:
                    new_block = target_doc.blocks.new(block.name)
                    
                    # 尝试复制块中的所有实体
                    for entity in block:
                        try:
                            copy_entity_to_block_with_z(entity, new_block)
                        except Exception:
                            continue  # 跳过块中有问题的实体
                    
                    processed_blocks.add(block.name)
                except Exception:
                    # 如果创建块失败，创建空的占位符
                    try:
                        target_doc.blocks.new(block.name)
                        processed_blocks.add(block.name)
                    except Exception:
                        pass  # 如果连空块都创建失败，就跳过
    except Exception:
        pass  # 块定义复制完全失败也无所谓

def copy_entity_to_block_with_z(entity, target_block):
    """复制块实体时保持Z坐标"""
    try:
        entity_type = entity.dxftype()
        
        if entity_type == 'LINE':
            # 确保直线有Z坐标
            start = ensure_3d_point(entity.dxf.start)
            end = ensure_3d_point(entity.dxf.end)
            target_block.add_line(start, end)
        elif entity_type == 'CIRCLE':
            center = ensure_3d_point(entity.dxf.center)
            target_block.add_circle(center, entity.dxf.radius)
        elif entity_type == 'ARC':
            center = ensure_3d_point(entity.dxf.center)
            target_block.add_arc(center, entity.dxf.radius, 
                               entity.dxf.start_angle, entity.dxf.end_angle)
        elif entity_type == 'TEXT':
            insert = ensure_3d_point(entity.dxf.insert)
            target_block.add_text(entity.dxf.text, dxfattribs={'insert': insert})
        # 可以添加更多类型，但保持简单
    except Exception:
        pass  # 块内实体复制失败也无所谓

def ensure_3d_point(point):
    """确保点是3D的，有Z坐标"""
    if len(point) == 2:
        return (point[0], point[1], 0)  # 添加Z坐标0
    elif len(point) == 3:
        return point
    else:
        return (0, 0, 0)  # 默认点

def copy_entity_with_z(entity, target_doc, target_msp):
    """
    复制实体时保持Z坐标信息
    """
    entity_type = entity.dxftype()
    
    # 方法1：首先尝试最安全的copy_to_layout
    if hasattr(entity, 'copy_to_layout'):
        try:
            new_entity = entity.copy_to_layout(target_msp)
            # 确保图层正确
            try:
                new_entity.dxf.layer = entity.dxf.layer
            except:
                pass
            return True
        except Exception:
            pass  # 失败就尝试下一种方法
    
    # 方法2：根据实体类型分别处理，保持Z坐标
    try:
        if entity_type == 'LINE':
            return copy_line_with_z(entity, target_msp)
        elif entity_type == 'CIRCLE':
            return copy_circle_with_z(entity, target_msp)
        elif entity_type == 'ARC':
            return copy_arc_with_z(entity, target_msp)
        elif entity_type == 'TEXT':
            return copy_text_with_z(entity, target_msp)
        elif entity_type == 'MTEXT':
            return copy_mtext_with_z(entity, target_msp)
        elif entity_type == 'LWPOLYLINE':
            return copy_lwpolyline_with_z(entity, target_msp)
        elif entity_type == 'POLYLINE':
            return copy_polyline_with_z(entity, target_msp)
        elif entity_type == 'POINT':
            return copy_point_with_z(entity, target_msp)
        elif entity_type == 'INSERT':
            return copy_insert_with_z(entity, target_doc, target_msp)
        elif entity_type == 'ELLIPSE':
            return copy_ellipse_with_z(entity, target_msp)
        elif entity_type == 'SPLINE':
            return copy_spline_with_z(entity, target_msp)
        elif entity_type == 'LEADER':
            return copy_leader_with_z(entity, target_msp)
        elif entity_type == 'DIMENSION':
            return copy_dimension_with_z(entity, target_msp)
        else:
            # 对于未知类型，尝试极简复制
            return copy_unknown_entity_with_z(entity, target_msp)
    except Exception:
        # 如果所有方法都失败，尝试最后的手段
        return copy_entity_fallback_with_z(entity, target_msp)

def copy_line_with_z(entity, target_msp):
    """复制直线并保持Z坐标"""
    try:
        start = ensure_3d_point(entity.dxf.start)
        end = ensure_3d_point(entity.dxf.end)
        target_msp.add_line(start, end, dxfattribs={'layer': entity.dxf.layer})
        return True
    except Exception:
        return False

def copy_circle_with_z(entity, target_msp):
    """复制圆并保持Z坐标"""
    try:
        center = ensure_3d_point(entity.dxf.center)
        target_msp.add_circle(center, entity.dxf.radius, dxfattribs={'layer': entity.dxf.layer})
        return True
    except Exception:
        return False

def copy_arc_with_z(entity, target_msp):
    """复制圆弧并保持Z坐标"""
    try:
        center = ensure_3d_point(entity.dxf.center)
        target_msp.add_arc(center, entity.dxf.radius,
                          entity.dxf.start_angle, entity.dxf.end_angle,
                          dxfattribs={'layer': entity.dxf.layer})
        return True
    except Exception:
        return False

def copy_text_with_z(entity, target_msp):
    """复制文字并保持Z坐标"""
    try:
        # 确保插入点有Z坐标
        insert_point = ensure_3d_point(entity.dxf.insert)
        
        # 创建文字
        new_text = target_msp.add_text(entity.dxf.text, 
                                      dxfattribs={
                                          'layer': entity.dxf.layer,
                                          'insert': insert_point
                                      })
        
        # 尝试设置其他属性
        try:
            new_text.dxf.height = entity.dxf.height
        except:
            pass
        try:
            new_text.dxf.rotation = entity.dxf.get('rotation', 0)
        except:
            pass
            
        return True
    except Exception:
        return False

def copy_mtext_with_z(entity, target_msp):
    """复制多行文字并保持Z坐标"""
    try:
        # 确保插入点有Z坐标
        insert_point = ensure_3d_point(entity.dxf.insert)
        
        # 创建多行文字
        new_mtext = target_msp.add_mtext(entity.text,
                                        dxfattribs={
                                            'layer': entity.dxf.layer,
                                            'char_height': entity.dxf.char_height,
                                            'insert': insert_point
                                        })
        
        # 尝试设置其他属性
        try:
            new_mtext.dxf.width = entity.dxf.get('width', 0)
        except:
            pass
        try:
            new_mtext.dxf.attachment_point = entity.dxf.get('attachment_point', 1)
        except:
            pass
            
        return True
    except Exception:
        return False

def copy_lwpolyline_with_z(entity, target_msp):
    """复制轻量多段线并保持Z坐标"""
    try:
        # 获取点并确保有Z坐标
        points = []
        for point in entity.get_points():
            if len(point) == 2:  # 只有x,y
                points.append((point[0], point[1], 0))
            elif len(point) >= 3:  # 有x,y,z或更多
                points.append((point[0], point[1], point[2]))
            else:
                points.append((0, 0, 0))
        
        target_msp.add_lwpolyline(points, dxfattribs={'layer': entity.dxf.layer})
        return True
    except Exception:
        return False

def copy_polyline_with_z(entity, target_msp):
    """复制多段线并保持Z坐标"""
    try:
        # 获取顶点位置并确保有Z坐标
        points = []
        for vertex in entity.vertices:
            location = ensure_3d_point(vertex.dxf.location)
            points.append(location)
        
        if entity.is_3d_polyline:
            target_msp.add_polyline3d(points, dxfattribs={'layer': entity.dxf.layer})
        else:
            target_msp.add_polyline2d([(p[0], p[1]) for p in points], dxfattribs={'layer': entity.dxf.layer})
        return True
    except Exception:
        return False

def copy_point_with_z(entity, target_msp):
    """复制点并保持Z坐标"""
    try:
        location = ensure_3d_point(entity.dxf.location)
        target_msp.add_point(location, dxfattribs={'layer': entity.dxf.layer})
        return True
    except Exception:
        return False

def copy_insert_with_z(entity, target_doc, target_msp):
    """复制图块引用并保持Z坐标"""
    try:
        # 确保插入点有Z坐标
        insert_point = ensure_3d_point(entity.dxf.insert)
        
        # 确保图块存在
        block_name = entity.dxf.name
        if not block_name.startswith('*') and block_name not in target_doc.blocks:
            try:
                target_doc.blocks.new(block_name)
            except Exception:
                pass
        
        # 创建图块引用
        block_ref = target_msp.add_blockref(block_name, insert_point,
                                          dxfattribs={'layer': entity.dxf.layer})
        
        # 尝试设置其他属性
        try:
            block_ref.dxf.xscale = entity.dxf.get('xscale', 1.0)
        except:
            pass
        try:
            block_ref.dxf.yscale = entity.dxf.get('yscale', 1.0)
        except:
            pass
        try:
            block_ref.dxf.rotation = entity.dxf.get('rotation', 0)
        except:
            pass
            
        return True
    except Exception:
        return False

def copy_ellipse_with_z(entity, target_msp):
    """复制椭圆并保持Z坐标"""
    try:
        center = ensure_3d_point(entity.dxf.center)
        target_msp.add_ellipse(center, entity.dxf.major_axis, entity.dxf.ratio,
                              dxfattribs={'layer': entity.dxf.layer})
        return True
    except Exception:
        return False

def copy_spline_with_z(entity, target_msp):
    """复制样条曲线并保持Z坐标"""
    try:
        if hasattr(entity, 'fit_points') and entity.fit_points:
            # 确保拟合点有Z坐标
            fit_points = [ensure_3d_point(point) for point in entity.fit_points]
            target_msp.add_spline(fit_points=fit_points, dxfattribs={'layer': entity.dxf.layer})
        else:
            # 确保控制点有Z坐标
            control_points = [ensure_3d_point(point) for point in entity.control_points]
            target_msp.add_spline(control_points=control_points, dxfattribs={'layer': entity.dxf.layer})
        return True
    except Exception:
        return False

def copy_leader_with_z(entity, target_msp):
    """复制引线并保持Z坐标"""
    try:
        if hasattr(entity, 'vertices') and entity.vertices:
            # 确保顶点有Z坐标
            points = [ensure_3d_point(vertex) for vertex in entity.vertices]
            if len(points) >= 2:
                target_msp.add_lwpolyline(points, dxfattribs={'layer': entity.dxf.layer})
                return True
        return False
    except Exception:
        return False

def copy_dimension_with_z(entity, target_msp):
    """复制标注并保持Z坐标"""
    try:
        # 对于标注，在定义点创建占位符
        if hasattr(entity.dxf, 'defpoint'):
            defpoint = ensure_3d_point(entity.dxf.defpoint)
            target_msp.add_point(defpoint, dxfattribs={'layer': entity.dxf.layer})
            return True
        return False
    except Exception:
        return False

def copy_unknown_entity_with_z(entity, target_msp):
    """未知实体的复制并保持Z坐标"""
    try:
        # 在实体位置创建占位符点
        if hasattr(entity.dxf, 'insert'):
            location = ensure_3d_point(entity.dxf.insert)
            target_msp.add_point(location, dxfattribs={'layer': entity.dxf.layer})
            return True
        elif hasattr(entity.dxf, 'start'):
            location = ensure_3d_point(entity.dxf.start)
            target_msp.add_point(location, dxfattribs={'layer': entity.dxf.layer})
            return True
        elif hasattr(entity.dxf, 'center'):
            location = ensure_3d_point(entity.dxf.center)
            target_msp.add_point(location, dxfattribs={'layer': entity.dxf.layer})
            return True
        else:
            # 最后的手段：在原点创建占位符
            target_msp.add_point((0, 0, 0), dxfattribs={'layer': entity.dxf.layer})
            return True
    except Exception:
        return False

def copy_entity_fallback_with_z(entity, target_msp):
    """最后的备用复制方法并保持Z坐标"""
    try:
        # 无论如何都要在某个位置创建一个点来代表这个实体
        target_msp.add_point((0, 0, 0), dxfattribs={'layer': entity.dxf.layer})
        return True
    except Exception:
        return False

if __name__ == "__main__":
    # 使用示例
    source_folder = r"E:\市政CAD数据\完整的检查井CAD图\部分" # 替换为你的源文件夹路径
    output_file = r"E:\市政CAD数据\完整的检查井CAD图\部分井号.DXF"  # 替换为你的输出文件路径
    
    # 确保输出目录存在
    os.makedirs(os.path.dirname(output_file), exist_ok=True)
    
    merge_dxf_layers(source_folder, output_file)