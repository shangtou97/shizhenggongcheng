import ezdxf
import os
import glob
from ezdxf.addons import Importer

def merge_layers_into_single_drawing(source_files, output_path, target_layers):
    """
    将多个源CAD文件中的指定图层合并到一个新的CAD文件中。

    :param source_files: 源文件路径的列表
    :param output_path: 最终合并后的输出文件路径 (dxf)
    :param target_layers: 一个包含目标图层名称的集合(set)
    """
    # 1. 在所有循环开始前，创建一个新的、总的DXF文档
    print("正在创建一个新的空白总图纸...")
    output_doc = ezdxf.new()
    output_msp = output_doc.modelspace()
    
    total_entities_imported = 0

    # 2. 遍历所有源文件
    for source_path in source_files:
        try:
            print(f"\n正在处理文件: {source_path}")
            source_doc = ezdxf.readfile(source_path)
            source_msp = source_doc.modelspace()
        except IOError:
            print(f"  > 错误: 无法读取文件 {source_path}。跳过此文件。")
            continue
        except ezdxf.DXFStructureError:
            print(f"  > 错误: 文件 {source_path} 不是有效的DXF或结构错误。跳过此文件。")
            continue

        # 3. 为当前源文件和总图纸创建一个Importer实例
        #    Importer会将实体从 source_doc 复制到 output_doc
        importer = Importer(source_doc, output_doc)
        
        print(f"  > 正在查找图层: {', '.join(target_layers)}")
        
        found_entities_in_file = 0
        # 遍历当前源文件模型空间中的所有实体
        for entity in source_msp:
            if entity.dxf.layer in target_layers:
                try:
                    # 将实体导入到总图纸中
                    importer.import_entity(entity)
                    found_entities_in_file += 1
                except Exception as e:
                    print(f"  > 警告: 导入实体时发生错误: {e} (实体类型: {entity.dxftype()})")

        # 提交当前文件的导入操作
        # finalize() 会处理图层、线型等资源的创建和关联
        importer.finalize()
        
        if found_entities_in_file > 0:
            print(f"  > 从此文件成功导入 {found_entities_in_file} 个实体。")
            total_entities_imported += found_entities_in_file
        else:
            print(f"  > 注意: 在此文件中未找到指定图层上的任何实体。")

    # 4. 所有文件处理完毕后，保存总图纸
    if total_entities_imported > 0:
        try:
            print(f"\n所有文件处理完毕。总共导入 {total_entities_imported} 个实体。")
            output_doc.saveas(output_path)
            print(f"成功! 所有图层已合并并保存到: {output_path}")
        except IOError:
            print(f"错误: 无法写入最终的合并文件 {output_path}。")
    else:
        print("\n处理完成，但未从任何文件中找到并导入任何实体。")


if __name__ == "__main__":
    # --- 配置区 ---
    # 1. 输入文件夹：包含所有源CAD文件的文件夹
    SOURCE_FOLDER = r"E:\CAD数据\完整的检查井CAD图"  # 使用 r"..." 原始字符串
    
    # 2. 输出文件路径：最终合并后的那一个文件的完整路径
    OUTPUT_FILE = r"E:\CAD数据\完整的检查井CAD图\1211.dxf"

    # 3. 目标图层：你想要提取的图层名称列表
    TARGET_LAYERS = {
        "井体材质引线",
        "井体材质",
        "缺陷引线",
        "缺陷描述"
    }
    # ----------------

    # 确保输出文件所在的文件夹存在
    output_dir = os.path.dirname(OUTPUT_FILE)
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
        print(f"已创建输出文件夹: {output_dir}")

    # 查找所有支持的CAD文件
    supported_extensions = ["*.dxf", "*.dwg"]
    source_files_list = []
    for ext in supported_extensions:
        source_files_list.extend(glob.glob(os.path.join(SOURCE_FOLDER, ext)))

    if not source_files_list:
        print(f"错误: 在文件夹 '{SOURCE_FOLDER}' 中未找到任何 .dxf 或 .dwg 文件。")
    else:
        print(f"找到 {len(source_files_list)} 个CAD文件，准备开始合并...")
        
        # 调用主函数执行合并操作
        merge_layers_into_single_drawing(source_files_list, OUTPUT_FILE, TARGET_LAYERS)
        
        print("\n任务完成！")