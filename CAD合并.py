import os
import ezdxf
import glob

def extract_text_from_dwg(dwg_path):
    """
    从DWG文件中提取YETEXT和WSTEXT图层的文本数据
    返回包含文本内容和坐标的列表
    """
    try:
        doc = ezdxf.readfile(dwg_path)
        msp = doc.modelspace()
        
        extracted_data = []
        
        for entity in msp:
            if (entity.dxf.layer in ['YETEXT', 'WSTEXT'] and 
                entity.dxftype() in ['TEXT', 'MTEXT']):
                
                if entity.dxftype() == 'TEXT':
                    text_data = {
                        'text': entity.dxf.text,
                        'position': (entity.dxf.insert.x, entity.dxf.insert.y, entity.dxf.insert.z),
                        'layer': entity.dxf.layer,
                        'rotation': entity.dxf.rotation,
                        'height': entity.dxf.height
                    }
                elif entity.dxftype() == 'MTEXT':
                    text_data = {
                        'text': entity.text,
                        'position': (entity.dxf.insert.x, entity.dxf.insert.y, entity.dxf.insert.z),
                        'layer': entity.dxf.layer,
                        'rotation': entity.dxf.rotation,
                        'height': entity.dxf.char_height
                    }
                
                extracted_data.append(text_data)
        
        return extracted_data
        
    except Exception as e:
        print(f"处理文件 {dwg_path} 时出错: {str(e)}")
        return []

def create_combined_dxf(output_path, text_data_list):
    """
    创建整合的DXF文件，将所有文本数据按照原坐标写入
    """
    doc = ezdxf.new('R2010')
    msp = doc.modelspace()
    
    for text_data in text_data_list:
        msp.add_text(
            text=text_data['text'],
            dxfattribs={
                'layer': text_data['layer'],
                'insert': text_data['position'],
                'rotation': text_data.get('rotation', 0),
                'height': text_data.get('height', 2.5)
            }
        )
    
    doc.saveas(output_path)

def process_cad_files(input_folder, output_file):
    """
    处理文件夹中的所有CAD文件
    """
    supported_formats = ['*.dwg', '*.dxf']
    all_text_data = []
    
    for file_format in supported_formats:
        pattern = os.path.join(input_folder, file_format)
        cad_files = glob.glob(pattern)
        
        for cad_file in cad_files:
            text_data = extract_text_from_dwg(cad_file)
            all_text_data.extend(text_data)
    
    create_combined_dxf(output_file, all_text_data)

# 使用示例
if __name__ == "__main__":
    input_folder = r"E:\市政CAD数据\完整的检查井CAD图\大部分"
    output_file = r"E:\市政CAD数据\完整的检查井CAD图\大部分.DXF"
    process_cad_files(input_folder, output_file)