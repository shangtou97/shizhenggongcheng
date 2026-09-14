import os
import pandas as pd
import re
from typing import List, Dict, Set, Tuple
import logging
import ezdxf
from ezdxf import recover
from collections import defaultdict

class CADWellMatcher:
    def __init__(self, source_folder: str, cad_folder: str, output_folder: str):
        """
        初始化CAD井号匹配器
        
        Args:
            source_folder: 源文件（Excel）文件夹路径
            cad_folder: CAD文件文件夹路径
            output_folder: 输出结果文件夹路径
        """
        self.source_folder = source_folder
        self.cad_folder = cad_folder
        self.output_folder = output_folder
        self.setup_logging()
        
    def setup_logging(self):
        """设置日志"""
        if not os.path.exists(self.output_folder):
            os.makedirs(self.output_folder)
            
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler(os.path.join(self.output_folder, 'well_matching_log.txt')),
                logging.StreamHandler()
            ]
        )
        self.logger = logging.getLogger(__name__)
    
    def get_source_files(self) -> List[str]:
        """获取所有源Excel文件"""
        source_files = []
        for file in os.listdir(self.source_folder):
            if file.lower().endswith(('.xlsx', '.xls')):
                source_files.append(file)
        self.logger.info(f"找到 {len(source_files)} 个源Excel文件")
        return source_files
    
    def get_cad_files(self) -> List[str]:
        """获取所有CAD文件"""
        cad_files = []
        for file in os.listdir(self.cad_folder):
            if file.lower().endswith(('.dwg', '.dxf')):
                cad_files.append(file)
        self.logger.info(f"找到 {len(cad_files)} 个CAD文件")
        return cad_files
    
    def extract_road_name_from_filename(self, filename: str) -> str:
        """
        从文件名中提取道路名称
        
        Args:
            filename: 文件名
            
        Returns:
            道路名称
        """
        # 移除文件扩展名
        name_without_ext = os.path.splitext(filename)[0]
        
        # 提取道路名称的模式
        patterns = [
            r'([\u4e00-\u9fa5]+(?:大道|西路|东路|南路|北路|路))',
            r'([A-Za-z0-9]+(?:大道|西路|东路|南路|北路|路))',
        ]
        
        for pattern in patterns:
            match = re.search(pattern, name_without_ext)
            if match:
                return match.group(1)
        
        # 如果没有匹配到道路名称，返回原文件名（不含扩展名）
        return name_without_ext
    
    def extract_full_data_from_excel(self, excel_file: str) -> Tuple[List[str], pd.DataFrame, str]:
        """
        从Excel文件中提取完整数据（所有列）
        
        Args:
            excel_file: Excel文件名
            
        Returns:
            (管段编号列表, 完整数据DataFrame, 道路名称)
        """
        try:
            file_path = os.path.join(self.source_folder, excel_file)
            
            # 尝试不同的引擎读取Excel文件
            try:
                df = pd.read_excel(file_path, engine='openpyxl')
            except:
                try:
                    df = pd.read_excel(file_path, engine='xlrd')
                except:
                    self.logger.error(f"无法读取Excel文件 {excel_file}")
                    return [], pd.DataFrame(), ""
            
            # 打印读取到的数据信息
            self.logger.info(f"从文件 {excel_file} 中读取到 {len(df)} 行数据，{len(df.columns)} 列")
            
            # 检查是否有数据
            if len(df) == 0:
                self.logger.warning(f"文件 {excel_file} 没有数据")
                return [], pd.DataFrame(), ""
            
            # 获取B列数据（第二列）作为管段编号
            if len(df.columns) >= 2:
                # 确保所有数据都是字符串，不删除任何行
                pipe_sections = df.iloc[:, 1].fillna('').astype(str).str.strip().tolist()
                
                # 提取道路名称
                road_name = self.extract_road_name_from_filename(excel_file)
                
                return pipe_sections, df, road_name  # 返回所有列数据和道路名称
            else:
                self.logger.warning(f"文件 {excel_file} 列数不足，无法获取B列数据")
                return [], pd.DataFrame(), ""
                
        except Exception as e:
            self.logger.error(f"读取Excel文件 {excel_file} 时出错: {str(e)}")
            return [], pd.DataFrame(), ""
    
    def extract_well_numbers_from_cad_file(self, cad_file: str) -> Set[str]:
        """
        从单个CAD文件中提取所有井号
        
        Args:
            cad_file: CAD文件名
            
        Returns:
            井号集合
        """
        well_numbers = set()
        
        try:
            cad_path = os.path.join(self.cad_folder, cad_file)
            
            # 尝试读取CAD文件
            try:
                doc, auditor = recover.readfile(cad_path)
            except:
                doc = ezdxf.readfile(cad_path)
                auditor = None
            
            # 检查文件完整性
            if auditor and auditor.has_errors:
                self.logger.warning(f"CAD文件 {cad_file} 存在错误，但将继续处理")
            
            # 获取模型空间
            msp = doc.modelspace()
            
            # 遍历所有实体，提取文本内容
            for entity in msp:
                text_content = ""
                
                # 处理TEXT实体
                if entity.dxftype() == 'TEXT':
                    text_content = entity.dxf.text
                
                # 处理MTEXT实体
                elif entity.dxftype() == 'MTEXT':
                    text_content = entity.text
                
                # 处理ATTRIB实体（块属性）
                elif entity.dxftype() == 'ATTRIB':
                    text_content = entity.dxf.text
                
                # 处理其他可能包含文本的实体
                elif hasattr(entity, 'dxf') and hasattr(entity.dxf, 'text'):
                    text_content = entity.dxf.text
                
                # 从文本内容中提取井号
                if text_content:
                    text_content = str(text_content).strip()
                    
                    # 使用更严格的井号提取规则
                    wells = self.extract_well_numbers_from_text(text_content)
                    for well in wells:
                        well_numbers.add(well)
            
            self.logger.info(f"从CAD文件 {cad_file} 中提取到 {len(well_numbers)} 个井号")
            return well_numbers
            
        except Exception as e:
            self.logger.error(f"读取CAD文件 {cad_file} 时出错: {str(e)}")
            return set()
    
    def extract_well_numbers_from_text(self, text: str) -> List[str]:
        """
        从文本中提取井号
        
        Args:
            text: 包含井号的文本
            
        Returns:
            提取到的井号列表
        """
        well_numbers = []
        
        if not text or not isinstance(text, str):
            return well_numbers
            
        # 移除常见的非井号字符
        cleaned_text = re.sub(r'[井#＃\s]', '', text)
        
        # 井号模式 - 更严格
        patterns = [
            # 匹配复合井号，如"BJXLWS1-BJXLWS2-1"
            r'([A-Z]{2,}\d+[A-Z]*(?:[-_][A-Z]{2,}\d+[A-Z]*(?:[-_]\d+)?)?)',
            # 匹配简单井号，如"WS1", "J001"
            r'([A-Z]{2,}\d+)',
            # 匹配更复杂的井号格式
            r'([A-Z]+\d+(?:[-_][A-Z]+\d+)*)',
        ]
        
        for pattern in patterns:
            matches = re.findall(pattern, text, re.IGNORECASE)
            for match in matches:
                # 检查是否是有效的井号
                if self.is_valid_well_number(match):
                    well_numbers.append(match.upper())  # 统一转为大写
        
        return well_numbers
    
    def is_valid_well_number(self, text: str) -> bool:
        """
        检查是否是有效的井号
        
        Args:
            text: 待检查的文本
            
        Returns:
            是否是有效的井号
        """
        if not text or not isinstance(text, str):
            return False
            
        # 长度检查
        if len(text) < 2 or len(text) > 30:
            return False
            
        # 必须包含字母和数字
        if not re.search(r'[A-Za-z]', text) or not re.search(r'\d', text):
            return False
            
        return True
    
    def split_pipe_section(self, pipe_section: str) -> List[str]:
        """
        拆分管段编号为单独的井号
        
        Args:
            pipe_section: 管段编号，如"WS1～WS2"
            
        Returns:
            拆分后的井号列表，如["WS1", "WS2"]
        """
        # 使用"～"、"~"、"-"或"_"拆分
        wells = re.split(r'[～~\-_]', pipe_section)
        
        # 过滤空字符串
        wells = [well.strip().upper() for well in wells if well.strip()]
        
        return wells
    
    def match_pipe_sections_with_cad_files(self) -> Dict[str, List[Dict]]:
        """
        匹配管段编号与CAD文件中的井号
        
        Returns:
            匹配结果字典
        """
        source_files = self.get_source_files()
        cad_files = self.get_cad_files()
        
        if not source_files or not cad_files:
            self.logger.warning("源文件或CAD文件为空，无法进行匹配")
            return {}
        
        # 为每个CAD文件提取井号
        cad_wells = {}
        for cad_file in cad_files:
            wells = self.extract_well_numbers_from_cad_file(cad_file)
            cad_wells[cad_file] = wells
            self.logger.info(f"CAD文件 {cad_file} 包含 {len(wells)} 个井号")
        
        all_results = {}
        total_original_rows = 0
        total_processed_rows = 0
        
        for source_file in source_files:
            self.logger.info(f"正在处理源文件: {source_file}")
            
            # 提取管段编号、完整数据和道路名称
            pipe_sections, full_data, road_name = self.extract_full_data_from_excel(source_file)
            
            # 记录原始数据行数
            original_rows = len(full_data)
            total_original_rows += original_rows
            
            if original_rows == 0 or full_data.empty:
                self.logger.warning(f"源文件 {source_file} 没有找到数据")
                continue
            
            file_results = []
            
            # 创建一个字典来存储每个管段编号对应的所有行数据
            pipe_section_to_rows = defaultdict(list)
            for idx, pipe_section in enumerate(pipe_sections):
                # 确保管段编号不为空
                if pd.notna(pipe_section) and str(pipe_section).strip():
                    pipe_section_to_rows[str(pipe_section).strip()].append(idx)
                else:
                    # 如果管段编号为空，仍然处理这一行，使用空字符串作为键
                    pipe_section_to_rows[""].append(idx)
            
            # 检查是否所有行都被处理
            total_indices = sum(len(indices) for indices in pipe_section_to_rows.values())
            if total_indices != original_rows:
                self.logger.error(f"文件 {source_file} 行数不匹配！原始行数: {original_rows}, 处理行数: {total_indices}")
            
            # 处理每个唯一的管段编号
            for pipe_section, row_indices in pipe_section_to_rows.items():
                if not row_indices:
                    continue
                
                # 拆分管段编号为单独的井号
                wells_in_section = []
                if pipe_section:  # 如果管段编号不为空
                    wells_in_section = self.split_pipe_section(pipe_section)
                
                if not wells_in_section:
                    # 如果无法拆分管段编号，使用原管段编号（如果存在）
                    if pipe_section:
                        wells_in_section = [pipe_section]
                    else:
                        wells_in_section = [""]  # 使用空字符串表示没有井号
                
                # 记录每个井号在哪些CAD文件中找到
                well_matches = {}
                for well in wells_in_section:
                    if well:  # 只处理非空井号
                        well_matches[well] = []
                        for cad_file, cad_well_set in cad_wells.items():
                            if well in cad_well_set:
                                well_matches[well].append(cad_file)
                
                # 确定匹配状态
                matched_wells = {well: files for well, files in well_matches.items() if files}
                unmatched_wells = {well: files for well, files in well_matches.items() if not files}
                
                # 确定匹配类型
                if len(matched_wells) == len(wells_in_section):
                    # 所有井号都匹配到了
                    # 检查是否在多个流域中找到
                    all_basins = set()
                    for well_files in matched_wells.values():
                        all_basins.update(well_files)
                    
                    if len(all_basins) > 1:
                        match_type = "多流域匹配"
                    else:
                        match_type = "完整匹配"
                    basins = list(all_basins)
                elif matched_wells:
                    match_type = "部分匹配"
                    # 收集所有匹配到的流域
                    basins = []
                    for well_files in matched_wells.values():
                        basins.extend(well_files)
                    basins = list(set(basins))
                else:
                    match_type = "未匹配"
                    basins = []
                
                # 获取该管段编号对应的所有行数据 - 处理多行数据
                # 为每一行创建单独的数据
                for row_idx in row_indices:
                    # 获取单行数据
                    single_row_data = full_data.iloc[[row_idx]].copy()
                    
                    # 记录结果
                    result = {
                        '管段编号': pipe_section if pipe_section else "无编号",
                        '拆分井号': '、'.join(wells_in_section) if wells_in_section else "无井号",
                        '匹配状态': match_type,
                        '匹配流域': '、'.join(basins) if basins else '无',
                        '匹配详情': self.format_match_details(well_matches),
                        '完整数据': single_row_data,  # 存储单行数据
                        '出现次数': 1,  # 每行都是单独的一次
                        '道路名称': road_name,  # 添加道路名称
                        '源文件名': source_file  # 添加源文件名
                    }
                    
                    file_results.append(result)
                    total_processed_rows += 1
                
                self.logger.info(f"管段 {pipe_section if pipe_section else '无编号'}: {match_type} - 流域: {basins if basins else '无'} - 道路: {road_name} - 行数: {len(row_indices)}")
            
            all_results[source_file] = file_results
            self.logger.info(f"文件 {source_file} 处理完成: 原始行数 {original_rows}, 处理行数 {len(file_results)}")
        
        self.logger.info(f"=== 数据统计 ===")
        self.logger.info(f"总原始数据行数: {total_original_rows}")
        self.logger.info(f"总处理数据行数: {total_processed_rows}")
        self.logger.info(f"数据完整性: {'完整' if total_original_rows == total_processed_rows else '不完整'}")
        
        return all_results
    
    def format_match_details(self, well_matches: Dict[str, List[str]]) -> str:
        """
        格式化匹配详情
        
        Args:
            well_matches: 井号匹配详情
            
        Returns:
            格式化的匹配详情字符串
        """
        details = []
        for well, cad_files in well_matches.items():
            if cad_files:
                details.append(f"{well}→[{', '.join(cad_files)}]")
            else:
                details.append(f"{well}→[未匹配]")
        
        return "; ".join(details) if details else "无井号"
    
    def save_results_to_excel(self, all_results: Dict[str, List[Dict]]):
        """
        将匹配结果保存到Excel文件
        
        Args:
            all_results: 所有匹配结果
        """
        # 创建Excel写入器
        output_excel = os.path.join(self.output_folder, '井号匹配结果.xlsx')
        
        with pd.ExcelWriter(output_excel, engine='openpyxl') as writer:
            # 为每个源文件创建工作表
            for source_file, results in all_results.items():
                if not results:
                    continue
                
                # 创建简化的工作表名称
                safe_sheet_name = re.sub(r'[\\/*?:[\]]', '', source_file)[:30]
                
                # 转换为DataFrame并保存
                df = pd.DataFrame([{k: v for k, v in r.items() if k not in ['完整数据', '道路名称']} for r in results])
                df.to_excel(writer, sheet_name=safe_sheet_name, index=False)
            
            # 创建汇总工作表
            summary_data = []
            for source_file, results in all_results.items():
                if not results:
                    continue
                
                total_rows = len(results)  # 总行数
                matched_rows = len([r for r in results if r['匹配状态'] in ['完整匹配', '多流域匹配']])
                partial_matched = len([r for r in results if r['匹配状态'] == '部分匹配'])
                unmatched_rows = len([r for r in results if r['匹配状态'] == '未匹配'])
                
                summary_data.append({
                    '源文件': source_file,
                    '总行数': total_rows,
                    '完整匹配': matched_rows,
                    '部分匹配': partial_matched,
                    '未匹配': unmatched_rows,
                    '匹配率': f"{(matched_rows/total_rows)*100:.2f}%" if total_rows > 0 else "0%"
                })
            
            if summary_data:
                df_summary = pd.DataFrame(summary_data)
                df_summary.to_excel(writer, sheet_name='汇总', index=False)
        
        self.logger.info(f"匹配结果已保存到: {output_excel}")
    
    def _sanitize_basin_for_filename(self, basin: str) -> str:
        """
        将流域字符串清洗成用于文件名的单一流域名。
        优先截取到包含 '流域' 的部分（包含 '流域' 两字），否则取分隔符前的第一段。
        """
        if not basin or not isinstance(basin, str):
            return "未知流域"
        # 如果包含"流域"，只保留到第一个"流域"字样（含"流域"）
        if '流域' in basin:
            idx = basin.find('流域') + len('流域')
            candidate = basin[:idx]
            return re.sub(r'[\\/*?:[\]]', '', candidate).strip()
        # 否则按常见分隔符分割，取第一段
        parts = re.split(r'[、_/\-]', basin)
        return re.sub(r'[\\/*?:[\]]', '', parts[0]).strip()
    
    def _sanitize_road_for_filename(self, road: str) -> str:
        """
        将道路字符串清洗成用于文件名的单一道路名。
        如果道路名包含多个（通过 '、','/','_','-' 等分隔），取第一个。
        """
        if not road or not isinstance(road, str):
            return "未知道路"
        parts = re.split(r'[、/\\_\-]', road)
        return re.sub(r'[\\/*?:[\]]', '', parts[0]).strip() or "未知道路"
    
    def save_matched_data_by_basin(self, all_results: Dict[str, List[Dict]]):
        """
        按照流域和道路将匹配到的管段数据保存到单独的Excel文件
        
        Args:
            all_results: 所有匹配结果
        """
        # 创建流域数据目录
        basin_output_folder = os.path.join(self.output_folder, '流域数据')
        if not os.path.exists(basin_output_folder):
            os.makedirs(basin_output_folder)
        
        # 创建一个字典来存储所有匹配数据
        basin_road_data = defaultdict(lambda: defaultdict(list))
        
        # 统计总行数
        total_rows = 0
        
        for source_file, results in all_results.items():
            for result in results:
                # 只处理匹配的数据（完整匹配、多流域匹配、部分匹配）
                if result['匹配状态'] in ['完整匹配', '多流域匹配', '部分匹配']:
                    basins = result['匹配流域'].split('、')
                    road_name = result['道路名称']
                    
                    # 对于多流域匹配的情况，我们需要决定将其分配给哪个流域
                    if len(basins) > 1 and basins[0] != '无':
                        # 选择第一个非空流域
                        selected_basin = next((basin for basin in basins if basin and basin != '无'), basins[0])
                        
                        # 将该管段数据添加到选定的流域和道路
                        if not result['完整数据'].empty:
                            basin_road_data[selected_basin][road_name].append(result['完整数据'])
                            total_rows += 1
                    else:
                        # 单流域匹配
                        for basin in basins:
                            if basin != '无':
                                if not result['完整数据'].empty:
                                    basin_road_data[basin][road_name].append(result['完整数据'])
                                    total_rows += 1
        
        self.logger.info(f"匹配数据总行数: {total_rows}")
        
        # 为每个流域的每条道路创建独立Excel文件
        for basin, road_data in basin_road_data.items():
            for road_name, data_frames in road_data.items():
                if not data_frames:
                    continue
                
                # 合并相同道路的所有数据
                combined_data = pd.concat(data_frames, ignore_index=True)
                
                # 使用清洗函数确保文件名只包含单一流域名与单一道路名
                safe_basin_name = self._sanitize_basin_for_filename(basin)
                safe_road_name = self._sanitize_road_for_filename(road_name)
                
                # 构造文件名： 流域_道路.xlsx （只包含单一流域与单一道路）
                file_name = f"{safe_basin_name}_{safe_road_name}.xlsx"
                file_path = os.path.join(basin_output_folder, file_name)
                
                # 保存到文件（单个sheet）
                combined_data.to_excel(file_path, index=False)
                
                self.logger.info(f"在流域 {basin} 中为道路 {road_name} 创建文件: {file_path}，共 {len(combined_data)} 行")
        
        self.logger.info(f"按流域和道路保存匹配数据完成，目录: {basin_output_folder}")
    
    def save_unmatched_data_by_road(self, all_results: Dict[str, List[Dict]]):
        """
        按照道路将未匹配的管段数据保存到单独的Excel文件
        
        Args:
            all_results: 所有匹配结果
        """
        # 创建未匹配数据目录
        unmatched_output_folder = os.path.join(self.output_folder, '未匹配管段')
        if not os.path.exists(unmatched_output_folder):
            os.makedirs(unmatched_output_folder)
        
        # 收集未匹配的管段数据，按道路组织
        road_unmatched_data = defaultdict(list)
        
        # 统计总行数
        total_rows = 0
        
        for source_file, results in all_results.items():
            for result in results:
                # 只处理未匹配的数据
                if result['匹配状态'] == '未匹配':
                    road_name = result['道路名称']
                    
                    # 将未匹配数据添加到对应的道路
                    if not result['完整数据'].empty:
                        road_unmatched_data[road_name].append(result['完整数据'])
                        total_rows += 1
        
        self.logger.info(f"未匹配数据总行数: {total_rows}")
        
        # 为每条道路创建未匹配管段文件
        for road_name, data_frames in road_unmatched_data.items():
            if data_frames:
                # 合并相同道路的所有未匹配数据
                combined_data = pd.concat(data_frames, ignore_index=True)
                
                # 创建简化道路名称
                safe_road_name = re.sub(r'[\\/*?:[\]]', '', road_name)
                if not safe_road_name:
                    safe_road_name = "未知道路"
                
                # 创建文件名
                file_name = f"{safe_road_name}_未匹配管段.xlsx"
                file_path = os.path.join(unmatched_output_folder, file_name)
                
                # 保存到文件
                combined_data.to_excel(file_path, index=False)
                
                self.logger.info(f"已创建未匹配管段文件: {file_path}，共 {len(combined_data)} 行数据")
    
    def save_detailed_report(self, all_results: Dict[str, List[Dict]]):
        """
        保存详细报告
        
        Args:
            all_results: 所有匹配结果
        """
        output_txt = os.path.join(self.output_folder, '井号匹配详细报告.txt')
        
        with open(output_txt, 'w', encoding='utf-8') as f:
            f.write("井号匹配详细报告\n")
            f.write("=" * 80 + "\n\n")
            
            # 统计总行数
            total_rows = 0
            for source_file, results in all_results.items():
                total_rows += len(results)
            
            f.write(f"总数据行数: {total_rows}\n\n")
            
            for source_file, results in all_results.items():
                f.write(f"源文件: {source_file}\n")
                f.write(f"道路名称: {results[0]['道路名称'] if results else '未知'}\n")
                f.write(f"总行数: {len(results)}\n")
                f.write("-" * 80 + "\n")
                
                # 按匹配状态分组
                full_matches = [r for r in results if r['匹配状态'] in ['完整匹配', '多流域匹配']]
                partial_matches = [r for r in results if r['匹配状态'] == '部分匹配']
                no_matches = [r for r in results if r['匹配状态'] == '未匹配']
                
                f.write(f"完整匹配 ({len(full_matches)} 行):\n")
                for result in full_matches:
                    f.write(f"  - {result['管段编号']} -> 流域: {result['匹配流域']}\n")
                
                f.write(f"部分匹配 ({len(partial_matches)} 行):\n")
                for result in partial_matches:
                    f.write(f"  - {result['管段编号']} -> 流域: {result['匹配流域']}\n")
                
                f.write(f"未匹配 ({len(no_matches)} 行):\n")
                for result in no_matches:
                    f.write(f"  - {result['管段编号']}\n")
                
                f.write("\n")
    
    def generate_summary_report(self, all_results: Dict[str, List[Dict]]):
        """生成汇总报告"""
        total_files = len(all_results)
        total_rows = sum(len(results) for results in all_results.values())
        total_full_matches = sum(len([r for r in results if r['匹配状态'] in ['完整匹配', '多流域匹配']]) 
                               for results in all_results.values())
        total_partial_matches = sum(len([r for r in results if r['匹配状态'] == '部分匹配']) 
                                  for results in all_results.values())
        total_no_matches = sum(len([r for r in results if r['匹配状态'] == '未匹配']) 
                             for results in all_results.values())
        
        report_path = os.path.join(self.output_folder, '井号匹配汇总报告.txt')
        with open(report_path, 'w', encoding='utf-8') as f:
            f.write("井号匹配汇总报告\n")
            f.write("=" * 50 + "\n")
            f.write(f"源文件总数: {total_files}\n")
            f.write(f"总行数: {total_rows}\n")
            f.write(f"完整匹配行数: {total_full_matches}\n")
            f.write(f"部分匹配行数: {total_partial_matches}\n")
            f.write(f"未匹配行数: {total_no_matches}\n")
            
            if total_rows > 0:
                match_rate = (total_full_matches / total_rows) * 100
                f.write(f"完整匹配率: {match_rate:.2f}%\n")
            
            f.write("\n")
            
            # 统计完全未匹配的源文件
            completely_unmatched = [source for source, results in all_results.items() 
                                  if all(r['匹配状态'] == '未匹配' for r in results)]
            if completely_unmatched:
                f.write(f"完全未匹配的源文件 ({len(completely_unmatched)} 个):\n")
                for source in completely_unmatched:
                    f.write(f"  - {source}\n")
        
        self.logger.info(f"汇总报告已生成: {report_path}")

def main():
    """主函数"""
    # 配置路径（请按需修改）
    source_folder = r"E:\管道报告3\所有市政管道报告\报告备份\报告\分流域报告\报告缺陷表"
    cad_folder = r"E:\管道报告3\按流域分市政分图（测试数据用图）"
    output_folder = r"E:\管道报告3\所有市政管道报告\报告备份\报告\分流域报告\报告缺陷表\匹配结果"
    
    # 创建匹配器并执行匹配
    matcher = CADWellMatcher(source_folder, cad_folder, output_folder)
    
    try:
        # 执行匹配
        all_results = matcher.match_pipe_sections_with_cad_files()
        
        # 保存结果
        matcher.save_results_to_excel(all_results)
        matcher.save_matched_data_by_basin(all_results)
        matcher.save_unmatched_data_by_road(all_results)
        matcher.save_detailed_report(all_results)
        matcher.generate_summary_report(all_results)
        
        matcher.logger.info("井号匹配完成！")
        
    except Exception as e:
        matcher.logger.error(f"匹配过程中发生错误: {str(e)}")

if __name__ == "__main__":
    # 运行主函数
    # 需要依赖: pip install ezdxf pandas openpyxl xlrd
    main()