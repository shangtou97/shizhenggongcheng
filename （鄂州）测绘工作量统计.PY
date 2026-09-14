import pandas as pd
import numpy as np
from datetime import datetime
import os
import re

# ================= 配置区 ================= #

LINE_FILE = r"E:\鄂州项目\鄂州测绘数据记录\管点数据6.24\管网测绘排查管线数据.xlsx"
POINT_FILE = r"E:\鄂州项目\鄂州测绘数据记录\管点数据6.24\管网测绘排查管点数据.xlsx"
OUTPUT_FILE = r"E:\鄂州项目\鄂州测绘数据记录\管点数据6.24\管网测绘每日工作量统计.xlsx"

# ========================================= #

def extract_region_from_id(obj_id):
    if pd.isna(obj_id):
        return "未知区域"
    obj_id = str(obj_id).strip()
    pattern = r'^([A-Za-z]\d{4})'
    match = re.match(pattern, obj_id)
    return match.group(1) if match else "未知区域"


def extract_pipe_diameter(row):
    if 'pipeDiameter' in row and pd.notna(row['pipeDiameter']):
        try:
            diameter = float(row['pipeDiameter'])
            if diameter > 0:
                return f"DN{int(diameter)}" if diameter.is_integer() else f"DN{diameter}"
        except:
            pass
    
    width, height = None, None
    if 'conduitWidth' in row and pd.notna(row['conduitWidth']):
        try: width = float(row['conduitWidth'])
        except: pass
    if 'conduitHeight' in row and pd.notna(row['conduitHeight']):
        try: height = float(row['conduitHeight'])
        except: pass
        
    if width is not None and height is not None and width > 0 and height > 0:
        return f"{int(width)}*{int(height)}" if (width.is_integer() and height.is_integer()) else f"{width}*{height}"
    
    return "未知管径"


def extract_pipe_material(row):
    if 'pipeMaterial1' in row and pd.notna(row['pipeMaterial1']):
        material = str(row['pipeMaterial1']).strip()
        if material: return material
    if 'conduitMaterial' in row and pd.notna(row['conduitMaterial']):
        material = str(row['conduitMaterial']).strip()
        if material: return material
    return "未知管材"


def clean_date(date_value):
    if pd.isna(date_value):
        return None
    if isinstance(date_value, str):
        date_str = date_value.split()[0]
        for fmt in ['%Y-%m-%d', '%Y/%m/%d']:
            try:
                return datetime.strptime(date_str, fmt).date()
            except:
                continue
        for fmt in ['%Y-%m-%d %H:%M:%S', '%Y-%m-%d %H:%M', '%Y/%m/%d %H:%M:%S', '%Y/%m/%d %H:%M']:
            try:
                return datetime.strptime(date_value, fmt).date()
            except:
                continue
        return None
    elif hasattr(date_value, 'date'):
        return date_value.date()
    else:
        return None


def fix_length(value):
    try:
        val = float(value) if pd.notna(value) else 0.0
        return round(val, 2) if abs(val) >= 1e-10 else 0.0
    except:
        return 0.0


def inspect_dataframe(df, name):
    print(f"\n{name} 数据检查:")
    print(f"总行数: {len(df)}")
    type_columns = [col for col in df.columns if 'type' in str(col).lower() or '性质' in str(col) or '类' in str(col)]
    if type_columns:
        print(f"可能包含类型信息的列: {type_columns}")


def process_line_data():
    print("\n" + "=" * 60)
    print("正在读取并处理管线数据...")
    print("=" * 60)
    
    if not os.path.exists(LINE_FILE):
        print(f"错误：找不到管线文件 {LINE_FILE}")
        return pd.DataFrame()
    
    df_line = pd.read_excel(LINE_FILE)
    inspect_dataframe(df_line, "管线")
    
    line_id_col = 'fromSurveyNo' if 'fromSurveyNo' in df_line.columns else next((col for col in df_line.columns if any(k in str(col).lower() for k in ['id', '编号', '管线', 'survey'])), None)
    type_col = next((col for col in df_line.columns if any(k in str(col).lower() or k in str(col) for k in ['subtype', 'linetype', '类型', '管线类型', '类'])), None)
    length_col = next((col for col in df_line.columns if 'length' in str(col).lower() or '长度' in str(col)), None)
    date_col = next((col for col in df_line.columns if any(k in str(col).lower() or k in str(col) for k in ['upload', '时间', 'time'])), None)
    person_col = next((col for col in df_line.columns if '人员' in str(col) or '姓名' in str(col) or 'account' in str(col).lower()), None)
    
    if not all([length_col, type_col, date_col, person_col]):
        print("错误：管线表找不到必要的列")
        return pd.DataFrame()

    df_result = pd.DataFrame()
    df_result['长度'] = df_line[length_col].apply(fix_length)
    
    df_line = df_line[df_result['长度'] > 0].copy()
    df_result = df_result[df_result['长度'] > 0].copy()
    
    df_result['日期'] = df_line[date_col].apply(clean_date)
    df_result['人员'] = df_line[person_col].fillna("未知").astype(str).str.strip()
    df_result['管线类型'] = df_line[type_col].fillna("").astype(str)
    df_result['管线编号'] = df_line[line_id_col].fillna("").astype(str) if line_id_col else ""
    df_result['区域'] = df_result['管线编号'].apply(extract_region_from_id)
    
    df_result['管径'] = df_line.apply(extract_pipe_diameter, axis=1)
    df_result['管材'] = df_line.apply(extract_pipe_material, axis=1)
    
    df_result = df_result.dropna(subset=['日期'])
    print(f"管线数据处理完成，有效数据 {len(df_result)} 行")
    return df_result


def process_point_data():
    print("\n" + "=" * 60)
    print("正在读取并处理管点数据...")
    print("=" * 60)
    
    if not os.path.exists(POINT_FILE):
        print(f"错误：找不到管点文件 {POINT_FILE}")
        return pd.DataFrame()
    
    df_point = pd.read_excel(POINT_FILE)
    inspect_dataframe(df_point, "管点")
    
    point_id_col = 'surveyNo' if 'surveyNo' in df_point.columns else next((col for col in df_point.columns if any(k in str(col).lower() for k in ['id', '编号', '管点', 'survey'])), None)
    property_col = next((col for col in df_point.columns if 'property' in str(col).lower() or '属性' in str(col)), None)
    date_col = next((col for col in df_point.columns if any(k in str(col).lower() or k in str(col) for k in ['upload', '时间', 'time'])), None)
    person_col = next((col for col in df_point.columns if '人员' in str(col) or '姓名' in str(col) or 'account' in str(col).lower()), None)
    
    if not all([property_col, date_col, person_col]):
        print("错误：管点表找不到必要的列")
        return pd.DataFrame()
        
    df_result = pd.DataFrame()
    df_result['日期'] = df_point[date_col].apply(clean_date)
    df_result['人员'] = df_point[person_col].fillna("未知").astype(str).str.strip()
    df_result['管点属性'] = df_point[property_col].fillna("").astype(str)
    df_result['管点编号'] = df_point[point_id_col].fillna("").astype(str) if point_id_col else ""
    df_result['区域'] = df_result['管点编号'].apply(extract_region_from_id)
    
    df_result = df_result.dropna(subset=['日期'])
    print(f"管点数据处理完成，有效数据 {len(df_result)} 行")
    return df_result


def print_daily_report_by_person(df_detailed, target_date, location="测绘排查"):
    if isinstance(target_date, str):
        target_date = datetime.strptime(target_date, '%Y-%m-%d').date()
    
    daily_data = df_detailed[df_detailed['日期'] == target_date]
    if daily_data.empty:
        print(f"\n未找到 {target_date} 的数据")
        return
        
    print("\n" + "=" * 60)
    print(f"{target_date.strftime('%Y-%m-%d')}\n施工地点：{location}")
    print("=" * 60)
    
    for person in sorted(daily_data['人员'].unique()):
        p_data = daily_data[daily_data['人员'] == person]
        print(f"\n施工人员：{person}")
        print(f"雨水管点{int(p_data['雨水管点数量(个)'].sum())}个")
        print(f"雨水管线{int(p_data['雨水管数量(段)'].sum())}段，雨水管长{p_data['雨水管长度(米)'].sum():.2f}米")
        print(f"污水管点{int(p_data['污水管点数量(个)'].sum())}个")
        print(f"污水管线{int(p_data['污水管数量(段)'].sum())}段，污水管长{p_data['污水管长度(米)'].sum():.2f}米")
        print(f"其他管点{int(p_data['其他管点数量(个)'].sum())}个")
        print(f"其他管线{int(p_data['其他管线数量(段)'].sum())}段，其他管长{p_data['环境管线长度' if '环境管线长度' in p_data else '其他管线长度(米)'].sum():.2f}米")
        print(f"总计所有管长{p_data['管线总长度(米)'].sum():.2f}米")


def main():
    print("=" * 60)
    print("管网测绘每日工作量统计（按区域划分，包含管径和管材统计）")
    print("=" * 60)

    df_line = process_line_data()
    df_point = process_point_data()
    
    if df_line.empty and df_point.empty:
        print("错误：没有有效数据可供统计")
        return
        
    print("\n" + "=" * 60)
    print("开始统计...")
    print("=" * 60)
    
    all_dates = set()
    all_persons = set()
    all_regions = set()
    if not df_line.empty:
        all_dates.update(df_line['日期'].unique())
        all_persons.update(df_line['人员'].unique())
        all_regions.update(df_line['区域'].unique())
    if not df_point.empty:
        all_dates.update(df_point['日期'].unique())
        all_persons.update(df_point['人员'].unique())
        all_regions.update(df_point['区域'].unique())
    if "未知区域" in all_regions:
        all_regions.remove("未知区域")
        
    all_dates = sorted(list(all_dates))
    all_persons = sorted(list(all_persons))
    all_regions = sorted(list(all_regions))
    
    print(f"统计范围：{len(all_dates)} 天, {len(all_persons)} 人, {len(all_regions)} 个区域")

    # 内存高效聚合
    line_summary = pd.DataFrame()
    if not df_line.empty:
        df_line['is_rain'] = df_line['管线类型'].str.contains('雨', na=False)
        df_line['is_sewage'] = df_line['管线类型'].str.contains('污', na=False)
        df_line['is_other'] = ~(df_line['is_rain'] | df_line['is_sewage'])
        df_line['rain_len'] = np.where(df_line['is_rain'], df_line['长度'], 0.0)
        df_line['sewage_len'] = np.where(df_line['is_sewage'], df_line['长度'], 0.0)
        df_line['other_len'] = np.where(df_line['is_other'], df_line['长度'], 0.0)
        
        line_summary = df_line.groupby(['日期', '人员', '区域']).agg(
            雨水管数量_段=('is_rain', 'sum'), 雨水管长度_米=('rain_len', 'sum'),
            污水管数量_段=('is_sewage', 'sum'), 污水管长度_米=('sewage_len', 'sum'),
            其他管线数量_段=('is_other', 'sum'), 其他管线长度_米=('other_len', 'sum'),
            管线总数_段=('长度', 'count'), 管线总长度_米=('长度', 'sum')
        ).reset_index()

    point_summary = pd.DataFrame()
    if not df_point.empty:
        df_point['is_rain'] = df_point['管点属性'].str.contains('雨', na=False)
        df_point['is_sewage'] = df_point['管点属性'].str.contains('污', na=False)
        df_point['is_other'] = ~(df_point['is_rain'] | df_point['is_sewage'])
        
        # 🎯 修复处：去掉了“其他管点数量_个”两边的反引号
        point_summary = df_point.groupby(['日期', '人员', '区域']).agg(
            雨水管点数量_个=('is_rain', 'sum'), 污水管点数量_个=('is_sewage', 'sum'),
            其他管点数量_个=('is_other', 'sum'), 管点总数_个=('管点属性', 'count')
        ).reset_index()

    if not line_summary.empty and not point_summary.empty:
        df_detailed = pd.merge(line_summary, point_summary, on=['日期', '人员', '区域'], how='outer')
    elif not line_summary.empty:
        df_detailed = line_summary
    else:
        df_detailed = point_summary
        
    df_detailed = df_detailed.fillna(0)
    
    col_mapping = {
        '雨水管数量_段': '雨水管数量(段)', '雨水管长度_米': '雨水管长度(米)',
        '污水管数量_段': '污水管数量(段)', '污水管长度_米': '污水管长度(米)',
        '其他管线数量_段': '其他管线数量(段)', '其他管线长度_米': '开放管线长度(米)',  # 兼顾命名规则
        '管线总数_段': '管线总数(段)', '管线总长度_米': '管线总长度(米)',
        '雨水管点数量_个': '雨水管点数量(个)', '污水管点数量_个': '污水管点数量(个)',
        '其他管点数量_个': '其他管点数量(个)', '管点总数_个': '管点总数(个)'
    }
    df_detailed = df_detailed.rename(columns=col_mapping)
    
    # 额外兼容下“其他管线长度(米)”与“开放管线长度(米)”
    if '开放管线长度(米)' in df_detailed.columns and '其他管线长度(米)' not in df_detailed.columns:
        df_detailed['其他管线长度(米)'] = df_detailed['开放管线长度(米)']
        
    for col in col_mapping.values():
        if col in df_detailed.columns:
            if '长度' in col or '米' in col: df_detailed[col] = df_detailed[col].round(2)
            else: df_detailed[col] = df_detailed[col].astype(int)
        else:
            df_detailed[col] = 0.0 if ('长度' in col or '米' in col) else 0
        
    base_cols = ['日期', '人员', '区域', '雨水管数量(段)', '雨水管长度(米)', '污水管数量(段)', '污水管长度(米)',
                 '其他管线数量(段)', '其他管线长度(米)', '管线总数(段)', '管线总长度(米)', 
                 '雨水管点数量(个)', '污水管点数量(个)', '开其它管点数量' if '开其它管点数量' in df_detailed else '其他管点数量(个)', '管点总数(个)']
    
    # 清理base_cols以适应当前列名
    base_cols = [c for c in base_cols if c in df_detailed.columns]
    df_detailed = df_detailed.sort_values(['日期', '区域', '人员'])

    # 竖向格式明细表
    df_vertical = pd.DataFrame()
    if not df_line.empty:
        df_line['pipe_type'] = np.select([df_line['is_rain'], df_line['is_sewage']], ['雨水', '污水'], default='其他')
        df_vertical = df_line.groupby(['日期', '区域', '人员', 'pipe_type', '管径', '管材']).agg(
            数量_段=('管线编号', 'count'), 长度_米=('长度', 'sum')
        ).reset_index().rename(columns={'pipe_type': '管线类型', '数量_段': '数量(段)', '长度_米': '长度(米)'})
        df_vertical['长度(米)'] = df_vertical['长度(米)'].round(2)
        df_vertical = df_vertical.sort_values(['日期', '区域', '人员', '管线类型', '管径', '管材'])

    df_region_diameter = pd.DataFrame()
    df_person_diameter = pd.DataFrame()
    if not df_vertical.empty:
        df_region_diameter = df_vertical.groupby(['区域', '管径']).agg({'数量(段)': 'sum', '长度(米)': 'sum'}).reset_index().sort_values(['区域', '管径'])
        df_person_diameter = df_vertical.groupby(['人员', '管径']).agg({'数量(段)': 'sum', '长度(米)': 'sum'}).reset_index().sort_values(['人员', '管径'])

    # 全局总计汇总
    print("\n" + "=" * 60)
    print("统计结果汇总：")
    print("=" * 60)
    print(f"管线总数: {int(df_detailed['管线总数(段)'].sum())} 段, {df_detailed['管线总长度(米)'].sum():.2f} 米")
    print(f"  雨水管: {int(df_detailed['雨水管数量(段)'].sum())} 段, {df_detailed['雨水管长度(米)'].sum():.2f} 米")
    print(f"  污水管: {int(df_detailed['污水管数量(段)'].sum())} 段, {df_detailed['污水管长度(米)'].sum():.2f} 米")
    print(f"  其他管线: {int(df_detailed['其他管线数量(段)'].sum())} 段, {df_detailed['其他管线长度(米)'].sum():.2f} 米")
    print(f"管点总数: {int(df_detailed['管点总数(个)'].sum())} 个")
    print(f"  雨水管点: {int(df_detailed['雨水管点数量(个)'].sum())} 个")
    print(f"  污水管点: {int(df_detailed['污水管点数量(个)'].sum())} 个")
    print(f"  其他管点: {int(df_detailed['其他管点数量(个)'].sum())} 个")

    # 保存 Excel
    try:
        with pd.ExcelWriter(OUTPUT_FILE, engine='openpyxl') as writer:
            df_detailed.to_excel(writer, sheet_name='每日工作量统计', index=False)
            if not df_vertical.empty: df_vertical.to_excel(writer, sheet_name='每日管径详细统计', index=False)
            if not df_region_diameter.empty: df_region_diameter.to_excel(writer, sheet_name='区域管径汇总', index=False)
            if not df_person_diameter.empty: df_person_diameter.to_excel(writer, sheet_name='人员管径汇总', index=False)
            
            p_sum = df_detailed.groupby('人员').sum(numeric_only=True).reset_index()
            p_sum['工作天数'] = df_detailed.groupby('人员')['日期'].nunique().values
            p_sum.to_excel(writer, sheet_name='人员汇总', index=False)
            
            df_detailed.groupby('区域').sum(numeric_only=True).reset_index().sort_values('区域').to_excel(writer, sheet_name='区域汇总', index=False)
            df_detailed.groupby(['日期', '区域']).sum(numeric_only=True).reset_index().sort_values(['日期', '区域']).to_excel(writer, sheet_name='每日区域汇总', index=False)
            df_detailed.groupby('日期').sum(numeric_only=True).reset_index().sort_values('日期').to_excel(writer, sheet_name='每日汇总', index=False)
        print(f"\n✅ 统计结果已保存到: {OUTPUT_FILE}")
    except Exception as e:
        print(f"保存Excel文件时出错: {e}")

    # 详细统计结果（按区域）
    print("\n" + "=" * 60)
    print("详细统计结果（按区域）：")
    print("=" * 60)
    for region in all_regions:
        region_data = df_detailed[df_detailed['区域'] == region]
        if len(region_data) > 0:
            print(f"\n🗺️  区域 {region}:")
            print(f"  📊 管线统计:")
            print(f"    雨水管: {int(region_data['雨水管数量(段)'].sum())} 段, {region_data['雨水管长度(米)'].sum():.2f} 米")
            print(f"    污水管: {int(region_data['污水管数量(段)'].sum())} 段, {region_data['污水管长度(米)'].sum():.2f} 米")
            print(f"    其他管线: {int(region_data['环境管线数量' if '环境管线数量' in region_data else '其他管线数量(段)'].sum())} 段, {region_data['其他管线长度(米)'].sum():.2f} 米")
            print(f"    管线合计: {int(region_data['管线总数(段)'].sum())} 段, {region_data['管线总长度(米)'].sum():.2f} 米")
            print(f"  📍 管点统计:")
            print(f"    雨水管点: {int(region_data['雨水管点数量(个)'].sum())} 个")
            print(f"    污水管点: {int(region_data['污水管点数量(个)'].sum())} 个")
            print(f"    其他管点: {int(region_data['其他管点数量(个)'].sum())} 个")
            print(f"    管点合计: {int(region_data['管点总数(个)'].sum())} 个")
            
            if not df_region_diameter.empty:
                region_diameter = df_region_diameter[df_region_diameter['区域'] == region]
                if len(region_diameter) > 0:
                    print(f"  📏 管径统计:")
                    for _, d_row in region_diameter.iterrows():
                        print(f"    {d_row['管径']}: {int(d_row['数量(段)'])} 段, {d_row['长度(米)']:.2f} 米")

    # 详细统计结果（按人员）
    print("\n" + "=" * 60)
    print("详细统计结果（按人员）：")
    print("=" * 60)
    for person in all_persons:
        person_data = df_detailed[df_detailed['人员'] == person]
        if len(person_data) > 0:
            print(f"\n👤 {person}")
            print(f"  📊 管线统计:")
            print(f"    雨水管: {int(person_data['雨水管数量(段)'].sum())} 段, {person_data['雨水管长度(米)'].sum():.2f} 米")
            print(f"    污水管: {int(person_data['污水管数量(段)'].sum())} 段, {person_data['污水管长度(米)'].sum():.2f} 米")
            print(f"    其他管线: {int(person_data['其他管线数量(段)'].sum())} 段, {person_data['其他管线长度(米)'].sum():.2f} 米")
            print(f"    管线合计: {int(person_data['管线总数(段)'].sum())} 段, {person_data['管线总长度(米)'].sum():.2f} 米")
            print(f"  📍 管点统计:")
            print(f"    雨水管点: {int(person_data['雨水管点数量(个)'].sum())} 个")
            print(f"    污水管点: {int(person_data['污水管点数量(个)'].sum())} 个")
            print(f"    其他管点: {int(person_data['其他管点数量(个)'].sum())} 个")
            print(f"    管点合计: {int(person_data['管点总数(个)'].sum())} 个")
            print(f"  📅 工作天数: {df_detailed[df_detailed['人员'] == person]['日期'].nunique()} 天")
            
            person_region_data = person_data.groupby('区域').agg({'管线总数(段)': 'sum', '管线总长度(米)': 'sum'}).reset_index()
            if len(person_region_data) > 0:
                print(f"  🗺️  区域分布:")
                for _, row in person_region_data.iterrows():
                    print(f"    区域 {row['区域']}: {int(row['管线总数(段)'])} 段, {row['管线总长度(米)']:.2f} 米")
            
            if not df_person_diameter.empty:
                person_diameter = df_person_diameter[df_person_diameter['人员'] == person]
                if len(person_diameter) > 0:
                    print(f"  📏 管径统计:")
                    for _, d_row in person_diameter.iterrows():
                        print(f"    {d_row['管径']}: {int(d_row['数量(段)'])} 段, {d_row['长度(米)']:.2f} 米")
                        
    # 每日指定日期简报打印（请修改为你需要看的那一天）
    print_daily_report_by_person(df_detailed, '2026-06-24', '测绘排查')


if __name__ == "__main__":
    start_time = datetime.now()
    main()
    print("\n" + "\n" + "=" * 60)
    print("统计完成！")
    print("=" * 60)