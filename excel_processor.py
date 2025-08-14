import pandas as pd
from datetime import datetime, time
import argparse

def parse_time_ranges(time_ranges_str):
    """解析时间段字符串"""
    ranges = []
    for range_str in time_ranges_str.split(';'):
        range_str = range_str.strip()
        if range_str:
            start_str, end_str = range_str.split('-')
            start_time = datetime.strptime(start_str.strip(), '%H:%M').time()
            end_time = datetime.strptime(end_str.strip(), '%H:%M').time()
            ranges.append((start_time, end_time))
    return ranges

def is_in_time_range(check_time, start_time, end_time):
    """检查时间是否在指定时间段内"""
    if start_time <= end_time:
        # 正常时间段，如 11:20-12:30
        if start_time <= check_time <= end_time:
            return True
    else:
        # 跨午夜时间段，如 23:00-00:00
        if check_time >= start_time or check_time <= end_time:
            return True
    return False

def get_time_range_index(check_time, time_ranges):
    """获取时间所属的时间段索引"""
    for i, (start_time, end_time) in enumerate(time_ranges):
        if is_in_time_range(check_time, start_time, end_time):
            return i
    return -1

def format_time_range(start_time, end_time):
    """格式化时间段为字符串"""
    return f"{start_time.strftime('%H:%M')}-{end_time.strftime('%H:%M')}"

def process_excel(input_file, output_file, time_ranges_str=None):
    """处理Excel文件"""
    
    # 默认时间段
    default_ranges = "11:20-12:30;16:20-17:30;07:00-08:00;23:00-00:30"
    if time_ranges_str is None:
        time_ranges_str = default_ranges
    
    time_ranges = parse_time_ranges(time_ranges_str)
    
    # 读取Excel文件
    df = None
    encodings = ['gb18030', 'gbk', 'gb2312', 'utf-8']
    
    for encoding in encodings:
        try:
            if input_file.endswith(('.xls', '.xlsx')):
                df = pd.read_excel(input_file)
            else:
                # 如果是CSV文件，尝试不同编码
                df = pd.read_csv(input_file, encoding=encoding)
            break  # 如果成功读取，跳出循环
        except Exception as e:
            if encoding == encodings[-1]:  # 如果是最后一个编码尝试
                raise Exception(f"无法读取文件，请检查文件格式或编码: {str(e)}")
            continue
    
    # 检查是否需要跳过第一行
    if str(df.columns[0]).startswith('出入记录报表统计'):
        try:
            if input_file.endswith('.xls') or input_file.endswith('.xlsx'):
                df = pd.read_excel(input_file, skiprows=1)
            else:
                # 尝试不同编码
                for encoding in encodings:
                    try:
                        df = pd.read_csv(input_file, skiprows=1, encoding=encoding)
                        break
                    except:
                        continue
            df.columns = ['姓名', '设备', '部门', '日期', '时间', '通行标签', '识别类型', '权限类型', '用户ID', '工号']
        except Exception as e:
            raise Exception(f"处理第一行时出错: {str(e)}")
    
    print(f"原始数据行数: {len(df)}")
    
    # 转换时间列 - 使用字符串格式处理
    df['时间_str'] = df['时间'].astype(str)
    df['时间'] = pd.to_datetime(df['时间_str'], format='%H:%M:%S')
    df['日期'] = pd.to_datetime(df['日期']).dt.date
    
    # 为每条记录标记所属的时间段
    def get_time_range_idx(time_str):
        try:
            t = datetime.strptime(time_str, '%H:%M:%S').time()
            return get_time_range_index(t, time_ranges)
        except:
            return -1
    
    df['时间段索引'] = df['时间_str'].apply(get_time_range_idx)
    
    # 过滤掉不在任何时间段内的记录
    filtered_df = df[df['时间段索引'] >= 0].copy()
    print(f"时间段内记录数: {len(filtered_df)}")
    
    # 添加时间段描述列
    def get_time_range_str(idx):
        if idx >= 0 and idx < len(time_ranges):
            start, end = time_ranges[idx]
            return format_time_range(start, end)
        return ""
    
    filtered_df['时间段'] = filtered_df['时间段索引'].apply(get_time_range_str)
    
    # 按姓名、日期和时间段索引分组，计算每组的记录数
    count_df = filtered_df.groupby(['姓名', '日期', '时间段索引', '时间段']).size().reset_index(name='重复次数')
    
    # 为每个姓名+日期+时间段组合保留最晚的一条记录
    def keep_latest_record(group):
        return group.loc[group['时间'].idxmax()]
    
    result_records = []
    
    # 按姓名和日期分组
    for (name, date), group in filtered_df.groupby(['姓名', '日期']):
        # 对于每个时间段，选择一条记录
        for range_idx in range(len(time_ranges)):
            range_records = group[group['时间段索引'] == range_idx]
            if not range_records.empty:
                # 保留该时间段内最晚的一条记录
                latest_record = keep_latest_record(range_records)
                result_records.append(latest_record)
    
    # 创建结果DataFrame
    if result_records:
        result_df = pd.DataFrame(result_records)
        
        # 合并重复次数
        result_df = result_df.merge(
            count_df, 
            on=['姓名', '日期', '时间段索引', '时间段'], 
            how='left'
        )
        
        # 删除辅助列
        result_df = result_df.drop(columns=['时间_str', '时间段索引'])
        
        # 重新排序列
        columns_order = ['姓名', '设备', '部门', '日期', '时间', '通行标签', '识别类型', '权限类型', '用户ID', '工号', '时间段', '重复次数']
        result_df = result_df[columns_order]
        
        # 转换回字符串格式
        result_df['日期'] = result_df['日期'].astype(str)
        # 修改时间格式，只保留时分秒部分 (HH:MM:SS)
        result_df['时间'] = result_df['时间'].dt.strftime('%H:%M:%S')
        
        # 保存结果
        result_df.to_excel(output_file, index=False, engine='openpyxl')
        
        print(f"处理完成，结果已保存到: {output_file}")
        print(f"最终记录数: {len(result_df)}")
        
        return result_df
    else:
        print("没有找到符合条件的记录")
        empty_df = pd.DataFrame(columns=['姓名', '设备', '部门', '日期', '时间', '通行标签', '识别类型', '权限类型', '用户ID', '工号', '时间段', '重复次数'])
        empty_df.to_excel(output_file, index=False, engine='openpyxl')
        return empty_df

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description='Excel出入记录统计工具')
    parser.add_argument('input', help='输入文件路径')
    parser.add_argument('-o', '--output', default='processed_output.xls', help='输出文件路径')
    parser.add_argument('-t', '--time-ranges', help='自定义时间段，格式: "HH:MM-HH:MM;HH:MM-HH:MM"')
    
    args = parser.parse_args()
    
    process_excel(args.input, args.output, args.time_ranges)