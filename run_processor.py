from excel_processor import process_excel
from config_manager import ConfigManager
import sys
import os

def main():
    # 加载配置
    config = ConfigManager()
    
    # 检查命令行参数
    if len(sys.argv) < 2:
        print("用法: python run_processor.py <输入文件> [输出文件]")
        return
    
    # 获取输入文件
    input_file = sys.argv[1]
    
    # 获取输出文件（如果提供）
    if len(sys.argv) > 2:
        output_file = sys.argv[2]
    else:
        # 自动生成输出文件名
        base_name = os.path.splitext(input_file)[0]
        output_file = f"{base_name}_统计结果.xls"
    
    # 获取时间段配置
    time_ranges = config.get_time_ranges()
    
    print(f"输入文件: {input_file}")
    print(f"输出文件: {output_file}")
    print(f"时间段配置: {time_ranges}")
    
    # 处理文件
    result = process_excel(input_file, output_file, time_ranges)
    
    print("\n处理结果预览：")
    print(result.head())
    print(f"\n共处理了 {len(result)} 条记录")

if __name__ == "__main__":
    main()