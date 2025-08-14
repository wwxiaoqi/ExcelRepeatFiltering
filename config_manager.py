import os
import configparser

class ConfigManager:
    def __init__(self, config_file='settings.ini'):
        self.config_file = config_file
        self.config = configparser.ConfigParser()
        self.load_config()
    
    def load_config(self):
        """加载配置文件，如果不存在则创建默认配置"""
        if os.path.exists(self.config_file):
            self.config.read(self.config_file, encoding='utf-8')
        
        # 确保必要的配置节点存在
        if 'TimeRanges' not in self.config:
            self.config['TimeRanges'] = {}
        
        # 设置默认值（如果不存在）
        time_ranges = self.config['TimeRanges']
        if 'ranges' not in time_ranges:
            time_ranges['ranges'] = "11:20-12:30;16:20-17:30;07:00-08:00;23:00-00:30"
        
        self.save_config()
    
    def save_config(self):
        """保存配置到文件"""
        with open(self.config_file, 'w', encoding='utf-8') as f:
            self.config.write(f)
    
    def get_time_ranges(self):
        """获取时间段配置"""
        return self.config['TimeRanges']['ranges']
    
    def set_time_ranges(self, time_ranges_str):
        """设置时间段配置"""
        self.config['TimeRanges']['ranges'] = time_ranges_str
        self.save_config() 