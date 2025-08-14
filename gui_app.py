import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
import sys
import threading
import queue
import logging
from datetime import datetime
from excel_processor import process_excel
from config_manager import ConfigManager

# 修正tkinterdnd2的导入
try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
    TKDND_AVAILABLE = True
except ImportError:
    # 如果没有安装tkinterdnd2，使用普通tkinter
    TKDND_AVAILABLE = False

class ExcelProcessorGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel 出入记录统计工具 V1.1")
        self.root.geometry("800x600")
        self.root.minsize(700, 500)
        
        # 加载配置
        self.config_manager = ConfigManager()
        
        # 设置图标
        self.set_icon()
        
        # 配置样式
        self.setup_styles()
        
        # 变量
        self.input_file = tk.StringVar()
        self.output_file = tk.StringVar()
        self.time_ranges = tk.StringVar(value=self.config_manager.get_time_ranges())
        self.is_processing = False
        
        # 日志队列
        self.log_queue = queue.Queue()
        
        # 创建界面
        self.create_widgets()
        
        # 启动日志更新
        self.root.after(100, self.update_log_display)
        
    def set_icon(self):
        try:
            if os.path.exists("icon.ico"):
                self.root.iconbitmap("icon.ico")
        except:
            pass
    
    def setup_styles(self):
        style = ttk.Style()
        style.theme_use('clam')
        
        # 配置颜色方案
        self.colors = {
            'bg': '#f0f0f0',
            'primary': '#2196F3',
            'secondary': '#FFC107',
            'success': '#4CAF50',
            'danger': '#f44336',
            'text': '#212121',
            'light': '#ffffff',
            'border': '#e0e0e0'
        }
        
        # 配置样式
        style.configure('TFrame', background=self.colors['bg'])
        style.configure('TLabelframe', background=self.colors['bg'])
        style.configure('TLabelframe.Label', background=self.colors['bg'], foreground=self.colors['text'])
        style.configure('TButton', background=self.colors['primary'], foreground='white', borderwidth=1)
        style.map('TButton', background=[('active', '#1976D2')])
        style.configure('TEntry', fieldbackground='white', background='white')
        style.configure('TText', background='white')
        
    def create_widgets(self):
        # 主容器
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # 配置权重
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        
        # 文件选择区域
        self.create_file_frame(main_frame)
        
        # 时间段配置区域
        self.create_time_frame(main_frame)
        
        # 处理按钮
        self.create_process_frame(main_frame)
        
        # 日志区域
        self.create_log_frame(main_frame)
        
    def create_file_frame(self, parent):
        file_frame = ttk.LabelFrame(parent, text="文件选择", padding="10")
        file_frame.grid(row=0, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))
        file_frame.columnconfigure(1, weight=1)
        
        # 输入文件
        ttk.Label(file_frame, text="输入文件:").grid(row=0, column=0, sticky=tk.W, padx=(0, 5))
        input_entry = ttk.Entry(file_frame, textvariable=self.input_file, width=50)
        input_entry.grid(row=0, column=1, sticky=(tk.W, tk.E), padx=(0, 5))
        ttk.Button(file_frame, text="浏览", command=self.browse_input).grid(row=0, column=2)
        
        # 输出文件
        ttk.Label(file_frame, text="输出文件:").grid(row=1, column=0, sticky=tk.W, padx=(0, 5), pady=(5, 0))
        output_entry = ttk.Entry(file_frame, textvariable=self.output_file, width=50)
        output_entry.grid(row=1, column=1, sticky=(tk.W, tk.E), padx=(0, 5), pady=(5, 0))
        ttk.Button(file_frame, text="浏览", command=self.browse_output).grid(row=1, column=2, pady=(5, 0))
        
        # 拖放支持（仅在tkinterdnd2可用时启用）
        if TKDND_AVAILABLE:
            # 为输入框注册拖放
            input_entry.drop_target_register(DND_FILES)
            input_entry.dnd_bind('<<Drop>>', self.on_drop)
            
            # 为整个窗口注册拖放
            self.root.drop_target_register(DND_FILES)
            self.root.dnd_bind('<<Drop>>', self.on_drop)
            
            # 添加拖放提示
            drop_label = ttk.Label(file_frame, text="可直接拖放文件到此处", 
                                  font=('Arial', 8), foreground='gray')
            drop_label.grid(row=2, column=0, columnspan=3, sticky=tk.W, pady=(2, 0))
        
    def create_time_frame(self, parent):
        time_frame = ttk.LabelFrame(parent, text="时间段配置", padding="10")
        time_frame.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(0, 10))
        time_frame.columnconfigure(0, weight=1)
        
        time_text = ttk.Entry(time_frame, textvariable=self.time_ranges, width=80)
        time_text.grid(row=0, column=0, sticky=(tk.W, tk.E), padx=(0, 5))
        
        save_btn = ttk.Button(time_frame, text="保存配置", command=self.save_time_ranges)
        save_btn.grid(row=0, column=1, padx=(5, 0))
        
        help_label = ttk.Label(time_frame, text="格式: HH:MM-HH:MM;HH:MM-HH:MM (支持跨午夜)", 
                              font=('Arial', 8), foreground='gray')
        help_label.grid(row=1, column=0, sticky=tk.W, pady=(2, 0))
        
    def save_time_ranges(self):
        """保存时间段配置"""
        try:
            time_ranges_str = self.time_ranges.get()
            self.config_manager.set_time_ranges(time_ranges_str)
            messagebox.showinfo("成功", "时间段配置已保存")
            self.logger.info("时间段配置已保存")
        except Exception as e:
            messagebox.showerror("错误", f"保存配置失败: {str(e)}")
            self.logger.error(f"保存配置失败: {str(e)}")
    
    def create_process_frame(self, parent):
        process_frame = ttk.Frame(parent)
        process_frame.grid(row=2, column=0, columnspan=2, pady=(0, 10))
        
        self.process_btn = ttk.Button(process_frame, text="开始处理", command=self.start_processing)
        self.process_btn.pack(side=tk.LEFT, padx=(0, 10))
        
        self.progress = ttk.Progressbar(process_frame, mode='indeterminate', length=200)
        self.progress.pack(side=tk.LEFT, padx=(0, 10))
        
        self.status_label = ttk.Label(process_frame, text="就绪")
        self.status_label.pack(side=tk.LEFT)
        
    def create_log_frame(self, parent):
        log_frame = ttk.LabelFrame(parent, text="处理日志", padding="10")
        log_frame.grid(row=3, column=0, columnspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 0))
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)
        parent.rowconfigure(3, weight=1)
        
        # 创建文本框和滚动条
        self.log_text = tk.Text(log_frame, height=15, width=80, wrap=tk.WORD)
        scrollbar = ttk.Scrollbar(log_frame, orient=tk.VERTICAL, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=scrollbar.set)
        
        self.log_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
        
        # 配置日志
        self.setup_logging()
    
    def setup_logging(self):
        # 创建自定义日志处理器
        class TextHandler(logging.Handler):
            def __init__(self, text_widget, queue):
                super().__init__()
                self.text_widget = text_widget
                self.queue = queue
                
            def emit(self, record):
                msg = self.format(record)
                self.queue.put(msg)
        
        # 配置日志
        self.logger = logging.getLogger('excel_processor')
        self.logger.setLevel(logging.INFO)
        
        # 创建格式器
        formatter = logging.Formatter('%(asctime)s - %(levelname)s - %(message)s')
        
        # 添加文本处理器
        text_handler = TextHandler(self.log_text, self.log_queue)
        text_handler.setFormatter(formatter)
        self.logger.addHandler(text_handler)
        
        # 添加控制台处理器
        console_handler = logging.StreamHandler()
        console_handler.setFormatter(formatter)
        self.logger.addHandler(console_handler)
    
    def update_log_display(self):
        try:
            while True:
                msg = self.log_queue.get_nowait()
                self.log_text.insert(tk.END, msg + '\n')
                self.log_text.see(tk.END)
        except queue.Empty:
            pass
        finally:
            self.root.after(100, self.update_log_display)
    
    def browse_input(self):
        filename = filedialog.askopenfilename(
            title="选择输入文件",
            filetypes=[("Excel files", "*.xls *.xlsx"), ("CSV files", "*.csv"), ("All files", "*.*")]
        )
        if filename:
            self.input_file.set(filename)
            # 自动生成输出文件名
            base_name = os.path.splitext(filename)[0]
            self.output_file.set(f"{base_name}_统计结果.xls")
    
    def browse_output(self):
        filename = filedialog.asksaveasfilename(
            title="选择输出文件",
            defaultextension=".xls",
            filetypes=[("Excel files", "*.xls"), ("All files", "*.*")]
        )
        if filename:
            self.output_file.set(filename)
    
    def on_drop(self, event):
        """处理文件拖放"""
        if TKDND_AVAILABLE:
            try:
                # 获取拖放的文件路径
                files = self.root.tk.splitlist(event.data)
                if files:
                    file_path = files[0]
                    # 移除可能的引号
                    if file_path.startswith('"') and file_path.endswith('"'):
                        file_path = file_path[1:-1]
                    
                    # 检查文件类型
                    if file_path.lower().endswith(('.xls', '.xlsx', '.csv')):
                        self.input_file.set(file_path)
                        base_name = os.path.splitext(file_path)[0]
                        self.output_file.set(f"{base_name}_统计结果.xls")
                        self.logger.info(f"拖入文件: {file_path}")
                    else:
                        messagebox.showerror("错误", "请拖入 Excel 或 CSV 文件")
                        self.logger.warning(f"拖入了不支持的文件类型: {file_path}")
            except Exception as e:
                self.logger.error(f"处理拖放文件时出错: {str(e)}")
                messagebox.showerror("错误", f"处理拖放文件时出错: {str(e)}")
    
    def start_processing(self):
        if not self.input_file.get():
            messagebox.showerror("错误", "请选择输入文件")
            return
        
        if not self.output_file.get():
            messagebox.showerror("错误", "请选择输出文件")
            return
        
        if self.is_processing:
            messagebox.showwarning("警告", "处理正在进行中...")
            return
        
        self.is_processing = True
        self.process_btn.configure(text="处理中...", state='disabled')
        self.progress.start()
        self.status_label.configure(text="处理中...")
        
        # 在后台线程中处理
        thread = threading.Thread(target=self.process_file)
        thread.daemon = True
        thread.start()
    
    def process_file(self):
        try:
            self.logger.info("开始处理文件...")
            self.logger.info(f"输入文件: {self.input_file.get()}")
            self.logger.info(f"输出文件: {self.output_file.get()}")
            self.logger.info(f"时间段: {self.time_ranges.get()}")
            
            result = process_excel(
                self.input_file.get(), 
                self.output_file.get(), 
                self.time_ranges.get()
            )
            
            self.logger.info(f"处理完成！共处理 {len(result)} 条记录")
            self.logger.info(f"结果已保存到: {self.output_file.get()}")
            
            self.root.after(0, self.process_complete, True)
            
        except Exception as e:
            self.logger.error(f"处理失败: {str(e)}")
            self.root.after(0, self.process_complete, False, str(e))
    
    def process_complete(self, success, error_msg=None):
        self.is_processing = False
        self.progress.stop()
        self.process_btn.configure(text="开始处理", state='normal')
        
        if success:
            self.status_label.configure(text="处理完成", foreground=self.colors['success'])
            messagebox.showinfo("成功", "文件处理完成！")
        else:
            self.status_label.configure(text="处理失败", foreground=self.colors['danger'])
            messagebox.showerror("错误", f"处理失败:\n{error_msg}")

def main():
    # 根据是否安装了tkinterdnd2来创建适当的根窗口
    if TKDND_AVAILABLE:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()
    
    app = ExcelProcessorGUI(root)
    root.mainloop()

if __name__ == "__main__":
    main()