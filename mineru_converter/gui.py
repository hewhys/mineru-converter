"""
MineRU结果转换器 - GUI界面
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import os
import sys
from pathlib import Path

# 添加项目根目录到路径
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from loguru import logger
from main import MinerUConverter


class MinerUConverterGUI:
    """MineRU转换器GUI类"""

    def __init__(self, root):
        """
        初始化GUI

        Args:
            root: Tkinter根窗口
        """
        self.root = root
        self.root.title("MineRU结果转换器 - JSON转Word/PPT")
        self.root.geometry("900x700")
        self.root.minsize(800, 600)

        # 配置样式
        self.setup_styles()

        # 创建界面
        self.create_widgets()

        # 初始化转换器
        self.converter = None

        # 配置日志
        self.setup_logging()

    def setup_styles(self):
        """配置界面样式"""
        style = ttk.Style()
        style.theme_use('clam')

        # 自定义样式
        style.configure('TButton', font=('微软雅黑', 10))
        style.configure('TLabel', font=('微软雅黑', 10))
        style.configure('Header.TLabel', font=('微软雅黑', 14, 'bold'))
        style.configure('TCheckbutton', font=('微软雅黑', 10))

    def setup_logging(self):
        """配置日志输出到界面"""
        class GUILogHandler:
            def __init__(self, text_widget):
                self.text_widget = text_widget

            def write(self, message):
                if message.strip():
                    self.text_widget.insert(tk.END, message)
                    self.text_widget.see(tk.END)

            def flush(self):
                pass

        self.log_handler = GUILogHandler(self.log_text)
        logger.remove()
        logger.add(self.log_handler, level="INFO")

    def create_widgets(self):
        """创建界面组件"""
        # 主容器
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 标题
        title_frame = ttk.Frame(main_frame)
        title_frame.pack(fill=tk.X, pady=(0, 20))

        title_label = ttk.Label(
            title_frame,
            text="MineRU结果转换器",
            style='Header.TLabel'
        )
        title_label.pack()

        subtitle_label = ttk.Label(
            title_frame,
            text="将MinerU输出的JSON文件转换为Word和PPT文档"
        )
        subtitle_label.pack()

        # 文件选择区域
        file_frame = ttk.LabelFrame(main_frame, text="文件选择", padding="15")
        file_frame.pack(fill=tk.X, pady=(0, 15))

        # JSON文件
        json_frame = ttk.Frame(file_frame)
        json_frame.pack(fill=tk.X, pady=5)

        ttk.Label(json_frame, text="JSON文件:").pack(side=tk.LEFT)

        self.json_path = tk.StringVar()
        json_entry = ttk.Entry(
            json_frame,
            textvariable=self.json_path,
            width=50
        )
        json_entry.pack(side=tk.LEFT, padx=(10, 10), fill=tk.X, expand=True)

        browse_btn = ttk.Button(
            json_frame,
            text="浏览...",
            command=self.browse_json_file
        )
        browse_btn.pack(side=tk.RIGHT)

        # 输出目录
        output_frame = ttk.Frame(file_frame)
        output_frame.pack(fill=tk.X, pady=5)

        ttk.Label(output_frame, text="输出目录:").pack(side=tk.LEFT)

        self.output_path = tk.StringVar()
        output_entry = ttk.Entry(
            output_frame,
            textvariable=self.output_path,
            width=50
        )
        output_entry.pack(side=tk.LEFT, padx=(10, 10), fill=tk.X, expand=True)

        browse_output_btn = ttk.Button(
            output_frame,
            text="浏览...",
            command=self.browse_output_dir
        )
        browse_output_btn.pack(side=tk.RIGHT)

        # 选项区域
        option_frame = ttk.LabelFrame(main_frame, text="输出选项", padding="15")
        option_frame.pack(fill=tk.X, pady=(0, 15))

        # 输出格式
        format_frame = ttk.Frame(option_frame)
        format_frame.pack(fill=tk.X, pady=5)

        ttk.Label(format_frame, text="输出格式:").pack(side=tk.LEFT)

        self.convert_word = tk.BooleanVar(value=True)
        word_check = ttk.Checkbutton(
            format_frame,
            text="Word文档 (.docx)",
            variable=self.convert_word
        )
        word_check.pack(side=tk.LEFT, padx=(20, 0))

        self.convert_ppt = tk.BooleanVar(value=True)
        ppt_check = ttk.Checkbutton(
            format_frame,
            text="PPT演示文稿 (.pptx)",
            variable=self.convert_ppt
        )
        ppt_check.pack(side=tk.LEFT, padx=(20, 0))

        self.convert_summary = tk.BooleanVar(value=False)
        summary_check = ttk.Checkbutton(
            format_frame,
            text="摘要PPT",
            variable=self.convert_summary
        )
        summary_check.pack(side=tk.LEFT, padx=(20, 0))

        # 高级选项
        advanced_frame = ttk.Frame(option_frame)
        advanced_frame.pack(fill=tk.X, pady=5)

        ttk.Label(advanced_frame, text="高级选项:").pack(side=tk.LEFT)

        self.include_images = tk.BooleanVar(value=True)
        images_check = ttk.Checkbutton(
            advanced_frame,
            text="Word包含图片",
            variable=self.include_images
        )
        images_check.pack(side=tk.LEFT, padx=(20, 0))

        # PPT选项
        ppt_frame = ttk.Frame(option_frame)
        ppt_frame.pack(fill=tk.X, pady=5)

        ttk.Label(ppt_frame, text="PPT分页:").pack(side=tk.LEFT)

        self.slides_per_page = tk.IntVar(value=1)
        slides_combo = ttk.Combobox(
            ppt_frame,
            textvariable=self.slides_per_page,
            values=[1, 2, 3, 5],
            width=10,
            state="readonly"
        )
        slides_combo.pack(side=tk.LEFT, padx=(10, 5))
        ttk.Label(ppt_frame, text="页/张").pack(side=tk.LEFT)

        # 文档标题
        title_frame2 = ttk.Frame(option_frame)
        title_frame2.pack(fill=tk.X, pady=5)

        ttk.Label(title_frame2, text="文档标题:").pack(side=tk.LEFT)

        self.doc_title = tk.StringVar()
        title_entry = ttk.Entry(
            title_frame2,
            textvariable=self.doc_title,
            width=30
        )
        title_entry.pack(side=tk.LEFT, padx=(10, 0))

        # 按钮区域
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill=tk.X, pady=(0, 15))

        self.convert_btn = ttk.Button(
            button_frame,
            text="开始转换",
            command=self.start_conversion
        )
        self.convert_btn.pack(side=tk.LEFT, padx=(0, 10))

        clear_btn = ttk.Button(
            button_frame,
            text="清空日志",
            command=self.clear_log
        )
        clear_btn.pack(side=tk.LEFT)

        # 进度条
        progress_frame = ttk.Frame(main_frame)
        progress_frame.pack(fill=tk.X, pady=(0, 10))

        self.progress = ttk.Progressbar(
            progress_frame,
            mode='determinate',
            length=100
        )
        self.progress.pack(fill=tk.X)

        self.progress_label = ttk.Label(progress_frame, text="就绪")
        self.progress_label.pack(anchor=tk.W)

        # 日志区域
        log_frame = ttk.LabelFrame(main_frame, text="处理日志", padding="10")
        log_frame.pack(fill=tk.BOTH, expand=True)

        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            height=15,
            font=('Consolas', 9),
            bg='#f5f5f5'
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)

    def browse_json_file(self):
        """浏览选择JSON文件"""
        filetypes = [
            ("JSON文件", "*.json"),
            ("所有文件", "*.*")
        ]

        filename = filedialog.askopenfilename(
            title="选择MinerU输出JSON文件",
            filetypes=filetypes
        )

        if filename:
            self.json_path.set(filename)
            # 自动设置默认输出目录
            default_output = os.path.join(
                os.path.dirname(filename),
                "converted_" + os.path.splitext(os.path.basename(filename))[0]
            )
            self.output_path.set(default_output)

            # 自动提取标题
            self.doc_title.set(
                os.path.splitext(os.path.basename(filename))[0]
                .replace('_', ' ')
                .replace('-', ' ')
            )

    def browse_output_dir(self):
        """浏览选择输出目录"""
        directory = filedialog.askdirectory(
            title="选择输出目录"
        )

        if directory:
            self.output_path.set(directory)

    def start_conversion(self):
        """开始转换"""
        json_file = self.json_path.get()
        output_dir = self.output_path.get()

        # 验证输入
        if not json_file:
            messagebox.showwarning("警告", "请选择JSON文件")
            return

        if not os.path.exists(json_file):
            messagebox.showerror("错误", "JSON文件不存在")
            return

        if not output_dir:
            messagebox.showwarning("警告", "请选择输出目录")
            return

        # 验证转换选项
        if not (self.convert_word.get() or
                self.convert_ppt.get() or
                self.convert_summary.get()):
            messagebox.showwarning("警告", "请至少选择一个输出格式")
            return

        # 禁用按钮
        self.convert_btn.configure(state='disabled')
        self.progress['value'] = 0
        self.progress_label.config(text="正在初始化...")

        # 在后台线程中执行转换
        thread = threading.Thread(
            target=self._conversion_thread,
            args=(json_file, output_dir)
        )
        thread.daemon = True
        thread.start()

    def _conversion_thread(self, json_file: str, output_dir: str):
        """转换线程"""
        try:
            # 初始化转换器
            self.converter = MinerUConverter(output_dir)

            # 确定输出格式
            formats = []
            if self.convert_word.get():
                formats.append('word')
            if self.convert_ppt.get():
                formats.append('ppt')
            if self.convert_summary.get():
                formats.append('summary')

            # 更新UI
            self.root.after(0, lambda: self.progress_label.config(text="正在处理..."))
            self.root.after(0, lambda: self.progress.config(mode='indeterminate'))
            self.root.after(0, lambda: self.progress.start())

            # 执行转换
            results = self.converter.convert_all(
                json_file,
                formats=formats
            )

            # 更新UI
            self.root.after(0, self._conversion_complete, results)

        except Exception as e:
            logger.error(f"转换失败: {e}")
            self.root.after(0, self._conversion_error, str(e))

    def _conversion_complete(self, results: dict):
        """转换完成"""
        self.progress.stop()
        self.progress.config(mode='determinate')
        self.progress['value'] = 100
        self.convert_btn.configure(state='normal')

        # 显示结果
        message = "转换完成！\n\n生成的文件:\n"
        for fmt, path in results.items():
            if os.path.exists(str(path)):
                message += f"✓ {fmt.upper()}: {path}\n"
            else:
                message += f"✗ {fmt.upper()}: 失败\n"

        messagebox.showinfo("完成", message)
        self.progress_label.config(text="转换完成")

    def _conversion_error(self, error: str):
        """转换错误"""
        self.progress.stop()
        self.progress.config(mode='determinate')
        self.convert_btn.configure(state='normal')

        messagebox.showerror("错误", f"转换失败:\n{error}")
        self.progress_label.config(text="转换失败")

    def clear_log(self):
        """清空日志"""
        self.log_text.delete(1.0, tk.END)


def main():
    """GUI主函数"""
    root = tk.Tk()

    # 设置DPI感知（Windows）
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except:
        pass

    app = MinerUConverterGUI(root)
    root.mainloop()


if __name__ == "__main__":
    main()
