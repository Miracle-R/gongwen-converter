"""
公文格式转换工具 - 图形界面版本
"""

import os
import sys
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from pathlib import Path

# 添加当前目录到模块搜索路径
if getattr(sys, 'frozen', False):
    BASE_DIR = sys._MEIPASS
else:
    BASE_DIR = str(Path(__file__).parent)
sys.path.insert(0, BASE_DIR)

from 文档提取器 import extract_text, get_supported_extensions
from 公文格式化器 import convert_to_gongwen


# 颜色主题
COLORS = {
    'bg': '#F5F7FA',           # 背景色
    'card': '#FFFFFF',         # 卡片背景
    'primary': '#4A90D9',      # 主色调
    'primary_hover': '#357ABD', # 主色调悬停
    'success': '#52C41A',      # 成功
    'error': '#FF4D4F',        # 错误
    'text': '#333333',         # 主文字
    'text_secondary': '#888888', # 次要文字
    'border': '#E8E8E8',       # 边框
    'input_bg': '#FAFAFA',     # 输入框背景
}


class GongwenConverterApp:
    def __init__(self, root):
        self.root = root
        self.root.title('公文格式转换工具')
        self.root.geometry('680x520')
        self.root.resizable(False, False)
        self.root.configure(bg=COLORS['bg'])

        # 居中显示
        self.center_window()

        # 变量
        self.input_path = tk.StringVar()
        self.output_path = tk.StringVar()
        self.title_text = tk.StringVar()
        self.is_batch = tk.BooleanVar(value=False)
        self.is_converting = False

        # 创建界面
        self.create_widgets()

    def center_window(self):
        """窗口居中"""
        self.root.update_idletasks()
        w = 680
        h = 520
        x = (self.root.winfo_screenwidth() // 2) - (w // 2)
        y = (self.root.winfo_screenheight() // 2) - (h // 2)
        self.root.geometry(f'{w}x{h}+{x}+{y}')

    def create_widgets(self):
        """创建界面组件"""
        # 主容器
        main_frame = tk.Frame(self.root, bg=COLORS['bg'])
        main_frame.pack(fill=tk.BOTH, expand=True, padx=24, pady=20)

        # 标题
        header_frame = tk.Frame(main_frame, bg=COLORS['bg'])
        header_frame.pack(fill=tk.X, pady=(0, 20))

        tk.Label(
            header_frame,
            text='公文格式转换工具',
            font=('Microsoft YaHei UI', 20, 'bold'),
            fg=COLORS['text'],
            bg=COLORS['bg']
        ).pack(side=tk.LEFT)

        tk.Label(
            header_frame,
            text='国家标准公文格式',
            font=('Microsoft YaHei UI', 10),
            fg=COLORS['text_secondary'],
            bg=COLORS['bg']
        ).pack(side=tk.LEFT, padx=(12, 0), pady=(8, 0))

        # 卡片容器
        card = tk.Frame(main_frame, bg=COLORS['card'], highlightbackground=COLORS['border'],
                       highlightthickness=1)
        card.pack(fill=tk.X, pady=(0, 16))

        card_inner = tk.Frame(card, bg=COLORS['card'])
        card_inner.pack(fill=tk.X, padx=24, pady=20)

        # 转换模式
        mode_frame = tk.Frame(card_inner, bg=COLORS['card'])
        mode_frame.pack(fill=tk.X, pady=(0, 16))

        tk.Label(
            mode_frame,
            text='转换模式',
            font=('Microsoft YaHei UI', 10, 'bold'),
            fg=COLORS['text'],
            bg=COLORS['card'],
            width=10,
            anchor='e'
        ).pack(side=tk.LEFT)

        # 单选按钮样式
        style = ttk.Style()
        style.configure('Custom.TRadiobutton',
                       background=COLORS['card'],
                       font=('Microsoft YaHei UI', 10))

        ttk.Radiobutton(
            mode_frame,
            text='单文件转换',
            variable=self.is_batch,
            value=False,
            style='Custom.TRadiobutton',
            command=self.on_mode_change
        ).pack(side=tk.LEFT, padx=(20, 30))

        ttk.Radiobutton(
            mode_frame,
            text='批量转换文件夹',
            variable=self.is_batch,
            value=True,
            style='Custom.TRadiobutton',
            command=self.on_mode_change
        ).pack(side=tk.LEFT)

        # 输入路径
        self.create_path_row(card_inner, '输入路径', self.input_path, self.browse_input, 'input')

        # 输出路径
        self.create_path_row(card_inner, '输出路径', self.output_path, self.browse_output, 'output')

        # 公文标题
        title_frame = tk.Frame(card_inner, bg=COLORS['card'])
        title_frame.pack(fill=tk.X, pady=(16, 0))

        tk.Label(
            title_frame,
            text='公文标题',
            font=('Microsoft YaHei UI', 10, 'bold'),
            fg=COLORS['text'],
            bg=COLORS['card'],
            width=10,
            anchor='e'
        ).pack(side=tk.LEFT)

        title_entry = tk.Entry(
            title_frame,
            textvariable=self.title_text,
            font=('Microsoft YaHei UI', 10),
            bg=COLORS['input_bg'],
            fg=COLORS['text'],
            relief=tk.SOLID,
            borderwidth=1,
            highlightthickness=0
        )
        title_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(20, 0), ipady=6)

        tk.Label(
            title_frame,
            text='选填，不填则使用文件首行',
            font=('Microsoft YaHei UI', 9),
            fg=COLORS['text_secondary'],
            bg=COLORS['card']
        ).pack(side=tk.LEFT, padx=(8, 0))

        # 转换按钮
        btn_frame = tk.Frame(main_frame, bg=COLORS['bg'])
        btn_frame.pack(fill=tk.X, pady=(0, 16))

        self.convert_btn = tk.Button(
            btn_frame,
            text='开始转换',
            font=('Microsoft YaHei UI', 12, 'bold'),
            fg='white',
            bg=COLORS['primary'],
            activebackground=COLORS['primary_hover'],
            activeforeground='white',
            relief=tk.FLAT,
            cursor='hand2',
            command=self.start_convert,
            width=20,
            height=2
        )
        self.convert_btn.pack()

        # 悬停效果
        self.convert_btn.bind('<Enter>', lambda e: self.convert_btn.configure(bg=COLORS['primary_hover']))
        self.convert_btn.bind('<Leave>', lambda e: self.convert_btn.configure(bg=COLORS['primary']))

        # 日志区域
        log_frame = tk.Frame(main_frame, bg=COLORS['bg'])
        log_frame.pack(fill=tk.BOTH, expand=True)

        tk.Label(
            log_frame,
            text='转换日志',
            font=('Microsoft YaHei UI', 10, 'bold'),
            fg=COLORS['text'],
            bg=COLORS['bg'],
            anchor='w'
        ).pack(fill=tk.X, pady=(0, 6))

        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            font=('Consolas', 9),
            bg='#2D2D2D',
            fg='#CCCCCC',
            relief=tk.FLAT,
            borderwidth=0,
            highlightthickness=0,
            state=tk.DISABLED,
            height=8
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)

        # 配置日志标签
        self.log_text.tag_configure('success', foreground='#52C41A')
        self.log_text.tag_configure('error', foreground='#FF4D4F')
        self.log_text.tag_configure('info', foreground='#4A90D9')

        # 支持格式提示
        tip_frame = tk.Frame(main_frame, bg=COLORS['bg'])
        tip_frame.pack(fill=tk.X, pady=(8, 0))

        tk.Label(
            tip_frame,
            text='支持格式：TXT / DOCX / XLSX / PPTX / WPS / 图片(OCR)',
            font=('Microsoft YaHei UI', 9),
            fg=COLORS['text_secondary'],
            bg=COLORS['bg']
        ).pack()

    def create_path_row(self, parent, label, variable, browse_cmd, row_type):
        """创建路径选择行"""
        frame = tk.Frame(parent, bg=COLORS['card'])
        pady_val = (16, 0) if row_type == 'output' else (0, 0)
        frame.pack(fill=tk.X, pady=pady_val)

        tk.Label(
            frame,
            text=label,
            font=('Microsoft YaHei UI', 10, 'bold'),
            fg=COLORS['text'],
            bg=COLORS['card'],
            width=10,
            anchor='e'
        ).pack(side=tk.LEFT)

        entry = tk.Entry(
            frame,
            textvariable=variable,
            font=('Microsoft YaHei UI', 10),
            bg=COLORS['input_bg'],
            fg=COLORS['text'],
            relief=tk.SOLID,
            borderwidth=1,
            highlightthickness=0,
            state='readonly'
        )
        entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(20, 12), ipady=6)

        btn = tk.Button(
            frame,
            text='选择',
            font=('Microsoft YaHei UI', 9),
            fg=COLORS['text'],
            bg=COLORS['border'],
            activebackground='#D0D0D0',
            relief=tk.FLAT,
            cursor='hand2',
            command=browse_cmd,
            padx=16
        )
        btn.pack(side=tk.LEFT)

    def on_mode_change(self):
        """切换模式时清空路径"""
        self.input_path.set('')
        self.output_path.set('')

    def browse_input(self):
        """选择输入"""
        if self.is_batch.get():
            path = filedialog.askdirectory(title='选择输入文件夹')
        else:
            path = filedialog.askopenfilename(
                title='选择输入文件',
                filetypes=[
                    ('所有支持格式', ' '.join(f'*{ext}' for ext in get_supported_extensions())),
                    ('所有文件', '*.*')
                ]
            )
        if path:
            self.input_path.set(path)

    def browse_output(self):
        """选择输出"""
        if self.is_batch.get():
            path = filedialog.askdirectory(title='选择输出文件夹')
        else:
            path = filedialog.asksaveasfilename(
                title='保存文件',
                defaultextension='.docx',
                filetypes=[('Word文档', '*.docx')]
            )
        if path:
            self.output_path.set(path)

    def log(self, message, tag='info'):
        """添加日志"""
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, message + '\n', tag)
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def clear_log(self):
        """清空日志"""
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.delete(1.0, tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def start_convert(self):
        """开始转换"""
        # 验证输入
        if not self.input_path.get():
            messagebox.showwarning('提示', '请选择输入路径')
            return
        if not self.output_path.get():
            messagebox.showwarning('提示', '请选择输出路径')
            return
        if not os.path.exists(self.input_path.get()):
            messagebox.showerror('错误', '输入路径不存在')
            return

        if self.is_converting:
            return

        self.is_converting = True
        self.convert_btn.configure(state=tk.DISABLED, text='转换中...', bg=COLORS['text_secondary'])
        self.clear_log()

        # 在新线程中执行转换
        thread = threading.Thread(target=self.do_convert, daemon=True)
        thread.start()

    def do_convert(self):
        """执行转换（在后台线程）"""
        try:
            input_path = self.input_path.get()
            output_path = self.output_path.get()
            title = self.title_text.get().strip() or None

            if self.is_batch.get():
                self.convert_batch(input_path, output_path, title)
            else:
                self.convert_single(input_path, output_path, title)
        except Exception as e:
            self.root.after(0, lambda: self.log(f'错误: {str(e)}', 'error'))
        finally:
            self.root.after(0, self.convert_done)

    def convert_single(self, input_file, output_file, title):
        """转换单文件"""
        self.root.after(0, lambda: self.log(f'正在转换: {os.path.basename(input_file)}', 'info'))

        # 确保输出目录存在
        os.makedirs(os.path.dirname(os.path.abspath(output_file)), exist_ok=True)

        lines = extract_text(input_file)
        convert_to_gongwen(lines, output_file, title)

        self.root.after(0, lambda: self.log(f'转换成功: {os.path.basename(output_file)}', 'success'))

    def convert_batch(self, input_dir, output_dir, title):
        """批量转换"""
        from 文档提取器 import get_supported_extensions

        os.makedirs(output_dir, exist_ok=True)
        supported_exts = get_supported_extensions()

        total = 0
        success = 0
        failed = 0

        self.root.after(0, lambda: self.log(f'开始扫描: {input_dir}', 'info'))

        for root, dirs, files in os.walk(input_dir):
            for filename in files:
                ext = Path(filename).suffix.lower()
                if ext in supported_exts:
                    total += 1
                    input_path = os.path.join(root, filename)
                    stem = Path(filename).stem
                    output_filename = f"{stem}_公文.docx"
                    output_path = os.path.join(output_dir, output_filename)

                    try:
                        self.root.after(0, lambda f=filename: self.log(f'正在转换: {f}', 'info'))
                        lines = extract_text(input_path)
                        convert_to_gongwen(lines, output_path, title)
                        success += 1
                        self.root.after(0, lambda f=output_filename: self.log(f'成功: {f}', 'success'))
                    except Exception as e:
                        failed += 1
                        self.root.after(0, lambda f=filename, e=str(e): self.log(f'失败 {f}: {e}', 'error'))

        self.root.after(0, lambda: self.log(f'\n转换完成: 共{total}个, 成功{success}个, 失败{failed}个', 'info'))

    def convert_done(self):
        """转换完成"""
        self.is_converting = False
        self.convert_btn.configure(state=tk.NORMAL, text='开始转换', bg=COLORS['primary'])


def main():
    root = tk.Tk()
    app = GongwenConverterApp(root)
    root.mainloop()


if __name__ == '__main__':
    main()
