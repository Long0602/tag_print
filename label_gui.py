"""
备货标签打印 - 桌面界面版（可打包成 exe 双击运行）

功能：
  1. 选择标签预览文件（自动列出同目录 *.html，也可浏览其他位置）
  2. 查看标签数量与全部唯一码
  3. 设置每个标签打印份数（同一唯一码连续重复：001,001,002,002...）
  4. 一键生成 Excel 表格，可打开输出文件夹

用法：
    python label_gui.py                          # windows（tkinter 自带）
    /opt/homebrew/bin/python3.12 label_gui.py    # mac（需 brew install python-tk@3.12）

依赖：xlsxwriter pillow（与 export_labels_to_excel.py 相同）
"""
import os
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import export_labels_to_excel as core

APP_TITLE = '备货标签打印'
OUTPUT_NAME = '备货标签打印表.xlsx'
MAX_COPIES = 50


def app_dir():
    """程序所在目录（打包后为 exe 所在目录）。"""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def ui_font():
    if sys.platform == 'darwin':
        return 'PingFang SC'
    if sys.platform == 'win32':
        return 'Microsoft YaHei UI'
    return 'DejaVu Sans'


def open_folder(path):
    try:
        if sys.platform == 'win32':
            os.startfile(path)                      # noqa: S606
        elif sys.platform == 'darwin':
            subprocess.Popen(['open', path])
        else:
            subprocess.Popen(['xdg-open', path])
    except Exception:
        pass


class App:

    def __init__(self, root):
        self.root = root
        self.src = ''
        self.total = 0
        root.title(APP_TITLE)
        root.geometry('600x600')
        root.minsize(520, 520)

        self._setup_style()
        self._build_ui()
        self.scan_files()

    # ---------- 界面 ----------
    def _setup_style(self):
        font = ui_font()
        style = ttk.Style()
        try:
            style.theme_use('clam')
        except Exception:
            pass
        style.configure('.', font=(font, 12))
        style.configure('Title.TLabel', font=(font, 17, 'bold'))
        style.configure('Sub.TLabel', font=(font, 11), foreground='#888888')
        style.configure('Info.TLabel', font=(font, 12))
        style.configure('Ok.TLabel', font=(font, 12, 'bold'), foreground='#237804')
        style.configure('Err.TLabel', font=(font, 12, 'bold'), foreground='#cf1322')
        style.configure('Big.TButton', font=(font, 14, 'bold'), padding=10)

    def _build_ui(self):
        pad = {'padx': 18}
        main = ttk.Frame(self.root, padding=18)
        main.pack(fill='both', expand=True)

        # 标题
        ttk.Label(main, text=APP_TITLE, style='Title.TLabel').pack(anchor='w')
        ttk.Label(main, text='解析标签预览页面，生成 Excel 表格', style='Sub.TLabel').pack(anchor='w', pady=(2, 14))

        # ① 文件选择
        ttk.Label(main, text='① 选择标签预览文件（preview.html）', style='Info.TLabel').pack(anchor='w')
        row = ttk.Frame(main)
        row.pack(fill='x', pady=(6, 14))
        self.file_box = ttk.Combobox(row, state='readonly')
        self.file_box.pack(side='left', fill='x', expand=True)
        self.file_box.bind('<<ComboboxSelected>>', lambda e: self.on_file_change())
        ttk.Button(row, text='浏览...', command=self.browse_file).pack(side='left', padx=(6, 0))

        # ② 文件信息
        info = ttk.LabelFrame(main, text=' 文件信息 ', padding=10)
        info.pack(fill='both', expand=True)
        self.total_var = tk.StringVar(value='未选择文件')
        ttk.Label(info, textvariable=self.total_var, style='Ok.TLabel').pack(anchor='w')

        codes_frame = ttk.Frame(info)
        codes_frame.pack(fill='both', expand=True, pady=(8, 0))
        scroll = ttk.Scrollbar(codes_frame)
        scroll.pack(side='right', fill='y')
        self.codes_list = tk.Listbox(codes_frame, height=7, font=(ui_font(), 11),
                                     yscrollcommand=scroll.set, activestyle='none',
                                     highlightthickness=0, borderwidth=0)
        self.codes_list.pack(side='left', fill='both', expand=True)
        scroll.config(command=self.codes_list.yview)

        # ③ 份数
        copies_row = ttk.Frame(main)
        copies_row.pack(fill='x', pady=(16, 4))
        ttk.Label(copies_row, text='② 每个标签打印份数', style='Info.TLabel').pack(side='left')
        self.copies_var = tk.StringVar(value='1')
        spin = ttk.Spinbox(copies_row, from_=1, to=MAX_COPIES, width=6,
                           textvariable=self.copies_var, justify='center')
        spin.pack(side='left', padx=(10, 0))
        ttk.Label(copies_row, text='（填 2 则按 001、001、002、002 排列）',
                  style='Sub.TLabel').pack(side='left', padx=(8, 0))

        # ④ 生成按钮
        self.gen_btn = ttk.Button(main, text='生成 Excel 表格', style='Big.TButton',
                                  command=self.generate)
        self.gen_btn.pack(fill='x', pady=(16, 10))

        # 状态栏
        status_row = ttk.Frame(main)
        status_row.pack(fill='x')
        self.status_var = tk.StringVar(value='')
        self.status_label = ttk.Label(status_row, textvariable=self.status_var, style='Info.TLabel')
        self.status_label.pack(side='left', anchor='w')
        self.open_btn = ttk.Button(status_row, text='打开文件夹', command=self.open_out_dir)
        self.open_btn.state(['disabled'])
        self.open_btn.pack(side='right')

        self.gen_btn.state(['disabled'])

    # ---------- 逻辑 ----------
    def scan_files(self):
        d = app_dir()
        try:
            files = sorted(f for f in os.listdir(d)
                           if f.lower().endswith(('.html', '.htm'))
                           and os.path.isfile(os.path.join(d, f)))
        except Exception:
            files = []
        self.file_box['values'] = files
        if files:
            default = 'preview.html' if 'preview.html' in files else files[0]
            self.file_box.set(default)
            self.on_file_change()
        else:
            self.total_var.set('当前文件夹下没有 html 文件，请点"浏览..."选择')

    def browse_file(self):
        path = filedialog.askopenfilename(
            title='请选择标签预览文件（preview.html）',
            initialdir=app_dir(),
            filetypes=[('HTML 文件', '*.html *.htm'), ('所有文件', '*.*')])
        if not path:
            return
        # 把所选文件加入下拉框并选中
        values = list(self.file_box['values'])
        name = os.path.basename(path)
        if name not in values:
            values.append(name)
            self.file_box['values'] = values
        self.file_box.set(name)
        self.on_file_change()

    def on_file_change(self):
        name = self.file_box.get()
        if not name:
            return
        path = os.path.join(app_dir(), name)
        if not os.path.isfile(path):
            self.total_var.set('文件不存在：%s' % path)
            self.gen_btn.state(['disabled'])
            return
        self.src = path
        self.status_var.set('')
        self.open_btn.state(['disabled'])
        try:
            labels = core.parse_file(path)
            codes = core.get_unique_codes(labels)
        except Exception as e:
            self.total_var.set('解析失败：%s' % e)
            self.gen_btn.state(['disabled'])
            return
        self.total = len(labels)
        self.total_var.set('共 %d 个标签' % len(labels))
        self.codes_list.delete(0, 'end')
        for i, c in enumerate(codes, 1):
            self.codes_list.insert('end', '%d.  %s' % (i, c or '(未识别)'))
        if labels:
            self.gen_btn.state(['!disabled'])
        else:
            self.total_var.set('文件中没有找到标签数据')
            self.gen_btn.state(['disabled'])

    def generate(self):
        if not self.src:
            messagebox.showwarning(APP_TITLE, '请先选择文件')
            return
        try:
            copies = int(self.copies_var.get())
        except ValueError:
            copies = 1
        copies = max(1, min(MAX_COPIES, copies))
        self.copies_var.set(str(copies))

        self.gen_btn.state(['disabled'])
        self.open_btn.state(['disabled'])
        self.status_label.configure(style='Info.TLabel')
        self.status_var.set('正在生成，请稍候...')
        threading.Thread(target=self._worker, args=(copies,), daemon=True).start()

    def _worker(self, copies):
        try:
            src_dir = os.path.dirname(self.src)
            dst = os.path.join(src_dir, OUTPUT_NAME)
            tmp = dst + '.tmp'
            n = core.process(self.src, tmp, copies)
            os.replace(tmp, dst)
            self.root.after(0, lambda: self._on_done(n, dst, copies))
        except Exception as e:
            err = str(e)
            self.root.after(0, lambda: self._on_fail(err))

    def _on_done(self, n, dst, copies):
        self.gen_btn.state(['!disabled'])
        self.open_btn.state(['!disabled'])
        self.out_dir = os.path.dirname(dst)
        self.status_label.configure(style='Ok.TLabel')
        self.status_var.set('生成成功：共 %d 个标签（%d 个唯一码 × %d 份）' % (n, self.total, copies))

    def _on_fail(self, err):
        self.gen_btn.state(['!disabled'])
        self.status_label.configure(style='Err.TLabel')
        self.status_var.set('生成失败：%s' % err)

    def open_out_dir(self):
        d = getattr(self, 'out_dir', None) or os.path.dirname(self.src)
        open_folder(d)


def main():
    # macOS 系统自带的 Python 3.9 附带的 Tk 8.5 在 macOS 15 上会直接崩溃退出，先拦截并给出提示
    if sys.platform == 'darwin' and tk.TkVersion < 8.6:
        print('当前 Python 自带的 Tk 版本为 %s，在 macOS 15 上无法打开窗口。\n'
              '请改用 Homebrew 版 Python：\n'
              '    brew install python-tk@3.12\n'
              '    /opt/homebrew/bin/python3.12 label_gui.py' % tk.TkVersion)
        return
    try:
        root = tk.Tk()
    except Exception as e:
        # 无图形环境时给出提示（如从无窗口的终端运行）
        print('无法创建窗口：%s' % e)
        return
    App(root)
    root.mainloop()


if __name__ == '__main__':
    main()
